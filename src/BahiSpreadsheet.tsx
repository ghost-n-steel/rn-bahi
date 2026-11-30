import React, {
  forwardRef,
  memo,
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import {
  FlatList,
  KeyboardAvoidingView,
  Modal,
  Platform,
  Pressable,
  ScrollView,
  StyleSheet,
  Text,
  TextInput,
  TouchableOpacity,
  View,
} from 'react-native';
import { FORMULA_CATALOG, PALETTE_COLORS, ZOOM_LEVELS } from './constants';
import {
  colIndexToLetter,
  computeSheetValues,
  evaluateFormula,
  formatDisplayValue,
  parseCellId,
} from './formulaEngine';
import { flushWorkbook, loadWorkbook, saveWorkbook } from './storage';
import {
  BahiSpreadsheetProps,
  BahiSpreadsheetRef,
  CellFormat,
  CellFormatMap,
  CellGrid,
  SheetData,
  TextAlign,
  ThemeMode,
} from './types';

interface HistorySnapshot {
  data: CellGrid;
  formats: CellFormatMap;
}

interface SelectionBounds {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

// Bitmask flags for range border edges (avoids allocating objects per cell)
const EDGE_TOP = 1;
const EDGE_BOTTOM = 2;
const EDGE_LEFT = 4;
const EDGE_RIGHT = 8;

const OVERSCAN_COLS = 3;
const OVERSCAN_ROWS = 14;

function getSelectionBounds(startId: string, endId?: string): SelectionBounds | null {
  const s = parseCellId(startId);
  if (!s) return null;
  const e = endId ? parseCellId(endId) : s;
  if (!e) return { minCol: s.colIndex, maxCol: s.colIndex, minRow: s.row, maxRow: s.row };
  return {
    minCol: Math.min(s.colIndex, e.colIndex),
    maxCol: Math.max(s.colIndex, e.colIndex),
    minRow: Math.min(s.row, e.row),
    maxRow: Math.max(s.row, e.row),
  };
}

function getSelectedCellIds(startId: string, endId?: string): string[] {
  const bounds = getSelectionBounds(startId, endId);
  if (!bounds) return [startId];
  const total = (bounds.maxCol - bounds.minCol + 1) * (bounds.maxRow - bounds.minRow + 1);
  if (total > 10000) return [startId];
  const ids: string[] = [];
  for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
    const col = colIndexToLetter(c);
    for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
      ids.push(`${col}${r}`);
    }
  }
  return ids;
}

function formatSelectionLabel(startId: string, endId?: string): string {
  if (!endId || endId === startId) return startId;
  const bounds = getSelectionBounds(startId, endId);
  if (!bounds) return startId;
  const tl = `${colIndexToLetter(bounds.minCol)}${bounds.minRow}`;
  const br = `${colIndexToLetter(bounds.maxCol)}${bounds.maxRow}`;
  return tl === br ? tl : `${tl}:${br}`;
}

interface PaletteTheme {
  bg: string;
  toolbarBg: string;
  toolbarBtnBg: string;
  toolbarBorder: string;
  toolbarDivider: string;
  toolbarIcon: string;
  toolbarActiveBg: string;
  toolbarActiveText: string;
  formulaBarBg: string;
  border: string;
  gridBorder: string;
  headerBg: string;
  headerText: string;
  activeHeaderBg: string;
  activeHeaderText: string;
  cellBg: string;
  cellText: string;
  selectedRangeBg: string;
  selectionBorder: string;
  formulaText: string;
  errorText: string;
  sheetBarBg: string;
  sheetTabActiveBg: string;
  sheetTabInactiveBg: string;
  sheetTabActiveText: string;
  sheetTabText: string;
  emeraldAccent: string;
  popoverBg: string;
  inputBg: string;
  mutedText: string;
  helpBg: string;
  helpBorder: string;
  helpTitle: string;
}

// --- Crisp Vector-Style Alignment Icon ---
const AlignIcon = memo(({ type, color }: { type: TextAlign; color: string }) => {
  const alignItems =
    type === 'left' ? 'flex-start' : type === 'center' ? 'center' : 'flex-end';
  return (
    <View style={[styles.alignIconWrap, { alignItems }]}>
      <View style={[styles.alignLineLong, { backgroundColor: color }]} />
      <View style={[styles.alignLineShort, { backgroundColor: color }]} />
      <View style={[styles.alignLineLong, { backgroundColor: color }]} />
    </View>
  );
});
AlignIcon.displayName = 'AlignIcon';

// --- Memoized Column & Row Header Cells ---

interface ColHeaderCellProps {
  col: string;
  width: number;
  height: number;
  isActive: boolean;
  palette: PaletteTheme;
  onPressCol: (col: string) => void;
}

const ColHeaderCell = memo(
  ({ col, width, height, isActive, palette, onPressCol }: ColHeaderCellProps) => (
    <Pressable
      onPress={() => onPressCol(col)}
      style={[
        styles.colHeaderCell,
        {
          width,
          height,
          backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
          borderColor: palette.gridBorder,
        },
        isActive && {
          borderBottomColor: palette.selectionBorder,
          borderBottomWidth: 2,
        },
      ]}
    >
      <Text
        numberOfLines={1}
        style={[
          styles.headerText,
          { color: isActive ? palette.activeHeaderText : palette.headerText },
          isActive && styles.headerTextBold,
        ]}
      >
        {col}
      </Text>
    </Pressable>
  )
);

ColHeaderCell.displayName = 'ColHeaderCell';

interface RowHeaderCellProps {
  rowNum: number;
  width: number;
  height: number;
  isActive: boolean;
  palette: PaletteTheme;
  onPressRow: (rowNum: number) => void;
}

const RowHeaderCell = memo(
  ({ rowNum, width, height, isActive, palette, onPressRow }: RowHeaderCellProps) => (
    <Pressable
      onPress={() => onPressRow(rowNum)}
      style={[
        styles.rowHeaderCell,
        {
          width,
          height,
          backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
          borderColor: palette.gridBorder,
        },
        isActive && {
          borderRightColor: palette.selectionBorder,
          borderRightWidth: 2,
        },
      ]}
    >
      <Text
        numberOfLines={1}
        style={[
          styles.headerText,
          { color: isActive ? palette.activeHeaderText : palette.headerText },
          isActive && styles.headerTextBold,
        ]}
      >
        {rowNum}
      </Text>
    </Pressable>
  )
);

RowHeaderCell.displayName = 'RowHeaderCell';

// --- Memoized Grid Cell ---

interface GridCellProps {
  cellId: string;
  width: number;
  height: number;
  displayText: string;
  rawText: string;
  cellFormat?: CellFormat;
  isSelected: boolean;
  isInRange: boolean;
  rangeEdgeMask: number;
  isEditing: boolean;
  editingText: string;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onChangeInline: (text: string) => void;
  onInlineKeyAction: (key: string, shiftKey: boolean) => void;
  onBlurInline: () => void;
}

const GridCell = memo(
  ({
    cellId,
    width,
    height,
    displayText,
    rawText,
    cellFormat,
    isSelected,
    isInRange,
    rangeEdgeMask,
    isEditing,
    editingText,
    zoomScale,
    palette,
    onPressCell,
    onChangeInline,
    onInlineKeyAction,
    onBlurInline,
  }: GridCellProps) => {
    const isFormula = rawText.startsWith('=');
    const isErrorVal = displayText.startsWith('#');
    const enterHandledRef = useRef(false);

    const isNumeric =
      !cellFormat?.align &&
      displayText !== '' &&
      !isErrorVal &&
      !isNaN(Number(displayText.replace(/[$,%\s]/g, '')));

    const textAlign: TextAlign = cellFormat?.align || (isNumeric ? 'right' : 'left');
    const baseFontSize = cellFormat?.fontSize ?? 10;
    const scaledFontSize = Math.max(9, Math.round(baseFontSize * 1.3 * zoomScale));

    const bgColor = cellFormat?.bgColor
      ? cellFormat.bgColor
      : isInRange && !isSelected
        ? palette.selectedRangeBg
        : palette.cellBg;

    const textColor = isErrorVal
      ? palette.errorText
      : cellFormat?.textColor
        ? cellFormat.textColor
        : isFormula
          ? palette.formulaText
          : palette.cellText;

    const hasBoxBorder = cellFormat?.border === 'box' || cellFormat?.border === 'all';
    const hasBottomBorder = cellFormat?.border === 'bottom';

    const edgeTop = (rangeEdgeMask & EDGE_TOP) !== 0;
    const edgeBottom = (rangeEdgeMask & EDGE_BOTTOM) !== 0;
    const edgeLeft = (rangeEdgeMask & EDGE_LEFT) !== 0;
    const edgeRight = (rangeEdgeMask & EDGE_RIGHT) !== 0;

    return (
      <Pressable
        onPress={(e: any) => {
          onPressCell(cellId, Boolean(e?.nativeEvent?.shiftKey));
        }}
        style={[
          styles.cell,
          {
            width,
            height,
            backgroundColor: bgColor,
            borderColor: palette.gridBorder,
          },
          hasBoxBorder && {
            borderColor: palette.cellText,
            borderWidth: 1,
          },
          hasBottomBorder && {
            borderBottomColor: palette.cellText,
            borderBottomWidth: 1.5,
          },
          isInRange && !isSelected && {
            borderTopColor: edgeTop ? palette.selectionBorder : palette.gridBorder,
            borderBottomColor: edgeBottom ? palette.selectionBorder : palette.gridBorder,
            borderLeftColor: edgeLeft ? palette.selectionBorder : palette.gridBorder,
            borderRightColor: edgeRight ? palette.selectionBorder : palette.gridBorder,
            borderTopWidth: edgeTop ? 1.5 : 0.5,
            borderBottomWidth: edgeBottom ? 1.5 : 0.5,
            borderLeftWidth: edgeLeft ? 1.5 : 0.5,
            borderRightWidth: edgeRight ? 1.5 : 0.5,
          },
          isSelected && {
            borderColor: palette.selectionBorder,
            borderWidth: 2,
            zIndex: 10,
          },
        ]}
      >
        {isEditing ? (
          <TextInput
            autoFocus
            value={editingText}
            onChangeText={onChangeInline}
            onKeyPress={(e: any) => {
              const key = e?.nativeEvent?.key;
              if (key === 'Enter' || key === 'Tab' || key === 'Escape') {
                e?.preventDefault?.();
                e?.stopPropagation?.();
                enterHandledRef.current = true;
                onInlineKeyAction(key, Boolean(e?.nativeEvent?.shiftKey));
              }
            }}
            onSubmitEditing={() => {
              if (enterHandledRef.current) {
                enterHandledRef.current = false;
                return;
              }
              onInlineKeyAction('Enter', false);
            }}
            onBlur={() => {
              if (enterHandledRef.current) {
                enterHandledRef.current = false;
                return;
              }
              onBlurInline();
            }}
            autoCapitalize="none"
            autoCorrect={false}
            returnKeyType="next"
            style={[
              styles.inlineInput,
              {
                color: palette.cellText,
                fontSize: scaledFontSize,
                fontWeight: cellFormat?.bold ? '700' : '400',
                fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                textAlign,
              },
              Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
            ]}
          />
        ) : displayText !== '' ? (
          <Text
            numberOfLines={1}
            style={[
              styles.cellText,
              {
                color: textColor,
                fontSize: scaledFontSize,
                fontWeight: cellFormat?.bold ? '700' : '400',
                fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                textDecorationLine: cellFormat?.strikethrough ? 'line-through' : 'none',
                textAlign,
              },
            ]}
          >
            {displayText}
          </Text>
        ) : null}

        {isSelected && !isEditing && (
          <View
            pointerEvents="none"
            style={[
              styles.fillHandle,
              {
                backgroundColor: palette.selectionBorder,
                borderColor: palette.cellBg,
              },
            ]}
          />
        )}
      </Pressable>
    );
  }
);

GridCell.displayName = 'GridCell';

// --- Memoized 2D-Virtualized Grid Row ---

interface GridRowProps {
  rowNum: number;
  visibleColStart: number;
  visibleColEnd: number;
  colLetters: string[];
  cellWidth: number;
  cellHeight: number;
  data: CellGrid;
  computedValues: Record<string, string>;
  formats: CellFormatMap;
  selectedCol: number;
  editingCol: number;
  editingText: string;
  rangeMinCol: number;
  rangeMaxCol: number;
  rangeRowEdgeMask: number;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onChangeInline: (text: string) => void;
  onInlineKeyAction: (key: string, shiftKey: boolean) => void;
  onBlurInline: () => void;
}

const GridRow = memo(
  ({
    rowNum,
    visibleColStart,
    visibleColEnd,
    colLetters,
    cellWidth,
    cellHeight,
    data,
    computedValues,
    formats,
    selectedCol,
    editingCol,
    editingText,
    rangeMinCol,
    rangeMaxCol,
    rangeRowEdgeMask,
    zoomScale,
    palette,
    onPressCell,
    onChangeInline,
    onInlineKeyAction,
    onBlurInline,
  }: GridRowProps) => {
    const rowInRange = rangeMinCol !== -1;
    const leftSpacerWidth = visibleColStart * cellWidth;
    const slicedCols = colLetters.slice(visibleColStart, visibleColEnd + 1);

    return (
      <View style={styles.row}>
        {leftSpacerWidth > 0 && <View style={{ width: leftSpacerWidth, height: cellHeight }} />}
        {slicedCols.map((col, offsetIdx) => {
          const colIdx = visibleColStart + offsetIdx;
          const cellId = `${col}${rowNum}`;
          const rawVal = data[cellId] || '';
          const compVal = computedValues[cellId] ?? rawVal;
          const fmt = formats[cellId];
          const displayText = compVal ? formatDisplayValue(compVal, fmt) : '';

          const isSelected = selectedCol === colIdx;
          const isEditing = editingCol === colIdx;
          const isInRange = rowInRange && colIdx >= rangeMinCol && colIdx <= rangeMaxCol;

          let rangeEdgeMask = 0;
          if (isInRange) {
            rangeEdgeMask = rangeRowEdgeMask;
            if (colIdx === rangeMinCol) rangeEdgeMask |= EDGE_LEFT;
            if (colIdx === rangeMaxCol) rangeEdgeMask |= EDGE_RIGHT;
          }

          return (
            <GridCell
              key={cellId}
              cellId={cellId}
              width={cellWidth}
              height={cellHeight}
              displayText={displayText}
              rawText={rawVal}
              cellFormat={fmt}
              isSelected={isSelected}
              isInRange={isInRange}
              rangeEdgeMask={rangeEdgeMask}
              isEditing={isEditing}
              editingText={isEditing ? editingText : ''}
              zoomScale={zoomScale}
              palette={palette}
              onPressCell={onPressCell}
              onChangeInline={onChangeInline}
              onInlineKeyAction={onInlineKeyAction}
              onBlurInline={onBlurInline}
            />
          );
        })}
      </View>
    );
  }
);

GridRow.displayName = 'GridRow';

// --- Main Spreadsheet Component ---

export const BahiSpreadsheet = forwardRef<BahiSpreadsheetRef, BahiSpreadsheetProps>(
  (
    {
      rows = 50,
      columns = 26,
      initialData = {},
      initialSheets,
      onChange,
      onSheetsChange,
      onSelectCell,
      onThemeChange,
      enableFormulas = true,
      accentColor,
      cellWidth = 108,
      cellHeight = 32,
      headerWidth = 52,
      showToolbar = true,
      showFormulaBar = true,
      showSheetTabs = true,
      showThemeToggle = true,
      persistKey = 'rn-bahi-workbook-v1',
      style,
      readOnly = false,
      theme = 'light',
      isDark = false,
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const initialThemeProp: ThemeMode = isDark || theme === 'dark' ? 'dark' : 'light';
    const defaultColCount = Array.isArray(columns) ? columns.length : Math.max(1, columns);

    // Initialize workbook from persisted store -> initialSheets -> initialData
    const initialWorkbook = useMemo(() => {
      const persisted = loadWorkbook(persistKey);
      if (persisted && persisted.sheets.length > 0) {
        return persisted;
      }
      if (initialSheets && initialSheets.length > 0) {
        return {
          sheets: initialSheets.map((s) => ({
            ...s,
            data: s.data || {},
            formats: s.formats || {},
            rowCount: s.rowCount ?? rows,
            colCount: s.colCount ?? defaultColCount,
            selectedCell: s.selectedCell || 'A1',
          })),
          activeSheetId: initialSheets[0].id,
          zoom: 100,
          themeMode: initialThemeProp,
        };
      }
      const firstSheet: SheetData = {
        id: 'sheet-1',
        name: 'Sheet1',
        data: initialData || {},
        formats: {},
        rowCount: rows,
        colCount: defaultColCount,
        selectedCell: 'A1',
      };
      return {
        sheets: [firstSheet],
        activeSheetId: firstSheet.id,
        zoom: 100,
        themeMode: initialThemeProp,
      };
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    const [sheets, setSheets] = useState<SheetData[]>(initialWorkbook.sheets);
    const [activeSheetId, setActiveSheetId] = useState<string>(initialWorkbook.activeSheetId);
    const [zoom, setZoom] = useState<number>(initialWorkbook.zoom || 100);
    const [themeMode, setThemeMode] = useState<ThemeMode>(
      initialWorkbook.themeMode || initialThemeProp
    );

    // Sync if parent explicitly changes theme/isDark props
    useEffect(() => {
      if (isDark) setThemeMode('dark');
    }, [isDark]);

    const darkMode = themeMode === 'dark';
    const resolvedAccent = accentColor || (darkMode ? '#6366f1' : '#4f46e5');

    // Undo/Redo stacks keyed by sheetId
    const [undoMap, setUndoMap] = useState<Record<string, HistorySnapshot[]>>({});
    const [redoMap, setRedoMap] = useState<Record<string, HistorySnapshot[]>>({});

    // Local editing draft state
    const [editingCell, setEditingCell] = useState<string | null>(null);
    const [inlineText, setInlineText] = useState<string>('');
    const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
    const [nameBoxText, setNameBoxText] = useState<string>('A1');
    const [isNameBoxFocused, setIsNameBoxFocused] = useState<boolean>(false);
    const [isFormulaBarFocused, setIsFormulaBarFocused] = useState<boolean>(false);

    // Vicharhub-style collapsible Formulas Help banner & quick row adder
    const [showFormulasHelp, setShowFormulasHelp] = useState<boolean>(false);
    const [rowsToAddText, setRowsToAddText] = useState<string>('10');

    // Popover / Menu states
    const [activePopover, setActivePopover] = useState<
      'none' | 'zoom' | 'textColor' | 'fillColor' | 'sheetList' | 'sheetMenu' | 'csvModal'
    >('none');
    const [csvExportText, setCsvExportText] = useState<string>('');
    const [menuSheetId, setMenuSheetId] = useState<string | null>(null);
    const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
    const [renameText, setRenameText] = useState<string>('');

    // 2D Virtualization viewport & window states
    const [gridSize, setGridSize] = useState<{ width: number; height: number }>({
      width: 960,
      height: 600,
    });
    const [colWindow, setColWindow] = useState<{ start: number; end: number }>({
      start: 0,
      end: Math.min(defaultColCount - 1, 16),
    });
    const [rowWindow, setRowWindow] = useState<{ start: number; end: number }>({
      start: 0,
      end: Math.min(rows - 1, 36),
    });

    // Refs
    const containerRef = useRef<any>(null);
    const flatListRef = useRef<FlatList<number>>(null);
    const rowHeaderScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const horizontalScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const formulaInputRef = useRef<React.ComponentRef<typeof TextInput>>(null);
    const lastTapRef = useRef<{ cellId: string; time: number }>({ cellId: '', time: 0 });
    const inlineTextRef = useRef<string>('');
    const formulaDraftRef = useRef<string | null>(null);
    const formulaEnterHandledRef = useRef<boolean>(false);
    const scrollXRef = useRef<number>(0);
    const scrollYRef = useRef<number>(0);

    const activeSheet = useMemo(
      () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
      [sheets, activeSheetId]
    );

    const currentRows = activeSheet.rowCount ?? rows;
    const currentCols = activeSheet.colCount ?? defaultColCount;

    const colLetters = useMemo(() => {
      if (Array.isArray(columns)) {
        if (currentCols <= columns.length) return columns.slice(0, currentCols);
        const extra = Array.from(
          { length: currentCols - columns.length },
          (_, i) => colIndexToLetter(columns.length + i)
        );
        return [...columns, ...extra];
      }
      return Array.from({ length: currentCols }, (_, i) => colIndexToLetter(i));
    }, [columns, currentCols]);

    const rowIndices = useMemo(
      () => Array.from({ length: currentRows }, (_, i) => i + 1),
      [currentRows]
    );

    const selectedCell = activeSheet.selectedCell || 'A1';
    const selectionEnd = activeSheet.selectionEnd;
    const data = activeSheet.data;
    const formats = activeSheet.formats;

    const zoomScale = zoom / 100;
    const scaledCellWidth = Math.round(cellWidth * zoomScale);
    const scaledCellHeight = Math.round(cellHeight * zoomScale);
    const scaledHeaderWidth = Math.round(headerWidth * zoomScale);

    // Recompute visible col/row windows when viewport, zoom, or row/col counts change
    useEffect(() => {
      const visibleColsCount = Math.max(1, Math.ceil(gridSize.width / scaledCellWidth));
      const startCol = Math.max(0, Math.floor(scrollXRef.current / scaledCellWidth) - OVERSCAN_COLS);
      const endCol = Math.min(currentCols - 1, startCol + visibleColsCount + OVERSCAN_COLS * 2);
      setColWindow((prev) =>
        prev.start === startCol && prev.end === endCol ? prev : { start: startCol, end: endCol }
      );

      const visibleRowsCount = Math.max(1, Math.ceil(gridSize.height / scaledCellHeight));
      const startRow = Math.max(0, Math.floor(scrollYRef.current / scaledCellHeight) - OVERSCAN_ROWS);
      const endRow = Math.min(currentRows - 1, startRow + visibleRowsCount + OVERSCAN_ROWS * 2);
      setRowWindow((prev) =>
        prev.start === startRow && prev.end === endRow ? prev : { start: startRow, end: endRow }
      );
    }, [gridSize.width, gridSize.height, scaledCellWidth, scaledCellHeight, currentCols, currentRows]);

    // Persist workbook (memory immediate, localStorage debounced 300ms)
    useEffect(() => {
      saveWorkbook(persistKey, { sheets, activeSheetId, zoom, themeMode });
      if (onSheetsChange) {
        onSheetsChange(sheets, activeSheetId);
      }
    }, [sheets, activeSheetId, zoom, themeMode, persistKey, onSheetsChange]);

    // Flush storage on unmount & browser tab hide/unload
    useEffect(() => {
      if (Platform.OS === 'web') {
        const g = globalThis as any;
        const handleFlush = () => flushWorkbook(persistKey);
        g.addEventListener?.('beforeunload', handleFlush);
        g.document?.addEventListener?.('visibilitychange', handleFlush);
        return () => {
          handleFlush();
          g.removeEventListener?.('beforeunload', handleFlush);
          g.document?.removeEventListener?.('visibilitychange', handleFlush);
        };
      }
      return () => {
        flushWorkbook(persistKey);
      };
    }, [persistKey]);

    // Sync Name Box display when selection changes
    useEffect(() => {
      if (!isNameBoxFocused) {
        setNameBoxText(formatSelectionLabel(selectedCell, selectionEnd));
      }
    }, [selectedCell, selectionEnd, isNameBoxFocused]);

    // Cross-sheet map for formulas like =Sheet2!A1
    const sheetsByName = useMemo(() => {
      const map: Record<string, CellGrid> = {};
      for (const s of sheets) {
        map[s.name] = s.data;
      }
      return map;
    }, [sheets]);

    // Compute all formulas on active sheet once per data commit
    const computedValues = useMemo(() => {
      if (!enableFormulas) return data;
      return computeSheetValues(data, sheetsByName, activeSheet.name);
    }, [enableFormulas, data, sheetsByName, activeSheet.name]);

    const selectionBounds = useMemo(
      () => getSelectionBounds(selectedCell, selectionEnd),
      [selectedCell, selectionEnd]
    );

    const selectedParsed = useMemo(() => parseCellId(selectedCell), [selectedCell]);
    const editingParsed = useMemo(
      () => (editingCell ? parseCellId(editingCell) : null),
      [editingCell]
    );

    // Vicharhub-inspired crisp Zinc + Indigo/Emerald Palette
    const palette: PaletteTheme = useMemo(
      () => ({
        bg: darkMode ? '#09090b' : '#ffffff',
        toolbarBg: darkMode ? '#18181b' : '#f4f4f5',
        toolbarBtnBg: darkMode ? '#27272a' : '#ffffff',
        toolbarBorder: darkMode ? '#27272a' : '#e4e4e7',
        toolbarDivider: darkMode ? '#3f3f46' : '#d4d4d8',
        toolbarIcon: darkMode ? '#e4e4e7' : '#27272a',
        toolbarActiveBg: darkMode ? 'rgba(99, 102, 241, 0.28)' : '#e0e7ff',
        toolbarActiveText: darkMode ? '#a5b4fc' : '#4338ca',
        formulaBarBg: darkMode ? '#09090b' : '#ffffff',
        border: darkMode ? '#27272a' : '#e4e4e7',
        gridBorder: darkMode ? '#27272a' : '#e4e4e7',
        headerBg: darkMode ? '#09090b' : '#f4f4f5',
        headerText: darkMode ? '#a1a1aa' : '#52525b',
        activeHeaderBg: darkMode ? 'rgba(99, 102, 241, 0.25)' : '#e0e7ff',
        activeHeaderText: darkMode ? '#c7d2fe' : '#3730a3',
        cellBg: darkMode ? '#18181b' : '#ffffff',
        cellText: darkMode ? '#f4f4f5' : '#18181b',
        selectedRangeBg: darkMode ? 'rgba(99, 102, 241, 0.20)' : 'rgba(79, 70, 229, 0.08)',
        selectionBorder: resolvedAccent,
        formulaText: darkMode ? '#f4f4f5' : '#18181b',
        errorText: '#ef4444',
        sheetBarBg: darkMode ? '#18181b' : '#f4f4f5',
        sheetTabActiveBg: darkMode ? '#09090b' : '#ffffff',
        sheetTabInactiveBg: darkMode ? '#27272a' : '#e4e4e7',
        sheetTabActiveText: darkMode ? '#f4f4f5' : '#18181b',
        sheetTabText: darkMode ? '#a1a1aa' : '#52525b',
        emeraldAccent: darkMode ? '#34d399' : '#059669',
        popoverBg: darkMode ? '#18181b' : '#ffffff',
        inputBg: darkMode ? '#18181b' : '#fafafa',
        mutedText: darkMode ? '#a1a1aa' : '#71717a',
        helpBg: darkMode ? 'rgba(49, 46, 129, 0.22)' : '#eef2ff',
        helpBorder: darkMode ? '#312e81' : '#c7d2fe',
        helpTitle: darkMode ? '#a5b4fc' : '#312e81',
      }),
      [darkMode, resolvedAccent]
    );

    const focusGridContainer = useCallback(() => {
      if (Platform.OS === 'web') {
        requestAnimationFrame(() => {
          containerRef.current?.focus?.();
        });
      }
    }, []);

    // --- History / Mutation Helpers ---

    const pushUndoSnapshot = useCallback(
      (sheetId: string, snapshot: HistorySnapshot) => {
        setUndoMap((prev) => {
          const stack = prev[sheetId] || [];
          return {
            ...prev,
            [sheetId]: [
              ...stack.slice(-49),
              { data: { ...snapshot.data }, formats: { ...snapshot.formats } },
            ],
          };
        });
        setRedoMap((prev) => ({ ...prev, [sheetId]: [] }));
      },
      []
    );

    const updateActiveSheet = useCallback(
      (updater: (sheet: SheetData) => SheetData, recordUndo = false) => {
        setSheets((prevSheets) =>
          prevSheets.map((s) => {
            if (s.id !== activeSheetId) return s;
            if (recordUndo) {
              pushUndoSnapshot(s.id, { data: s.data, formats: s.formats });
            }
            const next = updater(s);
            if (onChange && (next.data !== s.data || next.formats !== s.formats)) {
              onChange(next.data, next);
            }
            return next;
          })
        );
      },
      [activeSheetId, onChange, pushUndoSnapshot]
    );

    const setCellValueDirect = useCallback(
      (cellId: string, val: string, withUndo = true) => {
        if (readOnly) return;
        updateActiveSheet((s) => {
          const existing = s.data[cellId] || '';
          if (existing === val) return s;
          const nextData = { ...s.data };
          if (val === '') {
            delete nextData[cellId];
          } else {
            nextData[cellId] = val;
          }
          return { ...s, data: nextData };
        }, withUndo);
      },
      [readOnly, updateActiveSheet]
    );

    const commitPendingEdits = useCallback(() => {
      if (editingCell) {
        const val = inlineTextRef.current;
        if ((data[editingCell] || '') !== val) {
          setCellValueDirect(editingCell, val, true);
        }
        setEditingCell(null);
        inlineTextRef.current = '';
        setInlineText('');
      }
      if (formulaDraftRef.current !== null) {
        const val = formulaDraftRef.current;
        if ((data[selectedCell] || '') !== val) {
          setCellValueDirect(selectedCell, val, true);
        }
        formulaDraftRef.current = null;
        setFormulaDraft(null);
      }
    }, [editingCell, data, selectedCell, setCellValueDirect]);

    const scrollToCellIfNeeded = useCallback(
      (cellId: string) => {
        const parsed = parseCellId(cellId);
        if (!parsed) return;

        // Vertical scroll check: only scroll if target row is near/outside viewport
        const rowIndex = Math.max(0, Math.min(currentRows - 1, parsed.row - 1));
        const targetTop = rowIndex * scaledCellHeight;
        const targetBottom = targetTop + scaledCellHeight;
        const curY = scrollYRef.current;
        const viewH = gridSize.height - scaledCellHeight;

        if (targetTop < curY || targetBottom > curY + viewH) {
          const nextY = targetTop < curY ? targetTop : Math.max(0, targetBottom - viewH + scaledCellHeight);
          scrollYRef.current = nextY;
          flatListRef.current?.scrollToOffset({ offset: nextY, animated: false });
          rowHeaderScrollRef.current?.scrollTo({ y: nextY, animated: false });

          const visibleRowsCount = Math.max(1, Math.ceil(gridSize.height / scaledCellHeight));
          const startRow = Math.max(0, Math.floor(nextY / scaledCellHeight) - OVERSCAN_ROWS);
          const endRow = Math.min(currentRows - 1, startRow + visibleRowsCount + OVERSCAN_ROWS * 2);
          setRowWindow({ start: startRow, end: endRow });
        }

        // Horizontal scroll check
        const targetLeft = parsed.colIndex * scaledCellWidth;
        const targetRight = targetLeft + scaledCellWidth;
        const curX = scrollXRef.current;
        const viewW = gridSize.width;

        if (targetLeft < curX || targetRight > curX + viewW) {
          const nextX = targetLeft < curX ? targetLeft : Math.max(0, targetRight - viewW + scaledCellWidth);
          scrollXRef.current = nextX;
          horizontalScrollRef.current?.scrollTo({ x: nextX, animated: false });

          const visibleColsCount = Math.max(1, Math.ceil(viewW / scaledCellWidth));
          const startCol = Math.max(0, Math.floor(nextX / scaledCellWidth) - OVERSCAN_COLS);
          const endCol = Math.min(currentCols - 1, startCol + visibleColsCount + OVERSCAN_COLS * 2);
          setColWindow({ start: startCol, end: endCol });
        }
      },
      [currentRows, currentCols, scaledCellHeight, scaledCellWidth, gridSize.height, gridSize.width]
    );

    const selectCellTarget = useCallback(
      (cellId: string, extendRange = false, shouldScroll = false) => {
        updateActiveSheet((s) => ({
          ...s,
          selectedCell: extendRange ? s.selectedCell || cellId : cellId,
          selectionEnd: extendRange ? cellId : undefined,
        }));
        if (shouldScroll) {
          scrollToCellIfNeeded(cellId);
        }
        if (onSelectCell) {
          const raw = data[cellId] || '';
          const comp = computedValues[cellId] ?? raw;
          onSelectCell(cellId, raw, comp);
        }
      },
      [updateActiveSheet, scrollToCellIfNeeded, onSelectCell, data, computedValues]
    );

    const handleUndo = useCallback(() => {
      commitPendingEdits();
      const stack = undoMap[activeSheetId] || [];
      if (stack.length === 0) return;
      const previous = stack[stack.length - 1];
      setUndoMap((prev) => ({ ...prev, [activeSheetId]: stack.slice(0, -1) }));
      setRedoMap((prev) => ({
        ...prev,
        [activeSheetId]: [
          ...(prev[activeSheetId] || []),
          { data: { ...data }, formats: { ...formats } },
        ],
      }));
      updateActiveSheet((s) => ({
        ...s,
        data: previous.data,
        formats: previous.formats,
      }));
    }, [commitPendingEdits, undoMap, activeSheetId, data, formats, updateActiveSheet]);

    const handleRedo = useCallback(() => {
      commitPendingEdits();
      const stack = redoMap[activeSheetId] || [];
      if (stack.length === 0) return;
      const next = stack[stack.length - 1];
      setRedoMap((prev) => ({ ...prev, [activeSheetId]: stack.slice(0, -1) }));
      setUndoMap((prev) => ({
        ...prev,
        [activeSheetId]: [
          ...(prev[activeSheetId] || []),
          { data: { ...data }, formats: { ...formats } },
        ],
      }));
      updateActiveSheet((s) => ({
        ...s,
        data: next.data,
        formats: next.formats,
      }));
    }, [commitPendingEdits, redoMap, activeSheetId, data, formats, updateActiveSheet]);

    // --- Add Rows & Columns ---

    const handleAddRows = useCallback(
      (count = 10) => {
        if (readOnly) return;
        const n = Math.max(1, Math.min(5000, Math.floor(count) || 10));
        commitPendingEdits();
        updateActiveSheet((s) => ({
          ...s,
          rowCount: (s.rowCount ?? rows) + n,
        }));
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows]
    );

    const handleAddColumns = useCallback(
      (count = 1) => {
        if (readOnly) return;
        const n = Math.max(1, Math.min(1000, Math.floor(count) || 1));
        commitPendingEdits();
        updateActiveSheet((s) => ({
          ...s,
          colCount: (s.colCount ?? defaultColCount) + n,
        }));
      },
      [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount]
    );

    // --- Stable Callback Refs for Zero-Churn Memoization ---

    const stateRef = useRef({
      editingCell,
      selectedCell,
      selectionEnd,
      readOnly,
      data,
      currentRows,
      currentCols,
      colLetters,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
      focusGridContainer,
    });
    stateRef.current = {
      editingCell,
      selectedCell,
      selectionEnd,
      readOnly,
      data,
      currentRows,
      currentCols,
      colLetters,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
      focusGridContainer,
    };

    const handlePressCell = useCallback((cellId: string, shiftKey: boolean) => {
      const st = stateRef.current;
      if (st.activePopover !== 'none') setActivePopover('none');

      if (st.editingCell && st.editingCell !== cellId) {
        st.commitPendingEdits();
      } else if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
        st.commitPendingEdits();
      }

      if (shiftKey) {
        st.selectCellTarget(cellId, true, false);
        st.focusGridContainer();
        return;
      }

      const now = Date.now();
      const isSecondTap =
        lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 450;
      const alreadySelected = st.selectedCell === cellId && !st.selectionEnd;

      lastTapRef.current = { cellId, time: now };

      if ((alreadySelected || isSecondTap) && !st.readOnly) {
        const val = st.data[cellId] || '';
        inlineTextRef.current = val;
        setInlineText(val);
        setEditingCell(cellId);
        return;
      }

      st.selectCellTarget(cellId, false, false);
      st.focusGridContainer();
    }, []);

    const handleChangeInline = useCallback((text: string) => {
      inlineTextRef.current = text;
      setInlineText(text);
    }, []);

    const handleInlineKeyAction = useCallback((key: string, shiftKey: boolean) => {
      const st = stateRef.current;
      const current = st.editingCell || st.selectedCell;

      if (key === 'Escape') {
        setEditingCell(null);
        inlineTextRef.current = '';
        setInlineText('');
        st.focusGridContainer();
        return;
      }

      st.commitPendingEdits();
      const parsed = parseCellId(current);
      if (parsed) {
        if (key === 'Enter') {
          const nextRow = shiftKey
            ? Math.max(1, parsed.row - 1)
            : Math.min(st.currentRows, parsed.row + 1);
          st.selectCellTarget(`${parsed.col}${nextRow}`, false, true);
        } else if (key === 'Tab') {
          const nextCol = shiftKey
            ? Math.max(0, parsed.colIndex - 1)
            : Math.min(st.currentCols - 1, parsed.colIndex + 1);
          st.selectCellTarget(`${colIndexToLetter(nextCol)}${parsed.row}`, false, true);
        }
      }
      st.focusGridContainer();
    }, []);

    const handleBlurInline = useCallback(() => {
      stateRef.current.commitPendingEdits();
    }, []);

    const handlePressColHeader = useCallback((col: string) => {
      const st = stateRef.current;
      st.commitPendingEdits();
      st.updateActiveSheet((s) => ({
        ...s,
        selectedCell: `${col}1`,
        selectionEnd: `${col}${st.currentRows}`,
      }));
      st.focusGridContainer();
    }, []);

    const handlePressRowHeader = useCallback((rowNum: number) => {
      const st = stateRef.current;
      st.commitPendingEdits();
      const firstCol = st.colLetters[0] || 'A';
      const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
      st.updateActiveSheet((s) => ({
        ...s,
        selectedCell: `${firstCol}${rowNum}`,
        selectionEnd: `${lastCol}${rowNum}`,
      }));
      st.focusGridContainer();
    }, []);

    // --- Formula Bar Handlers ---

    const handleFormulaBarChange = useCallback(
      (text: string) => {
        if (readOnly) return;
        formulaDraftRef.current = text;
        setFormulaDraft(text);
        if (editingCell === selectedCell) {
          inlineTextRef.current = text;
          setInlineText(text);
        }
      },
      [readOnly, editingCell, selectedCell]
    );

    const handleFormulaBarSubmit = useCallback(
      (shiftKey = false) => {
        commitPendingEdits();
        const parsed = parseCellId(selectedCell);
        if (parsed) {
          const nextRow = shiftKey
            ? Math.max(1, parsed.row - 1)
            : Math.min(currentRows, parsed.row + 1);
          selectCellTarget(`${parsed.col}${nextRow}`, false, true);
        }
        focusGridContainer();
      },
      [commitPendingEdits, selectedCell, currentRows, selectCellTarget, focusGridContainer]
    );

    // --- Export CSV ---

    const generateCSV = useCallback(() => {
      // Find max populated row & col so CSV isn't bloated with 1000 empty rows/cols
      let maxR = 1;
      let maxC = 1;
      for (const key of Object.keys(data)) {
        if (!data[key]) continue;
        const p = parseCellId(key);
        if (p) {
          if (p.row > maxR) maxR = p.row;
          if (p.colIndex + 1 > maxC) maxC = p.colIndex + 1;
        }
      }
      const lines: string[] = [];
      for (let r = 1; r <= maxR; r++) {
        const rowVals: string[] = [];
        for (let c = 0; c < maxC; c++) {
          const col = colIndexToLetter(c);
          const val = computedValues[`${col}${r}`] ?? data[`${col}${r}`] ?? '';
          rowVals.push(
            val.includes(',') || val.includes('"') || val.includes('\n')
              ? `"${val.replace(/"/g, '""')}"`
              : val
          );
        }
        lines.push(rowVals.join(','));
      }
      return lines.join('\n');
    }, [data, computedValues]);

    const handleExportCSV = useCallback(() => {
      commitPendingEdits();
      const csv = generateCSV();
      if (Platform.OS === 'web') {
        try {
          const g = globalThis as any;
          const doc = g.document;
          if (doc && g.Blob && g.URL) {
            const blob = new g.Blob([csv], { type: 'text/csv;charset=utf-8;' });
            const url = g.URL.createObjectURL(blob);
            const link = doc.createElement('a');
            link.href = url;
            link.download = `${activeSheet.name || 'Sheet'}.csv`;
            doc.body.appendChild(link);
            link.click();
            doc.body.removeChild(link);
            g.URL.revokeObjectURL(url);
            return;
          }
        } catch {
          // Fall back to modal preview
        }
      }
      setCsvExportText(csv);
      setActivePopover('csvModal');
    }, [commitPendingEdits, generateCSV, activeSheet.name]);

    // --- Toggle Theme ---

    const handleToggleTheme = useCallback(() => {
      const next: ThemeMode = darkMode ? 'light' : 'dark';
      setThemeMode(next);
      onThemeChange?.(next);
    }, [darkMode, onThemeChange]);

    // --- Imperative Ref API ---

    useImperativeHandle(ref, () => ({
      getCellValue: (cellId: string) => data[cellId] || '',
      getComputedValue: (cellId: string) =>
        enableFormulas
          ? computedValues[cellId] ?? evaluateFormula(data[cellId] || '', data, { sheetsByName })
          : data[cellId] || '',
      setCellValue: (cellId: string, val: string) => {
        setCellValueDirect(cellId, val, true);
      },
      getCellFormat: (cellId: string) => formats[cellId] || {},
      setCellFormat: (cellId: string, fmt: Partial<CellFormat>) => {
        updateActiveSheet(
          (s) => ({
            ...s,
            formats: {
              ...s.formats,
              [cellId]: { ...(s.formats[cellId] || {}), ...fmt },
            },
          }),
          true
        );
      },
      getData: () => data,
      setData: (newData: CellGrid) => {
        updateActiveSheet((s) => ({ ...s, data: newData }), true);
      },
      selectCell: (cellId: string) => {
        selectCellTarget(cellId, false, true);
      },
      clear: () => {
        updateActiveSheet((s) => ({ ...s, data: {}, formats: {} }), true);
      },
      undo: handleUndo,
      redo: handleRedo,
      addRows: handleAddRows,
      addColumns: handleAddColumns,
      getSheets: () => sheets,
      setActiveSheet: (idOrName: string) => {
        const target = sheets.find(
          (s) => s.id === idOrName || s.name.toLowerCase() === idOrName.toLowerCase()
        );
        if (target) {
          commitPendingEdits();
          setActiveSheetId(target.id);
        }
      },
      addSheet: (name?: string) => {
        handleAddSheet(name);
      },
      exportCSV: generateCSV,
    }));

    // --- Formatting Actions ---

    const applyFormatToSelection = useCallback(
      (updater: (prevFmt: CellFormat) => CellFormat) => {
        if (readOnly) return;
        commitPendingEdits();
        const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
          const nextFormats = { ...s.formats };
          for (const id of targetIds) {
            nextFormats[id] = updater(nextFormats[id] || {});
          }
          return { ...s, formats: nextFormats };
        }, true);
      },
      [readOnly, commitPendingEdits, selectedCell, selectionEnd, updateActiveSheet]
    );

    const clearFormattingOnSelection = useCallback(() => {
      if (readOnly) return;
      const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
      updateActiveSheet((s) => {
        const nextFormats = { ...s.formats };
        for (const id of targetIds) {
          delete nextFormats[id];
        }
        return { ...s, formats: nextFormats };
      }, true);
    }, [readOnly, selectedCell, selectionEnd, updateActiveSheet]);

    const activeFormat = formats[selectedCell] || {};

    const handleInsertFunction = useCallback(
      (fnName: string) => {
        setShowFormulasHelp(false);
        if (readOnly) return;
        commitPendingEdits();

        if (selectionEnd && selectionEnd !== selectedCell && selectionBounds) {
          const rangeStr = formatSelectionLabel(selectedCell, selectionEnd);
          const targetRow = Math.min(currentRows, selectionBounds.maxRow + 1);
          const targetCol = colIndexToLetter(selectionBounds.minCol);
          const targetCell = `${targetCol}${targetRow}`;
          const formula = `=${fnName}(${rangeStr})`;
          if (targetRow > selectionBounds.maxRow) {
            setCellValueDirect(targetCell, formula, true);
            selectCellTarget(targetCell, false, true);
            return;
          }
        }

        const prefix = fnName === 'TODAY' ? '=TODAY()' : `=${fnName}(`;
        if (fnName === 'TODAY') {
          setCellValueDirect(selectedCell, prefix, true);
        } else {
          inlineTextRef.current = prefix;
          setInlineText(prefix);
          setEditingCell(selectedCell);
        }
      },
      [
        readOnly,
        commitPendingEdits,
        selectionEnd,
        selectionBounds,
        currentRows,
        selectedCell,
        setCellValueDirect,
        selectCellTarget,
      ]
    );

    // --- Sheet Tab Management ---

    const handleAddSheet = useCallback(
      (customName?: string) => {
        commitPendingEdits();
        setActivePopover('none');
        setSheets((prev) => {
          let index = prev.length + 1;
          let candidate = customName || `Sheet${index}`;
          while (prev.some((s) => s.name.toLowerCase() === candidate.toLowerCase())) {
            index++;
            candidate = `Sheet${index}`;
          }
          const newSheet: SheetData = {
            id: `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            name: candidate,
            data: {},
            formats: {},
            rowCount: rows,
            colCount: defaultColCount,
            selectedCell: 'A1',
          };
          setActiveSheetId(newSheet.id);
          return [...prev, newSheet];
        });
      },
      [commitPendingEdits, rows, defaultColCount]
    );

    const handleSwitchSheet = useCallback(
      (sheetId: string) => {
        if (sheetId === activeSheetId) return;
        commitPendingEdits();
        setActivePopover('none');
        setActiveSheetId(sheetId);
      },
      [activeSheetId, commitPendingEdits]
    );

    const handleDuplicateSheet = useCallback((sheetId: string) => {
      setActivePopover('none');
      setSheets((prev) => {
        const src = prev.find((s) => s.id === sheetId);
        if (!src) return prev;
        let copyName = `Copy of ${src.name}`;
        let i = 2;
        while (prev.some((s) => s.name.toLowerCase() === copyName.toLowerCase())) {
          copyName = `Copy of ${src.name} (${i++})`;
        }
        const newSheet: SheetData = {
          id: `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          name: copyName,
          data: { ...src.data },
          formats: { ...src.formats },
          rowCount: src.rowCount ?? rows,
          colCount: src.colCount ?? defaultColCount,
          selectedCell: src.selectedCell || 'A1',
        };
        setActiveSheetId(newSheet.id);
        return [...prev, newSheet];
      });
    }, [rows, defaultColCount]);

    const handleDeleteSheet = useCallback(
      (sheetId: string) => {
        setActivePopover('none');
        setSheets((prev) => {
          if (prev.length <= 1) return prev;
          const idx = prev.findIndex((s) => s.id === sheetId);
          const filtered = prev.filter((s) => s.id !== sheetId);
          if (activeSheetId === sheetId) {
            const fallback = filtered[Math.max(0, idx - 1)] || filtered[0];
            setActiveSheetId(fallback.id);
          }
          return filtered;
        });
      },
      [activeSheetId]
    );

    const handleCommitRename = useCallback(() => {
      if (!renamingSheetId) return;
      const trimmed = renameText.trim();
      if (trimmed) {
        setSheets((prev) =>
          prev.map((s) => (s.id === renamingSheetId ? { ...s, name: trimmed } : s))
        );
      }
      setRenamingSheetId(null);
    }, [renamingSheetId, renameText]);

    // --- Name Box Navigation ---

    const handleNameBoxSubmit = useCallback(() => {
      setIsNameBoxFocused(false);
      commitPendingEdits();
      const val = nameBoxText.trim().toUpperCase();
      if (val.includes(':')) {
        const [a, b] = val.split(':');
        const pa = parseCellId(a);
        const pb = parseCellId(b);
        if (
          pa &&
          pb &&
          pa.row <= currentRows &&
          pb.row <= currentRows &&
          pa.colIndex < currentCols &&
          pb.colIndex < currentCols
        ) {
          updateActiveSheet((s) => ({
            ...s,
            selectedCell: pa.cellId,
            selectionEnd: pb.cellId,
          }));
          scrollToCellIfNeeded(pa.cellId);
          focusGridContainer();
          return;
        }
      }
      const parsed = parseCellId(val);
      if (
        parsed &&
        parsed.row >= 1 &&
        parsed.row <= currentRows &&
        parsed.colIndex < currentCols
      ) {
        selectCellTarget(parsed.cellId, false, true);
        focusGridContainer();
      } else {
        setNameBoxText(formatSelectionLabel(selectedCell, selectionEnd));
      }
    }, [
      nameBoxText,
      commitPendingEdits,
      currentRows,
      currentCols,
      updateActiveSheet,
      scrollToCellIfNeeded,
      focusGridContainer,
      selectCellTarget,
      selectedCell,
      selectionEnd,
    ]);

    // --- Web Keyboard Navigation ---

    const handleWebKeyDown = useCallback(
      (e: any) => {
        if (Platform.OS !== 'web') return;
        if (editingCell || isFormulaBarFocused || isNameBoxFocused || renamingSheetId) return;

        const key: string = e.key;
        const ctrl = e.ctrlKey || e.metaKey;
        const shift = e.shiftKey;

        if (ctrl && key.toLowerCase() === 'z') {
          e.preventDefault();
          if (shift) handleRedo();
          else handleUndo();
          return;
        }
        if (ctrl && key.toLowerCase() === 'y') {
          e.preventDefault();
          handleRedo();
          return;
        }
        if (ctrl && key.toLowerCase() === 'b') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, bold: !f.bold }));
          return;
        }
        if (ctrl && key.toLowerCase() === 'i') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, italic: !f.italic }));
          return;
        }

        const anchor = parseCellId(selectionEnd || selectedCell) || parseCellId(selectedCell);
        if (!anchor) return;

        let nextCol = anchor.colIndex;
        let nextRow = anchor.row;

        if (key === 'ArrowUp') {
          e.preventDefault();
          nextRow = Math.max(1, anchor.row - 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'ArrowDown') {
          e.preventDefault();
          nextRow = Math.min(currentRows, anchor.row + 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'Enter') {
          e.preventDefault();
          nextRow = shift
            ? Math.max(1, anchor.row - 1)
            : Math.min(currentRows, anchor.row + 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, false, true);
          return;
        }
        if (key === 'ArrowLeft') {
          e.preventDefault();
          nextCol = Math.max(0, anchor.colIndex - 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'ArrowRight' || key === 'Tab') {
          e.preventDefault();
          nextCol =
            key === 'Tab' && shift
              ? Math.max(0, anchor.colIndex - 1)
              : Math.min(currentCols - 1, anchor.colIndex + 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, key !== 'Tab' && shift, true);
          return;
        }
        if (key === 'F2') {
          if (readOnly) return;
          e.preventDefault();
          const val = data[selectedCell] || '';
          inlineTextRef.current = val;
          setInlineText(val);
          setEditingCell(selectedCell);
          return;
        }
        if (key === 'Backspace' || key === 'Delete') {
          if (readOnly) return;
          e.preventDefault();
          const ids = getSelectedCellIds(selectedCell, selectionEnd);
          updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (const id of ids) delete nextData[id];
            return { ...s, data: nextData };
          }, true);
          return;
        }
        if (!ctrl && !e.altKey && key.length === 1 && !readOnly) {
          e.preventDefault();
          inlineTextRef.current = key;
          setInlineText(key);
          setEditingCell(selectedCell);
        }
      },
      [
        editingCell,
        isFormulaBarFocused,
        isNameBoxFocused,
        renamingSheetId,
        handleRedo,
        handleUndo,
        applyFormatToSelection,
        selectionEnd,
        selectedCell,
        currentRows,
        currentCols,
        selectCellTarget,
        readOnly,
        data,
        updateActiveSheet,
      ]
    );

    // --- Derived Values & Stats ---

    const totalColsWidth = currentCols * scaledCellWidth;
    const headerLeftSpacer = colWindow.start * scaledCellWidth;
    const slicedHeaderCols = useMemo(
      () => colLetters.slice(colWindow.start, colWindow.end + 1),
      [colLetters, colWindow.start, colWindow.end]
    );

    const visibleRowIndices = useMemo(
      () => rowIndices.slice(rowWindow.start, rowWindow.end + 1),
      [rowIndices, rowWindow.start, rowWindow.end]
    );
    const rowHeaderTopSpacer = rowWindow.start * scaledCellHeight;
    const rowHeaderBottomSpacer = Math.max(0, (currentRows - 1 - rowWindow.end) * scaledCellHeight);

    const displayedFormulaBarValue =
      editingCell === selectedCell
        ? inlineText
        : formulaDraft !== null
          ? formulaDraft
          : data[selectedCell] || '';

    const liveFormulaPreview = useMemo(() => {
      if (!enableFormulas || !displayedFormulaBarValue.startsWith('=')) return null;
      if (formulaDraft !== null || editingCell === selectedCell) {
        return evaluateFormula(displayedFormulaBarValue, data, {
          sheetsByName,
          currentSheetName: activeSheet.name,
        });
      }
      return computedValues[selectedCell] ?? displayedFormulaBarValue;
    }, [
      enableFormulas,
      displayedFormulaBarValue,
      formulaDraft,
      editingCell,
      selectedCell,
      data,
      sheetsByName,
      activeSheet.name,
      computedValues,
    ]);

    const rangeStats = useMemo(() => {
      if (!selectionEnd || selectionEnd === selectedCell) return null;
      const ids = getSelectedCellIds(selectedCell, selectionEnd);
      if (ids.length <= 1 || ids.length > 5000) return null;
      let sum = 0;
      let numCount = 0;
      for (const id of ids) {
        const val = computedValues[id] ?? data[id] ?? '';
        if (!val) continue;
        const n = Number(val.replace(/[$,%\s]/g, ''));
        if (!isNaN(n) && isFinite(n)) {
          sum += n;
          numCount++;
        }
      }
      if (numCount === 0) return null;
      const avg = sum / numCount;
      return {
        sum: parseFloat(sum.toPrecision(10)),
        avg: parseFloat(avg.toPrecision(6)),
      };
    }, [selectionEnd, selectedCell, computedValues, data]);

    const canUndo = (undoMap[activeSheetId]?.length || 0) > 0;
    const canRedo = (redoMap[activeSheetId]?.length || 0) > 0;

    // Render row item for FlatList
    const renderGridRow = useCallback(
      ({ item: rowNum }: { item: number }) => {
        const selectedCol =
          selectedParsed && selectedParsed.row === rowNum ? selectedParsed.colIndex : -1;
        const editingCol =
          editingParsed && editingParsed.row === rowNum ? editingParsed.colIndex : -1;
        const rowEditingText = editingCol !== -1 ? inlineText : '';

        const inRange =
          selectionBounds !== null &&
          rowNum >= selectionBounds.minRow &&
          rowNum <= selectionBounds.maxRow;

        let rangeRowEdgeMask = 0;
        if (inRange && selectionBounds) {
          if (rowNum === selectionBounds.minRow) rangeRowEdgeMask |= EDGE_TOP;
          if (rowNum === selectionBounds.maxRow) rangeRowEdgeMask |= EDGE_BOTTOM;
        }

        return (
          <GridRow
            rowNum={rowNum}
            visibleColStart={colWindow.start}
            visibleColEnd={colWindow.end}
            colLetters={colLetters}
            cellWidth={scaledCellWidth}
            cellHeight={scaledCellHeight}
            data={data}
            computedValues={computedValues}
            formats={formats}
            selectedCol={selectedCol}
            editingCol={editingCol}
            editingText={rowEditingText}
            rangeMinCol={inRange && selectionBounds ? selectionBounds.minCol : -1}
            rangeMaxCol={inRange && selectionBounds ? selectionBounds.maxCol : -1}
            rangeRowEdgeMask={rangeRowEdgeMask}
            zoomScale={zoomScale}
            palette={palette}
            onPressCell={handlePressCell}
            onChangeInline={handleChangeInline}
            onInlineKeyAction={handleInlineKeyAction}
            onBlurInline={handleBlurInline}
          />
        );
      },
      [
        colWindow.start,
        colWindow.end,
        colLetters,
        scaledCellWidth,
        scaledCellHeight,
        data,
        computedValues,
        formats,
        selectedParsed,
        editingParsed,
        inlineText,
        selectionBounds,
        zoomScale,
        palette,
        handlePressCell,
        handleChangeInline,
        handleInlineKeyAction,
        handleBlurInline,
      ]
    );

    const getRowLayout = useCallback(
      (_: ArrayLike<number> | null | undefined, index: number) => ({
        length: scaledCellHeight,
        offset: scaledCellHeight * index,
        index,
      }),
      [scaledCellHeight]
    );

    const webWrapperProps: any =
      Platform.OS === 'web'
        ? {
            tabIndex: 0,
            onKeyDown: handleWebKeyDown,
          }
        : {};

    return (
      <KeyboardAvoidingView
        ref={containerRef}
        behavior={Platform.OS === 'ios' ? 'padding' : undefined}
        style={[
          styles.container,
          { backgroundColor: palette.bg },
          Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
          style,
        ]}
        {...webWrapperProps}
      >
        {/* 1. Vicharhub + Google Sheets Hybrid Top Formatting Toolbar */}
        {showToolbar && (
          <View
            style={[
              styles.toolbarBar,
              {
                backgroundColor: palette.toolbarBg,
                borderBottomColor: palette.toolbarBorder,
              },
            ]}
          >
            <ScrollView
              horizontal
              showsHorizontalScrollIndicator={false}
              contentContainerStyle={styles.toolbarScrollContent}
            >
              {/* Undo / Redo */}
              <TouchableOpacity
                onPress={handleUndo}
                disabled={!canUndo}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  !canUndo && styles.toolDisabled,
                ]}
                accessibilityLabel="Undo"
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↶</Text>
              </TouchableOpacity>
              <TouchableOpacity
                onPress={handleRedo}
                disabled={!canRedo}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  !canRedo && styles.toolDisabled,
                ]}
                accessibilityLabel="Redo"
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↷</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Bold, Italic, Strikethrough */}
              <TouchableOpacity
                onPress={() => applyFormatToSelection((f) => ({ ...f, bold: !f.bold }))}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor: activeFormat.bold
                      ? palette.toolbarActiveBg
                      : palette.toolbarBtnBg,
                    borderColor: activeFormat.bold
                      ? resolvedAccent
                      : palette.toolbarBorder,
                  },
                ]}
                accessibilityLabel="Bold"
              >
                <Text
                  style={[
                    styles.toolText,
                    { fontWeight: '800' },
                    {
                      color: activeFormat.bold
                        ? palette.toolbarActiveText
                        : palette.toolbarIcon,
                    },
                  ]}
                >
                  B
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() => applyFormatToSelection((f) => ({ ...f, italic: !f.italic }))}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor: activeFormat.italic
                      ? palette.toolbarActiveBg
                      : palette.toolbarBtnBg,
                    borderColor: activeFormat.italic
                      ? resolvedAccent
                      : palette.toolbarBorder,
                  },
                ]}
                accessibilityLabel="Italic"
              >
                <Text
                  style={[
                    styles.toolText,
                    {
                      fontStyle: 'italic',
                      fontFamily: Platform.OS === 'ios' ? 'Georgia' : 'serif',
                      color: activeFormat.italic
                        ? palette.toolbarActiveText
                        : palette.toolbarIcon,
                    },
                  ]}
                >
                  I
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({ ...f, strikethrough: !f.strikethrough }))
                }
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor: activeFormat.strikethrough
                      ? palette.toolbarActiveBg
                      : palette.toolbarBtnBg,
                    borderColor: activeFormat.strikethrough
                      ? resolvedAccent
                      : palette.toolbarBorder,
                  },
                ]}
                accessibilityLabel="Strikethrough"
              >
                <Text
                  style={[
                    styles.toolText,
                    {
                      textDecorationLine: 'line-through',
                      color: activeFormat.strikethrough
                        ? palette.toolbarActiveText
                        : palette.toolbarIcon,
                    },
                  ]}
                >
                  S
                </Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Dedicated Align Left / Center / Right buttons (like Vicharhub) */}
              {(['left', 'center', 'right'] as TextAlign[]).map((alignVal) => {
                const isActive = activeFormat.align === alignVal;
                return (
                  <TouchableOpacity
                    key={alignVal}
                    onPress={() =>
                      applyFormatToSelection((f) => ({
                        ...f,
                        align: f.align === alignVal ? undefined : alignVal,
                      }))
                    }
                    style={[
                      styles.toolBtn,
                      {
                        backgroundColor: isActive
                          ? palette.toolbarActiveBg
                          : palette.toolbarBtnBg,
                        borderColor: isActive ? resolvedAccent : palette.toolbarBorder,
                      },
                    ]}
                    accessibilityLabel={`Align ${alignVal}`}
                  >
                    <AlignIcon
                      type={alignVal}
                      color={isActive ? palette.toolbarActiveText : palette.toolbarIcon}
                    />
                  </TouchableOpacity>
                );
              })}

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Currency, Percent, Decimals */}
              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    numberFormat: f.numberFormat === 'currency' ? 'general' : 'currency',
                  }))
                }
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activeFormat.numberFormat === 'currency'
                        ? palette.toolbarActiveBg
                        : palette.toolbarBtnBg,
                    borderColor:
                      activeFormat.numberFormat === 'currency'
                        ? resolvedAccent
                        : palette.toolbarBorder,
                  },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    {
                      color:
                        activeFormat.numberFormat === 'currency'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon,
                    },
                  ]}
                >
                  $
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    numberFormat: f.numberFormat === 'percent' ? 'general' : 'percent',
                  }))
                }
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activeFormat.numberFormat === 'percent'
                        ? palette.toolbarActiveBg
                        : palette.toolbarBtnBg,
                    borderColor:
                      activeFormat.numberFormat === 'percent'
                        ? resolvedAccent
                        : palette.toolbarBorder,
                  },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    {
                      color:
                        activeFormat.numberFormat === 'percent'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon,
                    },
                  ]}
                >
                  %
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    decimals: Math.max(0, (f.decimals ?? 2) - 1),
                    numberFormat: f.numberFormat || 'number',
                  }))
                }
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>.0←</Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    decimals: Math.min(6, (f.decimals ?? 1) + 1),
                    numberFormat: f.numberFormat || 'number',
                  }))
                }
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>.00→</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Font Size - [10] + */}
              <View
                style={[
                  styles.fontSizeGroup,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <TouchableOpacity
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.max(7, (f.fontSize ?? 10) - 1),
                    }))
                  }
                  style={styles.fontSizeStepBtn}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>−</Text>
                </TouchableOpacity>
                <View style={[styles.fontSizeValBox, { borderColor: palette.toolbarDivider }]}>
                  <Text style={[styles.fontSizeNum, { color: palette.toolbarIcon }]}>
                    {activeFormat.fontSize ?? 10}
                  </Text>
                </View>
                <TouchableOpacity
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.min(24, (f.fontSize ?? 10) + 1),
                    }))
                  }
                  style={styles.fontSizeStepBtn}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>+</Text>
                </TouchableOpacity>
              </View>

              {/* Text Color, Fill Color, Borders, Clear Format */}
              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'textColor' ? 'none' : 'textColor')
                }
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
                accessibilityLabel="Text color"
              >
                <View style={styles.colorBtnInner}>
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>A</Text>
                  <View
                    style={[
                      styles.colorUnderline,
                      { backgroundColor: activeFormat.textColor || palette.cellText },
                    ]}
                  />
                </View>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'fillColor' ? 'none' : 'fillColor')
                }
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
                accessibilityLabel="Fill color"
              >
                <View style={styles.colorBtnInner}>
                  <Text style={[styles.toolTextSmall, { color: palette.toolbarIcon }]}>◩</Text>
                  <View
                    style={[
                      styles.colorUnderline,
                      { backgroundColor: activeFormat.bgColor || resolvedAccent },
                    ]}
                  />
                </View>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    border:
                      f.border === 'box'
                        ? 'bottom'
                        : f.border === 'bottom'
                          ? 'none'
                          : 'box',
                  }))
                }
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activeFormat.border && activeFormat.border !== 'none'
                        ? palette.toolbarActiveBg
                        : palette.toolbarBtnBg,
                    borderColor:
                      activeFormat.border && activeFormat.border !== 'none'
                        ? resolvedAccent
                        : palette.toolbarBorder,
                  },
                ]}
                accessibilityLabel="Cell borders"
              >
                <Text
                  style={[
                    styles.toolSymbol,
                    {
                      color:
                        activeFormat.border && activeFormat.border !== 'none'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon,
                    },
                  ]}
                >
                  ⊞
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={clearFormattingOnSelection}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
                accessibilityLabel="Clear formatting"
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>Tx</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Zoom */}
              <TouchableOpacity
                onPress={() => setActivePopover(activePopover === 'zoom' ? 'none' : 'zoom')}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>{zoom}% ▾</Text>
              </TouchableOpacity>

              {/* Add Row & Add Column */}
              <TouchableOpacity
                onPress={() => handleAddRows(10)}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>+ Row</Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() => handleAddColumns(1)}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>+ Col</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Export CSV (like Vicharhub) */}
              <TouchableOpacity
                onPress={handleExportCSV}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>↓ CSV</Text>
              </TouchableOpacity>

              {/* Formulas Guide & Insert (like Vicharhub) */}
              <TouchableOpacity
                onPress={() => setShowFormulasHelp((v) => !v)}
                style={[
                  styles.toolWideBtn,
                  {
                    backgroundColor: showFormulasHelp
                      ? palette.toolbarActiveBg
                      : palette.toolbarBtnBg,
                    borderColor: showFormulasHelp ? resolvedAccent : palette.toolbarBorder,
                  },
                ]}
              >
                <Text
                  style={[
                    styles.toolLabel,
                    {
                      color: showFormulasHelp
                        ? palette.toolbarActiveText
                        : resolvedAccent,
                      fontWeight: '700',
                    },
                  ]}
                >
                  ∑ Formulas
                </Text>
              </TouchableOpacity>
            </ScrollView>

            {/* Single-Icon Theme Toggle (like rn-lekha) pinned cleanly at right of toolbar */}
            {showThemeToggle && (
              <TouchableOpacity
                onPress={handleToggleTheme}
                activeOpacity={0.7}
                accessibilityLabel={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
                style={[
                  styles.themeIconBtn,
                  {
                    backgroundColor: palette.toolbarBtnBg,
                    borderColor: palette.toolbarBorder,
                  },
                ]}
              >
                <Text
                  style={[
                    styles.themeIconGlyph,
                    { color: darkMode ? '#fbbf24' : '#334155' },
                  ]}
                >
                  {darkMode ? '☀' : '☾'}
                </Text>
              </TouchableOpacity>
            )}
          </View>
        )}

        {/* Collapsible Vicharhub-Style Formulas Guide & Quick Insert Panel */}
        {showFormulasHelp && (
          <View
            style={[
              styles.formulasHelpBanner,
              {
                backgroundColor: palette.helpBg,
                borderBottomColor: palette.helpBorder,
              },
            ]}
          >
            <View style={styles.formulasHelpHeader}>
              <Text style={[styles.formulasHelpTitle, { color: palette.helpTitle }]}>
                ∑ Supported Formulas (tap any to insert)
              </Text>
              <TouchableOpacity onPress={() => setShowFormulasHelp(false)} style={styles.helpCloseBtn}>
                <Text style={{ color: palette.mutedText, fontSize: 15, fontWeight: '700' }}>✕</Text>
              </TouchableOpacity>
            </View>
            <ScrollView
              horizontal
              showsHorizontalScrollIndicator={false}
              contentContainerStyle={styles.formulasHelpScroll}
            >
              {FORMULA_CATALOG.map((item) => (
                <TouchableOpacity
                  key={item.name}
                  onPress={() => handleInsertFunction(item.name)}
                  style={[
                    styles.formulaHelpChip,
                    {
                      backgroundColor: palette.toolbarBtnBg,
                      borderColor: palette.helpBorder,
                    },
                  ]}
                >
                  <Text style={[styles.formulaHelpSig, { color: resolvedAccent }]}>
                    ={item.signature}
                  </Text>
                  <Text style={[styles.formulaHelpDesc, { color: palette.mutedText }]}>
                    {item.description}
                  </Text>
                </TouchableOpacity>
              ))}
            </ScrollView>
          </View>
        )}

        {/* 2. Vicharhub-Style Formula Bar (Coordinate Badge + fx + Input) */}
        {showFormulaBar && (
          <View
            style={[
              styles.formulaBar,
              {
                backgroundColor: palette.formulaBarBg,
                borderBottomColor: palette.border,
              },
            ]}
          >
            <View
              style={[
                styles.nameBoxContainer,
                {
                  backgroundColor: palette.toolbarBg,
                  borderColor: palette.toolbarDivider,
                },
              ]}
            >
              <TextInput
                value={nameBoxText}
                onChangeText={setNameBoxText}
                onFocus={() => setIsNameBoxFocused(true)}
                onBlur={handleNameBoxSubmit}
                onSubmitEditing={handleNameBoxSubmit}
                autoCapitalize="characters"
                autoCorrect={false}
                style={[
                  styles.nameBoxInput,
                  { color: palette.cellText },
                  Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
                ]}
              />
            </View>

            <Text style={[styles.fxLabel, { color: palette.mutedText }]}>fx</Text>

            <View
              style={[
                styles.formulaInputBox,
                {
                  backgroundColor: palette.inputBg,
                  borderColor: isFormulaBarFocused ? resolvedAccent : palette.border,
                },
              ]}
            >
              <TextInput
                ref={formulaInputRef}
                value={displayedFormulaBarValue}
                onChangeText={handleFormulaBarChange}
                onFocus={() => {
                  const raw = data[selectedCell] || '';
                  formulaDraftRef.current = raw;
                  setFormulaDraft(raw);
                  setIsFormulaBarFocused(true);
                }}
                onKeyPress={(e: any) => {
                  const key = e?.nativeEvent?.key;
                  if (key === 'Enter') {
                    e?.preventDefault?.();
                    e?.stopPropagation?.();
                    formulaEnterHandledRef.current = true;
                    handleFormulaBarSubmit(Boolean(e?.nativeEvent?.shiftKey));
                  }
                }}
                onSubmitEditing={() => {
                  if (formulaEnterHandledRef.current) {
                    formulaEnterHandledRef.current = false;
                    return;
                  }
                  handleFormulaBarSubmit(false);
                }}
                onBlur={() => {
                  if (formulaEnterHandledRef.current) {
                    formulaEnterHandledRef.current = false;
                  } else {
                    commitPendingEdits();
                  }
                  setIsFormulaBarFocused(false);
                }}
                editable={!readOnly}
                placeholder="Enter text, numbers, or formulas (e.g. =SUM(A1:A5))"
                placeholderTextColor={palette.mutedText}
                autoCapitalize="none"
                autoCorrect={false}
                returnKeyType="next"
                style={[
                  styles.formulaInput,
                  { color: palette.cellText },
                  Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
                ]}
              />
            </View>

            {liveFormulaPreview !== null && (
              <View
                style={[
                  styles.formulaResultPill,
                  { backgroundColor: palette.toolbarActiveBg },
                ]}
              >
                <Text
                  numberOfLines={1}
                  style={[styles.formulaResultText, { color: palette.toolbarActiveText }]}
                >
                  = {liveFormulaPreview}
                </Text>
              </View>
            )}
          </View>
        )}

        {/* 3. Main 2D-Virtualized Scalable Grid */}
        <View
          style={styles.gridArea}
          onLayout={(e) => {
            const { width, height } = e.nativeEvent.layout;
            const innerW = Math.max(200, width - scaledHeaderWidth);
            setGridSize((prev) =>
              Math.abs(prev.width - innerW) < 4 && Math.abs(prev.height - height) < 4
                ? prev
                : { width: innerW, height }
            );
          }}
        >
          {/* Left Pinned Column: Corner + Windowed Row Numbers */}
          <View style={[styles.rowHeaderCol, { width: scaledHeaderWidth }]}>
            <Pressable
              onPress={() => {
                commitPendingEdits();
                const lastCol = colLetters[colLetters.length - 1] || 'Z';
                updateActiveSheet((s) => ({
                  ...s,
                  selectedCell: 'A1',
                  selectionEnd: `${lastCol}${currentRows}`,
                }));
                focusGridContainer();
              }}
              style={[
                styles.cornerHeader,
                {
                  width: scaledHeaderWidth,
                  height: scaledCellHeight,
                  backgroundColor: palette.headerBg,
                  borderColor: palette.gridBorder,
                },
              ]}
            >
              <Text style={[styles.cornerLabel, { color: palette.mutedText }]}>#</Text>
            </Pressable>

            <ScrollView
              ref={rowHeaderScrollRef}
              scrollEnabled={false}
              showsVerticalScrollIndicator={false}
              contentContainerStyle={styles.gridVerticalPadding}
            >
              {rowHeaderTopSpacer > 0 && <View style={{ height: rowHeaderTopSpacer }} />}
              {visibleRowIndices.map((rowNum) => (
                <RowHeaderCell
                  key={rowNum}
                  rowNum={rowNum}
                  width={scaledHeaderWidth}
                  height={scaledCellHeight}
                  isActive={
                    selectionBounds !== null &&
                    rowNum >= selectionBounds.minRow &&
                    rowNum <= selectionBounds.maxRow
                  }
                  palette={palette}
                  onPressRow={handlePressRowHeader}
                />
              ))}
              {rowHeaderBottomSpacer > 0 && <View style={{ height: rowHeaderBottomSpacer }} />}
            </ScrollView>
          </View>

          {/* Right Scrollable Matrix: Pinned Column Header + 2D Virtualized FlatList */}
          <ScrollView
            ref={horizontalScrollRef}
            horizontal
            showsHorizontalScrollIndicator={true}
            bounces={false}
            scrollEventThrottle={16}
            onScroll={(e) => {
              const x = e.nativeEvent.contentOffset.x;
              scrollXRef.current = x;
              const visibleColsCount = Math.max(1, Math.ceil(gridSize.width / scaledCellWidth));
              const start = Math.max(0, Math.floor(x / scaledCellWidth) - OVERSCAN_COLS);
              const end = Math.min(currentCols - 1, start + visibleColsCount + OVERSCAN_COLS * 2);
              if (start !== colWindow.start || end !== colWindow.end) {
                setColWindow({ start, end });
              }
            }}
            style={styles.horizontalScroll}
          >
            <View style={{ width: totalColsWidth, height: gridSize.height }}>
              {/* Pinned Column Headers (2D Windowed) */}
              <View style={styles.row}>
                {headerLeftSpacer > 0 && (
                  <View style={{ width: headerLeftSpacer, height: scaledCellHeight }} />
                )}
                {slicedHeaderCols.map((col, offsetIdx) => {
                  const colIdx = colWindow.start + offsetIdx;
                  return (
                    <ColHeaderCell
                      key={col}
                      col={col}
                      width={scaledCellWidth}
                      height={scaledCellHeight}
                      isActive={
                        selectionBounds !== null &&
                        colIdx >= selectionBounds.minCol &&
                        colIdx <= selectionBounds.maxCol
                      }
                      palette={palette}
                      onPressCol={handlePressColHeader}
                    />
                  );
                })}
              </View>

              <FlatList
                ref={flatListRef}
                data={rowIndices}
                keyExtractor={(item) => String(item)}
                renderItem={renderGridRow}
                getItemLayout={getRowLayout}
                initialNumToRender={24}
                maxToRenderPerBatch={12}
                updateCellsBatchingPeriod={16}
                windowSize={5}
                removeClippedSubviews={Platform.OS !== 'web'}
                showsVerticalScrollIndicator={true}
                bounces={false}
                contentContainerStyle={styles.gridVerticalPadding}
                onScroll={(e) => {
                  const y = e.nativeEvent.contentOffset.y;
                  scrollYRef.current = y;
                  rowHeaderScrollRef.current?.scrollTo({
                    y,
                    animated: false,
                  });
                  const firstVisible = Math.floor(y / scaledCellHeight);
                  const visibleCount = Math.max(1, Math.ceil(gridSize.height / scaledCellHeight));
                  if (
                    firstVisible < rowWindow.start + 4 ||
                    firstVisible + visibleCount > rowWindow.end - 4
                  ) {
                    const nextStart = Math.max(0, firstVisible - OVERSCAN_ROWS);
                    const nextEnd = Math.min(
                      currentRows - 1,
                      firstVisible + visibleCount + OVERSCAN_ROWS
                    );
                    if (nextStart !== rowWindow.start || nextEnd !== rowWindow.end) {
                      setRowWindow({ start: nextStart, end: nextEnd });
                    }
                  }
                }}
                scrollEventThrottle={16}
                onScrollToIndexFailed={() => {}}
              />
            </View>
          </ScrollView>
        </View>

        {/* 4. Bottom Sheet Tabs Bar + Vicharhub Row/Col Adder */}
        {showSheetTabs && (
          <View
            style={[
              styles.sheetBar,
              {
                backgroundColor: palette.sheetBarBg,
                borderTopColor: palette.border,
              },
            ]}
          >
            {/* Left: Sheet Tabs + Add Sheet + All Sheets */}
            <View style={styles.sheetBarLeft}>
              <TouchableOpacity
                onPress={() => handleAddSheet()}
                style={[
                  styles.sheetIconBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
                accessibilityLabel="Add sheet"
              >
                <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>+</Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList')
                }
                style={[
                  styles.sheetIconBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
                accessibilityLabel="All sheets"
              >
                <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>≡</Text>
              </TouchableOpacity>

              <ScrollView
                horizontal
                showsHorizontalScrollIndicator={false}
                contentContainerStyle={styles.sheetTabsScroll}
              >
                {sheets.map((sheet) => {
                  const isActive = sheet.id === activeSheet.id;
                  return (
                    <TouchableOpacity
                      key={sheet.id}
                      onPress={() => handleSwitchSheet(sheet.id)}
                      onLongPress={() => {
                        setMenuSheetId(sheet.id);
                        setActivePopover('sheetMenu');
                      }}
                      activeOpacity={0.75}
                      style={[
                        styles.sheetTab,
                        {
                          backgroundColor: isActive
                            ? palette.sheetTabActiveBg
                            : palette.sheetTabInactiveBg,
                          borderColor: isActive ? palette.border : 'transparent',
                        },
                      ]}
                    >
                      <Text
                        style={[
                          styles.sheetTabDot,
                          { color: isActive ? palette.emeraldAccent : palette.mutedText },
                        ]}
                      >
                        ▦
                      </Text>
                      <Text
                        style={[
                          styles.sheetTabText,
                          {
                            color: isActive ? palette.sheetTabActiveText : palette.sheetTabText,
                            fontWeight: isActive ? '700' : '500',
                          },
                        ]}
                      >
                        {sheet.name}
                      </Text>
                      {isActive && (
                        <TouchableOpacity
                          onPress={() => {
                            setMenuSheetId(sheet.id);
                            setActivePopover(
                              activePopover === 'sheetMenu' ? 'none' : 'sheetMenu'
                            );
                          }}
                          hitSlop={{ top: 8, bottom: 8, left: 6, right: 6 }}
                        >
                          <Text
                            style={[
                              styles.sheetTabCaret,
                              { color: palette.sheetTabActiveText },
                            ]}
                          >
                            ▾
                          </Text>
                        </TouchableOpacity>
                      )}
                    </TouchableOpacity>
                  );
                })}
              </ScrollView>
            </View>

            {/* Right: Stats + Vicharhub Quick Row/Column Adder */}
            <View style={styles.sheetBarRight}>
              {rangeStats && (
                <View
                  style={[
                    styles.rangeStatsPill,
                    { backgroundColor: palette.toolbarActiveBg },
                  ]}
                >
                  <Text
                    style={[styles.rangeStatsText, { color: palette.toolbarActiveText }]}
                  >
                    Sum: {rangeStats.sum} · Avg: {rangeStats.avg}
                  </Text>
                </View>
              )}

              <View style={styles.rowColAdder}>
                <Text style={[styles.adderLabel, { color: palette.mutedText }]}>
                  {currentRows}×{currentCols}
                </Text>
                <TextInput
                  value={rowsToAddText}
                  onChangeText={(t) => setRowsToAddText(t.replace(/[^0-9]/g, ''))}
                  keyboardType="number-pad"
                  style={[
                    styles.adderInput,
                    {
                      color: palette.cellText,
                      backgroundColor: palette.inputBg,
                      borderColor: palette.toolbarDivider,
                    },
                    Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
                  ]}
                />
                <TouchableOpacity
                  onPress={() => handleAddRows(parseInt(rowsToAddText, 10) || 10)}
                  style={[
                    styles.adderBtn,
                    { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  ]}
                >
                  <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Rows</Text>
                </TouchableOpacity>
                <TouchableOpacity
                  onPress={() => handleAddColumns(1)}
                  style={[
                    styles.adderBtn,
                    { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  ]}
                >
                  <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Col</Text>
                </TouchableOpacity>
              </View>
            </View>
          </View>
        )}

        {/* Popovers / Modals */}
        {activePopover !== 'none' && (
          <Modal
            transparent
            animationType="fade"
            visible={true}
            onRequestClose={() => setActivePopover('none')}
          >
            <Pressable
              style={styles.modalBackdrop}
              onPress={() => setActivePopover('none')}
            >
              <Pressable
                style={[
                  styles.popoverCard,
                  {
                    backgroundColor: palette.popoverBg,
                    borderColor: palette.border,
                  },
                ]}
                onPress={(e) => e.stopPropagation()}
              >
                {activePopover === 'zoom' && (
                  <View style={{ width: 160 }}>
                    <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                      Zoom Level
                    </Text>
                    {ZOOM_LEVELS.map((lvl) => (
                      <TouchableOpacity
                        key={lvl}
                        onPress={() => {
                          setZoom(lvl);
                          setActivePopover('none');
                        }}
                        style={[
                          styles.popoverRow,
                          zoom === lvl && { backgroundColor: palette.toolbarActiveBg },
                        ]}
                      >
                        <Text
                          style={[
                            styles.popoverRowText,
                            {
                              color:
                                zoom === lvl ? palette.toolbarActiveText : palette.cellText,
                            },
                          ]}
                        >
                          {lvl}%
                        </Text>
                      </TouchableOpacity>
                    ))}
                  </View>
                )}

                {(activePopover === 'textColor' || activePopover === 'fillColor') && (
                  <View style={{ width: 256 }}>
                    <View style={styles.popoverHeaderRow}>
                      <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                        {activePopover === 'textColor' ? 'Text Color' : 'Fill Color'}
                      </Text>
                      <TouchableOpacity
                        onPress={() => {
                          applyFormatToSelection((f) => ({
                            ...f,
                            [activePopover === 'textColor' ? 'textColor' : 'bgColor']:
                              undefined,
                          }));
                          setActivePopover('none');
                        }}
                      >
                        <Text style={{ color: resolvedAccent, fontSize: 12, fontWeight: '600' }}>
                          Reset
                        </Text>
                      </TouchableOpacity>
                    </View>
                    <View style={styles.paletteGrid}>
                      {PALETTE_COLORS.map((hex) => (
                        <TouchableOpacity
                          key={hex}
                          onPress={() => {
                            applyFormatToSelection((f) => ({
                              ...f,
                              [activePopover === 'textColor' ? 'textColor' : 'bgColor']: hex,
                            }));
                            setActivePopover('none');
                          }}
                          style={[
                            styles.colorSwatch,
                            { backgroundColor: hex, borderColor: palette.border },
                          ]}
                        />
                      ))}
                    </View>
                  </View>
                )}

                {activePopover === 'sheetList' && (
                  <View style={{ width: 220 }}>
                    <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                      Sheets ({sheets.length})
                    </Text>
                    {sheets.map((s) => (
                      <TouchableOpacity
                        key={s.id}
                        onPress={() => handleSwitchSheet(s.id)}
                        style={[
                          styles.popoverRow,
                          s.id === activeSheet.id && {
                            backgroundColor: palette.toolbarActiveBg,
                          },
                        ]}
                      >
                        <Text
                          style={[
                            styles.popoverRowText,
                            {
                              color:
                                s.id === activeSheet.id
                                  ? palette.toolbarActiveText
                                  : palette.cellText,
                            },
                          ]}
                        >
                          {s.id === activeSheet.id ? '✓ ' : ''}
                          {s.name}
                        </Text>
                      </TouchableOpacity>
                    ))}
                  </View>
                )}

                {activePopover === 'sheetMenu' && menuSheetId && (
                  <View style={{ width: 200 }}>
                    <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                      {sheets.find((s) => s.id === menuSheetId)?.name || 'Sheet'}
                    </Text>
                    <TouchableOpacity
                      onPress={() => {
                        const target = sheets.find((s) => s.id === menuSheetId);
                        setActivePopover('none');
                        if (target) {
                          setRenameText(target.name);
                          setRenamingSheetId(target.id);
                        }
                      }}
                      style={styles.popoverRow}
                    >
                      <Text style={[styles.popoverRowText, { color: palette.cellText }]}>
                        Rename
                      </Text>
                    </TouchableOpacity>
                    <TouchableOpacity
                      onPress={() => handleDuplicateSheet(menuSheetId)}
                      style={styles.popoverRow}
                    >
                      <Text style={[styles.popoverRowText, { color: palette.cellText }]}>
                        Duplicate
                      </Text>
                    </TouchableOpacity>
                    <TouchableOpacity
                      onPress={() => {
                        setActivePopover('none');
                        setSheets((prev) =>
                          prev.map((s) =>
                            s.id === menuSheetId ? { ...s, data: {}, formats: {} } : s
                          )
                        );
                      }}
                      style={styles.popoverRow}
                    >
                      <Text style={[styles.popoverRowText, { color: palette.cellText }]}>
                        Clear Sheet
                      </Text>
                    </TouchableOpacity>
                    {sheets.length > 1 && (
                      <TouchableOpacity
                        onPress={() => handleDeleteSheet(menuSheetId)}
                        style={styles.popoverRow}
                      >
                        <Text style={[styles.popoverRowText, { color: '#ef4444' }]}>
                          Delete
                        </Text>
                      </TouchableOpacity>
                    )}
                  </View>
                )}

                {activePopover === 'csvModal' && (
                  <View style={{ width: 320, maxHeight: 360 }}>
                    <View style={styles.popoverHeaderRow}>
                      <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                        CSV Export ({activeSheet.name})
                      </Text>
                      <TouchableOpacity onPress={() => setActivePopover('none')}>
                        <Text style={{ color: resolvedAccent, fontWeight: '700' }}>Close</Text>
                      </TouchableOpacity>
                    </View>
                    <ScrollView
                      style={[
                        styles.csvPreviewBox,
                        { backgroundColor: palette.inputBg, borderColor: palette.border },
                      ]}
                    >
                      <Text selectable style={{ color: palette.cellText, fontSize: 12 }}>
                        {csvExportText || '(Empty sheet)'}
                      </Text>
                    </ScrollView>
                  </View>
                )}
              </Pressable>
            </Pressable>
          </Modal>
        )}

        {renamingSheetId && (
          <Modal
            transparent
            animationType="fade"
            visible={true}
            onRequestClose={() => setRenamingSheetId(null)}
          >
            <Pressable
              style={styles.modalBackdrop}
              onPress={() => setRenamingSheetId(null)}
            >
              <Pressable
                style={[
                  styles.popoverCard,
                  {
                    width: 260,
                    backgroundColor: palette.popoverBg,
                    borderColor: palette.border,
                  },
                ]}
                onPress={(e) => e.stopPropagation()}
              >
                <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                  Rename Sheet
                </Text>
                <TextInput
                  autoFocus
                  value={renameText}
                  onChangeText={setRenameText}
                  onSubmitEditing={handleCommitRename}
                  style={[
                    styles.renameInput,
                    {
                      color: palette.cellText,
                      borderColor: resolvedAccent,
                      backgroundColor: palette.inputBg,
                    },
                  ]}
                />
                <View style={styles.renameActions}>
                  <TouchableOpacity
                    onPress={() => setRenamingSheetId(null)}
                    style={styles.renameCancelBtn}
                  >
                    <Text style={{ color: palette.mutedText, fontWeight: '600' }}>Cancel</Text>
                  </TouchableOpacity>
                  <TouchableOpacity
                    onPress={handleCommitRename}
                    style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }]}
                  >
                    <Text style={{ color: '#ffffff', fontWeight: '600' }}>Save</Text>
                  </TouchableOpacity>
                </View>
              </Pressable>
            </Pressable>
          </Modal>
        )}
      </KeyboardAvoidingView>
    );
  }
);

BahiSpreadsheet.displayName = 'BahiSpreadsheet';

const styles = StyleSheet.create({
  container: {
    flex: 1,
  },
  toolbarBar: {
    flexDirection: 'row',
    alignItems: 'center',
    borderBottomWidth: 1,
    paddingHorizontal: 10,
    paddingVertical: 7,
    gap: 8,
  },
  toolbarScrollContent: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 5,
    paddingRight: 6,
  },
  toolBtn: {
    minWidth: 34,
    height: 34,
    borderRadius: 7,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 6,
  },
  toolWideBtn: {
    height: 34,
    borderRadius: 7,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 10,
  },
  toolDisabled: {
    opacity: 0.38,
  },
  toolSymbol: {
    fontSize: 17,
    fontWeight: '600',
  },
  toolText: {
    fontSize: 15,
    fontWeight: '700',
  },
  toolTextSmall: {
    fontSize: 13,
    fontWeight: '700',
  },
  toolTextTiny: {
    fontSize: 12,
    fontWeight: '700',
  },
  toolLabel: {
    fontSize: 12.5,
    fontWeight: '600',
  },
  toolDivider: {
    width: 1,
    height: 22,
    marginHorizontal: 4,
  },
  alignIconWrap: {
    width: 15,
    height: 12,
    justifyContent: 'space-between',
  },
  alignLineLong: {
    width: 15,
    height: 2,
    borderRadius: 1,
  },
  alignLineShort: {
    width: 10,
    height: 2,
    borderRadius: 1,
  },
  fontSizeGroup: {
    flexDirection: 'row',
    alignItems: 'center',
    height: 34,
    borderRadius: 7,
    borderWidth: 1,
    paddingHorizontal: 3,
    gap: 2,
  },
  fontSizeStepBtn: {
    width: 24,
    height: 28,
    alignItems: 'center',
    justifyContent: 'center',
  },
  fontSizeValBox: {
    minWidth: 28,
    height: 24,
    borderLeftWidth: 1,
    borderRightWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 4,
  },
  fontSizeNum: {
    fontSize: 12.5,
    fontWeight: '700',
  },
  colorBtnInner: {
    alignItems: 'center',
    justifyContent: 'center',
  },
  colorUnderline: {
    width: 15,
    height: 3,
    borderRadius: 1,
    marginTop: 1,
  },
  themeIconBtn: {
    width: 36,
    height: 36,
    borderRadius: 18,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  themeIconGlyph: {
    fontSize: 17,
    fontWeight: '700',
  },
  formulasHelpBanner: {
    borderBottomWidth: 1,
    paddingHorizontal: 12,
    paddingVertical: 8,
  },
  formulasHelpHeader: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 6,
  },
  formulasHelpTitle: {
    fontSize: 12.5,
    fontWeight: '700',
  },
  helpCloseBtn: {
    padding: 4,
  },
  formulasHelpScroll: {
    flexDirection: 'row',
    gap: 8,
    paddingBottom: 2,
  },
  formulaHelpChip: {
    borderWidth: 1,
    borderRadius: 7,
    paddingHorizontal: 10,
    paddingVertical: 6,
    maxWidth: 220,
  },
  formulaHelpSig: {
    fontSize: 12,
    fontWeight: '700',
  },
  formulaHelpDesc: {
    fontSize: 11,
    marginTop: 2,
  },
  formulaBar: {
    height: 44,
    flexDirection: 'row',
    alignItems: 'center',
    borderBottomWidth: 1,
    paddingHorizontal: 10,
    gap: 8,
  },
  nameBoxContainer: {
    width: 74,
    height: 30,
    borderRadius: 6,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 6,
  },
  nameBoxInput: {
    width: '100%',
    fontSize: 12.5,
    fontWeight: '700',
    textAlign: 'center',
    padding: 0,
  },
  fxLabel: {
    fontSize: 15,
    fontStyle: 'italic',
    fontWeight: '700',
    fontFamily: Platform.OS === 'ios' ? 'Georgia' : 'serif',
  },
  formulaInputBox: {
    flex: 1,
    height: 32,
    borderRadius: 6,
    borderWidth: 1,
    justifyContent: 'center',
    paddingHorizontal: 10,
  },
  formulaInput: {
    width: '100%',
    fontSize: 13.5,
    padding: 0,
  },
  formulaResultPill: {
    paddingHorizontal: 10,
    paddingVertical: 4,
    borderRadius: 12,
    maxWidth: 150,
  },
  formulaResultText: {
    fontSize: 12,
    fontWeight: '700',
  },
  gridArea: {
    flex: 1,
    flexDirection: 'row',
    overflow: 'hidden',
  },
  rowHeaderCol: {
    zIndex: 2,
  },
  cornerHeader: {
    borderRightWidth: 1,
    borderBottomWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  cornerLabel: {
    fontSize: 11,
    fontWeight: '700',
  },
  rowHeaderCell: {
    borderRightWidth: 1,
    borderBottomWidth: 0.5,
    alignItems: 'center',
    justifyContent: 'center',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  horizontalScroll: {
    flex: 1,
  },
  colHeaderCell: {
    borderRightWidth: 0.5,
    borderBottomWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  headerText: {
    fontSize: 12.5,
    fontWeight: '600',
  },
  headerTextBold: {
    fontWeight: '800',
  },
  gridVerticalPadding: {
    paddingBottom: 28,
  },
  row: {
    flexDirection: 'row',
  },
  cell: {
    borderRightWidth: 0.5,
    borderBottomWidth: 0.5,
    justifyContent: 'center',
    paddingHorizontal: 7,
    position: 'relative',
  },
  cellText: {
    width: '100%',
  },
  inlineInput: {
    width: '100%',
    height: '100%',
    padding: 0,
    margin: 0,
  },
  fillHandle: {
    position: 'absolute',
    right: -4,
    bottom: -4,
    width: 8,
    height: 8,
    borderWidth: 1,
  },
  sheetBar: {
    height: 46,
    borderTopWidth: 1,
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingHorizontal: 10,
    gap: 8,
  },
  sheetBarLeft: {
    flex: 1,
    flexDirection: 'row',
    alignItems: 'center',
    gap: 5,
  },
  sheetIconBtn: {
    width: 30,
    height: 30,
    borderRadius: 6,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  sheetIconText: {
    fontSize: 17,
    fontWeight: '600',
  },
  sheetTabsScroll: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 2,
  },
  sheetTab: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 12,
    paddingVertical: 6,
    borderRadius: 7,
    borderWidth: 1,
  },
  sheetTabDot: {
    fontSize: 12,
  },
  sheetTabText: {
    fontSize: 13,
  },
  sheetTabCaret: {
    fontSize: 11,
  },
  sheetBarRight: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
  },
  rangeStatsPill: {
    paddingHorizontal: 10,
    paddingVertical: 5,
    borderRadius: 12,
  },
  rangeStatsText: {
    fontSize: 11.5,
    fontWeight: '700',
  },
  rowColAdder: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 5,
  },
  adderLabel: {
    fontSize: 11.5,
    fontWeight: '600',
    marginRight: 2,
  },
  adderInput: {
    width: 44,
    height: 28,
    borderRadius: 6,
    borderWidth: 1,
    textAlign: 'center',
    fontSize: 12,
    fontWeight: '600',
    padding: 0,
  },
  adderBtn: {
    height: 28,
    paddingHorizontal: 9,
    borderRadius: 6,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  adderBtnText: {
    fontSize: 12,
    fontWeight: '600',
  },
  modalBackdrop: {
    flex: 1,
    backgroundColor: 'rgba(0,0,0,0.32)',
    justifyContent: 'center',
    alignItems: 'center',
    padding: 20,
  },
  popoverCard: {
    borderRadius: 10,
    borderWidth: 1,
    padding: 14,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 6 },
    shadowOpacity: 0.2,
    shadowRadius: 14,
    elevation: 10,
  },
  popoverHeaderRow: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 8,
  },
  popoverTitle: {
    fontSize: 13.5,
    fontWeight: '700',
    marginBottom: 8,
  },
  popoverRow: {
    paddingHorizontal: 10,
    paddingVertical: 9,
    borderRadius: 6,
  },
  popoverRowText: {
    fontSize: 13,
    fontWeight: '500',
  },
  paletteGrid: {
    flexDirection: 'row',
    flexWrap: 'wrap',
    gap: 6,
  },
  colorSwatch: {
    width: 24,
    height: 24,
    borderRadius: 5,
    borderWidth: 0.5,
  },
  csvPreviewBox: {
    borderWidth: 1,
    borderRadius: 6,
    padding: 10,
    maxHeight: 240,
  },
  renameInput: {
    borderWidth: 1.5,
    borderRadius: 6,
    paddingHorizontal: 10,
    paddingVertical: 7,
    fontSize: 13.5,
    marginBottom: 12,
  },
  renameActions: {
    flexDirection: 'row',
    justifyContent: 'flex-end',
    gap: 8,
  },
  renameCancelBtn: {
    paddingHorizontal: 12,
    paddingVertical: 6,
  },
  renameSaveBtn: {
    paddingHorizontal: 14,
    paddingVertical: 6,
    borderRadius: 6,
  },
});
