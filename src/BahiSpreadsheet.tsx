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
  toolbarWrapperBg: string;
  toolbarPillBg: string;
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
  sheetTabActiveText: string;
  sheetTabText: string;
  popoverBg: string;
  inputBg: string;
  mutedText: string;
}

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
  onSubmitInline: () => void;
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
    onSubmitInline,
    onBlurInline,
  }: GridCellProps) => {
    const isFormula = rawText.startsWith('=');
    const isErrorVal = displayText.startsWith('#');

    const isNumeric =
      !cellFormat?.align &&
      displayText !== '' &&
      !isErrorVal &&
      !isNaN(Number(displayText.replace(/[$,%\s]/g, '')));

    const textAlign: TextAlign = cellFormat?.align || (isNumeric ? 'right' : 'left');
    const baseFontSize = cellFormat?.fontSize ?? 10;
    const scaledFontSize = Math.max(8, Math.round(baseFontSize * 1.25 * zoomScale));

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
            onSubmitEditing={onSubmitInline}
            onBlur={onBlurInline}
            autoCapitalize="none"
            autoCorrect={false}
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

// --- Memoized Grid Row (receives ONLY row-scoped selection props!) ---

interface GridRowProps {
  rowNum: number;
  colLetters: string[];
  cellWidth: number;
  cellHeight: number;
  data: CellGrid;
  computedValues: Record<string, string>;
  formats: CellFormatMap;
  selectedCol: number; // -1 if active cell is not on this row
  editingCol: number; // -1 if editing cell is not on this row
  editingText: string; // '' if editing cell is not on this row
  rangeMinCol: number; // -1 if this row is not inside range
  rangeMaxCol: number;
  rangeRowEdgeMask: number; // EDGE_TOP | EDGE_BOTTOM for this row
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onChangeInline: (text: string) => void;
  onSubmitInline: () => void;
  onBlurInline: () => void;
}

const GridRow = memo(
  ({
    rowNum,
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
    onSubmitInline,
    onBlurInline,
  }: GridRowProps) => {
    const rowInRange = rangeMinCol !== -1;

    return (
      <View style={styles.row}>
        {colLetters.map((col, colIdx) => {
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
              onSubmitInline={onSubmitInline}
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
      enableFormulas = true,
      accentColor = '#1a73e8',
      cellWidth = 96,
      cellHeight = 26,
      headerWidth = 46,
      showToolbar = true,
      showFormulaBar = true,
      showSheetTabs = true,
      persistKey = 'rn-bahi-workbook-v1',
      style,
      readOnly = false,
      theme = 'light',
      isDark = false,
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const darkMode = isDark || theme === 'dark';

    const colLetters = useMemo(() => {
      if (Array.isArray(columns)) return columns;
      const count = Math.max(1, columns);
      return Array.from({ length: count }, (_, i) => colIndexToLetter(i));
    }, [columns]);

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
            selectedCell: s.selectedCell || 'A1',
          })),
          activeSheetId: initialSheets[0].id,
          zoom: 100,
        };
      }
      const firstSheet: SheetData = {
        id: 'sheet-1',
        name: 'Sheet1',
        data: initialData || {},
        formats: {},
        selectedCell: 'A1',
      };
      return {
        sheets: [firstSheet],
        activeSheetId: firstSheet.id,
        zoom: 100,
      };
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    const [sheets, setSheets] = useState<SheetData[]>(initialWorkbook.sheets);
    const [activeSheetId, setActiveSheetId] = useState<string>(initialWorkbook.activeSheetId);
    const [zoom, setZoom] = useState<number>(initialWorkbook.zoom || 100);

    // Undo/Redo stacks keyed by sheetId
    const [undoMap, setUndoMap] = useState<Record<string, HistorySnapshot[]>>({});
    const [redoMap, setRedoMap] = useState<Record<string, HistorySnapshot[]>>({});

    // Local editing draft state (keeps keystrokes fast without re-rendering grid!)
    const [editingCell, setEditingCell] = useState<string | null>(null);
    const [inlineText, setInlineText] = useState<string>('');
    const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
    const [nameBoxText, setNameBoxText] = useState<string>('A1');
    const [isNameBoxFocused, setIsNameBoxFocused] = useState<boolean>(false);
    const [isFormulaBarFocused, setIsFormulaBarFocused] = useState<boolean>(false);

    // Popover / Menu states
    const [activePopover, setActivePopover] = useState<
      'none' | 'zoom' | 'textColor' | 'fillColor' | 'functions' | 'sheetList' | 'sheetMenu'
    >('none');
    const [menuSheetId, setMenuSheetId] = useState<string | null>(null);
    const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
    const [renameText, setRenameText] = useState<string>('');

    // Refs for scrolling & sync
    const flatListRef = useRef<FlatList<number>>(null);
    const rowHeaderScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const horizontalScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const formulaInputRef = useRef<React.ComponentRef<typeof TextInput>>(null);
    const lastTapRef = useRef<{ cellId: string; time: number }>({ cellId: '', time: 0 });
    const inlineTextRef = useRef<string>('');
    const formulaDraftRef = useRef<string | null>(null);

    const activeSheet = useMemo(
      () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
      [sheets, activeSheetId]
    );

    const selectedCell = activeSheet.selectedCell || 'A1';
    const selectionEnd = activeSheet.selectionEnd;
    const data = activeSheet.data;
    const formats = activeSheet.formats;

    // Persist workbook (memory immediate, localStorage debounced 300ms)
    useEffect(() => {
      saveWorkbook(persistKey, { sheets, activeSheetId, zoom });
      if (onSheetsChange) {
        onSheetsChange(sheets, activeSheetId);
      }
    }, [sheets, activeSheetId, zoom, persistKey, onSheetsChange]);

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

    const zoomScale = zoom / 100;
    const scaledCellWidth = Math.round(cellWidth * zoomScale);
    const scaledCellHeight = Math.round(cellHeight * zoomScale);
    const scaledHeaderWidth = Math.round(headerWidth * zoomScale);

    const palette: PaletteTheme = useMemo(
      () => ({
        bg: darkMode ? '#0b0f14' : '#ffffff',
        toolbarWrapperBg: darkMode ? '#11161d' : '#f9fbfd',
        toolbarPillBg: darkMode ? '#1b222c' : '#edf2fa',
        toolbarDivider: darkMode ? '#2f3846' : '#c7d0dd',
        toolbarIcon: darkMode ? '#e2e8f0' : '#444746',
        toolbarActiveBg: darkMode ? '#1e3a5f' : '#d3e3fd',
        toolbarActiveText: darkMode ? '#93c5fd' : '#0b57d0',
        formulaBarBg: darkMode ? '#11161d' : '#ffffff',
        border: darkMode ? '#262f3b' : '#e1e3e1',
        gridBorder: darkMode ? '#262f3b' : '#e1e3e1',
        headerBg: darkMode ? '#161c24' : '#f8fafd',
        headerText: darkMode ? '#94a3b8' : '#444746',
        activeHeaderBg: darkMode ? '#1e3a5f' : '#d3e3fd',
        activeHeaderText: darkMode ? '#93c5fd' : '#0b57d0',
        cellBg: darkMode ? '#0f141a' : '#ffffff',
        cellText: darkMode ? '#f1f5f9' : '#1f1f1f',
        selectedRangeBg: darkMode ? 'rgba(56, 189, 248, 0.14)' : 'rgba(26, 115, 232, 0.09)',
        selectionBorder: accentColor,
        formulaText: darkMode ? '#f1f5f9' : '#1f1f1f',
        errorText: '#d93025',
        sheetBarBg: darkMode ? '#11161d' : '#f8fafd',
        sheetTabActiveBg: darkMode ? '#1e3a5f' : '#d3e3fd',
        sheetTabActiveText: darkMode ? '#93c5fd' : '#0b57d0',
        sheetTabText: darkMode ? '#cbd5e1' : '#444746',
        popoverBg: darkMode ? '#1b222c' : '#ffffff',
        inputBg: darkMode ? '#161c24' : '#ffffff',
        mutedText: darkMode ? '#94a3b8' : '#5f6368',
      }),
      [darkMode, accentColor]
    );

    // --- History / Mutation Helpers ---

    const pushUndoSnapshot = useCallback(
      (sheetId: string, snapshot: HistorySnapshot) => {
        setUndoMap((prev) => {
          const stack = prev[sheetId] || [];
          return {
            ...prev,
            [sheetId]: [...stack.slice(-49), { data: { ...snapshot.data }, formats: { ...snapshot.formats } }],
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

    const selectCellTarget = useCallback(
      (cellId: string, extendRange = false) => {
        updateActiveSheet((s) => ({
          ...s,
          selectedCell: extendRange ? s.selectedCell || cellId : cellId,
          selectionEnd: extendRange ? cellId : undefined,
        }));
        if (onSelectCell) {
          const raw = data[cellId] || '';
          const comp = computedValues[cellId] ?? raw;
          onSelectCell(cellId, raw, comp);
        }
      },
      [updateActiveSheet, onSelectCell, data, computedValues]
    );

    const scrollToCellIfNeeded = useCallback(
      (cellId: string) => {
        const parsed = parseCellId(cellId);
        if (!parsed) return;
        const rowIndex = Math.max(0, Math.min(rows - 1, parsed.row - 1));
        flatListRef.current?.scrollToIndex({
          index: rowIndex,
          animated: true,
          viewPosition: 0.3,
        });
        const targetX = Math.max(0, (parsed.colIndex - 1) * scaledCellWidth);
        horizontalScrollRef.current?.scrollTo({ x: targetX, animated: true });
      },
      [rows, scaledCellWidth]
    );

    // --- Stable Callback Refs for Zero-Churn Memoization ---

    const stateRef = useRef({
      editingCell,
      selectedCell,
      selectionEnd,
      readOnly,
      data,
      rows,
      colLetters,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
    });
    stateRef.current = {
      editingCell,
      selectedCell,
      selectionEnd,
      readOnly,
      data,
      rows,
      colLetters,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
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
        st.selectCellTarget(cellId, true);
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

      st.selectCellTarget(cellId, false);
    }, []);

    const handleChangeInline = useCallback((text: string) => {
      inlineTextRef.current = text;
      setInlineText(text);
    }, []);

    const handleSubmitInline = useCallback(() => {
      const st = stateRef.current;
      const current = st.editingCell || st.selectedCell;
      st.commitPendingEdits();
      const parsed = parseCellId(current);
      if (parsed && parsed.row < st.rows) {
        st.selectCellTarget(`${parsed.col}${parsed.row + 1}`, false);
      }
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
        selectionEnd: `${col}${st.rows}`,
      }));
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

    const handleFormulaBarSubmit = useCallback(() => {
      commitPendingEdits();
      const parsed = parseCellId(selectedCell);
      if (parsed && parsed.row < rows) {
        selectCellTarget(`${parsed.col}${parsed.row + 1}`, false);
      }
    }, [commitPendingEdits, selectedCell, rows, selectCellTarget]);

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
        selectCellTarget(cellId, false);
        scrollToCellIfNeeded(cellId);
      },
      clear: () => {
        updateActiveSheet((s) => ({ ...s, data: {}, formats: {} }), true);
      },
      undo: handleUndo,
      redo: handleRedo,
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
      exportCSV: () => {
        const lines: string[] = [];
        for (let r = 1; r <= rows; r++) {
          const rowVals = colLetters.map((col) => {
            const val = computedValues[`${col}${r}`] ?? data[`${col}${r}`] ?? '';
            return val.includes(',') || val.includes('"') || val.includes('\n')
              ? `"${val.replace(/"/g, '""')}"`
              : val;
          });
          lines.push(rowVals.join(','));
        }
        return lines.join('\n');
      },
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
        setActivePopover('none');
        if (readOnly) return;
        commitPendingEdits();

        if (selectionEnd && selectionEnd !== selectedCell && selectionBounds) {
          const rangeStr = formatSelectionLabel(selectedCell, selectionEnd);
          const targetRow = Math.min(rows, selectionBounds.maxRow + 1);
          const targetCol = colIndexToLetter(selectionBounds.minCol);
          const targetCell = `${targetCol}${targetRow}`;
          const formula = `=${fnName}(${rangeStr})`;
          if (targetRow > selectionBounds.maxRow) {
            setCellValueDirect(targetCell, formula, true);
            selectCellTarget(targetCell, false);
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
        rows,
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
            selectedCell: 'A1',
          };
          setActiveSheetId(newSheet.id);
          return [...prev, newSheet];
        });
      },
      [commitPendingEdits]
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
          selectedCell: src.selectedCell || 'A1',
        };
        setActiveSheetId(newSheet.id);
        return [...prev, newSheet];
      });
    }, []);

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
        if (pa && pb && pa.row <= rows && pb.row <= rows) {
          updateActiveSheet((s) => ({
            ...s,
            selectedCell: pa.cellId,
            selectionEnd: pb.cellId,
          }));
          scrollToCellIfNeeded(pa.cellId);
          return;
        }
      }
      const parsed = parseCellId(val);
      if (parsed && parsed.row >= 1 && parsed.row <= rows && parsed.colIndex < colLetters.length) {
        selectCellTarget(parsed.cellId, false);
        scrollToCellIfNeeded(parsed.cellId);
      } else {
        setNameBoxText(formatSelectionLabel(selectedCell, selectionEnd));
      }
    }, [
      nameBoxText,
      commitPendingEdits,
      rows,
      colLetters.length,
      updateActiveSheet,
      scrollToCellIfNeeded,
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
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift);
          return;
        }
        if (key === 'ArrowDown') {
          e.preventDefault();
          nextRow = Math.min(rows, anchor.row + 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift);
          return;
        }
        if (key === 'ArrowLeft') {
          e.preventDefault();
          nextCol = Math.max(0, anchor.colIndex - 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift);
          return;
        }
        if (key === 'ArrowRight' || key === 'Tab') {
          e.preventDefault();
          nextCol =
            key === 'Tab' && shift
              ? Math.max(0, anchor.colIndex - 1)
              : Math.min(colLetters.length - 1, anchor.colIndex + 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, key !== 'Tab' && shift);
          return;
        }
        if (key === 'Enter' || key === 'F2') {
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
        rows,
        colLetters.length,
        selectCellTarget,
        readOnly,
        data,
        updateActiveSheet,
      ]
    );

    // --- Derived Status & Stats ---

    const rowIndices = useMemo(
      () => Array.from({ length: rows }, (_, i) => i + 1),
      [rows]
    );

    const totalColsWidth = colLetters.length * scaledCellWidth;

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

    // Render row item for FlatList — computes row-specific primitives so unaffected rows never re-render!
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
            onSubmitInline={handleSubmitInline}
            onBlurInline={handleBlurInline}
          />
        );
      },
      [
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
        handleSubmitInline,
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
        behavior={Platform.OS === 'ios' ? 'padding' : undefined}
        style={[styles.container, { backgroundColor: palette.bg }, style]}
        {...webWrapperProps}
      >
        {/* 1. Google Sheets Top Formatting Toolbar */}
        {showToolbar && (
          <View style={[styles.toolbarWrapper, { backgroundColor: palette.toolbarWrapperBg }]}>
            <ScrollView
              horizontal
              showsHorizontalScrollIndicator={false}
              contentContainerStyle={[
                styles.toolbarPill,
                { backgroundColor: palette.toolbarPillBg },
              ]}
            >
              <TouchableOpacity
                onPress={handleUndo}
                disabled={!canUndo}
                style={[styles.toolBtn, !canUndo && styles.toolDisabled]}
                accessibilityLabel="Undo"
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↶</Text>
              </TouchableOpacity>
              <TouchableOpacity
                onPress={handleRedo}
                disabled={!canRedo}
                style={[styles.toolBtn, !canRedo && styles.toolDisabled]}
                accessibilityLabel="Redo"
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↷</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              <TouchableOpacity
                onPress={() => setActivePopover(activePopover === 'zoom' ? 'none' : 'zoom')}
                style={styles.toolDropdownBtn}
              >
                <Text style={[styles.toolTextSmall, { color: palette.toolbarIcon }]}>
                  {zoom}% ▾
                </Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              <TouchableOpacity
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    numberFormat: f.numberFormat === 'currency' ? 'general' : 'currency',
                  }))
                }
                style={[
                  styles.toolBtn,
                  activeFormat.numberFormat === 'currency' && {
                    backgroundColor: palette.toolbarActiveBg,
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
                  activeFormat.numberFormat === 'percent' && {
                    backgroundColor: palette.toolbarActiveBg,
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
                style={styles.toolBtn}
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
                style={styles.toolBtn}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>.00→</Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              <View style={styles.fontSizeGroup}>
                <TouchableOpacity
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.max(7, (f.fontSize ?? 10) - 1),
                    }))
                  }
                  style={styles.toolBtnCompact}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>−</Text>
                </TouchableOpacity>
                <View style={[styles.fontSizeBox, { borderColor: palette.toolbarDivider }]}>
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
                  style={styles.toolBtnCompact}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>+</Text>
                </TouchableOpacity>
              </View>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              <TouchableOpacity
                onPress={() => applyFormatToSelection((f) => ({ ...f, bold: !f.bold }))}
                style={[
                  styles.toolBtn,
                  activeFormat.bold && { backgroundColor: palette.toolbarActiveBg },
                ]}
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
                  activeFormat.italic && { backgroundColor: palette.toolbarActiveBg },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    { fontStyle: 'italic', fontFamily: Platform.OS === 'ios' ? 'Georgia' : 'serif' },
                    {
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
                  activeFormat.strikethrough && { backgroundColor: palette.toolbarActiveBg },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    { textDecorationLine: 'line-through' },
                    {
                      color: activeFormat.strikethrough
                        ? palette.toolbarActiveText
                        : palette.toolbarIcon,
                    },
                  ]}
                >
                  S
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'textColor' ? 'none' : 'textColor')
                }
                style={styles.toolBtn}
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
                style={styles.toolBtn}
              >
                <View style={styles.colorBtnInner}>
                  <Text style={[styles.toolTextSmall, { color: palette.toolbarIcon }]}>◩</Text>
                  <View
                    style={[
                      styles.colorUnderline,
                      { backgroundColor: activeFormat.bgColor || palette.toolbarIcon },
                    ]}
                  />
                </View>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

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
                  activeFormat.border &&
                    activeFormat.border !== 'none' && {
                      backgroundColor: palette.toolbarActiveBg,
                    },
                ]}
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
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    align:
                      f.align === 'center'
                        ? 'right'
                        : f.align === 'right'
                          ? 'left'
                          : 'center',
                  }))
                }
                style={styles.toolBtn}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>
                  {activeFormat.align === 'center'
                    ? '≡C'
                    : activeFormat.align === 'right'
                      ? '≡R'
                      : '≡L'}
                </Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'functions' ? 'none' : 'functions')
                }
                style={[
                  styles.toolBtn,
                  activePopover === 'functions' && { backgroundColor: palette.toolbarActiveBg },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    { fontWeight: '700' },
                    {
                      color:
                        activePopover === 'functions'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon,
                    },
                  ]}
                >
                  ∑
                </Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={clearFormattingOnSelection}
                style={styles.toolBtn}
                accessibilityLabel="Clear formatting"
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>Tx</Text>
              </TouchableOpacity>
            </ScrollView>
          </View>
        )}

        {/* 2. Top Formula Bar (Name Box + fx + Input) */}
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
            <View style={[styles.nameBoxContainer, { borderRightColor: palette.border }]}>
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
              <Text style={[styles.nameBoxCaret, { color: palette.mutedText }]}>▾</Text>
            </View>

            <View style={styles.fxContainer}>
              <Text style={[styles.fxLabel, { color: palette.mutedText }]}>fx</Text>
            </View>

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
              onBlur={() => {
                commitPendingEdits();
                setIsFormulaBarFocused(false);
              }}
              onSubmitEditing={handleFormulaBarSubmit}
              editable={!readOnly}
              placeholder=""
              autoCapitalize="none"
              autoCorrect={false}
              style={[
                styles.formulaInput,
                { color: palette.cellText },
                Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
              ]}
            />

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

        {/* 3. Main Scalable Grid with Pinned Column Letters (A-Z) & Row Numbers (1-50) */}
        <View style={styles.gridArea}>
          {/* Left Pinned Column: Corner + Memoized Row Numbers 1..50 */}
          <View style={[styles.rowHeaderCol, { width: scaledHeaderWidth }]}>
            <Pressable
              onPress={() => {
                commitPendingEdits();
                const lastCol = colLetters[colLetters.length - 1] || 'Z';
                updateActiveSheet((s) => ({
                  ...s,
                  selectedCell: 'A1',
                  selectionEnd: `${lastCol}${rows}`,
                }));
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
            />

            <ScrollView
              ref={rowHeaderScrollRef}
              scrollEnabled={false}
              showsVerticalScrollIndicator={false}
              contentContainerStyle={styles.gridVerticalPadding}
            >
              {rowIndices.map((rowNum) => (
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
            </ScrollView>
          </View>

          {/* Right Scrollable Matrix: Pinned Column Header + Virtualized FlatList Rows */}
          <ScrollView
            ref={horizontalScrollRef}
            horizontal
            showsHorizontalScrollIndicator={true}
            bounces={false}
            style={styles.horizontalScroll}
          >
            <View style={{ width: totalColsWidth, flex: 1 }}>
              <View style={styles.row}>
                {colLetters.map((col, colIdx) => (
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
                ))}
              </View>

              <FlatList
                ref={flatListRef}
                data={rowIndices}
                keyExtractor={(item) => String(item)}
                renderItem={renderGridRow}
                getItemLayout={getRowLayout}
                initialNumToRender={22}
                maxToRenderPerBatch={10}
                updateCellsBatchingPeriod={16}
                windowSize={5}
                removeClippedSubviews={Platform.OS !== 'web'}
                showsVerticalScrollIndicator={true}
                bounces={false}
                contentContainerStyle={styles.gridVerticalPadding}
                onScroll={(e) => {
                  rowHeaderScrollRef.current?.scrollTo({
                    y: e.nativeEvent.contentOffset.y,
                    animated: false,
                  });
                }}
                scrollEventThrottle={16}
                onScrollToIndexFailed={() => {}}
              />
            </View>
          </ScrollView>
        </View>

        {/* 4. Bottom Google Sheets Tab Bar */}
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
            <View style={styles.sheetBarLeft}>
              <TouchableOpacity
                onPress={() => handleAddSheet()}
                style={styles.sheetIconBtn}
                accessibilityLabel="Add sheet"
              >
                <Text style={[styles.sheetIconText, { color: palette.sheetTabText }]}>+</Text>
              </TouchableOpacity>

              <TouchableOpacity
                onPress={() =>
                  setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList')
                }
                style={styles.sheetIconBtn}
                accessibilityLabel="All sheets"
              >
                <Text style={[styles.sheetIconText, { color: palette.sheetTabText }]}>≡</Text>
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
                      activeOpacity={0.7}
                      style={[
                        styles.sheetTab,
                        isActive && { backgroundColor: palette.sheetTabActiveBg },
                      ]}
                    >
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

            {rangeStats && (
              <View
                style={[
                  styles.rangeStatsPill,
                  { backgroundColor: palette.sheetTabActiveBg },
                ]}
              >
                <Text
                  style={[styles.rangeStatsText, { color: palette.sheetTabActiveText }]}
                >
                  Sum: {rangeStats.sum} · Avg: {rangeStats.avg}
                </Text>
              </View>
            )}
          </View>
        )}

        {/* Popovers / Menus */}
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
                  <View>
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
                        <Text style={{ color: accentColor, fontSize: 12, fontWeight: '600' }}>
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

                {activePopover === 'functions' && (
                  <View style={{ width: 290, maxHeight: 360 }}>
                    <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                      Insert Function
                    </Text>
                    <ScrollView showsVerticalScrollIndicator={true}>
                      {FORMULA_CATALOG.map((item) => (
                        <TouchableOpacity
                          key={item.name}
                          onPress={() => handleInsertFunction(item.name)}
                          style={[
                            styles.fnRow,
                            { borderBottomColor: palette.gridBorder },
                          ]}
                        >
                          <Text style={[styles.fnName, { color: accentColor }]}>
                            {item.signature}
                          </Text>
                          <Text style={[styles.fnDesc, { color: palette.mutedText }]}>
                            {item.description}
                          </Text>
                        </TouchableOpacity>
                      ))}
                    </ScrollView>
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
                        <Text style={[styles.popoverRowText, { color: '#d93025' }]}>
                          Delete
                        </Text>
                      </TouchableOpacity>
                    )}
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
                      borderColor: accentColor,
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
                    style={[styles.renameSaveBtn, { backgroundColor: accentColor }]}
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
  toolbarWrapper: {
    paddingHorizontal: 10,
    paddingVertical: 6,
  },
  toolbarPill: {
    flexDirection: 'row',
    alignItems: 'center',
    paddingHorizontal: 10,
    paddingVertical: 4,
    borderRadius: 20,
    gap: 2,
    minHeight: 36,
  },
  toolBtn: {
    minWidth: 28,
    height: 28,
    borderRadius: 6,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 5,
  },
  toolBtnCompact: {
    width: 22,
    height: 26,
    borderRadius: 4,
    alignItems: 'center',
    justifyContent: 'center',
  },
  toolDropdownBtn: {
    height: 28,
    borderRadius: 6,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 7,
  },
  toolDisabled: {
    opacity: 0.35,
  },
  toolSymbol: {
    fontSize: 15,
    fontWeight: '500',
  },
  toolText: {
    fontSize: 14,
    fontWeight: '600',
  },
  toolTextSmall: {
    fontSize: 12,
    fontWeight: '600',
  },
  toolTextTiny: {
    fontSize: 11,
    fontWeight: '700',
  },
  toolDivider: {
    width: 1,
    height: 18,
    marginHorizontal: 5,
  },
  fontSizeGroup: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 2,
  },
  fontSizeBox: {
    minWidth: 26,
    height: 22,
    borderWidth: 1,
    borderRadius: 4,
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 4,
  },
  fontSizeNum: {
    fontSize: 11.5,
    fontWeight: '600',
  },
  colorBtnInner: {
    alignItems: 'center',
    justifyContent: 'center',
  },
  colorUnderline: {
    width: 14,
    height: 3,
    borderRadius: 1,
    marginTop: 1,
  },
  formulaBar: {
    height: 34,
    flexDirection: 'row',
    alignItems: 'center',
    borderBottomWidth: 1,
  },
  nameBoxContainer: {
    width: 82,
    height: '100%',
    flexDirection: 'row',
    alignItems: 'center',
    paddingHorizontal: 8,
    borderRightWidth: 1,
  },
  nameBoxInput: {
    flex: 1,
    fontSize: 12.5,
    fontWeight: '500',
    padding: 0,
  },
  nameBoxCaret: {
    fontSize: 10,
    marginLeft: 2,
  },
  fxContainer: {
    paddingHorizontal: 10,
    justifyContent: 'center',
    alignItems: 'center',
  },
  fxLabel: {
    fontSize: 14,
    fontStyle: 'italic',
    fontWeight: '700',
    fontFamily: Platform.OS === 'ios' ? 'Georgia' : 'serif',
  },
  formulaInput: {
    flex: 1,
    height: '100%',
    fontSize: 13,
    paddingHorizontal: 4,
    paddingVertical: 0,
  },
  formulaResultPill: {
    marginRight: 8,
    paddingHorizontal: 8,
    paddingVertical: 2,
    borderRadius: 10,
    maxWidth: 140,
  },
  formulaResultText: {
    fontSize: 11,
    fontWeight: '700',
  },
  gridArea: {
    flex: 1,
    flexDirection: 'row',
  },
  rowHeaderCol: {
    zIndex: 2,
  },
  cornerHeader: {
    borderRightWidth: 1,
    borderBottomWidth: 1,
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
    fontSize: 11.5,
    fontWeight: '500',
  },
  headerTextBold: {
    fontWeight: '700',
  },
  gridVerticalPadding: {
    paddingBottom: 24,
  },
  row: {
    flexDirection: 'row',
  },
  cell: {
    borderRightWidth: 0.5,
    borderBottomWidth: 0.5,
    justifyContent: 'center',
    paddingHorizontal: 5,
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
    width: 7,
    height: 7,
    borderWidth: 1,
  },
  sheetBar: {
    height: 38,
    borderTopWidth: 1,
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingHorizontal: 8,
  },
  sheetBarLeft: {
    flex: 1,
    flexDirection: 'row',
    alignItems: 'center',
    gap: 2,
  },
  sheetIconBtn: {
    width: 30,
    height: 30,
    borderRadius: 15,
    alignItems: 'center',
    justifyContent: 'center',
  },
  sheetIconText: {
    fontSize: 18,
    fontWeight: '500',
  },
  sheetTabsScroll: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 4,
    paddingHorizontal: 4,
  },
  sheetTab: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 5,
    paddingHorizontal: 12,
    paddingVertical: 5,
    borderRadius: 6,
  },
  sheetTabText: {
    fontSize: 12.5,
  },
  sheetTabCaret: {
    fontSize: 10,
  },
  rangeStatsPill: {
    paddingHorizontal: 10,
    paddingVertical: 4,
    borderRadius: 12,
    marginLeft: 6,
  },
  rangeStatsText: {
    fontSize: 11,
    fontWeight: '600',
  },
  modalBackdrop: {
    flex: 1,
    backgroundColor: 'rgba(0,0,0,0.22)',
    justifyContent: 'center',
    alignItems: 'center',
    padding: 20,
  },
  popoverCard: {
    borderRadius: 10,
    borderWidth: 1,
    padding: 12,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 4 },
    shadowOpacity: 0.16,
    shadowRadius: 12,
    elevation: 8,
  },
  popoverHeaderRow: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 8,
  },
  popoverTitle: {
    fontSize: 13,
    fontWeight: '700',
    marginBottom: 8,
  },
  popoverRow: {
    paddingHorizontal: 10,
    paddingVertical: 8,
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
    width: 22,
    height: 22,
    borderRadius: 4,
    borderWidth: 0.5,
  },
  fnRow: {
    paddingVertical: 8,
    borderBottomWidth: 0.5,
  },
  fnName: {
    fontSize: 12.5,
    fontWeight: '700',
  },
  fnDesc: {
    fontSize: 11,
    marginTop: 2,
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
