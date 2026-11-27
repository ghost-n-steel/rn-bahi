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
  colLetterToIndex,
  computeSheetValues,
  evaluateFormula,
  formatDisplayValue,
  parseCellId,
} from './formulaEngine';
import { loadWorkbook, saveWorkbook } from './storage';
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

// --- Memoized Grid Cell ---

interface GridCellProps {
  cellId: string;
  colIndex: number;
  rowNum: number;
  width: number;
  height: number;
  displayText: string;
  rawText: string;
  cellFormat?: CellFormat;
  isSelected: boolean;
  isInRange: boolean;
  rangeEdges: { top: boolean; bottom: boolean; left: boolean; right: boolean };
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
    rangeEdges,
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

    // Numeric auto-right-align like Google Sheets unless explicitly aligned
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

    return (
      <Pressable
        onPress={(e: any) => {
          const shiftKey = Boolean(e?.nativeEvent?.shiftKey);
          onPressCell(cellId, shiftKey);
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
            borderTopColor: rangeEdges.top ? palette.selectionBorder : palette.gridBorder,
            borderBottomColor: rangeEdges.bottom ? palette.selectionBorder : palette.gridBorder,
            borderLeftColor: rangeEdges.left ? palette.selectionBorder : palette.gridBorder,
            borderRightColor: rangeEdges.right ? palette.selectionBorder : palette.gridBorder,
            borderTopWidth: rangeEdges.top ? 1.5 : 0.5,
            borderBottomWidth: rangeEdges.bottom ? 1.5 : 0.5,
            borderLeftWidth: rangeEdges.left ? 1.5 : 0.5,
            borderRightWidth: rangeEdges.right ? 1.5 : 0.5,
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
        ) : (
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
        )}

        {/* Google Sheets classic bottom-right fill handle square */}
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

// --- Memoized Grid Row ---

interface GridRowProps {
  rowNum: number;
  colLetters: string[];
  cellWidth: number;
  cellHeight: number;
  data: CellGrid;
  computedValues: Record<string, string>;
  formats: CellFormatMap;
  selectedCell: string;
  selectionBounds: SelectionBounds | null;
  editingCell: string | null;
  editingText: string;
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
    selectedCell,
    selectionBounds,
    editingCell,
    editingText,
    zoomScale,
    palette,
    onPressCell,
    onChangeInline,
    onSubmitInline,
    onBlurInline,
  }: GridRowProps) => {
    const rowInBounds =
      selectionBounds !== null &&
      rowNum >= selectionBounds.minRow &&
      rowNum <= selectionBounds.maxRow;

    return (
      <View style={styles.row}>
        {colLetters.map((col, colIdx) => {
          const cellId = `${col}${rowNum}`;
          const rawVal = data[cellId] || '';
          const compVal = computedValues[cellId] ?? rawVal;
          const fmt = formats[cellId];
          const displayText = formatDisplayValue(compVal, fmt);

          const isSelected = selectedCell === cellId;
          const isInRange =
            rowInBounds &&
            selectionBounds !== null &&
            colIdx >= selectionBounds.minCol &&
            colIdx <= selectionBounds.maxCol;

          const rangeEdges = isInRange && selectionBounds
            ? {
                top: rowNum === selectionBounds.minRow,
                bottom: rowNum === selectionBounds.maxRow,
                left: colIdx === selectionBounds.minCol,
                right: colIdx === selectionBounds.maxCol,
              }
            : { top: false, bottom: false, left: false, right: false };

          const isEditing = editingCell === cellId;

          return (
            <GridCell
              key={cellId}
              cellId={cellId}
              colIndex={colIdx}
              rowNum={rowNum}
              width={cellWidth}
              height={cellHeight}
              displayText={displayText}
              rawText={rawVal}
              cellFormat={fmt}
              isSelected={isSelected}
              isInRange={isInRange}
              rangeEdges={rangeEdges}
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

    // Inline editing & formula bar state
    const [editingCell, setEditingCell] = useState<string | null>(null);
    const [inlineText, setInlineText] = useState<string>('');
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
    const editSnapshotTakenRef = useRef<boolean>(false);

    const activeSheet = useMemo(
      () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
      [sheets, activeSheetId]
    );

    const selectedCell = activeSheet.selectedCell || 'A1';
    const selectionEnd = activeSheet.selectionEnd;
    const data = activeSheet.data;
    const formats = activeSheet.formats;

    // Persist workbook automatically whenever sheets, activeSheetId, or zoom change
    useEffect(() => {
      saveWorkbook(persistKey, { sheets, activeSheetId, zoom });
      if (onSheetsChange) {
        onSheetsChange(sheets, activeSheetId);
      }
    }, [sheets, activeSheetId, zoom, persistKey, onSheetsChange]);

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

    // Compute all formulas on active sheet once per data change
    const computedValues = useMemo(() => {
      if (!enableFormulas) return data;
      return computeSheetValues(data, sheetsByName, activeSheet.name);
    }, [enableFormulas, data, sheetsByName, activeSheet.name]);

    const selectionBounds = useMemo(
      () => getSelectionBounds(selectedCell, selectionEnd),
      [selectedCell, selectionEnd]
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
      (
        updater: (sheet: SheetData) => SheetData,
        recordUndo = false
      ) => {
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

    const handleUndo = useCallback(() => {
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
      setEditingCell(null);
    }, [undoMap, activeSheetId, data, formats, updateActiveSheet]);

    const handleRedo = useCallback(() => {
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
      setEditingCell(null);
    }, [redoMap, activeSheetId, data, formats, updateActiveSheet]);

    const setCellValueDirect = useCallback(
      (cellId: string, val: string, withUndo = false) => {
        if (readOnly) return;
        updateActiveSheet((s) => {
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

    const selectCellTarget = useCallback(
      (cellId: string, extendRange = false) => {
        editSnapshotTakenRef.current = false;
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

    // --- Imperative Ref API ---

    useImperativeHandle(ref, () => ({
      getCellValue: (cellId: string) => data[cellId] || '',
      getComputedValue: (cellId: string) =>
        enableFormulas ? computedValues[cellId] ?? evaluateFormula(data[cellId] || '', data, { sheetsByName }) : data[cellId] || '',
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
          setEditingCell(null);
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

    // --- Cell Tap & Inline Editing ---

    const commitInlineEdit = useCallback(() => {
      setEditingCell(null);
      editSnapshotTakenRef.current = false;
    }, []);

    const handlePressCell = useCallback(
      (cellId: string, shiftKey: boolean) => {
        setActivePopover('none');
        if (editingCell && editingCell !== cellId) {
          commitInlineEdit();
        }

        if (shiftKey) {
          selectCellTarget(cellId, true);
          return;
        }

        const now = Date.now();
        const isSecondTap =
          lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 450;
        const alreadySelected = selectedCell === cellId && !selectionEnd;

        lastTapRef.current = { cellId, time: now };

        if ((alreadySelected || isSecondTap) && !readOnly) {
          editSnapshotTakenRef.current = false;
          setInlineText(data[cellId] || '');
          setEditingCell(cellId);
          return;
        }

        selectCellTarget(cellId, false);
      },
      [editingCell, commitInlineEdit, selectCellTarget, selectedCell, selectionEnd, readOnly, data]
    );

    const handleChangeInline = useCallback(
      (text: string) => {
        if (!editingCell || readOnly) return;
        setInlineText(text);
        const shouldRecord = !editSnapshotTakenRef.current;
        if (shouldRecord) editSnapshotTakenRef.current = true;
        setCellValueDirect(editingCell, text, shouldRecord);
      },
      [editingCell, readOnly, setCellValueDirect]
    );

    const handleSubmitInline = useCallback(() => {
      const current = editingCell || selectedCell;
      commitInlineEdit();
      const parsed = parseCellId(current);
      if (parsed && parsed.row < rows) {
        selectCellTarget(`${parsed.col}${parsed.row + 1}`, false);
      }
    }, [editingCell, selectedCell, commitInlineEdit, rows, selectCellTarget]);

    const handleFormulaBarChange = useCallback(
      (text: string) => {
        if (readOnly) return;
        const shouldRecord = !editSnapshotTakenRef.current;
        if (shouldRecord) editSnapshotTakenRef.current = true;
        if (editingCell === selectedCell) {
          setInlineText(text);
        }
        setCellValueDirect(selectedCell, text, shouldRecord);
      },
      [readOnly, editingCell, selectedCell, setCellValueDirect]
    );

    const handleFormulaBarSubmit = useCallback(() => {
      editSnapshotTakenRef.current = false;
      const parsed = parseCellId(selectedCell);
      if (parsed && parsed.row < rows) {
        selectCellTarget(`${parsed.col}${parsed.row + 1}`, false);
      }
    }, [selectedCell, rows, selectCellTarget]);

    // --- Formatting Actions ---

    const applyFormatToSelection = useCallback(
      (updater: (prevFmt: CellFormat) => CellFormat) => {
        if (readOnly) return;
        const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
          const nextFormats = { ...s.formats };
          for (const id of targetIds) {
            nextFormats[id] = updater(nextFormats[id] || {});
          }
          return { ...s, formats: nextFormats };
        }, true);
      },
      [readOnly, selectedCell, selectionEnd, updateActiveSheet]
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

        // If user has a multi-cell range selected, place formula right below it (like Google Sheets AutoSum!)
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
        setCellValueDirect(selectedCell, prefix, true);
        if (fnName !== 'TODAY') {
          setInlineText(prefix);
          setEditingCell(selectedCell);
        }
      },
      [readOnly, selectionEnd, selectionBounds, rows, selectedCell, setCellValueDirect, selectCellTarget]
    );

    // --- Sheet Tab Management ---

    const handleAddSheet = useCallback(
      (customName?: string) => {
        setEditingCell(null);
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
      []
    );

    const handleSwitchSheet = useCallback(
      (sheetId: string) => {
        if (sheetId === activeSheetId) return;
        setEditingCell(null);
        setActivePopover('none');
        editSnapshotTakenRef.current = false;
        setActiveSheetId(sheetId);
      },
      [activeSheetId]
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

    // --- Header Tap Selection ---

    const handlePressColHeader = useCallback(
      (col: string) => {
        setEditingCell(null);
        updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${col}1`,
          selectionEnd: `${col}${rows}`,
        }));
      },
      [rows, updateActiveSheet]
    );

    const handlePressRowHeader = useCallback(
      (rowNum: number) => {
        setEditingCell(null);
        const lastCol = colLetters[colLetters.length - 1] || 'Z';
        updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${colLetters[0] || 'A'}${rowNum}`,
          selectionEnd: `${lastCol}${rowNum}`,
        }));
      },
      [colLetters, updateActiveSheet]
    );

    // --- Name Box Navigation ---

    const handleNameBoxSubmit = useCallback(() => {
      setIsNameBoxFocused(false);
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
          if (key === 'Tab' && shift) {
            nextCol = Math.max(0, anchor.colIndex - 1);
          } else {
            nextCol = Math.min(colLetters.length - 1, anchor.colIndex + 1);
          }
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, key !== 'Tab' && shift);
          return;
        }
        if (key === 'Enter' || key === 'F2') {
          if (readOnly) return;
          e.preventDefault();
          editSnapshotTakenRef.current = false;
          setInlineText(data[selectedCell] || '');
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
        // Start typing directly into selected cell
        if (!ctrl && !e.altKey && key.length === 1 && !readOnly) {
          e.preventDefault();
          editSnapshotTakenRef.current = true;
          pushUndoSnapshot(activeSheetId, { data, formats });
          setInlineText(key);
          setEditingCell(selectedCell);
          setCellValueDirect(selectedCell, key, false);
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
        pushUndoSnapshot,
        activeSheetId,
        formats,
        setCellValueDirect,
      ]
    );

    // --- Derived Status & Stats ---

    const rowIndices = useMemo(
      () => Array.from({ length: rows }, (_, i) => i + 1),
      [rows]
    );

    const totalColsWidth = colLetters.length * scaledCellWidth;
    const currentRaw = data[selectedCell] || '';
    const currentComputed = enableFormulas ? computedValues[selectedCell] ?? currentRaw : currentRaw;

    // Quick aggregate stats for multi-cell range selection (like Google Sheets bottom right)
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
        count: numCount,
      };
    }, [selectionEnd, selectedCell, computedValues, data]);

    const canUndo = (undoMap[activeSheetId]?.length || 0) > 0;
    const canRedo = (redoMap[activeSheetId]?.length || 0) > 0;

    // Render row item for FlatList
    const renderGridRow = useCallback(
      ({ item: rowNum }: { item: number }) => (
        <GridRow
          rowNum={rowNum}
          colLetters={colLetters}
          cellWidth={scaledCellWidth}
          cellHeight={scaledCellHeight}
          data={data}
          computedValues={computedValues}
          formats={formats}
          selectedCell={selectedCell}
          selectionBounds={selectionBounds}
          editingCell={editingCell}
          editingText={inlineText}
          zoomScale={zoomScale}
          palette={palette}
          onPressCell={handlePressCell}
          onChangeInline={handleChangeInline}
          onSubmitInline={handleSubmitInline}
          onBlurInline={commitInlineEdit}
        />
      ),
      [
        colLetters,
        scaledCellWidth,
        scaledCellHeight,
        data,
        computedValues,
        formats,
        selectedCell,
        selectionBounds,
        editingCell,
        inlineText,
        zoomScale,
        palette,
        handlePressCell,
        handleChangeInline,
        handleSubmitInline,
        commitInlineEdit,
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
              {/* Undo / Redo */}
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

              {/* Zoom */}
              <TouchableOpacity
                onPress={() => setActivePopover(activePopover === 'zoom' ? 'none' : 'zoom')}
                style={styles.toolDropdownBtn}
              >
                <Text style={[styles.toolTextSmall, { color: palette.toolbarIcon }]}>
                  {zoom}% ▾
                </Text>
              </TouchableOpacity>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Number Formatting: $  %  .0<-  .00-> */}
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

              {/* Font Size - [10] + */}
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

              {/* Bold, Italic, Strikethrough, Text Color, Fill Color */}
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

              {/* Borders & Alignment */}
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

              {/* Insert Function Sigma */}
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

              {/* Clear formatting */}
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
              value={currentRaw}
              onChangeText={handleFormulaBarChange}
              onFocus={() => {
                editSnapshotTakenRef.current = false;
                setIsFormulaBarFocused(true);
              }}
              onBlur={() => {
                editSnapshotTakenRef.current = false;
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

            {enableFormulas && currentRaw.startsWith('=') && (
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
                  = {currentComputed}
                </Text>
              </View>
            )}
          </View>
        )}

        {/* 3. Main Scalable Grid with Pinned Column Letters (A-Z) & Row Numbers (1-50) */}
        <View style={styles.gridArea}>
          {/* Left Pinned Column: Corner + Row Numbers 1..50 */}
          <View style={[styles.rowHeaderCol, { width: scaledHeaderWidth }]}>
            {/* Top-left corner */}
            <Pressable
              onPress={() => {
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

            {/* Vertical Row Headers synced with FlatList */}
            <ScrollView
              ref={rowHeaderScrollRef}
              scrollEnabled={false}
              showsVerticalScrollIndicator={false}
              contentContainerStyle={styles.gridVerticalPadding}
            >
              {rowIndices.map((rowNum) => {
                const isRowActive =
                  selectionBounds !== null &&
                  rowNum >= selectionBounds.minRow &&
                  rowNum <= selectionBounds.maxRow;
                return (
                  <Pressable
                    key={rowNum}
                    onPress={() => handlePressRowHeader(rowNum)}
                    style={[
                      styles.rowHeaderCell,
                      {
                        width: scaledHeaderWidth,
                        height: scaledCellHeight,
                        backgroundColor: isRowActive ? palette.activeHeaderBg : palette.headerBg,
                        borderColor: palette.gridBorder,
                      },
                      isRowActive && {
                        borderRightColor: palette.selectionBorder,
                        borderRightWidth: 2,
                      },
                    ]}
                  >
                    <Text
                      style={[
                        styles.headerText,
                        { color: isRowActive ? palette.activeHeaderText : palette.headerText },
                        isRowActive && { fontWeight: '700' },
                      ]}
                    >
                      {rowNum}
                    </Text>
                  </Pressable>
                );
              })}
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
              {/* Pinned Column Headers A..Z */}
              <View style={styles.row}>
                {colLetters.map((col, colIdx) => {
                  const isColActive =
                    selectionBounds !== null &&
                    colIdx >= selectionBounds.minCol &&
                    colIdx <= selectionBounds.maxCol;
                  return (
                    <Pressable
                      key={col}
                      onPress={() => handlePressColHeader(col)}
                      style={[
                        styles.colHeaderCell,
                        {
                          width: scaledCellWidth,
                          height: scaledCellHeight,
                          backgroundColor: isColActive ? palette.activeHeaderBg : palette.headerBg,
                          borderColor: palette.gridBorder,
                        },
                        isColActive && {
                          borderBottomColor: palette.selectionBorder,
                          borderBottomWidth: 2,
                        },
                      ]}
                    >
                      <Text
                        style={[
                          styles.headerText,
                          { color: isColActive ? palette.activeHeaderText : palette.headerText },
                          isColActive && { fontWeight: '700' },
                        ]}
                      >
                        {col}
                      </Text>
                    </Pressable>
                  );
                })}
              </View>

              {/* Virtualized Scalable Grid Rows */}
              <FlatList
                ref={flatListRef}
                data={rowIndices}
                keyExtractor={(item) => String(item)}
                renderItem={renderGridRow}
                getItemLayout={getRowLayout}
                initialNumToRender={28}
                maxToRenderPerBatch={20}
                windowSize={9}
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

        {/* 4. Bottom Google Sheets Tab Bar (+, ≡, Sheet1 ▾, Sheet2, ...) */}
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

            {/* Range Aggregate Pill (Sum / Avg) */}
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

        {/* --- Popovers / Menus --- */}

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
                {/* Zoom Picker */}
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

                {/* Color Picker (Text or Fill) */}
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

                {/* Insert Function Catalog */}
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

                {/* All Sheets Switcher */}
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

                {/* Sheet Tab Context Menu */}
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

        {/* Sheet Rename Modal */}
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
