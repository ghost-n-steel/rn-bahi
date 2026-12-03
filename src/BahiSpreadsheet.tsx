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
  useWindowDimensions,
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
import {
  buildClipboardPayload,
  ClipboardPayload,
  ColumnStats,
  computeColumnStats,
  deleteColsInGrid,
  deleteRowsInGrid,
  insertColsInGrid,
  insertRowsInGrid,
  moveColsInGrid,
  moveRangeInGrid,
  moveRowsInGrid,
  parseTSVToGrid,
  payloadToTSV,
  RangeBounds,
  sortSheetByColumn,
} from './gridOperations';
import { flushWorkbook, loadWorkbook, saveWorkbook } from './storage';
import {
  BahiSpreadsheetProps,
  BahiSpreadsheetRef,
  CellBorderType,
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

interface ContextMenuState {
  kind: 'cell' | 'col' | 'row';
  x: number;
  y: number;
  targetRow: number;
  targetCol: number;
}

interface TooltipState {
  label: string;
  shortcut?: string;
  x: number;
  y: number;
}

interface ToolButtonProps {
  label: string;
  shortcut?: string;
  onPress: (e?: any) => void;
  disabled?: boolean;
  style?: any;
  accessibilityLabel?: string;
  onShowTooltip?: (tip: TooltipState | null, targetEl?: any) => void;
  children: React.ReactNode;
}

const ToolButton = memo(
  ({
    label,
    shortcut,
    onPress,
    disabled,
    style,
    accessibilityLabel,
    onShowTooltip,
    children,
  }: ToolButtonProps) => {
    const hoverHandlers: any =
      Platform.OS === 'web' && onShowTooltip
        ? {
            onMouseEnter: (e: any) => {
              onShowTooltip({ label, shortcut, x: 0, y: 0 }, e?.currentTarget);
            },
            onMouseLeave: () => {
              onShowTooltip(null);
            },
          }
        : {};

    return (
      <TouchableOpacity
        onPress={(e: any) => {
          onShowTooltip?.(null);
          onPress(e);
        }}
        disabled={disabled}
        style={style}
        accessibilityLabel={accessibilityLabel || label}
        {...hoverHandlers}
      >
        {children}
      </TouchableOpacity>
    );
  }
);
ToolButton.displayName = 'ToolButton';

function isPointerOnSelectionEdge(
  e: any,
  isSelected: boolean,
  rangeEdgeMask: number
): boolean {
  const target = e?.currentTarget;
  if (!target?.getBoundingClientRect) return false;
  const rect = target.getBoundingClientRect();
  const x = e.clientX - rect.left;
  const y = e.clientY - rect.top;
  const w = rect.width;
  const h = rect.height;
  // Avoid bottom-right fill handle corner
  if (x >= w - 9 && y >= h - 9) return false;
  const threshold = 3.5;
  const hasTop = isSelected || (rangeEdgeMask & EDGE_TOP) !== 0;
  const hasBottom = isSelected || (rangeEdgeMask & EDGE_BOTTOM) !== 0;
  const hasLeft = isSelected || (rangeEdgeMask & EDGE_LEFT) !== 0;
  const hasRight = isSelected || (rangeEdgeMask & EDGE_RIGHT) !== 0;
  return (
    (hasTop && y <= threshold) ||
    (hasBottom && y >= h - threshold) ||
    (hasLeft && x <= threshold) ||
    (hasRight && x >= w - threshold)
  );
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

const BORDER_PRESETS: Array<{ type: CellBorderType; label: string }> = [
  { type: 'all', label: 'All' },
  { type: 'inner', label: 'Inner' },
  { type: 'horizontal', label: 'Horiz' },
  { type: 'vertical', label: 'Vert' },
  { type: 'box', label: 'Outer' },
  { type: 'left', label: 'Left' },
  { type: 'top', label: 'Top' },
  { type: 'right', label: 'Right' },
  { type: 'bottom', label: 'Bottom' },
  { type: 'none', label: 'Clear' },
];

const BORDER_SWATCHES = [
  '#000000',
  '#52525b',
  '#ef4444',
  '#f97316',
  '#eab308',
  '#16a34a',
  '#0ea5e9',
  '#4f46e5',
  '#9333ea',
];

const SHEET_TAB_COLORS = [
  '#ef4444',
  '#f97316',
  '#eab308',
  '#22c55e',
  '#14b8a6',
  '#3b82f6',
  '#6366f1',
  '#a855f7',
  '#ec4899',
  '#64748b',
];

const BorderDiagramIcon = memo(
  ({ type, color, faintColor }: { type: CellBorderType; color: string; faintColor: string }) => {
    const top = type === 'all' || type === 'box' || type === 'top';
    const bottom = type === 'all' || type === 'box' || type === 'bottom';
    const left = type === 'all' || type === 'box' || type === 'left';
    const right = type === 'all' || type === 'box' || type === 'right';
    const innerH = type === 'all' || type === 'inner' || type === 'horizontal';
    const innerV = type === 'all' || type === 'inner' || type === 'vertical';

    return (
      <View style={styles.borderDiagWrap}>
        {/* Faint base 2x2 guides */}
        <View style={[styles.borderDiagBase, { borderColor: faintColor }]}>
          <View style={[styles.borderDiagGuideH, { backgroundColor: faintColor }]} />
          <View style={[styles.borderDiagGuideV, { backgroundColor: faintColor }]} />
        </View>

        {/* Active segments */}
        {top && <View style={[styles.borderDiagTop, { backgroundColor: color }]} />}
        {bottom && <View style={[styles.borderDiagBottom, { backgroundColor: color }]} />}
        {left && <View style={[styles.borderDiagLeft, { backgroundColor: color }]} />}
        {right && <View style={[styles.borderDiagRight, { backgroundColor: color }]} />}
        {innerH && <View style={[styles.borderDiagInnerH, { backgroundColor: color }]} />}
        {innerV && <View style={[styles.borderDiagInnerV, { backgroundColor: color }]} />}
        {type === 'none' && (
          <View style={[styles.borderDiagSlash, { backgroundColor: '#ef4444' }]} />
        )}
      </View>
    );
  }
);
BorderDiagramIcon.displayName = 'BorderDiagramIcon';

// --- Memoized Column & Row Header Cells ---

interface ColHeaderCellProps {
  col: string;
  colIndex: number;
  width: number;
  height: number;
  isActive: boolean;
  isPrimaryCol: boolean;
  isDropColTarget: boolean;
  palette: PaletteTheme;
  onPressCol: (col: string) => void;
  onColMouseDown: (colIndex: number, startMove: boolean) => void;
  onColMouseEnter: (colIndex: number) => void;
  onOpenColMenu: (col: string, colIndex: number, clientX: number, clientY: number) => void;
}

const ColHeaderCell = memo(
  ({
    col,
    colIndex,
    width,
    height,
    isActive,
    isPrimaryCol,
    isDropColTarget,
    palette,
    onPressCol,
    onColMouseDown,
    onColMouseEnter,
    onOpenColMenu,
  }: ColHeaderCellProps) => {
    const [hovered, setHovered] = useState(false);
    const [grabHover, setGrabHover] = useState(false);
    const showCaret = Platform.OS === 'web' ? hovered || isPrimaryCol : isPrimaryCol;

    useEffect(() => {
      if (!isActive && grabHover) setGrabHover(false);
    }, [isActive, grabHover]);

    const webProps: any =
      Platform.OS === 'web'
        ? {
            onMouseMove: (e: any) => {
              if (!isActive || !e?.currentTarget?.getBoundingClientRect) {
                if (grabHover) setGrabHover(false);
                return;
              }
              const rect = e.currentTarget.getBoundingClientRect();
              const x = e.clientX - rect.left;
              const y = e.clientY - rect.top;
              const inCaretArea = x >= rect.width - 24 && y >= 4 && y <= rect.height - 4;
              const onEdge =
                !inCaretArea &&
                (x <= 6 || x >= rect.width - 6 || y <= 5 || y >= rect.height - 5);
              if (onEdge !== grabHover) setGrabHover(onEdge);
            },
            onMouseEnter: () => {
              setHovered(true);
              onColMouseEnter(colIndex);
            },
            onMouseLeave: () => {
              setHovered(false);
              if (grabHover) setGrabHover(false);
            },
            onMouseDown: (e: any) => {
              if (e?.button !== 0) return;
              if (isActive && e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const inCaretArea = x >= rect.width - 24 && y >= 4 && y <= rect.height - 4;
                const onEdge =
                  !inCaretArea &&
                  (x <= 6 || x >= rect.width - 6 || y <= 5 || y >= rect.height - 5);
                if (onEdge) {
                  e?.preventDefault?.();
                }
                onColMouseDown(colIndex, onEdge);
                return;
              }
              onColMouseDown(colIndex, false);
            },
            onContextMenu: (e: any) => {
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenColMenu(col, colIndex, e?.clientX ?? 200, e?.clientY ?? 140);
            },
          }
        : {};

    return (
      <Pressable
        onPress={() => onPressCol(col)}
        onLongPress={() => onOpenColMenu(col, colIndex, 100, 140)}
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
          isDropColTarget && {
            borderLeftColor: palette.selectionBorder,
            borderLeftWidth: 2.5,
          },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && grabHover && ({ cursor: 'grab' } as any),
        ]}
        {...webProps}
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

        {showCaret && (
          <Pressable
            onPress={(e: any) => {
              e?.stopPropagation?.();
              let x = 200;
              let y = 140;
              if (Platform.OS === 'web' && e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                x = rect.left;
                y = rect.bottom + 4;
              }
              onOpenColMenu(col, colIndex, x, y);
            }}
            {...(Platform.OS === 'web' ? ({ onMouseDown: (e: any) => e?.stopPropagation?.() } as any) : {})}
            hitSlop={{ top: 4, bottom: 4, left: 4, right: 4 }}
            style={[
              styles.colCaretBtn,
              {
                backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                borderColor: palette.toolbarDivider,
              },
              Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
            ]}
          >
            <Text style={[styles.colCaretGlyph, { color: palette.cellText }]}>▾</Text>
          </Pressable>
        )}
      </Pressable>
    );
  }
);

ColHeaderCell.displayName = 'ColHeaderCell';

interface RowHeaderCellProps {
  rowNum: number;
  width: number;
  height: number;
  isActive: boolean;
  isPrimaryRow: boolean;
  isDropRowTarget: boolean;
  palette: PaletteTheme;
  onPressRow: (rowNum: number) => void;
  onRowMouseDown: (rowNum: number, startMove: boolean) => void;
  onRowMouseEnter: (rowNum: number) => void;
  onOpenRowMenu: (rowNum: number, clientX: number, clientY: number) => void;
}

const RowHeaderCell = memo(
  ({
    rowNum,
    width,
    height,
    isActive,
    isPrimaryRow,
    isDropRowTarget,
    palette,
    onPressRow,
    onRowMouseDown,
    onRowMouseEnter,
    onOpenRowMenu,
  }: RowHeaderCellProps) => {
    const [hovered, setHovered] = useState(false);
    const [grabHover, setGrabHover] = useState(false);
    const showCaret = Platform.OS === 'web' ? hovered || isPrimaryRow : isPrimaryRow;

    useEffect(() => {
      if (!isActive && grabHover) setGrabHover(false);
    }, [isActive, grabHover]);

    const webProps: any =
      Platform.OS === 'web'
        ? {
            onMouseMove: (e: any) => {
              if (!isActive || !e?.currentTarget?.getBoundingClientRect) {
                if (grabHover) setGrabHover(false);
                return;
              }
              const rect = e.currentTarget.getBoundingClientRect();
              const x = e.clientX - rect.left;
              const y = e.clientY - rect.top;
              const inCaretArea = x >= rect.width - 18 && y >= 4 && y <= rect.height - 4;
              const onEdge = !inCaretArea && (y <= 5 || y >= rect.height - 5);
              if (onEdge !== grabHover) setGrabHover(onEdge);
            },
            onMouseEnter: () => {
              setHovered(true);
              onRowMouseEnter(rowNum);
            },
            onMouseLeave: () => {
              setHovered(false);
              if (grabHover) setGrabHover(false);
            },
            onMouseDown: (e: any) => {
              if (e?.button !== 0) return;
              if (isActive && e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const inCaretArea = x >= rect.width - 18 && y >= 4 && y <= rect.height - 4;
                const onEdge = !inCaretArea && (y <= 5 || y >= rect.height - 5);
                if (onEdge) e?.preventDefault?.();
                onRowMouseDown(rowNum, onEdge);
                return;
              }
              onRowMouseDown(rowNum, false);
            },
            onContextMenu: (e: any) => {
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenRowMenu(rowNum, e?.clientX ?? 80, e?.clientY ?? 200);
            },
          }
        : {};

    return (
      <Pressable
        onPress={() => onPressRow(rowNum)}
        onLongPress={() => onOpenRowMenu(rowNum, 80, 200)}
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
          isDropRowTarget && {
            borderTopColor: palette.selectionBorder,
            borderTopWidth: 2.5,
          },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && grabHover && ({ cursor: 'grab' } as any),
        ]}
        {...webProps}
      >
        <Text
          numberOfLines={1}
          style={[
            styles.headerText,
            showCaret && { paddingRight: 13 },
            { color: isActive ? palette.activeHeaderText : palette.headerText },
            isActive && styles.headerTextBold,
          ]}
        >
          {rowNum}
        </Text>

        {showCaret && (
          <Pressable
            onPress={(e: any) => {
              e?.stopPropagation?.();
              let x = 76;
              let y = 200;
              if (Platform.OS === 'web' && e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                x = rect.right + 4;
                y = rect.top;
              }
              onOpenRowMenu(rowNum, x, y);
            }}
            {...(Platform.OS === 'web' ? ({ onMouseDown: (e: any) => e?.stopPropagation?.() } as any) : {})}
            hitSlop={{ top: 5, bottom: 5, left: 4, right: 4 }}
            style={[
              styles.rowCaretBtn,
              {
                backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                borderColor: palette.toolbarDivider,
              },
              Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
            ]}
          >
            <Text style={[styles.rowCaretGlyph, { color: palette.cellText }]}>▾</Text>
          </Pressable>
        )}
      </Pressable>
    );
  }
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
  isMultiRange: boolean;
  isRangeCorner: boolean;
  isInRange: boolean;
  rangeEdgeMask: number;
  isDropTarget: boolean;
  isEditing: boolean;
  editingText: string;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onCellMouseDown: (cellId: string, shiftKey: boolean, startMove: boolean) => void;
  onCellMouseEnter: (cellId: string) => void;
  onCellTouchHoldStart: (cellId: string) => void;
  onOpenCellContextMenu: (cellId: string, clientX: number, clientY: number) => void;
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
    isMultiRange,
    isRangeCorner,
    isInRange,
    rangeEdgeMask,
    isDropTarget,
    isEditing,
    editingText,
    zoomScale,
    palette,
    onPressCell,
    onCellMouseDown,
    onCellMouseEnter,
    onCellTouchHoldStart,
    onOpenCellContextMenu,
    onChangeInline,
    onInlineKeyAction,
    onBlurInline,
  }: GridCellProps) => {
    const [grabHover, setGrabHover] = useState(false);

    useEffect(() => {
      if (!isSelected && !isInRange && grabHover) setGrabHover(false);
    }, [isSelected, isInRange, grabHover]);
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

    const fmtBorderColor = cellFormat?.borderColor || palette.cellText;
    const legacyBox = cellFormat?.border === 'box' || cellFormat?.border === 'all';
    const customTop = Boolean(cellFormat?.borderTop || legacyBox || cellFormat?.border === 'top');
    const customBottom = Boolean(
      cellFormat?.borderBottom || legacyBox || cellFormat?.border === 'bottom'
    );
    const customLeft = Boolean(cellFormat?.borderLeft || legacyBox || cellFormat?.border === 'left');
    const customRight = Boolean(
      cellFormat?.borderRight || legacyBox || cellFormat?.border === 'right'
    );
    const hasCustomBorder = customTop || customBottom || customLeft || customRight;

    const edgeTop = (rangeEdgeMask & EDGE_TOP) !== 0;
    const edgeBottom = (rangeEdgeMask & EDGE_BOTTOM) !== 0;
    const edgeLeft = (rangeEdgeMask & EDGE_LEFT) !== 0;
    const edgeRight = (rangeEdgeMask & EDGE_RIGHT) !== 0;

    const selTop = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeTop);
    const selBottom = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeBottom);
    const selLeft = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeLeft);
    const selRight = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeRight);

    const webCellEvents: any =
      Platform.OS === 'web'
        ? {
            onMouseMove: (e: any) => {
              if (isEditing || (!isSelected && !isInRange)) {
                if (grabHover) setGrabHover(false);
                return;
              }
              const onEdge = isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask);
              if (onEdge !== grabHover) setGrabHover(onEdge);
            },
            onMouseLeave: () => {
              if (grabHover) setGrabHover(false);
            },
            onMouseDown: (e: any) => {
              if (isEditing) return;
              if (e?.button === 0) {
                e?.preventDefault?.();
                const startMove =
                  (isSelected || isInRange) &&
                  isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask);
                onCellMouseDown(cellId, Boolean(e?.shiftKey), startMove);
              }
            },
            onMouseEnter: () => {
              onCellMouseEnter(cellId);
            },
            onContextMenu: (e: any) => {
              if (isEditing) return;
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenCellContextMenu(cellId, e?.clientX ?? 200, e?.clientY ?? 200);
            },
          }
        : {};

    return (
      <Pressable
        delayLongPress={300}
        onPress={(e: any) => {
          onPressCell(cellId, Boolean(e?.nativeEvent?.shiftKey));
        }}
        onLongPress={() => {
          if (!isEditing) {
            onCellTouchHoldStart(cellId);
          }
        }}
        style={[
          styles.cell,
          {
            width,
            height,
            backgroundColor: bgColor,
            borderTopWidth: selTop ? 2 : customTop ? 1.5 : 0,
            borderBottomWidth: selBottom ? 2 : customBottom ? 1.5 : 1,
            borderLeftWidth: selLeft ? 2 : customLeft ? 1.5 : 0,
            borderRightWidth: selRight ? 2 : customRight ? 1.5 : 1,
            borderTopColor: selTop
              ? palette.selectionBorder
              : customTop
                ? fmtBorderColor
                : palette.gridBorder,
            borderBottomColor: selBottom
              ? palette.selectionBorder
              : customBottom
                ? fmtBorderColor
                : palette.gridBorder,
            borderLeftColor: selLeft
              ? palette.selectionBorder
              : customLeft
                ? fmtBorderColor
                : palette.gridBorder,
            borderRightColor: selRight
              ? palette.selectionBorder
              : customRight
                ? fmtBorderColor
                : palette.gridBorder,
            zIndex: isRangeCorner
              ? 25
              : isSelected && !isMultiRange
                ? 20
                : isSelected || isInRange
                  ? 15
                  : hasCustomBorder
                    ? 5
                    : 1,
          },
          isRangeCorner && {
            overflow: 'visible',
          },
          isDropTarget && {
            borderColor: palette.emeraldAccent,
            borderWidth: 2,
            borderStyle: 'dashed',
            backgroundColor: palette.selectedRangeBg,
            zIndex: 12,
          },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && !isEditing && ({ userSelect: 'none' } as any),
          Platform.OS === 'web' && grabHover && !isEditing && ({ cursor: 'grab' } as any),
        ]}
        {...webCellEvents}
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

        {isRangeCorner && !isEditing && (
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
  isMultiRange: boolean;
  rangeCornerCol: number;
  editingCol: number;
  editingText: string;
  rangeMinCol: number;
  rangeMaxCol: number;
  rangeRowEdgeMask: number;
  dropMinCol: number;
  dropMaxCol: number;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onCellMouseDown: (cellId: string, shiftKey: boolean, startMove: boolean) => void;
  onCellMouseEnter: (cellId: string) => void;
  onCellTouchHoldStart: (cellId: string) => void;
  onOpenCellContextMenu: (cellId: string, clientX: number, clientY: number) => void;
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
    isMultiRange,
    rangeCornerCol,
    editingCol,
    editingText,
    rangeMinCol,
    rangeMaxCol,
    rangeRowEdgeMask,
    dropMinCol,
    dropMaxCol,
    zoomScale,
    palette,
    onPressCell,
    onCellMouseDown,
    onCellMouseEnter,
    onCellTouchHoldStart,
    onOpenCellContextMenu,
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
          const isDropTarget = dropMinCol !== -1 && colIdx >= dropMinCol && colIdx <= dropMaxCol;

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
              isMultiRange={isMultiRange}
              isRangeCorner={rangeCornerCol === colIdx}
              isInRange={isInRange}
              rangeEdgeMask={rangeEdgeMask}
              isDropTarget={isDropTarget}
              isEditing={isEditing}
              editingText={isEditing ? editingText : ''}
              zoomScale={zoomScale}
              palette={palette}
              onPressCell={onPressCell}
              onCellMouseDown={onCellMouseDown}
              onCellMouseEnter={onCellMouseEnter}
              onCellTouchHoldStart={onCellTouchHoldStart}
              onOpenCellContextMenu={onOpenCellContextMenu}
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
      theme,
      isDark,
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const { width: windowWidth } = useWindowDimensions();
    const isCompact = Platform.OS !== 'web' || windowWidth < 680;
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
      if (isDark === undefined && theme === undefined) return;
      setThemeMode(isDark || theme === 'dark' ? 'dark' : 'light');
    }, [isDark, theme]);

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
      | 'none'
      | 'zoom'
      | 'textColor'
      | 'fillColor'
      | 'borders'
      | 'sheetList'
      | 'sheetMenu'
      | 'csvModal'
      | 'colStats'
    >('none');
    const [selectedBorderColor, setSelectedBorderColor] = useState<string | null>(null);
    const [csvExportText, setCsvExportText] = useState<string>('');
    const [colStats, setColStats] = useState<ColumnStats | null>(null);
    const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
    const [tooltip, setTooltip] = useState<TooltipState | null>(null);
    const [dropPreviewBounds, setDropPreviewBounds] = useState<RangeBounds | null>(null);
    const [dropRowTarget, setDropRowTarget] = useState<number | null>(null);
    const [dropColTarget, setDropColTarget] = useState<number | null>(null);
    const [menuSheetId, setMenuSheetId] = useState<string | null>(null);
    const [popoverAnchor, setPopoverAnchor] = useState<{
      x: number;
      y: number;
      placement: 'above' | 'below';
    } | null>(null);
    const [showSheetColorPicker, setShowSheetColorPicker] = useState<boolean>(false);
    const [menuFocusIdx, setMenuFocusIdx] = useState<number>(0);
    const [isTouchSelecting, setIsTouchSelecting] = useState<boolean>(false);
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
    const clipboardRef = useRef<ClipboardPayload | null>(null);
    const isDraggingRef = useRef<boolean>(false);
    const dragAnchorRef = useRef<string | null>(null);
    const dragMovedRef = useRef<boolean>(false);
    const lastDragHoverRef = useRef<string | null>(null);
    const suppressNextPressRef = useRef<boolean>(false);
    const rowDragAnchorRef = useRef<number | null>(null);
    const touchSelectingRef = useRef<boolean>(false);
    const touchAnchorRef = useRef<string | null>(null);
    const touchDragMovedRef = useRef<boolean>(false);
    const gridRightPaneRef = useRef<any>(null);
    const gridPaneOriginRef = useRef<{ x: number; y: number }>({ x: 0, y: 0 });
    const handleWebKeyDownRef = useRef<(e: any) => void>(() => {});
    const moveDragRef = useRef<
      | null
      | { kind: 'cell'; grabOffsetCol: number; grabOffsetRow: number; sourceBounds: RangeBounds; destCol: number; destRow: number }
      | { kind: 'row'; startRow: number; count: number; destRow: number }
      | { kind: 'col'; startCol: number; count: number; destCol: number }
    >(null);
    const tooltipTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
    const menuFocusIdxRef = useRef<number>(0);
    menuFocusIdxRef.current = menuFocusIdx;
    const menuScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const menuScrollOffsetRef = useRef<number>(0);
    const menuScrollViewportHRef = useRef<number>(260);
    const menuItemPosRef = useRef<Record<number, { y: number; h: number }>>({});
    const menuSubGridYRef = useRef<number>(0);
    const menuControllerRef = useRef<{
      cols: number;
      actions: Array<() => void>;
      close: () => void;
    } | null>(null);

    if (activePopover === 'none' && !contextMenu) {
      menuControllerRef.current = null;
    }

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
    const scaledCellWidthRef = useRef<number>(scaledCellWidth);
    const scaledCellHeightRef = useRef<number>(scaledCellHeight);
    scaledCellWidthRef.current = scaledCellWidth;
    scaledCellHeightRef.current = scaledCellHeight;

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

    // Handle Web mouseup to finalize drag selection or Excel-style border drag-to-move
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      const g = globalThis as any;
      const onMouseUp = () => {
        if (moveDragRef.current) {
          const drag = moveDragRef.current;
          moveDragRef.current = null;
          setDropPreviewBounds(null);
          setDropRowTarget(null);
          setDropColTarget(null);
          suppressNextPressRef.current = true;
          setTimeout(() => {
            suppressNextPressRef.current = false;
          }, 60);

          if (drag.kind === 'cell') {
            if (drag.destCol !== drag.sourceBounds.minCol || drag.destRow !== drag.sourceBounds.minRow) {
              stateRef.current.commitCellRangeMove(drag.sourceBounds, drag.destCol, drag.destRow);
            }
          } else if (drag.kind === 'row') {
            if (drag.destRow !== drag.startRow) {
              stateRef.current.commitRowBlockMove(drag.startRow, drag.count, drag.destRow);
            }
          } else if (drag.kind === 'col') {
            if (drag.destCol !== drag.startCol) {
              stateRef.current.commitColBlockMove(drag.startCol, drag.count, drag.destCol);
            }
          }
          return;
        }

        if (isDraggingRef.current) {
          isDraggingRef.current = false;
          rowDragAnchorRef.current = null;
          if (dragMovedRef.current) {
            suppressNextPressRef.current = true;
            setTimeout(() => {
              suppressNextPressRef.current = false;
            }, 60);
          }
          dragMovedRef.current = false;
          lastDragHoverRef.current = null;
        }
      };
      g.addEventListener?.('mouseup', onMouseUp);
      return () => {
        g.removeEventListener?.('mouseup', onMouseUp);
      };
    }, []);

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
        gridBorder: darkMode ? '#2e2e33' : '#d4d4d8',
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
          const doc = (globalThis as any).document;
          const active = doc?.activeElement;
          const tag = active?.tagName?.toUpperCase?.();
          if (active && active !== doc.body && tag !== 'INPUT' && tag !== 'TEXTAREA' && !active.isContentEditable) {
            active.blur?.();
          }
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

    const capturePopoverAnchor = useCallback(
      (e: any, placement: 'above' | 'below', offsetX = 0) => {
        if (Platform.OS !== 'web') {
          setPopoverAnchor(null);
          return;
        }
        const rect = e?.currentTarget?.getBoundingClientRect?.();
        if (rect) {
          setPopoverAnchor({
            x: Math.max(8, rect.left + offsetX),
            y: placement === 'above' ? rect.top - 4 : rect.bottom + 4,
            placement,
          });
        } else {
          setPopoverAnchor(null);
        }
      },
      []
    );

    const scrollMenuHighlightIntoView = useCallback((idx: number) => {
      const info = menuItemPosRef.current[idx];
      const scroller = menuScrollRef.current;
      if (!info || !scroller) return;
      const viewH = menuScrollViewportHRef.current || 260;
      const curY = menuScrollOffsetRef.current;
      if (info.y < curY) {
        scroller.scrollTo({ y: Math.max(0, info.y - 6), animated: false });
      } else if (info.y + info.h > curY + viewH) {
        scroller.scrollTo({ y: Math.max(0, info.y + info.h - viewH + 6), animated: false });
      }
    }, []);

    // Reset focus index & scroll tracking when opening a dropdown/menu
    useEffect(() => {
      menuScrollOffsetRef.current = 0;
      menuItemPosRef.current = {};
      menuSubGridYRef.current = 0;
      if (contextMenu) {
        setMenuFocusIdx(0);
        return;
      }
      if (activePopover === 'sheetList') {
        const idx = sheets.findIndex((s) => s.id === activeSheetId);
        const startIdx = idx >= 0 ? idx : 0;
        setMenuFocusIdx(startIdx);
        requestAnimationFrame(() => scrollMenuHighlightIntoView(startIdx));
      } else if (activePopover === 'zoom') {
        const idx = ZOOM_LEVELS.indexOf(zoom as any);
        setMenuFocusIdx(idx >= 0 ? idx : 2);
      } else if (activePopover !== 'none') {
        setMenuFocusIdx(0);
      }
    }, [activePopover, contextMenu]); // eslint-disable-line react-hooks/exhaustive-deps

    // Global Web keyboard controller for all open dropdowns & context menus
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      if ((activePopover === 'none' && !contextMenu) || renamingSheetId) return;

      const g = globalThis as any;
      const onWindowKeyDown = (e: any) => {
        const ctrl = menuControllerRef.current;
        if (!ctrl) return;

        const key: string = e.key;
        const total = ctrl.actions.length;
        const cols = ctrl.cols || 1;

        if (key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          ctrl.close();
          return;
        }

        if (total === 0) {
          if (key === 'ArrowDown' || key === 'PageDown') {
            e.preventDefault();
            menuScrollRef.current?.scrollTo({
              y: menuScrollOffsetRef.current + (key === 'PageDown' ? 140 : 40),
              animated: false,
            });
          } else if (key === 'ArrowUp' || key === 'PageUp') {
            e.preventDefault();
            menuScrollRef.current?.scrollTo({
              y: Math.max(0, menuScrollOffsetRef.current - (key === 'PageUp' ? 140 : 40)),
              animated: false,
            });
          }
          return;
        }

        const cur = Math.max(0, Math.min(total - 1, menuFocusIdxRef.current));
        let next = cur;
        let handled = false;

        if (key === 'ArrowDown') {
          handled = true;
          if (cols === 1) {
            next = (cur + 1) % total;
          } else {
            next = cur + cols < total ? cur + cols : cur % cols;
          }
        } else if (key === 'ArrowUp') {
          handled = true;
          if (cols === 1) {
            next = (cur - 1 + total) % total;
          } else if (cur - cols >= 0) {
            next = cur - cols;
          } else {
            const colOffset = cur % cols;
            const lastRowIdx = Math.floor((total - 1) / cols) * cols + colOffset;
            next = lastRowIdx < total ? lastRowIdx : Math.max(0, lastRowIdx - cols);
          }
        } else if (key === 'ArrowRight') {
          if (cols > 1) {
            handled = true;
            next = (cur + 1) % total;
          }
        } else if (key === 'ArrowLeft') {
          if (cols > 1) {
            handled = true;
            next = (cur - 1 + total) % total;
          }
        } else if (key === 'PageDown') {
          handled = true;
          next = Math.min(total - 1, cur + (cols > 1 ? cols * 3 : 6));
        } else if (key === 'PageUp') {
          handled = true;
          next = Math.max(0, cur - (cols > 1 ? cols * 3 : 6));
        } else if (key === 'Home') {
          handled = true;
          next = 0;
        } else if (key === 'End') {
          handled = true;
          next = total - 1;
        } else if (key === 'Enter' || key === ' ') {
          e.preventDefault();
          e.stopPropagation();
          ctrl.actions[cur]?.();
          return;
        }

        if (handled) {
          e.preventDefault();
          e.stopPropagation();
          setMenuFocusIdx(next);
          scrollMenuHighlightIntoView(next);
        }
      };

      g.addEventListener?.('keydown', onWindowKeyDown, true);
      return () => {
        g.removeEventListener?.('keydown', onWindowKeyDown, true);
      };
    }, [activePopover, contextMenu, renamingSheetId, scrollMenuHighlightIntoView]);

    // --- Web-only Hover Tooltip Helper ---

    const handleShowTooltip = useCallback((tip: TooltipState | null, targetEl?: any) => {
      if (Platform.OS !== 'web') return;
      if (tooltipTimerRef.current) {
        clearTimeout(tooltipTimerRef.current);
        tooltipTimerRef.current = null;
      }
      if (!tip || !targetEl?.getBoundingClientRect) {
        setTooltip(null);
        return;
      }
      const btnRect = targetEl.getBoundingClientRect();
      const rootRect = containerRef.current?.getBoundingClientRect?.() || {
        left: 0,
        top: 0,
        width: 1000,
      };
      const localX = Math.max(
        70,
        Math.min((rootRect.width || 1000) - 90, btnRect.left - rootRect.left + btnRect.width / 2)
      );
      const localY = btnRect.bottom - rootRect.top + 6;
      tooltipTimerRef.current = setTimeout(() => {
        setTooltip({ label: tip.label, shortcut: tip.shortcut, x: localX, y: localY });
      }, 180);
    }, []);

    // --- Clipboard (Cut / Copy / Paste / Paste Values) ---

    const handleCopyOrCutSelection = useCallback(
      (isCut: boolean) => {
        if (isCut && readOnly) return;
        commitPendingEdits();
        const bounds: RangeBounds = selectionBounds || {
          minCol: selectedParsed?.colIndex ?? 0,
          maxCol: selectedParsed?.colIndex ?? 0,
          minRow: selectedParsed?.row ?? 1,
          maxRow: selectedParsed?.row ?? 1,
        };
        const payload = buildClipboardPayload(bounds, data, computedValues, formats, isCut);
        if (!payload) return;
        clipboardRef.current = payload;

        if (Platform.OS === 'web') {
          const tsv = payloadToTSV(payload);
          try {
            (globalThis as any).navigator?.clipboard?.writeText?.(tsv)?.catch?.(() => {});
          } catch {
            // ignore clipboard permission denial
          }
        }

        if (isCut) {
          const ids = getSelectedCellIds(selectedCell, selectionEnd);
          updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (const id of ids) delete nextData[id];
            return { ...s, data: nextData };
          }, true);
        }
      },
      [readOnly, commitPendingEdits, selectionBounds, selectedParsed, data, computedValues, formats, selectedCell, selectionEnd, updateActiveSheet]
    );

    const applyPastedGrid = useCallback(
      (rawGrid: string[][], fmtGrid: (CellFormat | undefined)[][] | null, valuesOnly: boolean) => {
        if (readOnly) return;
        commitPendingEdits();
        const anchor = selectedParsed || { colIndex: 0, row: 1 };
        const pRows = rawGrid.length;
        const pCols = rawGrid.reduce((m, r) => Math.max(m, r.length), 0);
        if (pRows === 0 || pCols === 0) return;

        updateActiveSheet((s) => {
          const nextData = { ...s.data };
          const nextFormats = { ...s.formats };
          const neededRows = Math.max(s.rowCount ?? rows, anchor.row + pRows - 1);
          const neededCols = Math.max(s.colCount ?? defaultColCount, anchor.colIndex + pCols);

          for (let rOff = 0; rOff < pRows; rOff++) {
            for (let cOff = 0; cOff < rawGrid[rOff].length; cOff++) {
              const targetId = `${colIndexToLetter(anchor.colIndex + cOff)}${anchor.row + rOff}`;
              const val = rawGrid[rOff][cOff] ?? '';
              if (val === '') {
                delete nextData[targetId];
              } else {
                nextData[targetId] = val;
              }
              if (!valuesOnly && fmtGrid && fmtGrid[rOff]?.[cOff]) {
                nextFormats[targetId] = { ...fmtGrid[rOff][cOff] };
              }
            }
          }

          const endId = `${colIndexToLetter(anchor.colIndex + pCols - 1)}${anchor.row + pRows - 1}`;
          return {
            ...s,
            data: nextData,
            formats: nextFormats,
            rowCount: neededRows,
            colCount: neededCols,
            selectedCell: `${colIndexToLetter(anchor.colIndex)}${anchor.row}`,
            selectionEnd: pRows === 1 && pCols === 1 ? undefined : endId,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, selectedParsed, updateActiveSheet, rows, defaultColCount]
    );

    const handlePasteSelection = useCallback(
      async (valuesOnly = false) => {
        if (readOnly) return;
        const internal = clipboardRef.current;
        if (internal) {
          applyPastedGrid(
            valuesOnly ? internal.computedValues : internal.rawValues,
            valuesOnly ? null : internal.formats,
            valuesOnly
          );
          if (internal.isCut) {
            clipboardRef.current = null;
          }
          return;
        }
        if (Platform.OS === 'web') {
          try {
            const txt = await (globalThis as any).navigator?.clipboard?.readText?.();
            if (typeof txt === 'string' && txt.length > 0) {
              applyPastedGrid(parseTSVToGrid(txt), null, valuesOnly);
            }
          } catch {
            // ignore clipboard permission denial
          }
        }
      },
      [readOnly, applyPastedGrid]
    );

    // --- Excel-style Move Cell Range & Move Rows / Columns ---

    const commitCellRangeMove = useCallback(
      (sourceBounds: RangeBounds, destCol: number, destRow: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const res = moveRangeInGrid(
            s.data,
            s.formats,
            sourceBounds,
            destCol,
            destRow,
            s.rowCount ?? rows,
            s.colCount ?? defaultColCount
          );
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            rowCount: res.rowCount,
            colCount: res.colCount,
            selectedCell: res.newSelectedCell,
            selectionEnd: res.newSelectionEnd,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    const commitRowBlockMove = useCallback(
      (startRow: number, count: number, destRow: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          const totalC = s.colCount ?? defaultColCount;
          const res = moveRowsInGrid(s.data, s.formats, totalR, startRow, count, destRow);
          const lastCol = colIndexToLetter(totalC - 1);
          const newEndRow = res.newStartRow + count - 1;
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            selectedCell: `A${res.newStartRow}`,
            selectionEnd: `${lastCol}${newEndRow}`,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    const commitColBlockMove = useCallback(
      (startCol: number, count: number, destCol: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          const totalC = s.colCount ?? defaultColCount;
          const res = moveColsInGrid(s.data, s.formats, totalC, startCol, count, destCol);
          const startL = colIndexToLetter(res.newStartCol);
          const endL = colIndexToLetter(res.newStartCol + count - 1);
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            selectedCell: `${startL}1`,
            selectionEnd: `${endL}${totalR}`,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    // --- Row / Col Insert, Delete, Clear, Sort, Stats ---

    const handleInsertRowsAt = useCallback(
      (atRow1Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const res = insertRowsInGrid(s.data, s.formats, s.rowCount ?? rows, atRow1Based, count);
          return { ...s, ...res };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows]
    );

    const handleDeleteRowsRange = useCallback(
      (startRow1Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          if (totalR <= 1) return s;
          const res = deleteRowsInGrid(s.data, s.formats, totalR, startRow1Based, count);
          const safeRow = Math.min(startRow1Based, res.rowCount);
          const col = selectedParsed?.col || 'A';
          return {
            ...s,
            ...res,
            selectedCell: `${col}${safeRow}`,
            selectionEnd: undefined,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, selectedParsed]
    );

    const handleInsertColsAt = useCallback(
      (atCol0Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const res = insertColsInGrid(
            s.data,
            s.formats,
            s.colCount ?? defaultColCount,
            atCol0Based,
            count
          );
          return { ...s, ...res };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount]
    );

    const handleDeleteColsRange = useCallback(
      (startCol0Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const totalC = s.colCount ?? defaultColCount;
          if (totalC <= 1) return s;
          const res = deleteColsInGrid(s.data, s.formats, totalC, startCol0Based, count);
          const safeCol = colIndexToLetter(Math.min(startCol0Based, res.colCount - 1));
          const row = selectedParsed?.row || 1;
          return {
            ...s,
            ...res,
            selectedCell: `${safeCol}${row}`,
            selectionEnd: undefined,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount, selectedParsed]
    );

    const handleClearSelectedCells = useCallback(() => {
      if (readOnly) return;
      commitPendingEdits();
      const ids = getSelectedCellIds(selectedCell, selectionEnd);
      updateActiveSheet((s) => {
        const nextData = { ...s.data };
        for (const id of ids) delete nextData[id];
        return { ...s, data: nextData };
      }, true);
    }, [readOnly, commitPendingEdits, selectedCell, selectionEnd, updateActiveSheet]);

    const handleSortColumn = useCallback(
      (col0Based: number, direction: 'asc' | 'desc') => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const sorted = sortSheetByColumn(s.data, s.formats, col0Based, direction, computedValues);
          return { ...s, ...sorted };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, computedValues]
    );

    const handleShowColStats = useCallback(
      (col0Based: number) => {
        setColStats(computeColumnStats(data, computedValues, col0Based, currentRows));
        setActivePopover('colStats');
      },
      [data, computedValues, currentRows]
    );

    // --- Stable Callback Refs for Zero-Churn Memoization ---

    const stateRef = useRef({
      editingCell,
      selectedCell,
      selectionEnd,
      selectionBounds,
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
      commitCellRangeMove,
      commitRowBlockMove,
      commitColBlockMove,
    });
    stateRef.current = {
      editingCell,
      selectedCell,
      selectionEnd,
      selectionBounds,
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
      commitCellRangeMove,
      commitRowBlockMove,
      commitColBlockMove,
    };

    const handleCellMouseDown = useCallback(
      (cellId: string, shiftKey: boolean, startMove: boolean) => {
        const st = stateRef.current;
        setContextMenu(null);
        if (st.activePopover !== 'none') setActivePopover('none');

        if (st.editingCell && st.editingCell !== cellId) {
          st.commitPendingEdits();
        } else if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
          st.commitPendingEdits();
        }

        if (startMove && !st.readOnly) {
          const parsed = parseCellId(cellId);
          const bounds =
            st.selectionBounds ||
            (parsed
              ? {
                  minCol: parsed.colIndex,
                  maxCol: parsed.colIndex,
                  minRow: parsed.row,
                  maxRow: parsed.row,
                }
              : null);
          if (parsed && bounds) {
            moveDragRef.current = {
              kind: 'cell',
              grabOffsetCol: parsed.colIndex - bounds.minCol,
              grabOffsetRow: parsed.row - bounds.minRow,
              sourceBounds: bounds,
              destCol: bounds.minCol,
              destRow: bounds.minRow,
            };
            setDropPreviewBounds(bounds);
            suppressNextPressRef.current = true;
            st.focusGridContainer();
            return;
          }
        }

        if (shiftKey) {
          st.selectCellTarget(cellId, true, false);
          suppressNextPressRef.current = true;
          setTimeout(() => {
            suppressNextPressRef.current = false;
          }, 60);
          st.focusGridContainer();
          return;
        }

        const now = Date.now();
        const isDoubleTap =
          lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 420;
        const alreadySingleSelected = st.selectedCell === cellId && !st.selectionEnd;

        dragAnchorRef.current = cellId;
        isDraggingRef.current = true;
        dragMovedRef.current = false;
        lastDragHoverRef.current = cellId;

        if (!alreadySingleSelected && !isDoubleTap) {
          lastTapRef.current = { cellId, time: now };
          st.selectCellTarget(cellId, false, false);
          suppressNextPressRef.current = true;
          setTimeout(() => {
            suppressNextPressRef.current = false;
          }, 60);
        }
        st.focusGridContainer();
      },
      []
    );

    const handleCellMouseEnter = useCallback((cellId: string) => {
      if (moveDragRef.current && moveDragRef.current.kind === 'cell') {
        const parsed = parseCellId(cellId);
        if (!parsed) return;
        const drag = moveDragRef.current;
        const nextDestCol = Math.max(0, parsed.colIndex - drag.grabOffsetCol);
        const nextDestRow = Math.max(1, parsed.row - drag.grabOffsetRow);
        if (nextDestCol !== drag.destCol || nextDestRow !== drag.destRow) {
          drag.destCol = nextDestCol;
          drag.destRow = nextDestRow;
          const w = drag.sourceBounds.maxCol - drag.sourceBounds.minCol;
          const h = drag.sourceBounds.maxRow - drag.sourceBounds.minRow;
          setDropPreviewBounds({
            minCol: nextDestCol,
            maxCol: nextDestCol + w,
            minRow: nextDestRow,
            maxRow: nextDestRow + h,
          });
        }
        return;
      }

      if (!isDraggingRef.current || !dragAnchorRef.current) return;
      if (lastDragHoverRef.current === cellId) return;
      lastDragHoverRef.current = cellId;
      dragMovedRef.current = true;
      const anchor = dragAnchorRef.current;
      stateRef.current.updateActiveSheet((s) => ({
        ...s,
        selectedCell: anchor,
        selectionEnd: cellId === anchor ? undefined : cellId,
      }));
    }, []);

    const handleCellTouchHoldStart = useCallback((cellId: string) => {
      if (isDraggingRef.current) return;
      const st = stateRef.current;
      if (st.editingCell) return;

      setContextMenu(null);
      if (st.activePopover !== 'none') setActivePopover('none');
      if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
        st.commitPendingEdits();
      }

      touchSelectingRef.current = true;
      touchAnchorRef.current = cellId;
      touchDragMovedRef.current = false;
      lastDragHoverRef.current = cellId;
      setIsTouchSelecting(true);
      st.selectCellTarget(cellId, false, false);

      if (Platform.OS === 'web') {
        const rect = gridRightPaneRef.current?.getBoundingClientRect?.();
        if (rect) {
          gridPaneOriginRef.current = { x: rect.left, y: rect.top };
        }
      } else {
        gridRightPaneRef.current?.measureInWindow?.((rx: number, ry: number) => {
          gridPaneOriginRef.current = { x: rx, y: ry };
        });
      }
    }, []);

    const handleGridTouchMove = useCallback((e: any) => {
      if (!touchSelectingRef.current || !touchAnchorRef.current) return;
      const touch = e?.nativeEvent?.touches?.[0] || e?.nativeEvent;
      if (!touch) return;
      const px = Platform.OS === 'web' ? (touch.clientX ?? touch.pageX) : touch.pageX;
      const py = Platform.OS === 'web' ? (touch.clientY ?? touch.pageY) : touch.pageY;
      if (typeof px !== 'number' || typeof py !== 'number') return;

      const origin = gridPaneOriginRef.current;
      const cellW = scaledCellWidthRef.current || 100;
      const cellH = scaledCellHeightRef.current || 36;
      const st = stateRef.current;

      const relX = px - origin.x + scrollXRef.current;
      const relY = py - (origin.y + cellH) + scrollYRef.current;
      const colIdx = Math.max(0, Math.min(st.currentCols - 1, Math.floor(relX / cellW)));
      const rowNum = Math.max(1, Math.min(st.currentRows, Math.floor(relY / cellH) + 1));
      const hoverCellId = `${colIndexToLetter(colIdx)}${rowNum}`;

      if (hoverCellId === lastDragHoverRef.current) return;
      lastDragHoverRef.current = hoverCellId;
      const anchor = touchAnchorRef.current;
      if (hoverCellId !== anchor) touchDragMovedRef.current = true;
      st.updateActiveSheet((s) => ({
        ...s,
        selectedCell: anchor,
        selectionEnd: hoverCellId === anchor ? undefined : hoverCellId,
      }));
    }, []);

    const handleRowMouseDown = useCallback((rowNum: number, startMove: boolean) => {
      const st = stateRef.current;
      setContextMenu(null);
      if (startMove && !st.readOnly && st.selectionBounds) {
        const count = st.selectionBounds.maxRow - st.selectionBounds.minRow + 1;
        moveDragRef.current = {
          kind: 'row',
          startRow: st.selectionBounds.minRow,
          count,
          destRow: st.selectionBounds.minRow,
        };
        setDropRowTarget(st.selectionBounds.minRow);
        suppressNextPressRef.current = true;
      }
    }, []);

    const handleRowMouseEnter = useCallback((rowNum: number) => {
      if (moveDragRef.current && moveDragRef.current.kind === 'row') {
        const drag = moveDragRef.current;
        const maxStart = Math.max(1, stateRef.current.currentRows - drag.count + 1);
        const clamped = Math.max(1, Math.min(maxStart, rowNum));
        if (clamped !== drag.destRow) {
          drag.destRow = clamped;
          setDropRowTarget(clamped);
        }
      }
    }, []);

    const handleColMouseDown = useCallback((colIndex: number, startMove: boolean) => {
      const st = stateRef.current;
      setContextMenu(null);
      if (startMove && !st.readOnly && st.selectionBounds) {
        const count = st.selectionBounds.maxCol - st.selectionBounds.minCol + 1;
        moveDragRef.current = {
          kind: 'col',
          startCol: st.selectionBounds.minCol,
          count,
          destCol: st.selectionBounds.minCol,
        };
        setDropColTarget(st.selectionBounds.minCol);
        suppressNextPressRef.current = true;
      }
    }, []);

    const handleColMouseEnter = useCallback((colIndex: number) => {
      if (moveDragRef.current && moveDragRef.current.kind === 'col') {
        const drag = moveDragRef.current;
        const maxStart = Math.max(0, stateRef.current.currentCols - drag.count);
        const clamped = Math.max(0, Math.min(maxStart, colIndex));
        if (clamped !== drag.destCol) {
          drag.destCol = clamped;
          setDropColTarget(clamped);
        }
      }
    }, []);

    const handleGridTouchEnd = useCallback(() => {
      if (!touchSelectingRef.current) return;
      const moved = touchDragMovedRef.current;
      const anchor = touchAnchorRef.current;

      touchSelectingRef.current = false;
      touchAnchorRef.current = null;
      touchDragMovedRef.current = false;
      lastDragHoverRef.current = null;
      setIsTouchSelecting(false);

      suppressNextPressRef.current = true;
      setTimeout(() => {
        suppressNextPressRef.current = false;
      }, 100);

      if (!moved && anchor && Platform.OS !== 'web') {
        const st = stateRef.current;
        st.commitPendingEdits();
        const parsed = parseCellId(anchor);
        if (parsed) {
          setContextMenu({
            kind: 'cell',
            x: 0,
            y: 0,
            targetRow: parsed.row,
            targetCol: parsed.colIndex,
          });
        }
      }
    }, []);

    const handleOpenCellContextMenu = useCallback(
      (cellId: string, clientX: number, clientY: number) => {
        const st = stateRef.current;
        st.commitPendingEdits();
        const parsed = parseCellId(cellId);
        if (!parsed) return;

        const b = st.selectionBounds;
        const isInsideExistingRange =
          b !== null &&
          parsed.colIndex >= b.minCol &&
          parsed.colIndex <= b.maxCol &&
          parsed.row >= b.minRow &&
          parsed.row <= b.maxRow;

        if (!isInsideExistingRange) {
          st.selectCellTarget(cellId, false, false);
        }

        setContextMenu({
          kind: 'cell',
          x: clientX,
          y: clientY,
          targetRow: parsed.row,
          targetCol: parsed.colIndex,
        });
      },
      []
    );

    const handleOpenColMenu = useCallback(
      (col: string, colIndex: number, clientX: number, clientY: number) => {
        const st = stateRef.current;
        st.commitPendingEdits();
        const b = st.selectionBounds;
        const fullColSelected =
          b !== null &&
          b.minRow === 1 &&
          b.maxRow === st.currentRows &&
          colIndex >= b.minCol &&
          colIndex <= b.maxCol;

        if (!fullColSelected) {
          st.updateActiveSheet((s) => ({
            ...s,
            selectedCell: `${col}1`,
            selectionEnd: `${col}${st.currentRows}`,
          }));
        }

        setContextMenu({
          kind: 'col',
          x: clientX,
          y: clientY,
          targetRow: 1,
          targetCol: colIndex,
        });
      },
      []
    );

    const handleOpenRowMenu = useCallback((rowNum: number, clientX: number, clientY: number) => {
      const st = stateRef.current;
      st.commitPendingEdits();
      const b = st.selectionBounds;
      const firstCol = st.colLetters[0] || 'A';
      const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
      const fullRowSelected =
        b !== null &&
        b.minCol === 0 &&
        b.maxCol === st.colLetters.length - 1 &&
        rowNum >= b.minRow &&
        rowNum <= b.maxRow;

      if (!fullRowSelected) {
        st.updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${firstCol}${rowNum}`,
          selectionEnd: `${lastCol}${rowNum}`,
        }));
      }

      setContextMenu({
        kind: 'row',
        x: clientX,
        y: clientY,
        targetRow: rowNum,
        targetCol: 0,
      });
    }, []);

    const handlePressCell = useCallback((cellId: string, shiftKey: boolean) => {
      if (suppressNextPressRef.current || dragMovedRef.current) {
        suppressNextPressRef.current = false;
        return;
      }
      setContextMenu(null);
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

    const applyBorderToSelection = useCallback(
      (mode: CellBorderType, explicitColor?: string) => {
        if (readOnly) return;
        commitPendingEdits();
        const b = selectionBounds || {
          minCol: selectedParsed?.colIndex ?? 0,
          maxCol: selectedParsed?.colIndex ?? 0,
          minRow: selectedParsed?.row ?? 1,
          maxRow: selectedParsed?.row ?? 1,
        };
        const total = (b.maxCol - b.minCol + 1) * (b.maxRow - b.minRow + 1);
        if (total > 10000) return;

        const colorToUse = explicitColor ?? selectedBorderColor ?? undefined;

        updateActiveSheet((s) => {
          const nextFormats = { ...s.formats };
          for (let c = b.minCol; c <= b.maxCol; c++) {
            const colL = colIndexToLetter(c);
            const isLeft = c === b.minCol;
            const isRight = c === b.maxCol;
            for (let r = b.minRow; r <= b.maxRow; r++) {
              const id = `${colL}${r}`;
              const isTop = r === b.minRow;
              const isBottom = r === b.maxRow;
              const prev = nextFormats[id] || {};

              if (mode === 'none') {
                const updated: CellFormat = { ...prev };
                delete updated.border;
                delete updated.borderColor;
                delete updated.borderTop;
                delete updated.borderBottom;
                delete updated.borderLeft;
                delete updated.borderRight;
                nextFormats[id] = updated;
                continue;
              }

              let addTop = false;
              let addBottom = false;
              let addLeft = false;
              let addRight = false;

              if (mode === 'all') {
                addTop = true;
                addBottom = true;
                addLeft = true;
                addRight = true;
              } else if (mode === 'box') {
                addTop = isTop;
                addBottom = isBottom;
                addLeft = isLeft;
                addRight = isRight;
              } else if (mode === 'inner') {
                addTop = !isTop;
                addBottom = !isBottom;
                addLeft = !isLeft;
                addRight = !isRight;
              } else if (mode === 'horizontal') {
                addTop = !isTop;
                addBottom = !isBottom;
              } else if (mode === 'vertical') {
                addLeft = !isLeft;
                addRight = !isRight;
              } else if (mode === 'left') {
                addLeft = isLeft;
              } else if (mode === 'right') {
                addRight = isRight;
              } else if (mode === 'top') {
                addTop = isTop;
              } else if (mode === 'bottom') {
                addBottom = isBottom;
              }

              if (addTop || addBottom || addLeft || addRight) {
                nextFormats[id] = {
                  ...prev,
                  border: mode,
                  borderColor: colorToUse ?? prev.borderColor,
                  borderTop: prev.borderTop || addTop || undefined,
                  borderBottom: prev.borderBottom || addBottom || undefined,
                  borderLeft: prev.borderLeft || addLeft || undefined,
                  borderRight: prev.borderRight || addRight || undefined,
                };
              }
            }
          }
          return { ...s, formats: nextFormats };
        }, true);
      },
      [readOnly, commitPendingEdits, selectionBounds, selectedParsed, selectedBorderColor, updateActiveSheet]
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

    const handleMoveSheet = useCallback((sheetId: string, delta: -1 | 1) => {
      setActivePopover('none');
      setShowSheetColorPicker(false);
      setSheets((prev) => {
        const idx = prev.findIndex((s) => s.id === sheetId);
        if (idx === -1) return prev;
        const nextIdx = idx + delta;
        if (nextIdx < 0 || nextIdx >= prev.length) return prev;
        const next = [...prev];
        const [item] = next.splice(idx, 1);
        next.splice(nextIdx, 0, item);
        return next;
      });
    }, []);

    const handleSetSheetColor = useCallback((sheetId: string, color?: string) => {
      setSheets((prev) =>
        prev.map((s) => (s.id === sheetId ? { ...s, tabColor: color } : s))
      );
      setShowSheetColorPicker(false);
      setActivePopover('none');
    }, []);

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
        if (
          editingCell ||
          isFormulaBarFocused ||
          isNameBoxFocused ||
          renamingSheetId ||
          activePopover !== 'none' ||
          contextMenu !== null
        ) {
          return;
        }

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
        if (ctrl && key.toLowerCase() === 'c') {
          e.preventDefault();
          handleCopyOrCutSelection(false);
          return;
        }
        if (ctrl && key.toLowerCase() === 'x') {
          e.preventDefault();
          handleCopyOrCutSelection(true);
          return;
        }
        if (ctrl && key.toLowerCase() === 'v') {
          e.preventDefault();
          handlePasteSelection(shift);
          return;
        }
        if (ctrl && key === '\\') {
          e.preventDefault();
          clearFormattingOnSelection();
          return;
        }
        if (e.altKey && shift && key === '5') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, strikethrough: !f.strikethrough }));
          return;
        }
        if (ctrl && shift && key.toLowerCase() === 'l') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, align: 'left' }));
          return;
        }
        if (ctrl && shift && key.toLowerCase() === 'e') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, align: 'center' }));
          return;
        }
        if (ctrl && shift && key.toLowerCase() === 'r') {
          e.preventDefault();
          applyFormatToSelection((f) => ({ ...f, align: 'right' }));
          return;
        }
        if (ctrl && shift && key.toLowerCase() === 'd') {
          e.preventDefault();
          handleToggleTheme();
          return;
        }
        if (key === 'Escape') {
          setContextMenu(null);
          setActivePopover('none');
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
        if (key === 'PageDown') {
          e.preventDefault();
          const step = Math.max(5, Math.floor(gridSize.height / scaledCellHeight) - 1);
          nextRow = Math.min(currentRows, anchor.row + step);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'PageUp') {
          e.preventDefault();
          const step = Math.max(5, Math.floor(gridSize.height / scaledCellHeight) - 1);
          nextRow = Math.max(1, anchor.row - step);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'Home') {
          e.preventDefault();
          nextCol = 0;
          if (ctrl) nextRow = 1;
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'End') {
          e.preventDefault();
          if (ctrl) {
            nextRow = currentRows;
            nextCol = currentCols - 1;
          } else {
            nextCol = currentCols - 1;
          }
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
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
        activePopover,
        contextMenu,
        gridSize.height,
        scaledCellHeight,
        handleRedo,
        handleUndo,
        applyFormatToSelection,
        handleCopyOrCutSelection,
        handlePasteSelection,
        clearFormattingOnSelection,
        handleToggleTheme,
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

    handleWebKeyDownRef.current = handleWebKeyDown;

    useEffect(() => {
      if (Platform.OS !== 'web') return;
      const g = globalThis as any;
      const onWindowGridKeyDown = (e: any) => {
        const doc = g.document;
        const activeEl = doc?.activeElement;
        const tag = activeEl?.tagName?.toUpperCase?.();
        if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || activeEl?.isContentEditable) {
          return;
        }
        handleWebKeyDownRef.current(e);
      };
      g.addEventListener?.('keydown', onWindowGridKeyDown);
      return () => {
        g.removeEventListener?.('keydown', onWindowGridKeyDown);
      };
    }, []);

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
        const isMultiRange =
          selectionBounds !== null &&
          (selectionBounds.maxCol > selectionBounds.minCol ||
            selectionBounds.maxRow > selectionBounds.minRow);
        const rangeCornerCol =
          selectionBounds && selectionBounds.maxRow === rowNum ? selectionBounds.maxCol : -1;
        const inDrop =
          dropPreviewBounds !== null &&
          rowNum >= dropPreviewBounds.minRow &&
          rowNum <= dropPreviewBounds.maxRow;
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
            isMultiRange={isMultiRange}
            rangeCornerCol={rangeCornerCol}
            editingCol={editingCol}
            editingText={rowEditingText}
            rangeMinCol={inRange && selectionBounds ? selectionBounds.minCol : -1}
            rangeMaxCol={inRange && selectionBounds ? selectionBounds.maxCol : -1}
            rangeRowEdgeMask={rangeRowEdgeMask}
            dropMinCol={inDrop && dropPreviewBounds ? dropPreviewBounds.minCol : -1}
            dropMaxCol={inDrop && dropPreviewBounds ? dropPreviewBounds.maxCol : -1}
            zoomScale={zoomScale}
            palette={palette}
            onPressCell={handlePressCell}
            onCellMouseDown={handleCellMouseDown}
            onCellMouseEnter={handleCellMouseEnter}
            onCellTouchHoldStart={handleCellTouchHoldStart}
            onOpenCellContextMenu={handleOpenCellContextMenu}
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
        dropPreviewBounds,
        zoomScale,
        palette,
        handlePressCell,
        handleCellMouseDown,
        handleCellMouseEnter,
        handleCellTouchHoldStart,
        handleOpenCellContextMenu,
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
              <ToolButton
                label="Undo"
                shortcut="Ctrl+Z"
                onPress={handleUndo}
                disabled={!canUndo}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  !canUndo && styles.toolDisabled,
                ]}
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↶</Text>
              </ToolButton>
              <ToolButton
                label="Redo"
                shortcut="Ctrl+Y"
                onPress={handleRedo}
                disabled={!canRedo}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                  !canRedo && styles.toolDisabled,
                ]}
              >
                <Text style={[styles.toolSymbol, { color: palette.toolbarIcon }]}>↷</Text>
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Bold, Italic, Strikethrough */}
              <ToolButton
                label="Bold"
                shortcut="Ctrl+B"
                onPress={() => applyFormatToSelection((f) => ({ ...f, bold: !f.bold }))}
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>

              <ToolButton
                label="Italic"
                shortcut="Ctrl+I"
                onPress={() => applyFormatToSelection((f) => ({ ...f, italic: !f.italic }))}
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>

              <ToolButton
                label="Strikethrough"
                shortcut="Alt+Shift+5"
                onPress={() =>
                  applyFormatToSelection((f) => ({ ...f, strikethrough: !f.strikethrough }))
                }
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Dedicated Align Left / Center / Right buttons */}
              {(['left', 'center', 'right'] as TextAlign[]).map((alignVal) => {
                const isActive = activeFormat.align === alignVal;
                const alignLabel =
                  alignVal === 'left'
                    ? 'Align left'
                    : alignVal === 'center'
                      ? 'Align center'
                      : 'Align right';
                const alignShortcut =
                  alignVal === 'left'
                    ? 'Ctrl+Shift+L'
                    : alignVal === 'center'
                      ? 'Ctrl+Shift+E'
                      : 'Ctrl+Shift+R';
                return (
                  <ToolButton
                    key={alignVal}
                    label={alignLabel}
                    shortcut={alignShortcut}
                    onPress={() =>
                      applyFormatToSelection((f) => ({
                        ...f,
                        align: f.align === alignVal ? undefined : alignVal,
                      }))
                    }
                    onShowTooltip={handleShowTooltip}
                    style={[
                      styles.toolBtn,
                      {
                        backgroundColor: isActive
                          ? palette.toolbarActiveBg
                          : palette.toolbarBtnBg,
                        borderColor: isActive ? resolvedAccent : palette.toolbarBorder,
                      },
                    ]}
                  >
                    <AlignIcon
                      type={alignVal}
                      color={isActive ? palette.toolbarActiveText : palette.toolbarIcon}
                    />
                  </ToolButton>
                );
              })}

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Currency, Percent, Decimals */}
              <ToolButton
                label="Format as currency"
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    numberFormat: f.numberFormat === 'currency' ? 'general' : 'currency',
                  }))
                }
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>

              <ToolButton
                label="Format as percent"
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    numberFormat: f.numberFormat === 'percent' ? 'general' : 'percent',
                  }))
                }
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>

              <ToolButton
                label="Decrease decimal places"
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    decimals: Math.max(0, (f.decimals ?? 2) - 1),
                    numberFormat: f.numberFormat || 'number',
                  }))
                }
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>.0←</Text>
              </ToolButton>

              <ToolButton
                label="Increase decimal places"
                onPress={() =>
                  applyFormatToSelection((f) => ({
                    ...f,
                    decimals: Math.min(6, (f.decimals ?? 1) + 1),
                    numberFormat: f.numberFormat || 'number',
                  }))
                }
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>.00→</Text>
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Font Size - [10] + */}
              <View
                style={[
                  styles.fontSizeGroup,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <ToolButton
                  label="Decrease font size"
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.max(7, (f.fontSize ?? 10) - 1),
                    }))
                  }
                  onShowTooltip={handleShowTooltip}
                  style={styles.fontSizeStepBtn}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>−</Text>
                </ToolButton>
                <View style={[styles.fontSizeValBox, { borderColor: palette.toolbarDivider }]}>
                  <Text style={[styles.fontSizeNum, { color: palette.toolbarIcon }]}>
                    {activeFormat.fontSize ?? 10}
                  </Text>
                </View>
                <ToolButton
                  label="Increase font size"
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.min(24, (f.fontSize ?? 10) + 1),
                    }))
                  }
                  onShowTooltip={handleShowTooltip}
                  style={styles.fontSizeStepBtn}
                >
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>+</Text>
                </ToolButton>
              </View>

              {/* Text Color, Fill Color, Borders, Clear Format */}
              <ToolButton
                label="Text color"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  setActivePopover(activePopover === 'textColor' ? 'none' : 'textColor');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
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
              </ToolButton>

              <ToolButton
                label="Fill color"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  setActivePopover(activePopover === 'fillColor' ? 'none' : 'fillColor');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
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
              </ToolButton>

              <ToolButton
                label="Cell borders"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  setActivePopover(activePopover === 'borders' ? 'none' : 'borders');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activePopover === 'borders' ||
                      Boolean(
                        activeFormat.borderTop ||
                          activeFormat.borderBottom ||
                          activeFormat.borderLeft ||
                          activeFormat.borderRight ||
                          (activeFormat.border && activeFormat.border !== 'none')
                      )
                        ? palette.toolbarActiveBg
                        : palette.toolbarBtnBg,
                    borderColor:
                      activePopover === 'borders' ||
                      Boolean(
                        activeFormat.borderTop ||
                          activeFormat.borderBottom ||
                          activeFormat.borderLeft ||
                          activeFormat.borderRight ||
                          (activeFormat.border && activeFormat.border !== 'none')
                      )
                        ? resolvedAccent
                        : palette.toolbarBorder,
                  },
                ]}
              >
                <Text
                  style={[
                    styles.toolSymbol,
                    {
                      color:
                        activePopover === 'borders' ||
                        Boolean(
                          activeFormat.borderTop ||
                            activeFormat.borderBottom ||
                            activeFormat.borderLeft ||
                            activeFormat.borderRight ||
                            (activeFormat.border && activeFormat.border !== 'none')
                        )
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon,
                    },
                  ]}
                >
                  ⊞
                </Text>
              </ToolButton>

              <ToolButton
                label="Clear formatting"
                shortcut="Ctrl+\"
                onPress={clearFormattingOnSelection}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>Tx</Text>
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Zoom */}
              <ToolButton
                label="Zoom"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  setActivePopover(activePopover === 'zoom' ? 'none' : 'zoom');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>{zoom}% ▾</Text>
              </ToolButton>

              {/* Add Row & Add Column */}
              <ToolButton
                label="Add 10 rows"
                onPress={() => handleAddRows(10)}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>+ Row</Text>
              </ToolButton>

              <ToolButton
                label="Add column"
                onPress={() => handleAddColumns(1)}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>+ Col</Text>
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Export CSV */}
              <ToolButton
                label="Export CSV"
                onPress={handleExportCSV}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolWideBtn,
                  { backgroundColor: palette.toolbarBtnBg, borderColor: palette.toolbarBorder },
                ]}
              >
                <Text style={[styles.toolLabel, { color: palette.toolbarIcon }]}>↓ CSV</Text>
              </ToolButton>

              {/* Formulas Guide & Insert */}
              <ToolButton
                label="Formulas guide"
                onPress={() => setShowFormulasHelp((v) => !v)}
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>
            </ScrollView>

            {/* Single-Icon Theme Toggle */}
            {showThemeToggle && (
              <ToolButton
                label={darkMode ? 'Light mode' : 'Dark mode'}
                shortcut="Ctrl+Shift+D"
                onPress={handleToggleTheme}
                onShowTooltip={handleShowTooltip}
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
              </ToolButton>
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
                Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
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
                  isPrimaryRow={selectedParsed?.row === rowNum}
                  isDropRowTarget={dropRowTarget === rowNum}
                  palette={palette}
                  onPressRow={handlePressRowHeader}
                  onRowMouseDown={handleRowMouseDown}
                  onRowMouseEnter={handleRowMouseEnter}
                  onOpenRowMenu={handleOpenRowMenu}
                />
              ))}
              {rowHeaderBottomSpacer > 0 && <View style={{ height: rowHeaderBottomSpacer }} />}
            </ScrollView>
          </View>

          {/* Right Scrollable Matrix: Pinned Column Header + 2D Virtualized FlatList */}
          <View
            ref={gridRightPaneRef}
            collapsable={false}
            style={styles.horizontalScroll}
            onTouchMove={handleGridTouchMove}
            onTouchEnd={handleGridTouchEnd}
            onTouchCancel={handleGridTouchEnd}
          >
          <ScrollView
            ref={horizontalScrollRef}
            horizontal
            scrollEnabled={!isTouchSelecting}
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
                      colIndex={colIdx}
                      width={scaledCellWidth}
                      height={scaledCellHeight}
                      isActive={
                        selectionBounds !== null &&
                        colIdx >= selectionBounds.minCol &&
                        colIdx <= selectionBounds.maxCol
                      }
                      isPrimaryCol={selectedParsed?.colIndex === colIdx}
                      isDropColTarget={dropColTarget === colIdx}
                      palette={palette}
                      onPressCol={handlePressColHeader}
                      onColMouseDown={handleColMouseDown}
                      onColMouseEnter={handleColMouseEnter}
                      onOpenColMenu={handleOpenColMenu}
                    />
                  );
                })}
              </View>

              <FlatList
                ref={flatListRef}
                scrollEnabled={!isTouchSelecting}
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
          {isTouchSelecting && (
            <View
              pointerEvents="none"
              style={[
                styles.touchSelectingPill,
                { backgroundColor: palette.toolbarActiveBg, borderColor: resolvedAccent },
              ]}
            >
              <Text style={[styles.touchSelectingPillText, { color: palette.toolbarActiveText }]}>
                Selecting {formatSelectionLabel(selectedCell, selectionEnd)}
              </Text>
            </View>
          )}
        </View>

        {/* 4. Responsive Bottom Sheet Tabs Bar + Quick Row/Column Controls */}
        {showSheetTabs && (
          <View
            style={[
              isCompact ? styles.sheetBarCompactWrap : styles.sheetBar,
              {
                backgroundColor: palette.sheetBarBg,
                borderTopColor: palette.border,
              },
            ]}
          >
            {isCompact ? (
              <>
                {/* Mobile Tier 1: Dimensions / Selection Stats + Quick + Rows / + Col */}
                <View
                  style={[
                    styles.sheetCompactTopRow,
                    { borderBottomColor: palette.border },
                  ]}
                >
                  <View style={styles.sheetCompactStatsRow}>
                    <Text style={[styles.adderLabel, { color: palette.mutedText }]}>
                      {currentRows}×{currentCols}
                    </Text>
                    {rangeStats && (
                      <View
                        style={[
                          styles.rangeStatsPill,
                          { backgroundColor: palette.toolbarActiveBg },
                        ]}
                      >
                        <Text
                          numberOfLines={1}
                          style={[styles.rangeStatsText, { color: palette.toolbarActiveText }]}
                        >
                          Sum: {rangeStats.sum} · Avg: {rangeStats.avg}
                        </Text>
                      </View>
                    )}
                  </View>
                  <View style={styles.rowColAdder}>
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
                      ]}
                    />
                    <TouchableOpacity
                      onPress={() => handleAddRows(parseInt(rowsToAddText, 10) || 10)}
                      style={[
                        styles.adderBtnCompact,
                        {
                          backgroundColor: palette.toolbarBtnBg,
                          borderColor: palette.toolbarBorder,
                        },
                      ]}
                    >
                      <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Rows</Text>
                    </TouchableOpacity>
                    <TouchableOpacity
                      onPress={() => handleAddColumns(1)}
                      style={[
                        styles.adderBtnCompact,
                        {
                          backgroundColor: palette.toolbarBtnBg,
                          borderColor: palette.toolbarBorder,
                        },
                      ]}
                    >
                      <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Col</Text>
                    </TouchableOpacity>
                  </View>
                </View>

                {/* Mobile Tier 2: Full-width Touch Sheet Tabs Dock */}
                <View style={styles.sheetCompactTabRow}>
                  <TouchableOpacity
                    onPress={() => handleAddSheet()}
                    style={[
                      styles.sheetIconBtnCompact,
                      {
                        backgroundColor: palette.toolbarBtnBg,
                        borderColor: palette.toolbarBorder,
                      },
                    ]}
                    accessibilityLabel="Add sheet"
                  >
                    <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>
                      +
                    </Text>
                  </TouchableOpacity>

                  <TouchableOpacity
                    onPress={() => {
                      setPopoverAnchor(null);
                      setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList');
                    }}
                    style={[
                      styles.sheetIconBtnCompact,
                      {
                        backgroundColor: palette.toolbarBtnBg,
                        borderColor: palette.toolbarBorder,
                      },
                    ]}
                    accessibilityLabel="All sheets"
                  >
                    <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>
                      ≡
                    </Text>
                  </TouchableOpacity>

                  <ScrollView
                    horizontal
                    showsHorizontalScrollIndicator={false}
                    contentContainerStyle={styles.sheetTabsScroll}
                  >
                    {sheets.map((sheet) => {
                      const isActive = sheet.id === activeSheet.id;
                      const tabDotColor =
                        sheet.tabColor || (isActive ? palette.emeraldAccent : palette.mutedText);
                      return (
                        <TouchableOpacity
                          key={sheet.id}
                          onPress={() => handleSwitchSheet(sheet.id)}
                          onLongPress={() => {
                            setMenuSheetId(sheet.id);
                            setPopoverAnchor(null);
                            setShowSheetColorPicker(false);
                            setActivePopover('sheetMenu');
                          }}
                          activeOpacity={0.75}
                          style={[
                            styles.sheetTabCompact,
                            {
                              backgroundColor: isActive
                                ? palette.sheetTabActiveBg
                                : palette.sheetTabInactiveBg,
                              borderColor: isActive ? palette.border : 'transparent',
                            },
                            sheet.tabColor && {
                              borderBottomColor: sheet.tabColor,
                              borderBottomWidth: 3,
                            },
                          ]}
                        >
                          <Text style={[styles.sheetTabDot, { color: tabDotColor }]}>▦</Text>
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
                                setPopoverAnchor(null);
                                setShowSheetColorPicker(false);
                                setActivePopover(
                                  activePopover === 'sheetMenu' ? 'none' : 'sheetMenu'
                                );
                              }}
                              hitSlop={{ top: 10, bottom: 10, left: 10, right: 10 }}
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
              </>
            ) : (
              <>
                {/* Desktop / Wide Web Single-Row Sheet Tabs + Quick Adder */}
                <View style={styles.sheetBarLeft}>
                  <TouchableOpacity
                    onPress={() => handleAddSheet()}
                    style={[
                      styles.sheetIconBtn,
                      {
                        backgroundColor: palette.toolbarBtnBg,
                        borderColor: palette.toolbarBorder,
                      },
                    ]}
                    accessibilityLabel="Add sheet"
                  >
                    <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>
                      +
                    </Text>
                  </TouchableOpacity>

                  <TouchableOpacity
                    onPress={(e: any) => {
                      capturePopoverAnchor(e, 'above');
                      setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList');
                    }}
                    style={[
                      styles.sheetIconBtn,
                      {
                        backgroundColor: palette.toolbarBtnBg,
                        borderColor: palette.toolbarBorder,
                      },
                    ]}
                    accessibilityLabel="All sheets"
                  >
                    <Text style={[styles.sheetIconText, { color: palette.sheetTabActiveText }]}>
                      ≡
                    </Text>
                  </TouchableOpacity>

                  <ScrollView
                    horizontal
                    showsHorizontalScrollIndicator={false}
                    contentContainerStyle={styles.sheetTabsScroll}
                  >
                    {sheets.map((sheet) => {
                      const isActive = sheet.id === activeSheet.id;
                      const tabDotColor =
                        sheet.tabColor || (isActive ? palette.emeraldAccent : palette.mutedText);
                      const webTabProps: any =
                        Platform.OS === 'web'
                          ? {
                              onContextMenu: (e: any) => {
                                e?.preventDefault?.();
                                e?.stopPropagation?.();
                                const rect = e?.currentTarget?.getBoundingClientRect?.();
                                setPopoverAnchor(
                                  rect
                                    ? { x: rect.left, y: rect.top - 4, placement: 'above' }
                                    : { x: e?.clientX ?? 120, y: e?.clientY ?? 640, placement: 'above' }
                                );
                                setMenuSheetId(sheet.id);
                                setShowSheetColorPicker(false);
                                setActivePopover('sheetMenu');
                              },
                            }
                          : {};
                      return (
                        <TouchableOpacity
                          key={sheet.id}
                          onPress={() => handleSwitchSheet(sheet.id)}
                          onLongPress={() => {
                            setMenuSheetId(sheet.id);
                            setPopoverAnchor(null);
                            setShowSheetColorPicker(false);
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
                            sheet.tabColor && {
                              borderBottomColor: sheet.tabColor,
                              borderBottomWidth: 3,
                            },
                          ]}
                          {...webTabProps}
                        >
                          <Text style={[styles.sheetTabDot, { color: tabDotColor }]}>▦</Text>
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
                              onPress={(e: any) => {
                                e?.stopPropagation?.();
                                capturePopoverAnchor(e, 'above', -70);
                                setMenuSheetId(sheet.id);
                                setShowSheetColorPicker(false);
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
                        {
                          backgroundColor: palette.toolbarBtnBg,
                          borderColor: palette.toolbarBorder,
                        },
                      ]}
                    >
                      <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Rows</Text>
                    </TouchableOpacity>
                    <TouchableOpacity
                      onPress={() => handleAddColumns(1)}
                      style={[
                        styles.adderBtn,
                        {
                          backgroundColor: palette.toolbarBtnBg,
                          borderColor: palette.toolbarBorder,
                        },
                      ]}
                    >
                      <Text style={[styles.adderBtnText, { color: palette.cellText }]}>+ Col</Text>
                    </TouchableOpacity>
                  </View>
                </View>
              </>
            )}
          </View>
        )}

        {/* Popovers / Anchored Dropdowns (Keyboard-navigable & Scrollable) */}
        {activePopover !== 'none' &&
          (() => {
            const closePopover = () => {
              setShowSheetColorPicker(false);
              setActivePopover('none');
              focusGridContainer();
            };

            const isBottomDocked = activePopover === 'sheetMenu' || activePopover === 'sheetList';
            const isWebAnchored =
              Platform.OS === 'web' &&
              popoverAnchor !== null &&
              activePopover !== 'csvModal' &&
              activePopover !== 'colStats';

            const winW =
              Platform.OS === 'web' ? (globalThis as any).window?.innerWidth || 1000 : windowWidth;
            const winH =
              Platform.OS === 'web' ? (globalThis as any).window?.innerHeight || 720 : 700;

            const estCardW =
              activePopover === 'borders'
                ? 304
                : activePopover === 'textColor' || activePopover === 'fillColor'
                  ? 284
                  : activePopover === 'sheetList'
                    ? 236
                    : activePopover === 'sheetMenu'
                      ? 216
                      : 184;

            const webFixedCardStyle: any =
              isWebAnchored && popoverAnchor
                ? popoverAnchor.placement === 'above'
                  ? {
                      position: 'fixed',
                      left: Math.max(8, Math.min(winW - estCardW - 8, popoverAnchor.x)),
                      bottom: Math.max(48, winH - popoverAnchor.y),
                    }
                  : {
                      position: 'fixed',
                      left: Math.max(8, Math.min(winW - estCardW - 8, popoverAnchor.x)),
                      top: Math.max(8, Math.min(winH - 260, popoverAnchor.y)),
                    }
                : null;

            return (
              <Modal
                transparent
                animationType="fade"
                visible={true}
                onRequestClose={closePopover}
              >
                <Pressable
                  style={[
                    isWebAnchored ? styles.contextBackdrop : styles.modalBackdrop,
                    !isWebAnchored &&
                      isBottomDocked && {
                        justifyContent: 'flex-end',
                        paddingBottom: isCompact ? 118 : 68,
                      },
                  ]}
                  onPress={closePopover}
                >
                  {activePopover === 'sheetMenu' && menuSheetId ? (
                    (() => {
                      const targetSheet = sheets.find((s) => s.id === menuSheetId);
                      const targetIdx = sheets.findIndex((s) => s.id === menuSheetId);
                      const canDelete = sheets.length > 1;
                      const canMoveLeft = targetIdx > 0;
                      const canMoveRight = targetIdx !== -1 && targetIdx < sheets.length - 1;

                      const actions: Array<() => void> = [];
                      let navIdx = 0;

                      const nextNavIdx = (action?: () => void) => {
                        if (!action) return -1;
                        const idx = navIdx++;
                        actions.push(action);
                        return idx;
                      };

                      const deleteIdx = nextNavIdx(
                        canDelete
                          ? () => {
                              handleDeleteSheet(menuSheetId);
                              focusGridContainer();
                            }
                          : undefined
                      );
                      const dupIdx = nextNavIdx(() => {
                        handleDuplicateSheet(menuSheetId);
                        focusGridContainer();
                      });
                      const renameIdx = nextNavIdx(() => {
                        setActivePopover('none');
                        if (targetSheet) {
                          setRenameText(targetSheet.name);
                          setRenamingSheetId(targetSheet.id);
                        }
                      });
                      const clearIdx = nextNavIdx(() => {
                        setActivePopover('none');
                        setSheets((prev) =>
                          prev.map((s) =>
                            s.id === menuSheetId ? { ...s, data: {}, formats: {} } : s
                          )
                        );
                        focusGridContainer();
                      });
                      const colorToggleIdx = nextNavIdx(() =>
                        setShowSheetColorPicker((v) => !v)
                      );
                      const swatchStartIdx = showSheetColorPicker ? navIdx : -1;
                      if (showSheetColorPicker) {
                        for (const hex of SHEET_TAB_COLORS) {
                          nextNavIdx(() => {
                            handleSetSheetColor(menuSheetId, hex);
                            focusGridContainer();
                          });
                        }
                      }
                      const colorResetIdx = showSheetColorPicker
                        ? nextNavIdx(() => {
                            handleSetSheetColor(menuSheetId, undefined);
                            focusGridContainer();
                          })
                        : -1;
                      const moveRightIdx = nextNavIdx(
                        canMoveRight
                          ? () => {
                              handleMoveSheet(menuSheetId, 1);
                              focusGridContainer();
                            }
                          : undefined
                      );
                      const moveLeftIdx = nextNavIdx(
                        canMoveLeft
                          ? () => {
                              handleMoveSheet(menuSheetId, -1);
                              focusGridContainer();
                            }
                          : undefined
                      );

                      menuControllerRef.current = { cols: 1, actions, close: closePopover };

                      return (
                        <Pressable
                          onPress={(e) => e.stopPropagation()}
                          style={[
                            styles.sheetMenuCard,
                            {
                              backgroundColor: palette.popoverBg,
                              borderColor: palette.border,
                            },
                            webFixedCardStyle,
                            Platform.OS === 'web' &&
                              ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                          ]}
                        >
                          <ScrollView
                            ref={menuScrollRef}
                            style={{ maxHeight: Math.min(340, winH - 96) }}
                            onLayout={(e) => {
                              menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                            }}
                            onScroll={(e) => {
                              menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                            }}
                            scrollEventThrottle={16}
                            showsVerticalScrollIndicator={true}
                          >
                            <TouchableOpacity
                              disabled={!canDelete}
                              onPress={() => canDelete && handleDeleteSheet(menuSheetId)}
                              onLayout={(e) => {
                                if (deleteIdx >= 0) {
                                  menuItemPosRef.current[deleteIdx] = {
                                    y: e.nativeEvent.layout.y,
                                    h: e.nativeEvent.layout.height,
                                  };
                                }
                              }}
                              {...(Platform.OS === 'web' && canDelete
                                ? ({ onMouseEnter: () => setMenuFocusIdx(deleteIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                !canDelete && styles.toolDisabled,
                                deleteIdx >= 0 &&
                                  menuFocusIdx === deleteIdx && {
                                    backgroundColor: palette.toolbarActiveBg,
                                  },
                              ]}
                            >
                              <Text
                                style={[
                                  styles.sheetMenuText,
                                  { color: canDelete ? '#ef4444' : palette.mutedText },
                                ]}
                              >
                                Delete
                              </Text>
                            </TouchableOpacity>

                            <TouchableOpacity
                              onPress={() => handleDuplicateSheet(menuSheetId)}
                              onLayout={(e) => {
                                menuItemPosRef.current[dupIdx] = {
                                  y: e.nativeEvent.layout.y,
                                  h: e.nativeEvent.layout.height,
                                };
                              }}
                              {...(Platform.OS === 'web'
                                ? ({ onMouseEnter: () => setMenuFocusIdx(dupIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                menuFocusIdx === dupIdx && {
                                  backgroundColor: palette.toolbarActiveBg,
                                },
                              ]}
                            >
                              <Text style={[styles.sheetMenuText, { color: palette.cellText }]}>
                                Duplicate
                              </Text>
                            </TouchableOpacity>

                            <TouchableOpacity
                              onPress={() => {
                                setActivePopover('none');
                                if (targetSheet) {
                                  setRenameText(targetSheet.name);
                                  setRenamingSheetId(targetSheet.id);
                                }
                              }}
                              onLayout={(e) => {
                                menuItemPosRef.current[renameIdx] = {
                                  y: e.nativeEvent.layout.y,
                                  h: e.nativeEvent.layout.height,
                                };
                              }}
                              {...(Platform.OS === 'web'
                                ? ({ onMouseEnter: () => setMenuFocusIdx(renameIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                menuFocusIdx === renameIdx && {
                                  backgroundColor: palette.toolbarActiveBg,
                                },
                              ]}
                            >
                              <Text style={[styles.sheetMenuText, { color: palette.cellText }]}>
                                Rename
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
                              onLayout={(e) => {
                                menuItemPosRef.current[clearIdx] = {
                                  y: e.nativeEvent.layout.y,
                                  h: e.nativeEvent.layout.height,
                                };
                              }}
                              {...(Platform.OS === 'web'
                                ? ({ onMouseEnter: () => setMenuFocusIdx(clearIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                menuFocusIdx === clearIdx && {
                                  backgroundColor: palette.toolbarActiveBg,
                                },
                              ]}
                            >
                              <Text style={[styles.sheetMenuText, { color: palette.cellText }]}>
                                Clear sheet
                              </Text>
                            </TouchableOpacity>

                            <TouchableOpacity
                              onPress={() => setShowSheetColorPicker((v) => !v)}
                              onLayout={(e) => {
                                menuItemPosRef.current[colorToggleIdx] = {
                                  y: e.nativeEvent.layout.y,
                                  h: e.nativeEvent.layout.height,
                                };
                              }}
                              {...(Platform.OS === 'web'
                                ? ({ onMouseEnter: () => setMenuFocusIdx(colorToggleIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                menuFocusIdx === colorToggleIdx && {
                                  backgroundColor: palette.toolbarActiveBg,
                                },
                              ]}
                            >
                              <View style={styles.sheetMenuRowSpread}>
                                <View style={styles.sheetMenuColorLabel}>
                                  <Text style={[styles.sheetMenuText, { color: palette.cellText }]}>
                                    Change color
                                  </Text>
                                  {targetSheet?.tabColor ? (
                                    <View
                                      style={[
                                        styles.sheetColorPreviewDot,
                                        { backgroundColor: targetSheet.tabColor },
                                      ]}
                                    />
                                  ) : null}
                                </View>
                                <Text style={{ color: palette.mutedText, fontSize: 12 }}>
                                  {showSheetColorPicker ? '▾' : '▸'}
                                </Text>
                              </View>
                            </TouchableOpacity>

                            {showSheetColorPicker && (
                              <View
                                onLayout={(e) => {
                                  menuSubGridYRef.current = e.nativeEvent.layout.y;
                                }}
                                style={[
                                  styles.sheetColorSubGrid,
                                  {
                                    borderTopColor: palette.border,
                                    borderBottomColor: palette.border,
                                  },
                                ]}
                              >
                                {SHEET_TAB_COLORS.map((hex, sIdx) => {
                                  const idx = swatchStartIdx + sIdx;
                                  const isFocused = menuFocusIdx === idx;
                                  const isSelected = targetSheet?.tabColor === hex;
                                  return (
                                    <TouchableOpacity
                                      key={hex}
                                      onPress={() => handleSetSheetColor(menuSheetId, hex)}
                                        onLayout={(e) => {
                                          menuItemPosRef.current[idx] = {
                                            y: menuSubGridYRef.current + e.nativeEvent.layout.y,
                                            h: e.nativeEvent.layout.height,
                                          };
                                        }}
                                      {...(Platform.OS === 'web'
                                        ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                        : {})}
                                      style={[
                                        styles.colorSwatch,
                                        {
                                          backgroundColor: hex,
                                          borderColor: isFocused
                                            ? resolvedAccent
                                            : isSelected
                                              ? palette.cellText
                                              : palette.border,
                                          borderWidth: isFocused || isSelected ? 2 : 0.5,
                                        },
                                      ]}
                                    />
                                  );
                                })}
                                <TouchableOpacity
                                  onPress={() => handleSetSheetColor(menuSheetId, undefined)}
                                  {...(Platform.OS === 'web'
                                    ? ({
                                        onMouseEnter: () => setMenuFocusIdx(colorResetIdx),
                                      } as any)
                                    : {})}
                                  style={[
                                    styles.sheetColorResetBtn,
                                    {
                                      borderColor:
                                        menuFocusIdx === colorResetIdx
                                          ? resolvedAccent
                                          : palette.border,
                                      backgroundColor:
                                        menuFocusIdx === colorResetIdx
                                          ? palette.toolbarActiveBg
                                          : palette.toolbarBtnBg,
                                    },
                                  ]}
                                >
                                  <Text
                                    style={{
                                      color:
                                        menuFocusIdx === colorResetIdx
                                          ? palette.toolbarActiveText
                                          : palette.mutedText,
                                      fontSize: 11,
                                      fontWeight: '600',
                                    }}
                                  >
                                    Reset
                                  </Text>
                                </TouchableOpacity>
                              </View>
                            )}

                            <View
                              style={[styles.contextDivider, { backgroundColor: palette.border }]}
                            />

                            <TouchableOpacity
                              disabled={!canMoveRight}
                              onPress={() => canMoveRight && handleMoveSheet(menuSheetId, 1)}
                              onLayout={(e) => {
                                if (moveRightIdx >= 0) {
                                  menuItemPosRef.current[moveRightIdx] = {
                                    y: e.nativeEvent.layout.y,
                                    h: e.nativeEvent.layout.height,
                                  };
                                }
                              }}
                              {...(Platform.OS === 'web' && canMoveRight
                                ? ({ onMouseEnter: () => setMenuFocusIdx(moveRightIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                !canMoveRight && styles.toolDisabled,
                                moveRightIdx >= 0 &&
                                  menuFocusIdx === moveRightIdx && {
                                    backgroundColor: palette.toolbarActiveBg,
                                  },
                              ]}
                            >
                              <Text
                                style={[
                                  styles.sheetMenuText,
                                  { color: canMoveRight ? palette.cellText : palette.mutedText },
                                ]}
                              >
                                Move right
                              </Text>
                            </TouchableOpacity>

                            <TouchableOpacity
                              disabled={!canMoveLeft}
                              onPress={() => canMoveLeft && handleMoveSheet(menuSheetId, -1)}
                              onLayout={(e) => {
                                if (moveLeftIdx >= 0) {
                                  menuItemPosRef.current[moveLeftIdx] = {
                                    y: e.nativeEvent.layout.y,
                                    h: e.nativeEvent.layout.height,
                                  };
                                }
                              }}
                              {...(Platform.OS === 'web' && canMoveLeft
                                ? ({ onMouseEnter: () => setMenuFocusIdx(moveLeftIdx) } as any)
                                : {})}
                              style={[
                                styles.sheetMenuItem,
                                !canMoveLeft && styles.toolDisabled,
                                moveLeftIdx >= 0 &&
                                  menuFocusIdx === moveLeftIdx && {
                                    backgroundColor: palette.toolbarActiveBg,
                                  },
                              ]}
                            >
                              <Text
                                style={[
                                  styles.sheetMenuText,
                                  { color: canMoveLeft ? palette.cellText : palette.mutedText },
                                ]}
                              >
                                Move left
                              </Text>
                            </TouchableOpacity>
                          </ScrollView>
                        </Pressable>
                      );
                    })()
                  ) : (
                    <Pressable
                      style={[
                        styles.popoverCard,
                        {
                          backgroundColor: palette.popoverBg,
                          borderColor: palette.border,
                        },
                        webFixedCardStyle,
                        Platform.OS === 'web' &&
                          ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                      ]}
                      onPress={(e) => e.stopPropagation()}
                    >
                      {activePopover === 'zoom' &&
                        (() => {
                          menuControllerRef.current = {
                            cols: 1,
                            actions: ZOOM_LEVELS.map((lvl) => () => {
                              setZoom(lvl);
                              setActivePopover('none');
                              focusGridContainer();
                            }),
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: 156 }}>
                              <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                Zoom Level
                              </Text>
                              <ScrollView
                                ref={menuScrollRef}
                                style={{ maxHeight: 240 }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                              >
                                {ZOOM_LEVELS.map((lvl, idx) => {
                                  const isActive = zoom === lvl;
                                  const isFocused = menuFocusIdx === idx;
                                  return (
                                    <TouchableOpacity
                                      key={lvl}
                                      onPress={() => {
                                        setZoom(lvl);
                                        setActivePopover('none');
                                        focusGridContainer();
                                      }}
                                      onLayout={(e) => {
                                        menuItemPosRef.current[idx] = {
                                          y: e.nativeEvent.layout.y,
                                          h: e.nativeEvent.layout.height,
                                        };
                                      }}
                                      {...(Platform.OS === 'web'
                                        ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                        : {})}
                                      style={[
                                        styles.popoverRow,
                                        (isFocused || isActive) && {
                                          backgroundColor: isFocused
                                            ? palette.toolbarActiveBg
                                            : palette.toolbarBg,
                                        },
                                      ]}
                                    >
                                      <Text
                                        style={[
                                          styles.popoverRowText,
                                          {
                                            color: isFocused
                                              ? palette.toolbarActiveText
                                              : isActive
                                                ? resolvedAccent
                                                : palette.cellText,
                                            fontWeight: isActive || isFocused ? '700' : '500',
                                          },
                                        ]}
                                      >
                                        {isActive ? '✓ ' : '   '}
                                        {lvl}%
                                      </Text>
                                    </TouchableOpacity>
                                  );
                                })}
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {(activePopover === 'textColor' || activePopover === 'fillColor') &&
                        (() => {
                          const propKey = activePopover === 'textColor' ? 'textColor' : 'bgColor';
                          const resetAction = () => {
                            applyFormatToSelection((f) => ({ ...f, [propKey]: undefined }));
                            setActivePopover('none');
                            focusGridContainer();
                          };
                          menuControllerRef.current = {
                            cols: 8,
                            actions: [
                              ...PALETTE_COLORS.map((hex) => () => {
                                applyFormatToSelection((f) => ({ ...f, [propKey]: hex }));
                                setActivePopover('none');
                                focusGridContainer();
                              }),
                              resetAction,
                            ],
                            close: closePopover,
                          };
                          const resetIdx = PALETTE_COLORS.length;
                          return (
                            <View style={{ width: 256 }}>
                              <View style={styles.popoverHeaderRow}>
                                <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                  {activePopover === 'textColor' ? 'Text Color' : 'Fill Color'}
                                </Text>
                                <TouchableOpacity
                                  onPress={resetAction}
                                  {...(Platform.OS === 'web'
                                    ? ({ onMouseEnter: () => setMenuFocusIdx(resetIdx) } as any)
                                    : {})}
                                  style={
                                    menuFocusIdx === resetIdx
                                      ? {
                                          backgroundColor: palette.toolbarActiveBg,
                                          paddingHorizontal: 6,
                                          paddingVertical: 2,
                                          borderRadius: 4,
                                        }
                                      : undefined
                                  }
                                >
                                  <Text
                                    style={{
                                      color: resolvedAccent,
                                      fontSize: 12,
                                      fontWeight: '600',
                                    }}
                                  >
                                    Reset
                                  </Text>
                                </TouchableOpacity>
                              </View>
                              <ScrollView
                                ref={menuScrollRef}
                                style={{ maxHeight: 240 }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                              >
                                <View style={styles.paletteGrid}>
                                  {PALETTE_COLORS.map((hex, idx) => {
                                    const isFocused = menuFocusIdx === idx;
                                    return (
                                      <TouchableOpacity
                                        key={hex}
                                        onPress={() => {
                                          applyFormatToSelection((f) => ({
                                            ...f,
                                            [propKey]: hex,
                                          }));
                                          setActivePopover('none');
                                          focusGridContainer();
                                        }}
                                        onLayout={(e) => {
                                          menuItemPosRef.current[idx] = {
                                            y: e.nativeEvent.layout.y,
                                            h: e.nativeEvent.layout.height,
                                          };
                                        }}
                                        {...(Platform.OS === 'web'
                                          ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                          : {})}
                                        style={[
                                          styles.colorSwatch,
                                          {
                                            backgroundColor: hex,
                                            borderColor: isFocused ? resolvedAccent : palette.border,
                                            borderWidth: isFocused ? 2.5 : 0.5,
                                          },
                                        ]}
                                      />
                                    );
                                  })}
                                </View>
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {activePopover === 'sheetList' &&
                        (() => {
                          menuControllerRef.current = {
                            cols: 1,
                            actions: sheets.map((s) => () => {
                              handleSwitchSheet(s.id);
                              focusGridContainer();
                            }),
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: 214 }}>
                              <Text
                                style={[
                                  styles.popoverTitle,
                                  { color: palette.cellText, marginBottom: 6 },
                                ]}
                              >
                                Sheets ({sheets.length})
                              </Text>
                              <ScrollView
                                ref={menuScrollRef}
                                style={{ maxHeight: Math.min(280, winH - 110) }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                              >
                                {sheets.map((s, idx) => {
                                  const isCurrent = s.id === activeSheet.id;
                                  const isFocused = menuFocusIdx === idx;
                                  return (
                                    <TouchableOpacity
                                      key={s.id}
                                      onPress={() => {
                                        handleSwitchSheet(s.id);
                                        focusGridContainer();
                                      }}
                                      onLayout={(e) => {
                                        menuItemPosRef.current[idx] = {
                                          y: e.nativeEvent.layout.y,
                                          h: e.nativeEvent.layout.height,
                                        };
                                      }}
                                      {...(Platform.OS === 'web'
                                        ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                        : {})}
                                      style={[
                                        styles.popoverRow,
                                        styles.sheetListRow,
                                        (isFocused || isCurrent) && {
                                          backgroundColor: isFocused
                                            ? palette.toolbarActiveBg
                                            : palette.toolbarBg,
                                        },
                                      ]}
                                    >
                                      <View style={styles.sheetListLeft}>
                                        <Text
                                          style={[
                                            styles.sheetTabDot,
                                            {
                                              color:
                                                s.tabColor ||
                                                (isCurrent
                                                  ? palette.emeraldAccent
                                                  : palette.mutedText),
                                            },
                                          ]}
                                        >
                                          ▦
                                        </Text>
                                        <Text
                                          numberOfLines={1}
                                          style={[
                                            styles.popoverRowText,
                                            {
                                              color: isFocused
                                                ? palette.toolbarActiveText
                                                : isCurrent
                                                  ? resolvedAccent
                                                  : palette.cellText,
                                              fontWeight: isCurrent || isFocused ? '700' : '500',
                                            },
                                          ]}
                                        >
                                          {s.name}
                                        </Text>
                                      </View>
                                      {isCurrent && (
                                        <Text
                                          style={{
                                            color: isFocused
                                              ? palette.toolbarActiveText
                                              : resolvedAccent,
                                            fontSize: 12,
                                            fontWeight: '700',
                                          }}
                                        >
                                          ✓
                                        </Text>
                                      )}
                                    </TouchableOpacity>
                                  );
                                })}
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {activePopover === 'borders' &&
                        (() => {
                          const swatchOffset = BORDER_PRESETS.length;
                          const clearAction = () => {
                            applyBorderToSelection('none');
                            setActivePopover('none');
                            focusGridContainer();
                          };
                          menuControllerRef.current = {
                            cols: 5,
                            actions: [
                              ...BORDER_PRESETS.map((p) => () => {
                                applyBorderToSelection(p.type);
                                setActivePopover('none');
                                focusGridContainer();
                              }),
                              ...BORDER_SWATCHES.map((hex) => () => {
                                setSelectedBorderColor(hex);
                              }),
                              clearAction,
                            ],
                            close: closePopover,
                          };
                          const clearBtnIdx = swatchOffset + BORDER_SWATCHES.length;
                          return (
                            <View style={{ width: 276 }}>
                              <View style={styles.popoverHeaderRow}>
                                <Text
                                  style={[
                                    styles.popoverTitle,
                                    { color: palette.cellText, marginBottom: 0 },
                                  ]}
                                >
                                  Cell Borders
                                </Text>
                                <TouchableOpacity
                                  onPress={clearAction}
                                  {...(Platform.OS === 'web'
                                    ? ({ onMouseEnter: () => setMenuFocusIdx(clearBtnIdx) } as any)
                                    : {})}
                                  style={
                                    menuFocusIdx === clearBtnIdx
                                      ? {
                                          backgroundColor: palette.toolbarActiveBg,
                                          paddingHorizontal: 6,
                                          paddingVertical: 2,
                                          borderRadius: 4,
                                        }
                                      : undefined
                                  }
                                >
                                  <Text
                                    style={{
                                      color: resolvedAccent,
                                      fontSize: 12,
                                      fontWeight: '600',
                                    }}
                                  >
                                    Clear
                                  </Text>
                                </TouchableOpacity>
                              </View>

                              <ScrollView
                                ref={menuScrollRef}
                                style={{ maxHeight: 280 }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                              >
                                <View style={styles.bordersGrid}>
                                  {BORDER_PRESETS.map((preset, idx) => {
                                    const isSelectedPreset = activeFormat.border === preset.type;
                                    const isFocused = menuFocusIdx === idx;
                                    return (
                                      <TouchableOpacity
                                        key={preset.type}
                                        onPress={() => {
                                          applyBorderToSelection(preset.type);
                                          setActivePopover('none');
                                          focusGridContainer();
                                        }}
                                        onLayout={(e) => {
                                          menuItemPosRef.current[idx] = {
                                            y: e.nativeEvent.layout.y,
                                            h: e.nativeEvent.layout.height,
                                          };
                                        }}
                                        {...(Platform.OS === 'web'
                                          ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                          : {})}
                                        style={[
                                          styles.borderPresetBtn,
                                          {
                                            backgroundColor:
                                              isFocused || isSelectedPreset
                                                ? palette.toolbarActiveBg
                                                : palette.toolbarBtnBg,
                                            borderColor:
                                              isFocused || isSelectedPreset
                                                ? resolvedAccent
                                                : palette.toolbarBorder,
                                          },
                                        ]}
                                      >
                                        <BorderDiagramIcon
                                          type={preset.type}
                                          color={
                                            isFocused || isSelectedPreset
                                              ? palette.toolbarActiveText
                                              : selectedBorderColor || palette.cellText
                                          }
                                          faintColor={palette.toolbarDivider}
                                        />
                                        <Text
                                          numberOfLines={1}
                                          style={[
                                            styles.borderPresetLabel,
                                            {
                                              color:
                                                isFocused || isSelectedPreset
                                                  ? palette.toolbarActiveText
                                                  : palette.mutedText,
                                            },
                                          ]}
                                        >
                                          {preset.label}
                                        </Text>
                                      </TouchableOpacity>
                                    );
                                  })}
                                </View>

                                <View
                                  style={[
                                    styles.contextDivider,
                                    { backgroundColor: palette.border, marginVertical: 10 },
                                  ]}
                                />

                                <View style={styles.popoverHeaderRow}>
                                  <Text
                                    style={{
                                      color: palette.mutedText,
                                      fontSize: 11.5,
                                      fontWeight: '600',
                                    }}
                                  >
                                    Border color
                                  </Text>
                                  {selectedBorderColor && (
                                    <TouchableOpacity onPress={() => setSelectedBorderColor(null)}>
                                      <Text
                                        style={{
                                          color: resolvedAccent,
                                          fontSize: 11.5,
                                          fontWeight: '600',
                                        }}
                                      >
                                        Default
                                      </Text>
                                    </TouchableOpacity>
                                  )}
                                </View>
                                <View
                                  style={styles.paletteGrid}
                                  onLayout={(e) => {
                                    menuSubGridYRef.current = e.nativeEvent.layout.y;
                                  }}
                                >
                                  {BORDER_SWATCHES.map((hex, sIdx) => {
                                    const idx = swatchOffset + sIdx;
                                    const isFocused = menuFocusIdx === idx;
                                    const activeSwatch =
                                      (selectedBorderColor || palette.cellText) === hex;
                                    return (
                                      <TouchableOpacity
                                        key={hex}
                                        onPress={() => setSelectedBorderColor(hex)}
                                        onLayout={(e) => {
                                          menuItemPosRef.current[idx] = {
                                            y: menuSubGridYRef.current + e.nativeEvent.layout.y,
                                            h: e.nativeEvent.layout.height,
                                          };
                                        }}
                                        {...(Platform.OS === 'web'
                                          ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                          : {})}
                                        style={[
                                          styles.colorSwatch,
                                          {
                                            backgroundColor: hex,
                                            borderColor:
                                              isFocused || activeSwatch
                                                ? resolvedAccent
                                                : palette.border,
                                            borderWidth: isFocused ? 2.5 : activeSwatch ? 2 : 0.5,
                                          },
                                        ]}
                                      />
                                    );
                                  })}
                                </View>
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {activePopover === 'csvModal' &&
                        (() => {
                          menuControllerRef.current = {
                            cols: 1,
                            actions: [],
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: 320, maxHeight: 360 }}>
                              <View style={styles.popoverHeaderRow}>
                                <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                  CSV Export ({activeSheet.name})
                                </Text>
                                <TouchableOpacity onPress={closePopover}>
                                  <Text style={{ color: resolvedAccent, fontWeight: '700' }}>
                                    Close
                                  </Text>
                                </TouchableOpacity>
                              </View>
                              <ScrollView
                                ref={menuScrollRef}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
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
                          );
                        })()}

                      {activePopover === 'colStats' &&
                        colStats &&
                        (() => {
                          menuControllerRef.current = {
                            cols: 1,
                            actions: [],
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: 260 }}>
                              <View style={styles.popoverHeaderRow}>
                                <Text
                                  style={[
                                    styles.popoverTitle,
                                    { color: palette.cellText, marginBottom: 0 },
                                  ]}
                                >
                                  Column {colStats.colLabel} Stats
                                </Text>
                                <TouchableOpacity onPress={closePopover}>
                                  <Text style={{ color: resolvedAccent, fontWeight: '700' }}>
                                    Close
                                  </Text>
                                </TouchableOpacity>
                              </View>
                              {[
                                ['Total rows', String(colStats.totalRows)],
                                ['Non-empty cells', String(colStats.nonEmptyCount)],
                                ['Numeric values', String(colStats.numericCount)],
                                ['Sum', colStats.numericCount > 0 ? String(colStats.sum) : '—'],
                                [
                                  'Average',
                                  colStats.average !== null ? String(colStats.average) : '—',
                                ],
                                ['Min', colStats.min !== null ? String(colStats.min) : '—'],
                                ['Max', colStats.max !== null ? String(colStats.max) : '—'],
                              ].map(([k, v]) => (
                                <View
                                  key={k}
                                  style={[styles.statRow, { borderBottomColor: palette.border }]}
                                >
                                  <Text style={{ color: palette.mutedText, fontSize: 12.5 }}>{k}</Text>
                                  <Text
                                    style={{
                                      color: palette.cellText,
                                      fontSize: 12.5,
                                      fontWeight: '700',
                                    }}
                                  >
                                    {v}
                                  </Text>
                                </View>
                              ))}
                            </View>
                          );
                        })()}
                    </Pressable>
                  )}
                </Pressable>
              </Modal>
            );
          })()}

        {/* Context Menu / Column Dropdown Menu (Positioned at mouse on Web, touch sheet on Mobile) */}
        {contextMenu && (
          <Modal
            transparent
            animationType="fade"
            visible={true}
            onRequestClose={() => setContextMenu(null)}
          >
            <Pressable
              style={[
                styles.contextBackdrop,
                Platform.OS !== 'web' && styles.modalBackdrop,
              ]}
              onPress={() => {
                setContextMenu(null);
                focusGridContainer();
              }}
            >
              {(() => {
                const b = selectionBounds || {
                  minCol: contextMenu.targetCol,
                  maxCol: contextMenu.targetCol,
                  minRow: contextMenu.targetRow,
                  maxRow: contextMenu.targetRow,
                };
                const selRows = b.maxRow - b.minRow + 1;
                const selCols = b.maxCol - b.minCol + 1;
                const rowRangeStr =
                  selRows === 1 ? `row ${b.minRow}` : `rows ${b.minRow} - ${b.maxRow}`;
                const colStartL = colIndexToLetter(b.minCol);
                const colEndL = colIndexToLetter(b.maxCol);
                const colRangeStr =
                  selCols === 1 ? `column ${colStartL}` : `columns ${colStartL} - ${colEndL}`;

                const menuItems: Array<
                  | { type: 'divider' }
                  | {
                      type: 'item';
                      icon: string;
                      label: string;
                      shortcut?: string;
                      danger?: boolean;
                      onSelect: () => void;
                    }
                > = [
                  {
                    type: 'item',
                    icon: '✂',
                    label: 'Cut',
                    shortcut: 'Ctrl+X',
                    onSelect: () => handleCopyOrCutSelection(true),
                  },
                  {
                    type: 'item',
                    icon: '❐',
                    label: 'Copy',
                    shortcut: 'Ctrl+C',
                    onSelect: () => handleCopyOrCutSelection(false),
                  },
                  {
                    type: 'item',
                    icon: '📋',
                    label: 'Paste',
                    shortcut: 'Ctrl+V',
                    onSelect: () => handlePasteSelection(false),
                  },
                  {
                    type: 'item',
                    icon: '📋',
                    label: 'Paste values only',
                    shortcut: 'Ctrl+Shift+V',
                    onSelect: () => handlePasteSelection(true),
                  },
                ];

                if (contextMenu.kind === 'col') {
                  menuItems.push(
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                      onSelect: () => handleInsertColsAt(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                      onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                    },
                    ...(b.minCol > 0
                      ? [
                          {
                            type: 'item' as const,
                            icon: '←',
                            label: `Move ${colRangeStr} left`,
                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol - 1),
                          },
                        ]
                      : []),
                    ...(b.maxCol < currentCols - 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: '→',
                            label: `Move ${colRangeStr} right`,
                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol + 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: '🗑',
                      label: `Delete ${colRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: '✕',
                      label: `Clear ${colRangeStr}`,
                      onSelect: handleClearSelectedCells,
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '↓',
                      label: 'Sort sheet A to Z',
                      onSelect: () => handleSortColumn(contextMenu.targetCol, 'asc'),
                    },
                    {
                      type: 'item',
                      icon: '↑',
                      label: 'Sort sheet Z to A',
                      onSelect: () => handleSortColumn(contextMenu.targetCol, 'desc'),
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '◔',
                      label: 'Column stats',
                      onSelect: () => handleShowColStats(contextMenu.targetCol),
                    }
                  );
                } else if (contextMenu.kind === 'row') {
                  menuItems.push(
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                      onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                      onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                    },
                    ...(b.minRow > 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: '↑',
                            label: `Move ${rowRangeStr} up`,
                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow - 1),
                          },
                        ]
                      : []),
                    ...(b.maxRow < currentRows
                      ? [
                          {
                            type: 'item' as const,
                            icon: '↓',
                            label: `Move ${rowRangeStr} down`,
                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow + 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: '🗑',
                      label: `Delete ${rowRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: '✕',
                      label: `Clear ${rowRangeStr}`,
                      onSelect: handleClearSelectedCells,
                    }
                  );
                } else {
                  menuItems.push(
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                      onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                      onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                    },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                      onSelect: () => handleInsertColsAt(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: '+',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                      onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                    },
                    { type: 'divider' },
                    ...(b.minRow > 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: '↑',
                            label: 'Move cells up',
                            onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow - 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: '↓',
                      label: 'Move cells down',
                      onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow + 1),
                    },
                    ...(b.minCol > 0
                      ? [
                          {
                            type: 'item' as const,
                            icon: '←',
                            label: 'Move cells left',
                            onSelect: () => commitCellRangeMove(b, b.minCol - 1, b.minRow),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: '→',
                      label: 'Move cells right',
                      onSelect: () => commitCellRangeMove(b, b.minCol + 1, b.minRow),
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: '🗑',
                      label: `Delete ${rowRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: '🗑',
                      label: `Delete ${colRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: '✕',
                      label: selRows * selCols > 1 ? 'Clear cells' : 'Clear cell',
                      shortcut: 'Del',
                      onSelect: handleClearSelectedCells,
                    },
                    {
                      type: 'item',
                      icon: 'Tx',
                      label: 'Clear formatting',
                      shortcut: 'Ctrl+\\',
                      onSelect: clearFormattingOnSelection,
                    }
                  );
                }

                const ctxActions: Array<() => void> = [];
                const itemNavIndexByRawIdx: Record<number, number> = {};
                menuItems.forEach((entry, rawIdx) => {
                  if (entry.type === 'item') {
                    itemNavIndexByRawIdx[rawIdx] = ctxActions.length;
                    ctxActions.push(() => {
                      setContextMenu(null);
                      entry.onSelect();
                      focusGridContainer();
                    });
                  }
                });
                menuControllerRef.current = {
                  cols: 1,
                  actions: ctxActions,
                  close: () => {
                    setContextMenu(null);
                    focusGridContainer();
                  },
                };

                const winW = Platform.OS === 'web' ? ((globalThis as any).window?.innerWidth || 1000) : 380;
                const winH = Platform.OS === 'web' ? ((globalThis as any).window?.innerHeight || 720) : 700;
                const estHeight = Math.min(480, menuItems.length * 36 + 24);
                const posX = Math.max(8, Math.min(winW - 268, contextMenu.x));
                const posY = Math.max(8, Math.min(winH - estHeight - 12, contextMenu.y));

                return (
                  <Pressable
                    onPress={(e) => e.stopPropagation()}
                    style={[
                      styles.contextMenuCard,
                      {
                        backgroundColor: palette.popoverBg,
                        borderColor: palette.border,
                      },
                      Platform.OS === 'web' &&
                        ({
                          position: 'fixed',
                          left: posX,
                          top: posY,
                          maxHeight: Math.max(240, winH - 24),
                          outlineStyle: 'none',
                          outlineWidth: 0,
                        } as any),
                    ]}
                  >
                    <ScrollView
                      ref={menuScrollRef}
                      onLayout={(e) => {
                        menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                      }}
                      onScroll={(e) => {
                        menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                      }}
                      scrollEventThrottle={16}
                      showsVerticalScrollIndicator={true}
                    >
                      {menuItems.map((entry, idx) => {
                        if (entry.type === 'divider') {
                          return (
                            <View
                              key={`div-${idx}`}
                              style={[styles.contextDivider, { backgroundColor: palette.border }]}
                            />
                          );
                        }
                        const navIdx = itemNavIndexByRawIdx[idx];
                        const isFocused = navIdx !== undefined && menuFocusIdx === navIdx;
                        return (
                          <TouchableOpacity
                            key={`item-${idx}`}
                            onPress={() => {
                              setContextMenu(null);
                              entry.onSelect();
                              focusGridContainer();
                            }}
                            onLayout={(e) => {
                              if (navIdx !== undefined) {
                                menuItemPosRef.current[navIdx] = {
                                  y: e.nativeEvent.layout.y,
                                  h: e.nativeEvent.layout.height,
                                };
                              }
                            }}
                            {...(Platform.OS === 'web' && navIdx !== undefined
                              ? ({ onMouseEnter: () => setMenuFocusIdx(navIdx) } as any)
                              : {})}
                            style={[
                              styles.contextMenuItem,
                              isFocused && { backgroundColor: palette.toolbarActiveBg },
                            ]}
                            activeOpacity={0.65}
                          >
                            <View style={styles.contextMenuLeft}>
                              <Text
                                style={[
                                  styles.contextMenuIcon,
                                  {
                                    color: entry.danger
                                      ? '#ef4444'
                                      : isFocused
                                        ? palette.toolbarActiveText
                                        : palette.mutedText,
                                  },
                                ]}
                              >
                                {entry.icon}
                              </Text>
                              <Text
                                style={[
                                  styles.contextMenuLabel,
                                  {
                                    color: entry.danger
                                      ? '#ef4444'
                                      : isFocused
                                        ? palette.toolbarActiveText
                                        : palette.cellText,
                                  },
                                ]}
                              >
                                {entry.label}
                              </Text>
                            </View>
                            {Platform.OS === 'web' && entry.shortcut ? (
                              <Text
                                style={[
                                  styles.contextMenuShortcut,
                                  {
                                    color: isFocused
                                      ? palette.toolbarActiveText
                                      : palette.mutedText,
                                  },
                                ]}
                              >
                                {entry.shortcut}
                              </Text>
                            ) : null}
                          </TouchableOpacity>
                        );
                      })}
                    </ScrollView>
                  </Pressable>
                );
              })()}
            </Pressable>
          </Modal>
        )}

        {/* Web-only Floating Toolbar Tooltip with Shortcut */}
        {Platform.OS === 'web' && tooltip && (
          <View
            pointerEvents="none"
            style={[
              styles.tooltipBox,
              {
                left: tooltip.x,
                top: tooltip.y,
                backgroundColor: darkMode ? '#27272a' : '#18181b',
                borderColor: darkMode ? '#3f3f46' : '#27272a',
              },
            ]}
          >
            <Text style={styles.tooltipText}>{tooltip.label}</Text>
            {tooltip.shortcut ? (
              <View style={styles.tooltipShortcutBadge}>
                <Text style={styles.tooltipShortcutText}>{tooltip.shortcut}</Text>
              </View>
            ) : null}
          </View>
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
    borderBottomWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    position: 'relative',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  rowCaretBtn: {
    position: 'absolute',
    right: 2,
    width: 14,
    height: 14,
    borderRadius: 7,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  rowCaretGlyph: {
    fontSize: 8.5,
    fontWeight: '700',
    lineHeight: 10,
  },
  horizontalScroll: {
    flex: 1,
  },
  touchSelectingPill: {
    position: 'absolute',
    top: 8,
    right: 12,
    paddingHorizontal: 10,
    paddingVertical: 5,
    borderRadius: 14,
    borderWidth: 1,
    zIndex: 50,
    elevation: 6,
  },
  touchSelectingPillText: {
    fontSize: 11.5,
    fontWeight: '700',
  },
  colHeaderCell: {
    borderRightWidth: 1,
    borderBottomWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    position: 'relative',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  colCaretBtn: {
    position: 'absolute',
    right: 4,
    width: 18,
    height: 18,
    borderRadius: 9,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  colCaretGlyph: {
    fontSize: 10,
    fontWeight: '700',
    lineHeight: 12,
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
    borderRightWidth: 1,
    borderBottomWidth: 1,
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
    right: -3,
    bottom: -2,
    width: 8,
    height: 8,
    borderRadius: 4,
    borderWidth: 1.5,
    zIndex: 30,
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
  sheetBarCompactWrap: {
    borderTopWidth: 1,
  },
  sheetCompactTopRow: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingHorizontal: 10,
    paddingVertical: 6,
    borderBottomWidth: 1,
    gap: 8,
  },
  sheetCompactStatsRow: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    flex: 1,
    minWidth: 0,
  },
  sheetCompactTabRow: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 10,
    paddingTop: 8,
    paddingBottom: Platform.OS === 'android' ? 24 : Platform.OS === 'ios' ? 14 : 10,
  },
  sheetIconBtnCompact: {
    width: 36,
    height: 36,
    borderRadius: 8,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
  },
  sheetTabCompact: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 14,
    paddingVertical: 8,
    borderRadius: 8,
    borderWidth: 1,
  },
  adderBtnCompact: {
    height: 30,
    paddingHorizontal: 11,
    borderRadius: 7,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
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
  sheetListRow: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: 8,
  },
  sheetListLeft: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
    flex: 1,
    minWidth: 0,
  },
  popoverRowText: {
    fontSize: 13,
    fontWeight: '500',
  },
  bordersGrid: {
    flexDirection: 'row',
    flexWrap: 'wrap',
    gap: 6,
  },
  borderPresetBtn: {
    width: 45,
    height: 44,
    borderRadius: 7,
    borderWidth: 1,
    alignItems: 'center',
    justifyContent: 'center',
    gap: 2,
  },
  borderPresetLabel: {
    fontSize: 9.5,
    fontWeight: '600',
  },
  borderDiagWrap: {
    width: 18,
    height: 18,
    position: 'relative',
  },
  borderDiagBase: {
    position: 'absolute',
    inset: 0,
    borderWidth: 1,
    borderStyle: 'dashed',
  },
  borderDiagGuideH: {
    position: 'absolute',
    left: 0,
    right: 0,
    top: 8,
    height: 1,
    opacity: 0.45,
  },
  borderDiagGuideV: {
    position: 'absolute',
    top: 0,
    bottom: 0,
    left: 8,
    width: 1,
    opacity: 0.45,
  },
  borderDiagTop: {
    position: 'absolute',
    left: 0,
    right: 0,
    top: 0,
    height: 2,
  },
  borderDiagBottom: {
    position: 'absolute',
    left: 0,
    right: 0,
    bottom: 0,
    height: 2,
  },
  borderDiagLeft: {
    position: 'absolute',
    top: 0,
    bottom: 0,
    left: 0,
    width: 2,
  },
  borderDiagRight: {
    position: 'absolute',
    top: 0,
    bottom: 0,
    right: 0,
    width: 2,
  },
  borderDiagInnerH: {
    position: 'absolute',
    left: 0,
    right: 0,
    top: 8,
    height: 2,
  },
  borderDiagInnerV: {
    position: 'absolute',
    top: 0,
    bottom: 0,
    left: 8,
    width: 2,
  },
  borderDiagSlash: {
    position: 'absolute',
    left: -1,
    right: -1,
    top: 8,
    height: 2,
    transform: [{ rotate: '-45deg' }],
  },
  sheetMenuCard: {
    width: 212,
    borderRadius: 8,
    borderWidth: 1,
    paddingVertical: 6,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 6 },
    shadowOpacity: 0.18,
    shadowRadius: 14,
    elevation: 12,
  },
  sheetMenuItem: {
    paddingHorizontal: 14,
    paddingVertical: 9,
  },
  sheetMenuRowSpread: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
  },
  sheetMenuColorLabel: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
  },
  sheetColorPreviewDot: {
    width: 10,
    height: 10,
    borderRadius: 5,
  },
  sheetMenuText: {
    fontSize: 13.5,
    fontWeight: '500',
  },
  sheetColorSubGrid: {
    flexDirection: 'row',
    flexWrap: 'wrap',
    gap: 6,
    paddingHorizontal: 12,
    paddingVertical: 8,
    borderTopWidth: 1,
    borderBottomWidth: 1,
    alignItems: 'center',
  },
  sheetColorResetBtn: {
    paddingHorizontal: 8,
    paddingVertical: 4,
    borderRadius: 5,
    borderWidth: 1,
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
  statRow: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    paddingVertical: 7,
    borderBottomWidth: 0.5,
  },
  contextBackdrop: {
    flex: 1,
  },
  contextMenuCard: {
    width: 262,
    borderRadius: 9,
    borderWidth: 1,
    paddingVertical: 6,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 8 },
    shadowOpacity: 0.22,
    shadowRadius: 16,
    elevation: 12,
    maxHeight: 480,
  },
  contextMenuItem: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    paddingHorizontal: 12,
    paddingVertical: 8,
  },
  contextMenuLeft: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 10,
    flex: 1,
  },
  contextMenuIcon: {
    width: 18,
    textAlign: 'center',
    fontSize: 13,
    fontWeight: '700',
  },
  contextMenuLabel: {
    fontSize: 13,
    fontWeight: '500',
  },
  contextMenuShortcut: {
    fontSize: 11,
    fontWeight: '600',
    marginLeft: 10,
  },
  contextDivider: {
    height: 1,
    marginVertical: 4,
  },
  tooltipBox: {
    position: 'absolute',
    transform: [{ translateX: -50 }],
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 9,
    paddingVertical: 5,
    borderRadius: 6,
    borderWidth: 1,
    zIndex: 999,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 3 },
    shadowOpacity: 0.24,
    shadowRadius: 8,
  },
  tooltipText: {
    color: '#fafafa',
    fontSize: 11.5,
    fontWeight: '600',
  },
  tooltipShortcutBadge: {
    backgroundColor: 'rgba(255,255,255,0.16)',
    borderRadius: 4,
    paddingHorizontal: 5,
    paddingVertical: 1,
  },
  tooltipShortcutText: {
    color: '#e4e4e7',
    fontSize: 10.5,
    fontWeight: '700',
  },
});
