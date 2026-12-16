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
  Dimensions,
  FlatList,
  Keyboard,
  KeyboardAvoidingView,
  Linking,
  Modal,
  PixelRatio,
  Platform,
  Pressable,
  ScrollView,
  StatusBar,
  StyleSheet,
  Text,
  TextInput,
  TouchableOpacity,
  useWindowDimensions,
  View,
} from 'react-native';
import {
  FORMULA_CATALOG,
  FORMULA_CATEGORIES,
  getFormulaCategory,
  PALETTE_COLORS,
  ZOOM_LEVELS,
} from './constants';
import {
  colIndexToLetter,
  colLetterToIndex,
  computeSheetValues,
  evaluateFormula,
  formatDisplayValue,
  formatSheetPrefix,
  parseCellId,
  parseSpreadsheetNumber,
} from './formulaEngine';
import {
  adjustMergedCellsForDeleteCols,
  adjustMergedCellsForDeleteRows,
  adjustMergedCellsForInsertCols,
  adjustMergedCellsForInsertRows,
  adjustMergedCellsForMoveCols,
  adjustMergedCellsForMoveRows,
  buildClipboardPayload,
  ClipboardPayload,
  ColumnStats,
  computeAutofillGrid,
  computeColumnStats,
  deleteColsInGrid,
  deleteRowsInGrid,
  dropMergedCellsIntersecting,
  insertColsInGrid,
  insertRowsInGrid,
  moveColsInGrid,
  moveRangeInGrid,
  moveRowsInGrid,
  parseTSVToGrid,
  payloadToTSV,
  RangeBounds,
  renameSheetInFormula,
  shiftFormulaByOffset,
  shiftFormulaReferencesInWorkbook,
  sortSheetByColumn,
} from './gridOperations';
import {
  aoaToCellGrid,
  detectAndParseSpreadsheet,
  exportCSV as exportDelimitedCSV,
  exportTSV as exportDelimitedTSV,
  getPopulatedBounds,
  isDelimitedImportFormat,
  ParsedSheetResult,
  parseSpreadsheetInput,
  parseWorkbookExcelXML,
  parseWorkbookJSON,
  parseWorkbookXLSX,
  serializeWorkbookExcelXML,
  serializeWorkbookJSON,
  serializeWorkbookPDF,
  serializeWorkbookXLSX,
  sheetToAOA,
} from './interop';
import {
  broadcastTabPresence,
  flushWorkbook,
  getLocalTabId,
  loadWorkbook,
  loadWorkbookAsync,
  PersistedWorkbook,
  saveWorkbook,
  subscribeWorkbookSync,
  WorkbookSyncEvent,
} from './storage';
import {
  BahiSpreadsheetProps,
  BahiSpreadsheetRef,
  CellBorderType,
  CellFormat,
  CellFormatMap,
  CellGrid,
  CellValidation,
  CollaboratorPresence,
  ConditionalFormatRule,
  MergedRange,
  ExportAOAOptions,
  ExportDelimitedOptions,
  ExportFilePayload,
  ExportFormat,
  ExportPDFOptions,
  ExportXLSXOptions,
  ImportFilePayload,
  ImportFormat,
  ImportSheetOptions,
  ImportTargetMode,
  ImportWorkbookOptions,
  SeparatorMode,
  SheetData,
  TextAlign,
  ThemeMode,
  WorkbookExportData,
  WorkbookOperation,
} from './types';
import {
  AddColumnIcon,
  AddRowIcon,
  AlignIcon,
  AtSignIcon,
  BahiMenuIcon,
  BahiMenuIconName,
  BarChartIcon,
  CalendarIcon,
  CheckboxIcon,
  CheckIcon,
  ChevronDownIcon,
  ChevronRightIcon,
  CloseIcon,
  CommentIcon,
  ConditionalIcon,
  DecimalDecreaseIcon,
  DecimalIncreaseIcon,
  DownloadIcon,
  EraserIcon,
  FillIcon,
  FilterIcon,
  FreezeIcon,
  HideToolbarIcon,
  ListIcon,
  LockIcon,
  MergeIcon,
  MinusIcon,
  MoonIcon,
  PaintBrushIcon,
  PencilIcon,
  PlusIcon,
  RedoIcon,
  RemoveDuplicatesIcon,
  SearchIcon,
  ShowToolbarIcon,
  SigmaIcon,
  SparklineIcon,
  SunIcon,
  TableIcon,
  UndoIcon,
  UploadIcon,
  WrapIcon,
} from './icons';

interface HistorySnapshot {
  data: CellGrid;
  formats: CellFormatMap;
  colWidths?: Record<number, number>;
  rowHeights?: Record<number, number>;
  mergedCells?: MergedRange[];
  conditionalFormats?: ConditionalFormatRule[];
  dataValidations?: Record<string, CellValidation>;
  freezeRows?: number;
  filterState?: SheetData['filterState'];
  sheetProtection?: SheetData['sheetProtection'];
}

function findOffsetIndex(offsets: number[], pos: number): number {
  const n = offsets.length - 1;
  if (n <= 0) return 0;
  if (pos <= offsets[0]) return 0;
  if (pos >= offsets[n]) return n - 1;
  let lo = 0;
  let hi = n - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (offsets[mid + 1] <= pos) {
      lo = mid + 1;
    } else if (offsets[mid] > pos) {
      hi = mid - 1;
    } else {
      return mid;
    }
  }
  return Math.max(0, Math.min(n - 1, lo));
}

function computeVisibleOffsetWindow(
  offsets: number[],
  scrollPos: number,
  viewSpan: number,
  totalCount: number,
  overscan: number
): { start: number; end: number } {
  if (totalCount <= 0) return { start: 0, end: 0 };
  const first = findOffsetIndex(offsets, Math.max(0, scrollPos));
  const last = findOffsetIndex(offsets, Math.max(0, scrollPos + Math.max(40, viewSpan)));
  return {
    start: Math.max(0, first - overscan),
    end: Math.min(totalCount - 1, last + overscan),
  };
}

interface SelectionBounds {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

function renderCellEdgeBars(
  top: boolean,
  bottom: boolean,
  left: boolean,
  right: boolean,
  thickness: number,
  color: string,
  zIndex: number,
) {
  if (!top && !bottom && !left && !right) return null;
  return (
    <>
      {top && (
        <View
          pointerEvents="none"
          style={{ position: 'absolute', top: 0, left: 0, right: -1, height: thickness, backgroundColor: color, zIndex }}
        />
      )}
      {bottom && (
        <View
          pointerEvents="none"
          style={{ position: 'absolute', bottom: -1, left: 0, right: -1, height: thickness, backgroundColor: color, zIndex }}
        />
      )}
      {left && (
        <View
          pointerEvents="none"
          style={{ position: 'absolute', left: 0, top: 0, bottom: -1, width: thickness, backgroundColor: color, zIndex }}
        />
      )}
      {right && (
        <View
          pointerEvents="none"
          style={{ position: 'absolute', right: -1, top: 0, bottom: -1, width: thickness, backgroundColor: color, zIndex }}
        />
      )}
    </>
  );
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

/** Parse a range label like 'B2:B50', '$A$1:$A$10' or 'Sheet1!A1:B2' into bounds. */
function parseRangeLabel(
  label: string,
): { minCol: number; maxCol: number; minRow: number; maxRow: number } | null {
  if (!label) return null;
  const clean = label.includes('!') ? label.slice(label.lastIndexOf('!') + 1) : label;
  const parts = clean.split(':');
  const a = parseCellId(parts[0]?.trim() || '');
  if (!a) return null;
  const b = parts[1] ? parseCellId(parts[1].trim()) : a;
  if (!b) return null;
  return {
    minCol: Math.min(a.colIndex, b.colIndex),
    maxCol: Math.max(a.colIndex, b.colIndex),
    minRow: Math.min(a.row, b.row),
    maxRow: Math.max(a.row, b.row),
  };
}

function isCellInBounds(
  cellId: string,
  bounds: { minCol: number; maxCol: number; minRow: number; maxRow: number } | null,
): boolean {
  if (!bounds) return false;
  const p = parseCellId(cellId);
  if (!p) return false;
  return (
    p.colIndex >= bounds.minCol &&
    p.colIndex <= bounds.maxCol &&
    p.row >= bounds.minRow &&
    p.row <= bounds.maxRow
  );
}

type SheetRangeBounds = { minCol: number; maxCol: number; minRow: number; maxRow: number };

function formatBoundsLabel(b: SheetRangeBounds): string {
  const tl = `${colIndexToLetter(b.minCol)}${b.minRow}`;
  const br = `${colIndexToLetter(b.maxCol)}${b.maxRow}`;
  return tl === br ? tl : `${tl}:${br}`;
}

/** Insert: indexes >= at move down/right; a range containing the insert point expands. */
function shiftBoundsForInsert(b: SheetRangeBounds, axis: 'row' | 'col', at: number, count: number): SheetRangeBounds {
  if (axis === 'row') {
    return {
      ...b,
      minRow: b.minRow >= at ? b.minRow + count : b.minRow,
      maxRow: b.maxRow >= at ? b.maxRow + count : b.maxRow,
    };
  }
  return {
    ...b,
    minCol: b.minCol >= at ? b.minCol + count : b.minCol,
    maxCol: b.maxCol >= at ? b.maxCol + count : b.maxCol,
  };
}

/** Delete [at, at+count): indexes after shift back; range fully inside deletion -> null. */
function shiftBoundsForDelete(b: SheetRangeBounds, axis: 'row' | 'col', at: number, count: number): SheetRangeBounds | null {
  const mapMin = (v: number) => (v < at ? v : v >= at + count ? v - count : at);
  const mapMax = (v: number) => (v < at ? v : v >= at + count ? v - count : at - 1);
  if (axis === 'row') {
    const minRow = mapMin(b.minRow);
    const maxRow = mapMax(b.maxRow);
    return maxRow < minRow ? null : { ...b, minRow, maxRow };
  }
  const minCol = mapMin(b.minCol);
  const maxCol = mapMax(b.maxCol);
  return maxCol < minCol ? null : { ...b, minCol, maxCol };
}

function shiftRangeLabelForInsert(label: string, axis: 'row' | 'col', at: number, count: number): string {
  const b = parseRangeLabel(label);
  return b ? formatBoundsLabel(shiftBoundsForInsert(b, axis, at, count)) : label;
}

function shiftRangeLabelForDelete(label: string, axis: 'row' | 'col', at: number, count: number): string | null {
  const b = parseRangeLabel(label);
  if (!b) return label;
  const nb = shiftBoundsForDelete(b, axis, at, count);
  return nb ? formatBoundsLabel(nb) : null;
}

/** Map one index through a block move, mirroring moveRowsInGrid/moveColsInGrid semantics. */
function mapIndexForMove(idx: number, start: number, count: number, dest: number, minIdx: number, total: number): number {
  const avail = Math.max(1, total + minIdx - start);
  const safeCount = Math.max(1, Math.min(avail, total, Math.floor(count) || 1));
  const maxStart = Math.max(minIdx, minIdx + total - safeCount);
  const clampedDest = Math.max(minIdx, Math.min(maxStart, dest));
  const end = start + safeCount - 1;
  if (clampedDest === start) return idx;
  if (idx >= start && idx <= end) return clampedDest + (idx - start);
  if (clampedDest < start) {
    if (idx >= clampedDest && idx < start) return idx + safeCount;
  } else {
    const shiftEnd = clampedDest + safeCount - 1;
    if (idx > end && idx <= shiftEnd) return idx - safeCount;
  }
  return idx;
}

function shiftSheetMetaInsert(sheet: SheetData, axis: 'row' | 'col', at: number, count: number): Partial<SheetData> {
  // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
  const out: Partial<SheetData> = {};
  if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
    out.conditionalFormats = sheet.conditionalFormats.map((r) => ({
      ...r,
      range: shiftRangeLabelForInsert(r.range, axis, at, count),
    }));
  }
  if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
    const next: Record<string, CellValidation> = {};
    for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
      const p = parseCellId(cellId);
      if (!p) { next[cellId] = v; continue; }
      next[axis === 'row' ? `${p.col}${p.row >= at ? p.row + count : p.row}` : `${colIndexToLetter(p.colIndex >= at ? p.colIndex + count : p.colIndex)}${p.row}`] = v;
    }
    out.dataValidations = next;
  }
  if (axis === 'col' && sheet.filterState && sheet.filterState.colIndex >= at) {
    out.filterState = { ...sheet.filterState, colIndex: sheet.filterState.colIndex + count };
  }
  return out;
}

function shiftSheetMetaDelete(sheet: SheetData, axis: 'row' | 'col', at: number, count: number): Partial<SheetData> {
  // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
  const out: Partial<SheetData> = {};
  if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
    out.conditionalFormats = sheet.conditionalFormats
      .map((r) => {
        const nr = shiftRangeLabelForDelete(r.range, axis, at, count);
        return nr ? { ...r, range: nr } : null;
      })
      .filter(Boolean) as ConditionalFormatRule[];
  }
  if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
    const next: Record<string, CellValidation> = {};
    for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
      const p = parseCellId(cellId);
      if (!p) { next[cellId] = v; continue; }
      if (axis === 'row') {
        if (p.row >= at && p.row < at + count) continue;
        next[`${p.col}${p.row >= at + count ? p.row - count : p.row}`] = v;
      } else {
        if (p.colIndex >= at && p.colIndex < at + count) continue;
        next[`${colIndexToLetter(p.colIndex >= at + count ? p.colIndex - count : p.colIndex)}${p.row}`] = v;
      }
    }
    out.dataValidations = next;
  }
  if (axis === 'col' && sheet.filterState) {
    const fc = sheet.filterState.colIndex;
    if (fc >= at && fc < at + count) out.filterState = null;
    else if (fc >= at + count) out.filterState = { ...sheet.filterState, colIndex: fc - count };
  }
  return out;
}

function shiftSheetMetaMove(
  sheet: SheetData,
  axis: 'row' | 'col',
  start: number,
  count: number,
  dest: number,
  total: number,
): Partial<SheetData> {
  const minIdx = axis === 'row' ? 1 : 0;
  const avail = Math.max(1, total + minIdx - start);
  const safeCount = Math.max(1, Math.min(avail, total, Math.floor(count) || 1));
  const blockEnd = start + safeCount - 1;
  const out: Partial<SheetData> = {};

  const remapBounds = (b: SheetRangeBounds): SheetRangeBounds | null => {
    const lo = axis === 'row' ? b.minRow : b.minCol;
    const hi = axis === 'row' ? b.maxRow : b.maxCol;
    const loIn = lo >= start && lo <= blockEnd;
    const hiIn = hi >= start && hi <= blockEnd;
    if (loIn !== hiIn) return null; // partially moved: drop merge/rule rather than distort it
    const nLo = mapIndexForMove(lo, start, count, dest, minIdx, total);
    const nHi = mapIndexForMove(hi, start, count, dest, minIdx, total);
    const nMin = Math.min(nLo, nHi);
    const nMax = Math.max(nLo, nHi);
    return axis === 'row' ? { ...b, minRow: nMin, maxRow: nMax } : { ...b, minCol: nMin, maxCol: nMax };
  };

  // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
  if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
    out.conditionalFormats = sheet.conditionalFormats
      .map((r) => {
        const b = parseRangeLabel(r.range);
        if (!b) return r;
        const nb = remapBounds(b);
        return nb ? { ...r, range: formatBoundsLabel(nb) } : null;
      })
      .filter(Boolean) as ConditionalFormatRule[];
  }
  if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
    const next: Record<string, CellValidation> = {};
    for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
      const p = parseCellId(cellId);
      if (!p) { next[cellId] = v; continue; }
      if (axis === 'row') {
        next[`${p.col}${mapIndexForMove(p.row, start, count, dest, 1, total)}`] = v;
      } else {
        next[`${colIndexToLetter(mapIndexForMove(p.colIndex, start, count, dest, 0, total))}${p.row}`] = v;
      }
    }
    out.dataValidations = next;
  }
  if (axis === 'col' && sheet.filterState) {
    out.filterState = {
      ...sheet.filterState,
      colIndex: mapIndexForMove(sheet.filterState.colIndex, start, count, dest, 0, total),
    };
  }
  return out;
}

/** Shift a defined-name reference if it points at `sheetName` (or is unqualified). */
function shiftNamedRangeRef(
  ref: string,
  sheetName: string | undefined,
  transform: (b: SheetRangeBounds) => SheetRangeBounds | null,
): string {
  const bang = ref.lastIndexOf('!');
  const prefix = bang >= 0 ? ref.slice(0, bang + 1) : '';
  if (bang >= 0 && sheetName) {
    const sheetPart = ref.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    if (sheetPart.toLowerCase() !== sheetName.toLowerCase()) return ref;
  }
  const b = parseRangeLabel(ref);
  if (!b) return ref;
  const nb = transform(b);
  return nb ? prefix + formatBoundsLabel(nb) : '#REF!';
}

/** Returns an error message when `value` breaks the validation rule, or null when valid. Empty is always valid. */
function getCellValidationError(
  validation: CellValidation | undefined,
  value: string,
): string | null {
  if (!validation) return null;
  const v = (value ?? '').trim();
  if (v === '') return null;
  if (validation.type === 'list') {
    const opts = validation.options || [];
    if (opts.length > 0 && !opts.some((o) => o.trim().toLowerCase() === v.toLowerCase())) {
      return validation.message || `Pick one of: ${opts.join(', ')}`;
    }
    return null;
  }
  if (validation.type === 'checkbox') {
    return /^(true|false|✓|✔|yes|no|1|0)$/i.test(v)
      ? null
      : validation.message || 'Use TRUE or FALSE';
  }
  if (validation.type === 'number') {
    const n = parseSpreadsheetNumber(v);
    if (n === null) return validation.message || 'Enter a number';
    if (typeof validation.min === 'number' && n < validation.min) {
      return validation.message || `Must be at least ${validation.min}`;
    }
    if (typeof validation.max === 'number' && n > validation.max) {
      return validation.message || `Must be at most ${validation.max}`;
    }
    return null;
  }
  if (validation.type === 'date') {
    const d = new Date(v.replace(/\//g, '-'));
    const ok = !Number.isNaN(d.getTime()) || parseSpreadsheetNumber(v) !== null;
    return ok ? null : validation.message || 'Enter a valid date';
  }
  if (validation.type === 'textLength') {
    if (typeof validation.min === 'number' && v.length < validation.min) {
      return validation.message || `At least ${validation.min} characters`;
    }
    if (typeof validation.max === 'number' && v.length > validation.max) {
      return validation.message || `At most ${validation.max} characters`;
    }
    return null;
  }
  return null;
}

function isCellLockedOnSheet(sheet: SheetData, cellId: string): boolean {
  const prot = sheet.sheetProtection;
  if (!prot || !prot.locked) return false;
  const allowed = prot.allowedRanges || [];
  return !allowed.some((range) => isCellInBounds(cellId, parseRangeLabel(range)));
}

function matchesConditionalRule(
  rule: ConditionalFormatRule,
  computedValue: string,
  duplicateCount?: number,
): boolean {
  const raw = computedValue ?? '';
  if (rule.operator === 'duplicate') return (duplicateCount ?? 0) > 1;
  if (rule.operator === 'contains') {
    return raw.toLowerCase().includes(String(rule.value ?? '').toLowerCase());
  }
  const num = parseSpreadsheetNumber(raw);
  const target =
    typeof rule.value === 'number' ? rule.value : parseSpreadsheetNumber(String(rule.value ?? ''));
  if (num !== null && target !== null) {
    if (rule.operator === 'gt') return num > target;
    if (rule.operator === 'lt') return num < target;
    if (rule.operator === 'gte') return num >= target;
    if (rule.operator === 'lte') return num <= target;
    if (rule.operator === 'eq') return num === target;
    if (rule.operator === 'between') {
      const target2 =
        typeof rule.value2 === 'number'
          ? rule.value2
          : parseSpreadsheetNumber(String(rule.value2 ?? ''));
      return target2 !== null && num >= target && num <= target2;
    }
    return false;
  }
  if (rule.operator === 'eq') return raw.trim() === String(rule.value ?? '').trim();
  return false;
}

function findCurrentRegionBounds(
  data: CellGrid,
  seed: RangeBounds,
  maxCols: number,
  maxRows: number
): RangeBounds | null {
  const populated: Array<{ c: number; r: number }> = [];
  for (const [k, v] of Object.entries(data)) {
    if (v === undefined || v === null || v === '') continue;
    const parsed = parseCellId(k);
    if (!parsed) continue;
    if (parsed.colIndex < 0 || parsed.colIndex >= maxCols) continue;
    if (parsed.row < 1 || parsed.row > maxRows) continue;
    populated.push({ c: parsed.colIndex, r: parsed.row });
  }
  if (populated.length === 0) return null;

  let minCol = seed.minCol;
  let maxCol = seed.maxCol;
  let minRow = seed.minRow;
  let maxRow = seed.maxRow;
  let hasTouch = false;

  for (let i = 0; i < populated.length; i++) {
    const pt = populated[i];
    if (
      pt.c >= minCol - 1 &&
      pt.c <= maxCol + 1 &&
      pt.r >= minRow - 1 &&
      pt.r <= maxRow + 1
    ) {
      if (!hasTouch) {
        hasTouch = true;
        minCol = pt.c;
        maxCol = pt.c;
        minRow = pt.r;
        maxRow = pt.r;
      } else {
        if (pt.c < minCol) minCol = pt.c;
        if (pt.c > maxCol) maxCol = pt.c;
        if (pt.r < minRow) minRow = pt.r;
        if (pt.r > maxRow) maxRow = pt.r;
      }
    }
  }
  if (!hasTouch) return null;

  let expanded = true;
  while (expanded) {
    expanded = false;
    for (let i = 0; i < populated.length; i++) {
      const pt = populated[i];
      if (
        pt.c >= minCol - 1 &&
        pt.c <= maxCol + 1 &&
        pt.r >= minRow - 1 &&
        pt.r <= maxRow + 1
      ) {
        if (pt.c < minCol) {
          minCol = pt.c;
          expanded = true;
        }
        if (pt.c > maxCol) {
          maxCol = pt.c;
          expanded = true;
        }
        if (pt.r < minRow) {
          minRow = pt.r;
          expanded = true;
        }
        if (pt.r > maxRow) {
          maxRow = pt.r;
          expanded = true;
        }
      }
    }
  }

  return { minCol, maxCol, minRow, maxRow };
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
  estW?: number;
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

// Align / Freeze / Filter / Merge / Wrap icons live in ./icons (shared vector set).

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
  onPressCol: (col: string, shiftKey?: boolean) => void;
  onColMouseDown: (
    colIndex: number,
    startMove: boolean,
    shiftKey?: boolean,
    point?: { clientX?: number; clientY?: number }
  ) => void;
  onColMouseEnter: (colIndex: number) => void;
  onStartColResize: (colIndex: number, clientX: number) => void;
  onAutoFitCol: (colIndex: number) => void;
  onOpenColMenu: (col: string, colIndex: number, clientX: number, clientY: number, viaTouch?: boolean) => void;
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
    onStartColResize,
    onAutoFitCol,
    onOpenColMenu,
  }: ColHeaderCellProps) => {
    const [hovered, setHovered] = useState(false);
    const [grabHover, setGrabHover] = useState(false);
    const [resizeHover, setResizeHover] = useState(false);
    const edgeClickRef = useRef<number>(0);
    const showCaret = (Platform.OS === 'web' ? hovered || isPrimaryCol : isPrimaryCol) && width >= 44;
    const isNarrow = width < 64;

    useEffect(() => {
      if (!isActive && grabHover) setGrabHover(false);
    }, [isActive, grabHover]);

    const webProps: any =
      Platform.OS === 'web'
        ? {
            onMouseMove: (e: any) => {
              if (!e?.currentTarget?.getBoundingClientRect) {
                if (grabHover) setGrabHover(false);
                if (resizeHover) setResizeHover(false);
                return;
              }
              const rect = e.currentTarget.getBoundingClientRect();
              const x = e.clientX - rect.left;
              const y = e.clientY - rect.top;
              const onResizeEdge = x >= rect.width - 6;
              if (onResizeEdge !== resizeHover) setResizeHover(onResizeEdge);
              const caretW = isNarrow ? 18 : 24;
              const inCaretArea = showCaret && x >= rect.width - caretW - 4 && x < rect.width - 6 && y >= 2 && y <= rect.height - 2;
              const canGrab = isActive && !onResizeEdge && !inCaretArea;
              if (canGrab !== grabHover) setGrabHover(canGrab);
            },
            onMouseEnter: () => {
              setHovered(true);
              onColMouseEnter(colIndex);
            },
            onMouseLeave: () => {
              setHovered(false);
              if (grabHover) setGrabHover(false);
              if (resizeHover) setResizeHover(false);
            },
            onMouseDown: (e: any) => {
              if (e?.button !== 0) return;
              // Touch compat mousedown: let Pressable handle taps/long-press.
              if (e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents) return;
              if (e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const onResizeEdge = x >= rect.width - 6;
                if (onResizeEdge) {
                  e?.preventDefault?.();
                  e?.stopPropagation?.();
                  const now = Date.now();
                  if (now - edgeClickRef.current < 320) {
                    edgeClickRef.current = 0;
                    onAutoFitCol(colIndex);
                    return;
                  }
                  edgeClickRef.current = now;
                  onStartColResize(colIndex, e.clientX);
                  return;
                }
                const caretW = isNarrow ? 18 : 24;
                const inCaretArea = showCaret && x >= rect.width - caretW - 4 && y >= 2 && y <= rect.height - 2;
                if (isActive && !inCaretArea && !e?.shiftKey) {
                  e?.preventDefault?.();
                  onColMouseDown(colIndex, true, false, { clientX: e?.clientX, clientY: e?.clientY });
                  return;
                }
              }
              onColMouseDown(colIndex, false, Boolean(e?.shiftKey), {
                clientX: e?.clientX,
                clientY: e?.clientY,
              });
            },
            onContextMenu: (e: any) => {
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenColMenu(col, colIndex, e?.clientX ?? 200, e?.clientY ?? 140, e?.button === 0);
            },
          }
        : {};

    return (
      <Pressable
        onPress={(e: any) => onPressCol(col, Boolean(e?.nativeEvent?.shiftKey))}
        onLongPress={() => onOpenColMenu(col, colIndex, 100, 140, true)}
        style={[
          styles.colHeaderCell,
          {
            width,
            height,
            backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
            borderColor: palette.gridBorder,
          },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && resizeHover && ({ cursor: 'col-resize' } as any),
          Platform.OS === 'web' && !resizeHover && grabHover && ({ cursor: 'grab' } as any),
        ]}
        {...webProps}
      >
        {isActive && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              left: 0,
              right: 0,
              bottom: 0,
              height: 2,
              backgroundColor: palette.selectionBorder,
              zIndex: 10,
            }}
          />
        )}
        {isDropColTarget && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              left: 0,
              top: 0,
              bottom: 0,
              width: 3,
              backgroundColor: palette.selectionBorder,
              zIndex: 12,
            }}
          />
        )}
        <Text
          numberOfLines={1}
          style={[
            styles.headerText,
            showCaret && isNarrow && { paddingRight: 16 },
            { color: isActive ? palette.activeHeaderText : palette.headerText },
            isActive && styles.headerTextBold,
          ]}
        >
          {col}
        </Text>

        {resizeHover && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              right: -1,
              top: 0,
              bottom: 0,
              width: 3,
              backgroundColor: palette.selectionBorder,
              zIndex: 30,
            }}
          />
        )}

        {showCaret && (
          <Pressable
            onPress={(e: any) => {
              e?.stopPropagation?.();
              let x = 200;
              let y = 140;
              if (Platform.OS === 'web' && e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                const winW = (globalThis as any).window?.innerWidth || 1000;
                // Anchor cleanly below the caret; if column widened past ~160px or near right edge, align menu right edge with caret right edge
                x =
                  width > 160 || rect.left + 266 > winW
                    ? Math.max(8, rect.right - 262)
                    : rect.left;
                y = rect.bottom + 4;
              }
              onOpenColMenu(col, colIndex, x, y);
            }}
            {...(Platform.OS === 'web' ? ({ onMouseDown: (e: any) => e?.stopPropagation?.() } as any) : {})}
            hitSlop={Platform.OS === 'web' ? { top: 4, bottom: 4, left: 4, right: 2 } : { top: 10, bottom: 10, left: 10, right: 8 }}
            style={[
              styles.colCaretBtn,
              isNarrow && { width: 14, height: 14, borderRadius: 7, right: 5 },
              !isNarrow && { right: 6 },
              {
                zIndex: 25,
                backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                borderColor: palette.toolbarDivider,
              },
              Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0, cursor: 'pointer' } as any),
            ]}
          >
            <ChevronDownIcon color={palette.cellText} size={isNarrow ? 9 : 11} />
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
  onPressRow: (rowNum: number, shiftKey?: boolean) => void;
  onRowMouseDown: (
    rowNum: number,
    startMove: boolean,
    shiftKey?: boolean,
    point?: { clientX?: number; clientY?: number }
  ) => void;
  onRowMouseEnter: (rowNum: number) => void;
  onStartRowResize: (rowNum: number, clientY: number) => void;
  onResetRowHeight: (rowNum: number) => void;
  onOpenRowMenu: (rowNum: number, clientX: number, clientY: number, viaTouch?: boolean) => void;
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
    onStartRowResize,
    onResetRowHeight,
    onOpenRowMenu,
  }: RowHeaderCellProps) => {
    const [hovered, setHovered] = useState(false);
    const [grabHover, setGrabHover] = useState(false);
    const [resizeHover, setResizeHover] = useState(false);
    const edgeClickRef = useRef<number>(0);
    const showCaret = Platform.OS === 'web' ? hovered || isPrimaryRow : isPrimaryRow;

    useEffect(() => {
      if (!isActive && grabHover) setGrabHover(false);
    }, [isActive, grabHover]);

    const webProps: any =
      Platform.OS === 'web'
        ? {
            onMouseMove: (e: any) => {
              if (!e?.currentTarget?.getBoundingClientRect) {
                if (grabHover) setGrabHover(false);
                if (resizeHover) setResizeHover(false);
                return;
              }
              const rect = e.currentTarget.getBoundingClientRect();
              const x = e.clientX - rect.left;
              const y = e.clientY - rect.top;
              const onResizeEdge = y >= rect.height - 5;
              if (onResizeEdge !== resizeHover) setResizeHover(onResizeEdge);
              const inCaretArea = showCaret && x >= rect.width - 18 && y >= 2 && y < rect.height - 5;
              const canGrab = isActive && !onResizeEdge && !inCaretArea;
              if (canGrab !== grabHover) setGrabHover(canGrab);
            },
            onMouseEnter: () => {
              setHovered(true);
              onRowMouseEnter(rowNum);
            },
            onMouseLeave: () => {
              setHovered(false);
              if (grabHover) setGrabHover(false);
              if (resizeHover) setResizeHover(false);
            },
            onMouseDown: (e: any) => {
              if (e?.button !== 0) return;
              if (e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents) return;
              if (e?.currentTarget?.getBoundingClientRect) {
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const onResizeEdge = y >= rect.height - 5;
                if (onResizeEdge) {
                  e?.preventDefault?.();
                  e?.stopPropagation?.();
                  const now = Date.now();
                  if (now - edgeClickRef.current < 320) {
                    edgeClickRef.current = 0;
                    onResetRowHeight(rowNum);
                    return;
                  }
                  edgeClickRef.current = now;
                  onStartRowResize(rowNum, e.clientY);
                  return;
                }
                const inCaretArea = showCaret && x >= rect.width - 18 && y >= 2 && y < rect.height - 5;
                if (isActive && !inCaretArea && !e?.shiftKey) {
                  e?.preventDefault?.();
                  onRowMouseDown(rowNum, true, false, { clientX: e?.clientX, clientY: e?.clientY });
                  return;
                }
              }
              onRowMouseDown(rowNum, false, Boolean(e?.shiftKey), {
                clientX: e?.clientX,
                clientY: e?.clientY,
              });
            },
            onContextMenu: (e: any) => {
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenRowMenu(rowNum, e?.clientX ?? 80, e?.clientY ?? 200, e?.button === 0);
            },
          }
        : {};

    return (
      <Pressable
        onPress={(e: any) => onPressRow(rowNum, Boolean(e?.nativeEvent?.shiftKey))}
        onLongPress={() => onOpenRowMenu(rowNum, 80, 200, true)}
        style={[
          styles.rowHeaderCell,
          {
            width,
            height,
            backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
            borderColor: palette.gridBorder,
          },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && resizeHover && ({ cursor: 'row-resize' } as any),
          Platform.OS === 'web' && !resizeHover && grabHover && ({ cursor: 'grab' } as any),
        ]}
        {...webProps}
      >
        {isActive && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              top: 0,
              bottom: 0,
              right: 0,
              width: 2,
              backgroundColor: palette.selectionBorder,
              zIndex: 10,
            }}
          />
        )}
        {isDropRowTarget && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              left: 0,
              right: 0,
              top: 0,
              height: 2.5,
              backgroundColor: palette.selectionBorder,
              zIndex: 12,
            }}
          />
        )}
        <Text
          numberOfLines={1}
          adjustsFontSizeToFit={Platform.OS !== 'web'}
          minimumFontScale={0.75}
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
            hitSlop={Platform.OS === 'web' ? { top: 5, bottom: 5, left: 4, right: 4 } : { top: 10, bottom: 10, left: 10, right: 10 }}
            style={[
              styles.rowCaretBtn,
              {
                zIndex: 25,
                backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                borderColor: palette.toolbarDivider,
              },
              Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
            ]}
          >
            <ChevronDownIcon color={palette.cellText} size={11} />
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
  sparklineValues?: number[];
  isMergedCovered?: boolean;
  isMergedAnchor?: boolean;
  readOnly: boolean;
  collaborators?: CollaboratorPresence[];
  isSelected: boolean;
  isMultiRange: boolean;
  isRangeCorner: boolean;
  isInRange: boolean;
  rangeEdgeMask: number;
  isDropTarget: boolean;
  isAutofillTarget: boolean;
  isEditing: boolean;
  editingText: string;
  stickyTextColor?: string | null;
  isCompact?: boolean;
  inlineInputRef?: React.RefObject<any>;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onCellMouseDown: (
    cellId: string,
    shiftKey: boolean,
    startMove: boolean,
    clickCount?: number,
    point?: { clientX?: number; clientY?: number }
  ) => void;
  onCellMouseEnter: (cellId: string) => void;
  onStartFillHandle: (
    cellId: string,
    point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
  ) => void;
  onCellTouchHoldStart: (
    cellId: string,
    point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
  ) => void;
  onOpenCellContextMenu: (cellId: string, clientX: number, clientY: number, viaTouch?: boolean) => void;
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
    sparklineValues,
    isMergedCovered,
    isMergedAnchor,
    readOnly,
    collaborators,
    isSelected,
    isMultiRange,
    isRangeCorner,
    isInRange,
    rangeEdgeMask,
    isDropTarget,
    isAutofillTarget,
    isEditing,
    editingText,
    stickyTextColor,
    isCompact = false,
    inlineInputRef,
    zoomScale,
    palette,
    onPressCell,
    onCellMouseDown,
    onCellMouseEnter,
    onStartFillHandle,
    onCellTouchHoldStart,
    onOpenCellContextMenu,
    onChangeInline,
    onInlineKeyAction,
    onBlurInline,
  }: GridCellProps) => {
    const [grabHover, setGrabHover] = useState(false);
    const touchDownPosRef = useRef<{ x: number; y: number; lx?: number; ly?: number } | null>(null);
    const touchMovedTooFarRef = useRef(false);
    const inlineComposingRef = useRef(false);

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
    const baseFontSize = cellFormat?.fontSize ?? 12;
    const scaledFontSize = Math.max(9, Math.round(baseFontSize * 1.3 * zoomScale));
    // Inline editor input: >=16px on compact web stops iOS Safari focus-zoom; native uses true scaled size so text fits cell height.
    const editorFontSize =
      Platform.OS === 'web' && isCompact ? Math.max(16, scaledFontSize) : scaledFontSize;

    const showRangeTint = isInRange && isMultiRange;
    const bgColor = cellFormat?.bgColor
      ? cellFormat.bgColor
      : showRangeTint
        ? palette.selectedRangeBg
        : palette.cellBg;

    const textColor = isErrorVal
      ? palette.errorText
      : cellFormat?.hyperlink && !isEditing
        ? palette.selectionBorder
        : cellFormat?.textColor
          ? cellFormat.textColor
          : isFormula
            ? palette.formulaText
            : palette.cellText;

    const editorTextColor =
      cellFormat?.textColor ||
      (isEditing && stickyTextColor ? stickyTextColor : null) ||
      palette.cellText;

    const decorationLine = [
      cellFormat?.strikethrough ? 'line-through' : null,
      cellFormat?.underline || cellFormat?.hyperlink ? 'underline' : null,
    ]
      .filter(Boolean)
      .join(' ') as any;

    const sparklineMax = sparklineValues && sparklineValues.length > 0
      ? Math.max(...sparklineValues.map((v) => Math.abs(v)), 0)
      : 0;

    const fmtBorderColor = cellFormat?.borderColor || palette.cellText;
    const hasExplicitSides =
      cellFormat?.borderTop !== undefined ||
      cellFormat?.borderBottom !== undefined ||
      cellFormat?.borderLeft !== undefined ||
      cellFormat?.borderRight !== undefined;
    const legacyBox =
      cellFormat?.border === 'all' || (cellFormat?.border === 'box' && !hasExplicitSides);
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
              // Touch-generated compatibility mouse events (firesTouchEvents):
              // let the Pressable touch path own taps (select, tap-again-to-edit,
              // long-press) instead of the mouse path suppressing it.
              const compatFromTouch =
                e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents;
              if (compatFromTouch) return;
              if (e?.button === 0) {
                e?.preventDefault?.();
                const startMove =
                  !readOnly &&
                  (isSelected || isInRange) &&
                  isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask);
                onCellMouseDown(cellId, Boolean(e?.shiftKey), startMove, e?.detail ?? 1, {
                  clientX: e?.clientX,
                  clientY: e?.clientY,
                });
              }
            },
            onMouseEnter: () => {
              onCellMouseEnter(cellId);
            },
            onContextMenu: (e: any) => {
              if (isEditing) return;
              e?.preventDefault?.();
              e?.stopPropagation?.();
              onOpenCellContextMenu(cellId, e?.clientX ?? 200, e?.clientY ?? 200, e?.button === 0);
            },
          }
        : {};

    return (
      <Pressable
        delayLongPress={300}
        onPress={(e: any) => {
          onPressCell(cellId, Boolean(e?.nativeEvent?.shiftKey));
        }}
        onPressIn={(e: any) => {
          touchMovedTooFarRef.current = false;
          const ne = e?.nativeEvent;
          if (ne && typeof ne.pageX === 'number' && typeof ne.pageY === 'number') {
            touchDownPosRef.current = {
              x: ne.pageX,
              y: ne.pageY,
              lx: typeof ne.locationX === 'number' ? ne.locationX : undefined,
              ly: typeof ne.locationY === 'number' ? ne.locationY : undefined,
            };
          } else {
            touchDownPosRef.current = null;
          }
        }}
        onTouchMove={(e: any) => {
          const origin = touchDownPosRef.current;
          const t = e?.nativeEvent?.touches?.[0] || e?.nativeEvent;
          if (origin && t && typeof t.pageX === 'number' && typeof t.pageY === 'number') {
            const dx = t.pageX - origin.x;
            const dy = t.pageY - origin.y;
            if (dx * dx + dy * dy > 36) {
              touchMovedTooFarRef.current = true;
            }
          }
        }}
        onLongPress={(e: any) => {
          if (!isEditing && !touchMovedTooFarRef.current) {
            const ne = e?.nativeEvent;
            const origin = touchDownPosRef.current;
            const pt =
              ne && typeof ne.pageX === 'number' && typeof ne.pageY === 'number'
                ? {
                    pageX: ne.pageX,
                    pageY: ne.pageY,
                    clientX: ne.clientX,
                    clientY: ne.clientY,
                    locationX: typeof ne.locationX === 'number' ? ne.locationX : origin?.lx,
                    locationY: typeof ne.locationY === 'number' ? ne.locationY : origin?.ly,
                  }
                : origin
                  ? { pageX: origin.x, pageY: origin.y, locationX: origin.lx, locationY: origin.ly }
                  : undefined;
            onCellTouchHoldStart(cellId, pt);
          }
        }}
        style={[
          styles.cell,
          {
            width,
            height,
            backgroundColor: bgColor,
            borderTopWidth: 0,
            borderLeftWidth: 0,
            borderBottomWidth: isMergedCovered ? 0 : 1,
            borderRightWidth: isMergedCovered ? 0 : 1,
            borderColor: palette.gridBorder,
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
          (isSelected || isInRange || isRangeCorner || isMergedAnchor || hasCustomBorder) && {
            overflow: 'visible',
          },
          isMergedAnchor && {
            zIndex: 18,
          },
          isMergedCovered && {
            backgroundColor: 'transparent',
            zIndex: 0,
          },
          (isDropTarget || isAutofillTarget) && {
            zIndex: 12,
          },
          !isSelected &&
            !isInRange &&
            collaborators &&
            collaborators.length > 0 && {
              zIndex: 14,
            },
          Platform.OS === 'web' && ({ outlineStyle: 'none', outlineWidth: 0 } as any),
          Platform.OS === 'web' && !isEditing && ({ userSelect: 'none' } as any),
          Platform.OS === 'web' && grabHover && !isEditing && ({ cursor: 'grab' } as any),
        ]}
        {...webCellEvents}
      >
        {!isMergedCovered &&
          renderCellEdgeBars(customTop, customBottom, customLeft, customRight, 1.5, fmtBorderColor, 16)}
        {!isMergedCovered &&
          renderCellEdgeBars(selTop, selBottom, selLeft, selRight, 2, palette.selectionBorder, 22)}
        {(isDropTarget || isAutofillTarget) && (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              top: 0,
              left: 0,
              right: -1,
              bottom: -1,
              borderWidth: 2,
              borderStyle: 'dashed',
              borderColor: isDropTarget ? palette.emeraldAccent : palette.selectionBorder,
              backgroundColor: palette.selectedRangeBg,
              zIndex: 12,
            }}
          />
        )}
        {!isSelected &&
          !isInRange &&
          collaborators &&
          collaborators.length > 0 && (
            <View
              pointerEvents="none"
              style={{
                position: 'absolute',
                top: 0,
                left: 0,
                right: -1,
                bottom: -1,
                borderWidth: 2,
                borderColor: collaborators[0].user.color || '#ec4899',
                zIndex: 14,
              }}
            />
          )}
        {showRangeTint && cellFormat?.bgColor && !isEditing ? (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              top: 0,
              right: 0,
              bottom: 0,
              left: 0,
              backgroundColor: palette.selectedRangeBg,
            }}
          />
        ) : null}
        {collaborators && collaborators.length > 0 && !isEditing ? (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              top: 0,
              right: 0,
              backgroundColor: collaborators[0].user.color || '#ec4899',
              paddingHorizontal: 4,
              paddingVertical: 1,
              borderBottomLeftRadius: 3,
              zIndex: 30,
              maxWidth: Math.max(24, width - 4),
              flexDirection: 'row',
              alignItems: 'center',
              gap: 3,
            }}
          >
            {collaborators[0].editingCell === cellId ? (
              <PencilIcon color="#ffffff" size={9} />
            ) : null}
            <Text
              numberOfLines={1}
              style={{ color: '#ffffff', fontSize: 9, fontWeight: '700' }}
            >
              {collaborators[0].user.name}
            </Text>
          </View>
        ) : null}
        {isEditing ? (
          <TextInput
            ref={inlineInputRef}
            autoFocus
            value={editingText}
            onChangeText={onChangeInline}
            blurOnSubmit={Platform.OS === 'web'}
            {...(Platform.OS === 'web'
              ? ({
                  onCompositionStart: () => {
                    inlineComposingRef.current = true;
                  },
                  onCompositionEnd: () => {
                    inlineComposingRef.current = false;
                  },
                } as any)
              : {})}
            onKeyPress={(e: any) => {
              const ne = e?.nativeEvent;
              if (inlineComposingRef.current || ne?.isComposing || ne?.keyCode === 229) return;
              const key = ne?.key;
              if (key === 'Enter' || key === 'Tab' || key === 'Escape') {
                e?.preventDefault?.();
                e?.stopPropagation?.();
                enterHandledRef.current = true;
                onInlineKeyAction(key, Boolean(ne?.shiftKey));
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
            multiline={Boolean(cellFormat?.wrapText)}
            returnKeyType="next"
            style={[
              styles.inlineInput,
              {
                color: editorTextColor,
                fontSize: editorFontSize,
                fontWeight: cellFormat?.bold ? '700' : '400',
                fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                fontFamily: cellFormat?.fontFamily,
                textDecorationLine: decorationLine || 'none',
                textAlign,
              },
              Platform.OS === 'android' && ({ textAlignVertical: 'center', includeFontPadding: false } as any),
              Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
            ]}
          />
        ) : displayText !== '' ? (
          <>
            {!isEditing && sparklineValues && sparklineValues.length > 0 && sparklineMax > 0 ? (
              <View
                pointerEvents="none"
                style={{
                  position: 'absolute',
                  left: 3,
                  right: 3,
                  bottom: 2,
                  height: Math.max(10, Math.round(height * 0.45)),
                  flexDirection: 'row',
                  alignItems: 'flex-end',
                  gap: 1,
                }}
              >
                {sparklineValues.map((v, idx) => (
                  <View
                    key={idx}
                    style={{
                      flex: 1,
                      height: `${Math.max(8, Math.round((Math.abs(v) / sparklineMax) * 100))}%`,
                      backgroundColor: textColor,
                      opacity: 0.45,
                      borderRadius: 1,
                    }}
                  />
                ))}
              </View>
            ) : null}
            <Text
              numberOfLines={cellFormat?.wrapText ? 0 : 1}
              style={[
                styles.cellText,
                {
                  color: textColor,
                  fontSize: scaledFontSize,
                  fontWeight: cellFormat?.bold ? '700' : '400',
                  fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                  fontFamily: cellFormat?.fontFamily,
                  textDecorationLine: decorationLine,
                  textAlign,
                },
              ]}
            >
              {displayText}
            </Text>
          </>
        ) : null}
        {!isEditing && cellFormat?.comment ? (
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              top: 0,
              right: 0,
              width: 0,
              height: 0,
              borderTopWidth: 7,
              borderLeftWidth: 7,
              borderTopColor: palette.selectionBorder,
              borderLeftColor: 'transparent',
              zIndex: 28,
            }}
          />
        ) : null}

        {isRangeCorner && !isEditing && !readOnly && (
          <Pressable
            hitSlop={{ top: 8, bottom: 8, left: 8, right: 8 }}
            onPressIn={(e: any) => {
              e?.stopPropagation?.();
              if (Platform.OS !== 'web') {
                onStartFillHandle(cellId, e?.nativeEvent);
              }
            }}
            {...(Platform.OS === 'web'
              ? ({
                  onMouseDown: (e: any) => {
                    if (e?.button === 0) {
                      e?.preventDefault?.();
                      e?.stopPropagation?.();
                      onStartFillHandle(cellId, { clientX: e.clientX, clientY: e.clientY });
                    }
                  },
                } as any)
              : {})}
            style={[
              styles.fillHandle,
              {
                backgroundColor: palette.selectionBorder,
                borderColor: palette.cellBg,
              },
              Platform.OS === 'web' && ({ cursor: 'crosshair' } as any),
            ]}
          />
        )}
      </Pressable>
    );
  }
);

GridCell.displayName = 'GridCell';

// --- Memoized 2D-Virtualized Grid Row ---

type MergedCellMeta = { covered: boolean; anchor: boolean; spanW: number; spanH: number };
type ConditionalBoundEntry = { rule: ConditionalFormatRule; bounds: RangeBounds | null };
const EMPTY_MERGED_INFO_MAP = new Map<string, MergedCellMeta>();
const EMPTY_CONDITIONAL_BOUNDS: ConditionalBoundEntry[] = [];

interface GridRowProps {
  rowNum: number;
  visibleColStart: number;
  visibleColEnd: number;
  colLetters: string[];
  colWidths: number[];
  showFormulas?: boolean;
  conditionalBounds: ConditionalBoundEntry[];
  mergedInfoByCell: Map<string, MergedCellMeta>;
  isCompact?: boolean;
  leftSpacerWidth: number;
  cellHeight: number;
  data: CellGrid;
  computedValues: Record<string, string>;
  formats: CellFormatMap;
  selectedCol: number;
  isMultiRange: boolean;
  rangeCornerCol: number;
  editingCol: number;
  editingText: string;
  stickyTextColor?: string | null;
  inlineInputRef?: React.RefObject<any>;
  readOnly: boolean;
  collaboratorsByCell: Record<string, CollaboratorPresence[]>;
  rangeMinCol: number;
  rangeMaxCol: number;
  rangeRowEdgeMask: number;
  dropMinCol: number;
  dropMaxCol: number;
  autofillMinCol: number;
  autofillMaxCol: number;
  zoomScale: number;
  palette: PaletteTheme;
  onPressCell: (cellId: string, shiftKey: boolean) => void;
  onCellMouseDown: (
    cellId: string,
    shiftKey: boolean,
    startMove: boolean,
    clickCount?: number,
    point?: { clientX?: number; clientY?: number }
  ) => void;
  onCellMouseEnter: (cellId: string) => void;
  onStartFillHandle: (
    cellId: string,
    point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
  ) => void;
  onCellTouchHoldStart: (
    cellId: string,
    point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
  ) => void;
  onOpenCellContextMenu: (cellId: string, clientX: number, clientY: number, viaTouch?: boolean) => void;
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
    colWidths,
    showFormulas,
    conditionalBounds,
    mergedInfoByCell,
    isCompact = false,
    leftSpacerWidth,
    cellHeight,
    data,
    computedValues,
    formats,
    selectedCol,
    isMultiRange,
    rangeCornerCol,
    editingCol,
    editingText,
    stickyTextColor,
    inlineInputRef,
    readOnly,
    collaboratorsByCell,
    rangeMinCol,
    rangeMaxCol,
    rangeRowEdgeMask,
    dropMinCol,
    dropMaxCol,
    autofillMinCol,
    autofillMaxCol,
    zoomScale,
    palette,
    onPressCell,
    onCellMouseDown,
    onCellMouseEnter,
    onStartFillHandle,
    onCellTouchHoldStart,
    onOpenCellContextMenu,
    onChangeInline,
    onInlineKeyAction,
    onBlurInline,
  }: GridRowProps) => {
    const rowInRange = rangeMinCol !== -1;

    const slicedCols = colLetters.slice(visibleColStart, visibleColEnd + 1);

    return (
      <View style={[styles.row, { height: cellHeight }]}>
        {leftSpacerWidth > 0 && <View style={{ width: leftSpacerWidth, height: cellHeight }} />}
        {slicedCols.map((col, offsetIdx) => {
          const colIdx = visibleColStart + offsetIdx;
          const colW = colWidths[colIdx] ?? 108;
          const cellId = `${col}${rowNum}`;
          const rawVal = data[cellId] || '';
          const compVal = computedValues[cellId] ?? rawVal;
          const baseFmt = formats[cellId];
          let fmt = baseFmt;
          if (conditionalBounds.length > 0 && !showFormulas) {
            for (const { rule, bounds: rb } of conditionalBounds) {
              if (!rb || !isCellInBounds(cellId, rb)) continue;
              let dupCount: number | undefined;
              if (rule.operator === 'duplicate') {
                dupCount = 0;
                const targetVal = compVal;
                for (let c = rb.minCol; c <= rb.maxCol; c++) {
                  for (let r = rb.minRow; r <= rb.maxRow; r++) {
                    const cid = `${colIndexToLetter(c)}${r}`;
                    if ((computedValues[cid] ?? data[cid] ?? '') === targetVal && targetVal !== '')
                      dupCount++;
                  }
                }
              }
              if (matchesConditionalRule(rule, compVal, dupCount)) {
                fmt = {
                  ...(fmt || {}),
                  bgColor: rule.bgColor ?? fmt?.bgColor,
                  textColor: rule.textColor ?? fmt?.textColor,
                  bold: rule.bold ?? fmt?.bold,
                };
              }
            }
          }
          const mergedInfo = mergedInfoByCell.get(cellId);
          const displayText = mergedInfo?.covered
            ? ''
            : showFormulas
              ? rawVal
              : compVal
                ? formatDisplayValue(compVal, fmt)
                : '';
          let sparklineVals: number[] | undefined;
          if (baseFmt?.sparkline && !mergedInfo?.covered) {
            const sb = parseRangeLabel(baseFmt.sparkline);
            if (sb) {
              sparklineVals = [];
              for (let c = sb.minCol; c <= sb.maxCol; c++) {
                for (let r = sb.minRow; r <= sb.maxRow; r++) {
                  const cid = `${colIndexToLetter(c)}${r}`;
                  const n = parseSpreadsheetNumber(computedValues[cid] ?? data[cid] ?? '');
                  sparklineVals.push(n ?? 0);
                }
              }
            }
          }

          const isSelected = selectedCol === colIdx;
          const isEditing = editingCol === colIdx;
          const isInRange = rowInRange && colIdx >= rangeMinCol && colIdx <= rangeMaxCol;
          const isDropTarget = dropMinCol !== -1 && colIdx >= dropMinCol && colIdx <= dropMaxCol;
          const isAutofillTarget =
            autofillMinCol !== -1 && colIdx >= autofillMinCol && colIdx <= autofillMaxCol;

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
              width={mergedInfo?.anchor ? mergedInfo.spanW : colW}
              height={mergedInfo?.anchor ? mergedInfo.spanH : cellHeight}
              displayText={displayText}
              rawText={rawVal}
              cellFormat={fmt}
              sparklineValues={sparklineVals}
              isMergedCovered={mergedInfo?.covered}
              isMergedAnchor={mergedInfo?.anchor}
              readOnly={readOnly}
              collaborators={collaboratorsByCell[cellId]}
              isSelected={isSelected}
              isMultiRange={isMultiRange}
              isRangeCorner={rangeCornerCol === colIdx}
              isInRange={isInRange}
              rangeEdgeMask={rangeEdgeMask}
              isDropTarget={isDropTarget}
              isAutofillTarget={isAutofillTarget}
              isEditing={isEditing}
              editingText={isEditing ? editingText : ''}
              stickyTextColor={isEditing ? stickyTextColor : null}
              isCompact={isCompact}
              inlineInputRef={isEditing ? inlineInputRef : undefined}
              zoomScale={zoomScale}
              palette={palette}
              onPressCell={onPressCell}
              onCellMouseDown={onCellMouseDown}
              onCellMouseEnter={onCellMouseEnter}
              onStartFillHandle={onStartFillHandle}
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

const snapLayoutPx = (v: number) =>
  Platform.OS === 'web' ? Math.round(v) : PixelRatio.roundToNearestPixel(v);

function findFirstGe(arr: number[], target: number): number {
  let lo = 0;
  let hi = arr.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (arr[mid] < target) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function findLastLe(arr: number[], target: number): number {
  let lo = 0;
  let hi = arr.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (arr[mid] <= target) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}

export interface NameBoxFieldHandle {
  setDragLabel: (label: string | null) => void;
}

interface NameBoxFieldProps {
  selectionLabel: string;
  isFocused: boolean;
  isCompact: boolean;
  palette: PaletteTheme;
  onFocusChange: (focused: boolean) => void;
  onSubmitAddress: (raw: string) => void;
}

/**
 * Isolated Name Box input so drag-selection label updates re-render only this
 * tiny field instead of the full spreadsheet component.
 */
const NameBoxField = memo(
  forwardRef<NameBoxFieldHandle, NameBoxFieldProps>(
    ({ selectionLabel, isFocused, isCompact, palette, onFocusChange, onSubmitAddress }, ref) => {
      const [draftText, setDraftText] = useState<string>(selectionLabel);
      const [dragLabel, setDragLabel] = useState<string | null>(null);

      useImperativeHandle(
        ref,
        () => ({
          setDragLabel: (next: string | null) => {
            setDragLabel((prev) => (prev === next ? prev : next));
          },
        }),
        []
      );

      const displayValue = isFocused ? draftText : (dragLabel ?? selectionLabel);
      const charCount = displayValue?.length || 2;

      return (
        <View
          style={[
            styles.nameBoxContainer,
            {
              backgroundColor: 'transparent',
              borderRightColor: palette.toolbarDivider,
            },
            isCompact && {
              width: Math.max(
                isFocused ? 76 : 58,
                Math.min(112, charCount * (Platform.OS === 'web' ? 10 : 8.5) + 16)
              ),
              height: 24,
            },
          ]}
        >
          <TextInput
            value={displayValue}
            onChangeText={setDraftText}
            onFocus={() => {
              setDraftText(dragLabel ?? selectionLabel);
              onFocusChange(true);
            }}
            onBlur={() => onSubmitAddress(draftText)}
            onSubmitEditing={() => onSubmitAddress(draftText)}
            autoCapitalize="characters"
            autoCorrect={false}
            style={[
              styles.nameBoxInput,
              { color: palette.cellText },
              // 16px on compact web stops iOS Safari focus-zoom (inputs <16px zoom)
              isCompact && Platform.OS === 'web' && { fontSize: 16 },
              Platform.OS === 'android' &&
                ({ textAlignVertical: 'center', includeFontPadding: false } as any),
              Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
            ]}
          />
        </View>
      );
    }
  )
);

NameBoxField.displayName = 'NameBoxField';

interface DragPreviewState {
  mode: 'cell' | 'autofill' | 'row' | 'col';
  anchorCol: number;
  anchorRow: number;
  focusCol: number;
  focusRow: number;
  autofillBounds?: RangeBounds | null;
  pillText?: string | null;
}

interface DragSelectionOverlayHandle {
  setPreview: (next: DragPreviewState | null, sx?: number, sy?: number) => void;
  syncScroll: (sx: number, sy: number) => void;
}

interface DragSelectionOverlayProps {
  colOffsets: number[];
  rowOffsets: number[];
  displayedRowNums: number[];
  displayedOffsets: number[];
  freezeCount: number;
  frozenTotalHeight: number;
  headerWidth: number;
  colHeaderHeight: number;
  gridWidth: number;
  gridHeight: number;
  palette: PaletteTheme;
  accentColor: string;
}

/**
 * Hardware-clipped overlay that renders live drag selection, header highlights,
 * autofill previews, and selection badge at 60fps with zero grid row re-renders.
 */
const DragSelectionOverlay = memo(
  forwardRef<DragSelectionOverlayHandle, DragSelectionOverlayProps>(
    (
      {
        colOffsets,
        rowOffsets,
        displayedRowNums,
        displayedOffsets,
        freezeCount,
        frozenTotalHeight,
        headerWidth,
        colHeaderHeight,
        gridWidth,
        gridHeight,
        palette,
        accentColor,
      },
      ref
    ) => {
      const [preview, setPreviewState] = useState<DragPreviewState | null>(null);
      const [scrollPos, setScrollPos] = useState<{ sx: number; sy: number }>({ sx: 0, sy: 0 });
      const activeRef = useRef(false);

      useImperativeHandle(
        ref,
        () => ({
          setPreview: (next, sx, sy) => {
            activeRef.current = next !== null;
            setPreviewState(next);
            if (typeof sx === 'number' && typeof sy === 'number') {
              setScrollPos((prev) => (prev.sx === sx && prev.sy === sy ? prev : { sx, sy }));
            }
          },
          syncScroll: (sx, sy) => {
            if (!activeRef.current) return;
            setScrollPos((prev) =>
              Math.abs(prev.sx - sx) < 0.5 && Math.abs(prev.sy - sy) < 0.5 ? prev : { sx, sy }
            );
          },
        }),
        []
      );

      if (!preview) return null;

      const bodyHeight = Math.max(0, gridHeight - colHeaderHeight);
      const minCol = Math.min(preview.anchorCol, preview.focusCol);
      const maxCol = Math.max(preview.anchorCol, preview.focusCol);
      const minRow = Math.min(preview.anchorRow, preview.focusRow);
      const maxRow = Math.max(preview.anchorRow, preview.focusRow);

      const x0 = colOffsets[minCol] ?? 0;
      const x1 = colOffsets[maxCol + 1] ?? x0;
      const relLeft = snapLayoutPx(x0 - scrollPos.sx);
      const boxW = Math.max(2, snapLayoutPx(x1 - x0));

      const computeVertSpan = (rMin: number, rMax: number) => {
        const spansFrozenTop = rMin <= freezeCount && freezeCount > 0;
        const spansFrozenOnly = rMax <= freezeCount && freezeCount > 0;

        if (spansFrozenOnly) {
          const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
          const b = snapLayoutPx(rowOffsets[rMax] ?? t);
          return {
            clipTop: colHeaderHeight,
            clipHeight: frozenTotalHeight,
            relTop: t,
            boxH: Math.max(2, b - t),
          };
        }

        const iMin = findFirstGe(displayedRowNums, Math.max(rMin, freezeCount + 1));
        const iMax = findLastLe(displayedRowNums, rMax);
        if (iMin >= displayedRowNums.length || iMax < iMin) {
          if (!spansFrozenTop) return null;
          const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
          const b = snapLayoutPx(frozenTotalHeight);
          return {
            clipTop: colHeaderHeight,
            clipHeight: bodyHeight,
            relTop: t,
            boxH: Math.max(2, b - t),
          };
        }

        const scrollBottomPx = frozenTotalHeight + displayedOffsets[iMax + 1] - scrollPos.sy;
        if (spansFrozenTop) {
          const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
          const b = snapLayoutPx(Math.max(frozenTotalHeight, scrollBottomPx));
          return {
            clipTop: colHeaderHeight,
            clipHeight: bodyHeight,
            relTop: t,
            boxH: Math.max(2, b - t),
          };
        }

        const scrollTopPx = displayedOffsets[iMin] - scrollPos.sy;
        const scrollBotRel = displayedOffsets[iMax + 1] - scrollPos.sy;
        return {
          clipTop: colHeaderHeight + frozenTotalHeight,
          clipHeight: Math.max(0, bodyHeight - frozenTotalHeight),
          relTop: snapLayoutPx(scrollTopPx),
          boxH: Math.max(2, snapLayoutPx(scrollBotRel - scrollTopPx)),
        };
      };

      const vSpan = computeVertSpan(minRow, maxRow);
      const afBounds = preview.mode === 'autofill' ? preview.autofillBounds : null;
      const afSpan = afBounds ? computeVertSpan(afBounds.minRow, afBounds.maxRow) : null;
      const afX0 = afBounds ? (colOffsets[afBounds.minCol] ?? 0) : 0;
      const afX1 = afBounds ? (colOffsets[afBounds.maxCol + 1] ?? afX0) : 0;
      const afRelLeft = snapLayoutPx(afX0 - scrollPos.sx);
      const afBoxW = Math.max(2, snapLayoutPx(afX1 - afX0));

      return (
        <View
          pointerEvents="none"
          style={{ position: 'absolute', top: 0, right: 0, bottom: 0, left: 0, zIndex: 42 }}
        >
          {/* Column Header highlight strip */}
          <View
            pointerEvents="none"
            style={{
              position: 'absolute',
              left: headerWidth,
              top: 0,
              width: gridWidth,
              height: colHeaderHeight,
              overflow: 'hidden',
            }}
          >
            <View
              style={{
                position: 'absolute',
                left: relLeft,
                top: 0,
                width: boxW,
                height: colHeaderHeight,
                backgroundColor: palette.selectedRangeBg,
                borderBottomWidth: 2,
                borderBottomColor: palette.selectionBorder,
              }}
            />
          </View>

          {/* Row Header highlight strip */}
          {vSpan && vSpan.clipHeight > 0 && (
            <View
              pointerEvents="none"
              style={{
                position: 'absolute',
                left: 0,
                top: vSpan.clipTop,
                width: headerWidth,
                height: vSpan.clipHeight,
                overflow: 'hidden',
              }}
            >
              <View
                style={{
                  position: 'absolute',
                  left: 0,
                  top: vSpan.relTop,
                  width: headerWidth,
                  height: vSpan.boxH,
                  backgroundColor: palette.selectedRangeBg,
                  borderRightWidth: 2,
                  borderRightColor: palette.selectionBorder,
                }}
              />
            </View>
          )}

          {/* Selection box clipped to the grid body */}
          {vSpan && vSpan.clipHeight > 0 && (
            <View
              pointerEvents="none"
              style={{
                position: 'absolute',
                left: headerWidth,
                top: vSpan.clipTop,
                width: gridWidth,
                height: vSpan.clipHeight,
                overflow: 'hidden',
              }}
            >
              <View
                style={{
                  position: 'absolute',
                  left: relLeft,
                  top: vSpan.relTop,
                  width: boxW,
                  height: vSpan.boxH,
                  backgroundColor: palette.selectedRangeBg,
                  borderWidth: 2,
                  borderStyle: 'solid',
                  borderColor: palette.selectionBorder,
                }}
              />
              {preview.mode !== 'autofill' && (
                <View
                  style={{
                    position: 'absolute',
                    left: relLeft + boxW - 5,
                    top: vSpan.relTop + vSpan.boxH - 5,
                    width: 9,
                    height: 9,
                    borderRadius: 2,
                    backgroundColor: palette.selectionBorder,
                    borderWidth: 1.5,
                    borderColor: palette.cellBg,
                  }}
                />
              )}
            </View>
          )}

          {/* Autofill target dashed preview */}
          {afSpan && afSpan.clipHeight > 0 && (
            <View
              pointerEvents="none"
              style={{
                position: 'absolute',
                left: headerWidth,
                top: afSpan.clipTop,
                width: gridWidth,
                height: afSpan.clipHeight,
                overflow: 'hidden',
              }}
            >
              <View
                style={{
                  position: 'absolute',
                  left: afRelLeft,
                  top: afSpan.relTop,
                  width: afBoxW,
                  height: afSpan.boxH,
                  backgroundColor: palette.selectedRangeBg,
                  borderWidth: 2,
                  borderStyle: 'dashed',
                  borderColor: palette.selectionBorder,
                }}
              />
            </View>
          )}

          {/* Floating badge while dragging */}
          {!!preview.pillText && (
            <View
              pointerEvents="none"
              style={[
                styles.touchSelectingPill,
                { backgroundColor: palette.toolbarActiveBg, borderColor: accentColor },
              ]}
            >
              <Text style={[styles.touchSelectingPillText, { color: palette.toolbarActiveText }]}>
                {preview.pillText}
              </Text>
            </View>
          )}
        </View>
      );
    }
  )
);

DragSelectionOverlay.displayName = 'DragSelectionOverlay';

// --- Main Spreadsheet Component ---

export const BahiSpreadsheet = forwardRef<BahiSpreadsheetRef, BahiSpreadsheetProps>(
  (
    {
      rows = 50,
      columns = 26,
      initialData = {},
      initialSheets,
      initialDefinedNames,
      onChange,
      onSheetsChange,
      onSelectCell,
      onThemeChange,
      onExport,
      onExportFile,
      onPickImportFile,
      onImport,
      enableFormulas = true,
      accentColor,
      cellWidth = 108,
      cellHeight = 32,
      headerWidth = 52,
      showToolbar = true,
      showFormulaBar = true,
      showSheetTabs = true,
      showThemeToggle = true,
      showToolbarToggle = true,
      initialToolbarHidden = false,
      onToolbarHiddenChange,
      persistKey = 'rn-bahi-workbook-v1',
      storageAdapter,
      enableMultiTabSync = true,
      user,
      collaborators,
      onPresenceChange,
      onOperation,
      style,
      bottomInset,
      readOnly = false,
      theme,
      isDark,
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const { width: windowWidth, height: windowHeight } = useWindowDimensions();
    const isCompact = Platform.OS !== 'web' || windowWidth < 680;
    const initialThemeProp: ThemeMode = isDark || theme === 'dark' ? 'dark' : 'light';
    const defaultColCount = Array.isArray(columns) ? columns.length : Math.max(1, columns);

    // Initialize workbook from persisted store -> initialSheets -> initialData
    const buildFallbackWorkbook = useCallback((): PersistedWorkbook => {
      if (initialSheets && initialSheets.length > 0) {
        return {
          sheets: initialSheets.map((s) => ({
            ...s,
            data: { ...(s.data || {}) },
            formats: { ...(s.formats || {}) },
            rowCount: s.rowCount ?? rows,
            colCount: s.colCount ?? defaultColCount,
            selectedCell: s.selectedCell || 'A1',
          })),
          activeSheetId: initialSheets[0].id,
          zoom: 90,
          themeMode: initialThemeProp,
        };
      }
      const firstSheet: SheetData = {
        id: 'sheet-1',
        name: 'Sheet1',
        data: { ...(initialData || {}) },
        formats: {},
        rowCount: rows,
        colCount: defaultColCount,
        selectedCell: 'A1',
      };
      return {
        sheets: [firstSheet],
        activeSheetId: firstSheet.id,
        zoom: 90,
        themeMode: initialThemeProp,
      };
    }, [initialSheets, initialData, rows, defaultColCount, initialThemeProp]);

    const initialWorkbook = useMemo(() => {
      const persisted = loadWorkbook(persistKey, storageAdapter);
      if (persisted && persisted.sheets.length > 0) {
        const hasActive = persisted.sheets.some((s) => s.id === persisted.activeSheetId);
        return {
          ...persisted,
          // 75% was a shipped default (not a user choice); migrate it to the current 90% default.
          zoom: persisted.zoom === 75 ? 90 : persisted.zoom,
          activeSheetId: hasActive ? persisted.activeSheetId : persisted.sheets[0].id,
        };
      }
      return buildFallbackWorkbook();
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    const [sheets, setSheets] = useState<SheetData[]>(initialWorkbook.sheets);
    const [activeSheetId, setActiveSheetId] = useState<string>(initialWorkbook.activeSheetId);
    const [zoom, setZoom] = useState<number>(initialWorkbook.zoom || 90);
    const [themeMode, setThemeMode] = useState<ThemeMode>(
      initialWorkbook.themeMode || initialThemeProp
    );
    const [tabPresences, setTabPresences] = useState<Record<string, CollaboratorPresence>>({});
    const [autofillPreviewBounds, setAutofillPreviewBounds] = useState<RangeBounds | null>(null);
    const [namedRanges, setNamedRanges] = useState<Record<string, string>>(() => ({
      ...(initialDefinedNames || {}),
      ...(initialWorkbook.namedRanges || {}),
    }));
    const namedRangesRef = useRef<Record<string, string>>(namedRanges);
    useEffect(() => {
      namedRangesRef.current = namedRanges;
    }, [namedRanges]);

    // --- Compact tools state (icon toolbar + one shared modal) ---
    const [toolbarHidden, setToolbarHidden] = useState<boolean>(!!initialToolbarHidden);
    const [showFormulas, setShowFormulas] = useState<boolean>(false);
    const [formulaCategory, setFormulaCategory] = useState<string>('All');
    const [painterFormat, setPainterFormat] = useState<CellFormat | null>(null);
    const painterFormatRef = useRef<CellFormat | null>(null);
    const [toolModal, setToolModal] = useState<
      | 'find'
      | 'filter'
      | 'freeze'
      | 'conditional'
      | 'validation'
      | 'note'
      | 'named'
      | 'chart'
      | 'protect'
      | 'font'
      | null
    >(null);
    const [findText, setFindText] = useState('');
    const [replaceText, setReplaceText] = useState('');
    const [filterModalText, setFilterModalText] = useState('');
    const [condOperator, setCondOperator] = useState<ConditionalFormatRule['operator']>('gt');
    const [condValue, setCondValue] = useState('');
    const [condValue2, setCondValue2] = useState('');
    const [condColor, setCondColor] = useState('#dcfce7');
    const [valType, setValType] = useState<CellValidation['type']>('list');
    const [valOptions, setValOptions] = useState('');
    const [valMin, setValMin] = useState('');
    const [valMax, setValMax] = useState('');
    const [noteText, setNoteText] = useState('');
    const [linkText, setLinkText] = useState('');
    const [namedName, setNamedName] = useState('');
    const [namedRefText, setNamedRefText] = useState('');
    const [chartType, setChartType] = useState<'bar' | 'line'>('bar');
    const [chartSelectionLabel, setChartSelectionLabel] = useState('');
    const [toolError, setToolError] = useState('');

    const instanceIdRef = useRef<string>(
      `bahi-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`
    );
    const localPresenceTabIdRef = useRef<string>(`${getLocalTabId()}:${instanceIdRef.current}`);
    const sheetsRef = useRef<SheetData[]>(initialWorkbook.sheets);
    const activeSheetIdRef = useRef<string>(initialWorkbook.activeSheetId);
    const zoomRef = useRef<number>(initialWorkbook.zoom || 90);
    zoomRef.current = zoom;
    const themeModeRef = useRef<ThemeMode>(initialWorkbook.themeMode || initialThemeProp);
    themeModeRef.current = themeMode;
    const hasLocalEditRef = useRef<boolean>(false);
    const pendingSaveRef = useRef<boolean>(false);
    const applyingRemoteRef = useRef<boolean>(false);
    const instanceFocusedRef = useRef<boolean>(false);
    const isComposingRef = useRef<boolean>(false);
    const onChangeRef = useRef(onChange);
    onChangeRef.current = onChange;
    const onSheetsChangeRef = useRef(onSheetsChange);
    onSheetsChangeRef.current = onSheetsChange;
    const onOperationRef = useRef(onOperation);
    onOperationRef.current = onOperation;
    const onPresenceChangeRef = useRef(onPresenceChange);
    onPresenceChangeRef.current = onPresenceChange;
    const readOnlyRef = useRef(readOnly);
    readOnlyRef.current = readOnly;
    const prevPersistSigRef = useRef<string | null | undefined>(persistKey);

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
    const undoMapRef = useRef<Record<string, HistorySnapshot[]>>({});
    const redoMapRef = useRef<Record<string, HistorySnapshot[]>>({});
    const editingCellRef = useRef<string | null>(null);
    const formulaPointRef = useRef<{
      originSheetId: string;
      originSheetName: string;
      targetCellId: string;
      baseFormula: string;
      viaFormulaBar: boolean;
      lastInsertedLen: number;
    } | null>(null);

    // Local editing draft state
    const [editingCell, setEditingCell] = useState<string | null>(null);
    const [inlineText, setInlineText] = useState<string>('');
    const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
    const nameBoxRef = useRef<NameBoxFieldHandle>(null);
    const dragOverlayRef = useRef<DragSelectionOverlayHandle>(null);
    const [isDragOverlayActive, setIsDragOverlayActive] = useState<boolean>(false);
    const [isNameBoxFocused, setIsNameBoxFocused] = useState<boolean>(false);
    const [isFormulaBarFocused, setIsFormulaBarFocused] = useState<boolean>(false);
    const [stickyTextColor, setStickyTextColor] = useState<string | null>(null);
    const stickyTextColorRef = useRef<string | null>(null);
    const [keyboardHeight, setKeyboardHeight] = useState<number>(0);
    const [containerBottom, setContainerBottom] = useState<number | null>(null);

    // Vicharhub-style collapsible Formulas Help banner & quick row adder
    const [showFormulasHelp, setShowFormulasHelp] = useState<boolean>(false);
    const [hoveredFormulaName, setHoveredFormulaName] = useState<string | null>(null);
    const [formulaSearch, setFormulaSearch] = useState<string>('');
    const filteredFormulaCatalog = useMemo(() => {
      const q = formulaSearch.trim().toLowerCase();
      return FORMULA_CATALOG.filter((item) => {
        if (formulaCategory !== 'All' && getFormulaCategory(item.name) !== formulaCategory) {
          return false;
        }
        if (!q) return true;
        return (
          item.name.toLowerCase().includes(q) ||
          item.signature.toLowerCase().includes(q) ||
          item.description.toLowerCase().includes(q) ||
          getFormulaCategory(item.name).toLowerCase().includes(q)
        );
      });
    }, [formulaSearch, formulaCategory]);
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
      | 'exportMenu'
      | 'formatMenu'
      | 'insertMenu'
      | 'dataMenu'
      | 'utilsMenu'
      | 'importModal'
      | 'colStats'
      | 'resizeModal'
      | 'toolFind'
      | 'toolFilter'
      | 'toolFreeze'
      | 'toolConditional'
      | 'toolValidation'
      | 'toolNote'
      | 'toolNamed'
      | 'toolChart'
      | 'toolProtect'
      | 'toolFont'
    >('none');
    const [selectedBorderColor, setSelectedBorderColor] = useState<string | null>(null);
    const [csvExportText, setCsvExportText] = useState<string>('');
    const [exportPreviewMeta, setExportPreviewMeta] = useState<{
      title: string;
      filename: string;
      mime: string;
    }>({ title: 'CSV Export', filename: 'Sheet.csv', mime: 'text/csv;charset=utf-8;' });
    const [exportCopyFeedback, setExportCopyFeedback] = useState<boolean>(false);
    const [stagedImportFile, setStagedImportFile] = useState<{
      name: string;
      data: string | ArrayBuffer | Uint8Array;
      isBinary: boolean;
      isDelimited: boolean;
      detectedFormat: ImportFormat;
      sheetCount: number;
      rowCount: number;
      colCount: number;
      cellCount: number;
    } | null>(null);
    const [importTargetMode, setImportTargetMode] = useState<ImportTargetMode>('replace-workbook');
    const [importSeparatorMode, setImportSeparatorMode] = useState<SeparatorMode>('auto');
    const [importCustomSeparator, setImportCustomSeparator] = useState<string>('|');
    const [importConvertText, setImportConvertText] = useState<boolean>(true);
    const [importOpenMenu, setImportOpenMenu] = useState<'none' | 'location' | 'separator'>('none');
    const [importError, setImportError] = useState<string | null>(null);
    const [colStats, setColStats] = useState<ColumnStats | null>(null);
    const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
    const [tooltip, setTooltip] = useState<TooltipState | null>(null);
    const [tooltipWidth, setTooltipWidth] = useState<number | null>(null);
    const [dropPreviewBounds, setDropPreviewBounds] = useState<RangeBounds | null>(null);
    const [dropRowTarget, setDropRowTarget] = useState<number | null>(null);
    const [dropColTarget, setDropColTarget] = useState<number | null>(null);
    const [resizeGuide, setResizeGuide] = useState<{
      kind: 'col' | 'row';
      pos: number;
      sizePx: number;
    } | null>(null);
    const [resizeModalState, setResizeModalState] = useState<{
      kind: 'col' | 'row';
      indices: number[];
      title: string;
      defaultPx: number;
      valueText: string;
    } | null>(null);
    const [menuSheetId, setMenuSheetId] = useState<string | null>(null);
    const [popoverAnchor, setPopoverAnchor] = useState<{
      x: number;
      y: number;
      placement: 'above' | 'below';
    } | null>(null);
    const [showSheetColorPicker, setShowSheetColorPicker] = useState<boolean>(false);
    const [menuFocusIdx, setMenuFocusIdx] = useState<number>(-1);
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
    const colWindowRef = useRef(colWindow);
    colWindowRef.current = colWindow;
    const [rowWindow, setRowWindow] = useState<{ start: number; end: number }>({
      start: 0,
      end: Math.min(rows - 1, 36),
    });
    const rowWindowRef = useRef(rowWindow);
    rowWindowRef.current = rowWindow;

    // Refs
    const containerRef = useRef<any>(null);
    const flatListRef = useRef<FlatList<number>>(null);
    const rowHeaderScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const horizontalScrollRef = useRef<React.ComponentRef<typeof ScrollView>>(null);
    const formulaInputRef = useRef<React.ComponentRef<typeof TextInput>>(null);
    const inlineInputRef = useRef<React.ComponentRef<typeof TextInput>>(null);
    const isFormulaBarFocusedRef = useRef<boolean>(false);
    const activePopoverRef = useRef(activePopover);
    activePopoverRef.current = activePopover;
    const toolModalRef = useRef(toolModal);
    toolModalRef.current = toolModal;
    const contextMenuRef = useRef(contextMenu);
    contextMenuRef.current = contextMenu;
    const suppressBlurExitRef = useRef<boolean>(false);
    const pendingEditRestoreRef = useRef<null | { kind: 'inline' | 'formula'; cellId: string }>(null);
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
    const colDragAnchorRef = useRef<number | null>(null);
    const touchSelectingRef = useRef<boolean>(false);
    const sheetLongPressAtRef = useRef<number>(0);
    const menuOpenedAtRef = useRef<number>(0);
    const menuOpenedViaTouchRef = useRef<boolean>(false);
    const lastMenuCellIdRef = useRef<string | null>(null);
    const touchAnchorRef = useRef<string | null>(null);
    const touchHoldPointRef = useRef<{ x: number; y: number } | null>(null);
    const touchDragMovedRef = useRef<boolean>(false);
    const gridRightPaneRef = useRef<any>(null);
    const gridPaneOriginRef = useRef<{ x: number; y: number }>({ x: 0, y: 0 });
    const dragOverlayActiveRef = useRef<boolean>(false);
    const activeSelectionDragRef = useRef<
      | null
      | {
          kind: 'cell';
          anchorCol: number;
          anchorRow: number;
          anchorId: string;
          focusCol: number;
          focusRow: number;
          focusId: string;
          moved: boolean;
          formulaMode: boolean;
        }
      | { kind: 'row'; anchorRow: number; focusRow: number; moved: boolean }
      | { kind: 'col'; anchorCol: number; focusCol: number; moved: boolean }
    >(null);
    const dragPointerRef = useRef<{ px: number; py: number } | null>(null);
    const dragStartPointerRef = useRef<{ px: number; py: number } | null>(null);
    const dragMoveRafRef = useRef<number | null>(null);
    const autoScrollRafRef = useRef<number | null>(null);
    const autoScrollLastTsRef = useRef<number>(0);
    const handleWebKeyDownRef = useRef<(e: any) => void>(() => {});
    const moveDragRef = useRef<
      | null
      | { kind: 'cell'; grabOffsetCol: number; grabOffsetRow: number; sourceBounds: RangeBounds; destCol: number; destRow: number }
      | { kind: 'row'; startRow: number; count: number; destRow: number }
      | { kind: 'col'; startCol: number; count: number; destCol: number }
      | { kind: 'col-resize'; colIndex: number; startX: number; startWidth: number; currentWidth: number }
      | { kind: 'row-resize'; rowNum: number; startY: number; startHeight: number; currentHeight: number }
      | { kind: 'autofill'; sourceBounds: RangeBounds; targetBounds: RangeBounds }
    >(null);
    const tooltipTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
    const menuFocusIdxRef = useRef<number>(-1);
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
    const scaledCellWidth = snapLayoutPx(cellWidth * zoomScale);
    const scaledCellHeight = snapLayoutPx(cellHeight * zoomScale);
    const scaledHeaderWidth = snapLayoutPx(headerWidth * zoomScale);
    const scaledCellWidthRef = useRef<number>(scaledCellWidth);
    const scaledCellHeightRef = useRef<number>(scaledCellHeight);
    scaledCellWidthRef.current = scaledCellWidth;
    scaledCellHeightRef.current = scaledCellHeight;

    const sheetColWidths = activeSheet.colWidths;
    const sheetRowHeights = activeSheet.rowHeights;

    const scaledColWidths = useMemo(() => {
      const arr = new Array<number>(currentCols);
      for (let i = 0; i < currentCols; i++) {
        const base = sheetColWidths?.[i];
        arr[i] = typeof base === 'number' && base > 0 ? snapLayoutPx(base * zoomScale) : scaledCellWidth;
      }
      return arr;
    }, [currentCols, sheetColWidths, zoomScale, scaledCellWidth]);

    const colOffsets = useMemo(() => {
      const offs = new Array<number>(currentCols + 1);
      offs[0] = 0;
      for (let i = 0; i < currentCols; i++) {
        offs[i + 1] = offs[i] + scaledColWidths[i];
      }
      return offs;
    }, [currentCols, scaledColWidths]);

    const scaledRowHeights = useMemo(() => {
      const arr = new Array<number>(currentRows);
      for (let i = 0; i < currentRows; i++) {
        const base = sheetRowHeights?.[i + 1];
        arr[i] = typeof base === 'number' && base > 0 ? snapLayoutPx(base * zoomScale) : scaledCellHeight;
      }
      // Wrapped cells grow their row unless an explicit height is set,
      // so wrapped text no longer spills over the rows below.
      if (formats) {
        for (const [cellId, fmt] of Object.entries(formats)) {
          if (!fmt?.wrapText) continue;
          const parsed = parseCellId(cellId);
          if (!parsed) continue;
          if (typeof sheetRowHeights?.[parsed.row] === 'number') continue;
          const text = data?.[cellId] ?? '';
          if (!text || text.startsWith('=')) continue;
          const colW = scaledColWidths[parsed.colIndex] ?? scaledCellWidth;
          const fontPx = Math.max(9, Math.round(((fmt.fontSize ?? 12) * 1.3) * zoomScale));
          const charsPerLine = Math.max(4, Math.floor((colW - 16) / (fontPx * 0.5)));
          let lines = 0;
          for (const seg of String(text).split('\n')) {
            lines += Math.max(1, Math.ceil(seg.length / charsPerLine));
          }
          const needed = Math.min(scaledCellHeight * 12, Math.ceil(lines * fontPx * 1.35) + 8);
          const idx = parsed.row - 1;
          if (idx >= 0 && idx < arr.length && needed > arr[idx]) arr[idx] = needed;
        }
      }
      return arr;
    }, [currentRows, sheetRowHeights, zoomScale, scaledCellHeight, formats, data, scaledColWidths, scaledCellWidth]);

    const rowOffsets = useMemo(() => {
      const offs = new Array<number>(currentRows + 1);
      offs[0] = 0;
      for (let i = 0; i < currentRows; i++) {
        offs[i + 1] = offs[i] + scaledRowHeights[i];
      }
      return offs;
    }, [currentRows, scaledRowHeights]);

    // Recompute visible col/row windows when viewport, zoom, sizes, or row/col counts change
    useEffect(() => {
      const nextColWin = computeVisibleOffsetWindow(
        colOffsets,
        scrollXRef.current,
        gridSize.width,
        currentCols,
        OVERSCAN_COLS
      );
      setColWindow((prev) =>
        prev.start === nextColWin.start && prev.end === nextColWin.end ? prev : nextColWin
      );
      // Row window is recomputed after displayedRowNums (freeze/filter) is derived below.
    }, [gridSize.width, colOffsets, currentCols]);

    // Re-hydrate on persistKey / storageAdapter changes (supports Expo AsyncStorage/MMKV)
    useEffect(() => {
      let cancelled = false;
      const keyChanged = prevPersistSigRef.current !== persistKey;
      prevPersistSigRef.current = persistKey;
      if (keyChanged) {
        hasLocalEditRef.current = false;
        pendingSaveRef.current = false;
        const syncLoaded = loadWorkbook(persistKey, storageAdapter);
        const nextWb = syncLoaded && syncLoaded.sheets.length > 0 ? syncLoaded : buildFallbackWorkbook();
        const hasActive = nextWb.sheets.some((s) => s.id === nextWb.activeSheetId);
        const safeActiveId = hasActive ? nextWb.activeSheetId : nextWb.sheets[0].id;
        applyingRemoteRef.current = true;
        sheetsRef.current = nextWb.sheets;
        activeSheetIdRef.current = safeActiveId;
        setSheets(nextWb.sheets);
        setActiveSheetId(safeActiveId);
        setNamedRanges(nextWb.namedRanges ? { ...nextWb.namedRanges } : {});
        if (nextWb.zoom) setZoom(nextWb.zoom);
        if (nextWb.themeMode) setThemeMode(nextWb.themeMode);
        setTimeout(() => { applyingRemoteRef.current = false; }, 0);
      }
      if (persistKey && storageAdapter) {
        loadWorkbookAsync(persistKey, storageAdapter)
          .then((loaded) => {
            if (cancelled || !loaded || loaded.sheets.length === 0 || hasLocalEditRef.current) return;
            const hasActive = loaded.sheets.some((s) => s.id === loaded.activeSheetId);
            const safeActiveId = hasActive ? loaded.activeSheetId : loaded.sheets[0].id;
            applyingRemoteRef.current = true;
            sheetsRef.current = loaded.sheets;
            activeSheetIdRef.current = safeActiveId;
            setSheets(loaded.sheets);
            setActiveSheetId(safeActiveId);
            setNamedRanges(loaded.namedRanges ? { ...loaded.namedRanges } : {});
            if (loaded.zoom) setZoom(loaded.zoom);
            if (loaded.themeMode) setThemeMode(loaded.themeMode);
            setTimeout(() => { applyingRemoteRef.current = false; }, 0);
          })
          .catch(() => {});
      }
      return () => { cancelled = true; };
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [persistKey, storageAdapter]);

    // Persist ONLY when local edits are pending (prevents idle-tab clobbering)
    useEffect(() => {
      if (pendingSaveRef.current && !applyingRemoteRef.current) {
        pendingSaveRef.current = false;
        saveWorkbook(
          persistKey,
          { sheets, activeSheetId, zoom, themeMode, namedRanges },
          storageAdapter,
        );
      }
      if (onSheetsChange) {
        onSheetsChange(sheets, activeSheetId);
      }
    }, [sheets, activeSheetId, zoom, themeMode, namedRanges, persistKey, storageAdapter, onSheetsChange]);

    // Cross-tab & in-process real-time sync (BroadcastChannel + storage + presence)
    useEffect(() => {
      if (!persistKey || !enableMultiTabSync) return;
      return subscribeWorkbookSync(persistKey, (ev: WorkbookSyncEvent) => {
        if (ev.type === 'presence') {
          const p = ev.presence;
          if (!p || p.tabId === localPresenceTabIdRef.current) return;
          const now = Date.now();
          setTabPresences((prev) => {
            const next: Record<string, CollaboratorPresence> = {};
            for (const [k, ex] of Object.entries(prev)) {
              if (now - (ex.updatedAt || 0) < 30000) next[k] = ex;
            }
            next[p.tabId || p.user.id] = p;
            return next;
          });
          return;
        }
        if (ev.senderId === getLocalTabId()) return;
        if (ev.type === 'clear') {
          const fallback = buildFallbackWorkbook();
          applyingRemoteRef.current = true;
          sheetsRef.current = fallback.sheets;
          activeSheetIdRef.current = fallback.activeSheetId;
          setSheets(fallback.sheets);
          setActiveSheetId(fallback.activeSheetId);
          setNamedRanges({});
          setTimeout(() => { applyingRemoteRef.current = false; }, 0);
          return;
        }
        if (ev.type === 'workbook' && ev.workbook && ev.workbook.sheets.length > 0) {
          const incoming = ev.workbook;
          const prevById = new Map(sheetsRef.current.map((s) => [s.id, s]));
          const nextSheets = incoming.sheets.map((rs) => {
            const localSheet = prevById.get(rs.id);
            const maxR = rs.rowCount ?? rows;
            const maxC = rs.colCount ?? defaultColCount;
            const clampCell = (id?: string): string | undefined => {
              if (!id) return undefined;
              const p = parseCellId(id);
              if (!p) return 'A1';
              return `${colIndexToLetter(Math.min(maxC - 1, Math.max(0, p.colIndex)))}${Math.min(maxR, Math.max(1, p.row))}`;
            };
            return {
              ...rs,
              data: { ...(rs.data || {}) },
              formats: { ...(rs.formats || {}) },
              colWidths: rs.colWidths ? { ...rs.colWidths } : undefined,
              rowHeights: rs.rowHeights ? { ...rs.rowHeights } : undefined,
              selectedCell: localSheet ? clampCell(localSheet.selectedCell) || 'A1' : rs.selectedCell || 'A1',
              selectionEnd: localSheet ? clampCell(localSheet.selectionEnd) : rs.selectionEnd,
            };
          });
          const curActiveId = activeSheetIdRef.current;
          const activeExists = nextSheets.some((s) => s.id === curActiveId);
          const nextActiveId = activeExists
            ? curActiveId
            : nextSheets.some((s) => s.id === incoming.activeSheetId)
              ? incoming.activeSheetId
              : nextSheets[0].id;
          applyingRemoteRef.current = true;
          sheetsRef.current = nextSheets;
          activeSheetIdRef.current = nextActiveId;
          setSheets(nextSheets);
          setNamedRanges(incoming.namedRanges ? { ...incoming.namedRanges } : {});
          if (!activeExists) setActiveSheetId(nextActiveId);
          setTimeout(() => { applyingRemoteRef.current = false; }, 0);
        }
      });
    }, [persistKey, enableMultiTabSync, buildFallbackWorkbook, rows, defaultColCount]);

    // Handle Web mousemove & mouseup to finalize drag selection, border drag-to-move, and col/row resize
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      const g = globalThis as any;

      const onMouseMove = (e: any) => {
        const drag = moveDragRef.current;
        if (drag) {
          const st = stateRef.current;

          if (drag.kind === 'col-resize') {
            const z = st.zoomScale || 1;
            const nextW = Math.round(
              Math.max(44, Math.min(640, drag.startWidth + (e.clientX - drag.startX) / z))
            );
            if (nextW !== drag.currentWidth) {
              drag.currentWidth = nextW;
            }
            const colStart = st.colOffsets[drag.colIndex] ?? 0;
            const pos = Math.max(20, colStart + Math.round(drag.currentWidth * z) - scrollXRef.current);
            setResizeGuide({ kind: 'col', pos, sizePx: drag.currentWidth });
            return;
          }
          if (drag.kind === 'row-resize') {
            const z = st.zoomScale || 1;
            const nextH = Math.round(
              Math.max(24, Math.min(320, drag.startHeight + (e.clientY - drag.startY) / z))
            );
            if (nextH !== drag.currentHeight) {
              drag.currentHeight = nextH;
            }
            const rowStart = st.rowOffsets[drag.rowNum - 1] ?? 0;
            const pos = Math.max(
              st.scaledCellHeight + 12,
              rowStart + Math.round(drag.currentHeight * z) - scrollYRef.current + st.scaledCellHeight
            );
            setResizeGuide({ kind: 'row', pos, sizePx: drag.currentHeight });
            return;
          }
          // Autofill, cell-move, row-move, and col-move share the rAF pointer + edge auto-scroll engine.
          dragPointerRef.current = { px: e.clientX, py: e.clientY };
          if (!dragStartPointerRef.current) {
            dragStartPointerRef.current = { px: e.clientX, py: e.clientY };
          }
          schedulePointerDragUpdateRef.current();
          ensureAutoScrollLoopRef.current();
          return;
        }

        if (isDraggingRef.current && activeSelectionDragRef.current) {
          dragPointerRef.current = { px: e.clientX, py: e.clientY };
          if (!dragStartPointerRef.current) {
            dragStartPointerRef.current = { px: e.clientX, py: e.clientY };
          }
          schedulePointerDragUpdateRef.current();
          ensureAutoScrollLoopRef.current();
        }
      };

      const onMouseUp = () => {
        stopDragLoopsRef.current();
        dragPointerRef.current = null;
        dragStartPointerRef.current = null;

        if (moveDragRef.current) {
          const drag = moveDragRef.current;
          moveDragRef.current = null;
          setDropPreviewBounds(null);
          setDropRowTarget(null);
          setDropColTarget(null);
          setResizeGuide(null);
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
          } else if (drag.kind === 'col-resize') {
            if (drag.currentWidth !== drag.startWidth) {
              stateRef.current.setColWidthsBase([drag.colIndex], drag.currentWidth);
            }
          } else if (drag.kind === 'row-resize') {
            if (drag.currentHeight !== drag.startHeight) {
              stateRef.current.setRowHeightsBase([drag.rowNum], drag.currentHeight);
            }
          } else if (drag.kind === 'autofill') {
            clearDragVisualsRef.current();
            setIsTouchSelecting(false);
            setAutofillPreviewBounds(null);
            if (
              drag.targetBounds.minCol !== drag.sourceBounds.minCol ||
              drag.targetBounds.maxCol !== drag.sourceBounds.maxCol ||
              drag.targetBounds.minRow !== drag.sourceBounds.minRow ||
              drag.targetBounds.maxRow !== drag.sourceBounds.maxRow
            ) {
              stateRef.current.commitAutofillRange(drag.sourceBounds, drag.targetBounds);
            }
          }
          return;
        }

        if (isDraggingRef.current) {
          isDraggingRef.current = false;
          rowDragAnchorRef.current = null;
          colDragAnchorRef.current = null;
          const hadMoved = dragMovedRef.current || Boolean(activeSelectionDragRef.current?.moved);
          commitSelectionDragRef.current();
          if (hadMoved) {
            suppressNextPressRef.current = true;
            setTimeout(() => {
              suppressNextPressRef.current = false;
            }, 60);
          }
          dragMovedRef.current = false;
          lastDragHoverRef.current = null;
        }
      };
      g.addEventListener?.('mousemove', onMouseMove);
      g.addEventListener?.('mouseup', onMouseUp);
      return () => {
        stopDragLoopsRef.current();
        g.removeEventListener?.('mousemove', onMouseMove);
        g.removeEventListener?.('mouseup', onMouseUp);
      };
    }, []);

    // Flush storage ONLY on unmount, pagehide/beforeunload, or visibility === 'hidden'
    useEffect(() => {
      if (Platform.OS === 'web') {
        const g = globalThis as any;
        const handleUnloadFlush = () => flushWorkbook(persistKey, storageAdapter);
        const handleVisibilityFlush = () => {
          if (g.document?.visibilityState === 'hidden') {
            flushWorkbook(persistKey, storageAdapter);
          }
        };
        g.addEventListener?.('beforeunload', handleUnloadFlush);
        g.addEventListener?.('pagehide', handleUnloadFlush);
        g.document?.addEventListener?.('visibilitychange', handleVisibilityFlush);
        return () => {
          handleUnloadFlush();
          g.removeEventListener?.('beforeunload', handleUnloadFlush);
          g.removeEventListener?.('pagehide', handleUnloadFlush);
          g.document?.removeEventListener?.('visibilitychange', handleVisibilityFlush);
        };
      }
      return () => {
        flushWorkbook(persistKey, storageAdapter);
      };
    }, [persistKey, storageAdapter]);

    // Cross-sheet map for formulas like =Sheet2!A1 (stabilized by sheet name + data ref so cursor moves do not recompute 2000+ cells)
    const prevSheetsByNameRef = useRef<{
      sigs: Array<{ name: string; data: CellGrid }>;
      map: Record<string, CellGrid>;
    }>({ sigs: [], map: {} });
    const sheetsByName = useMemo(() => {
      const prev = prevSheetsByNameRef.current;
      const prevSigs = prev?.sigs;
      const same =
        !!prevSigs &&
        prevSigs.length === sheets.length &&
        sheets.every((s, idx) => prevSigs[idx].name === s.name && prevSigs[idx].data === s.data);
      if (same) return prev.map;
      const map: Record<string, CellGrid> = {};
      const sigs: Array<{ name: string; data: CellGrid }> = [];
      for (const s of sheets) {
        map[s.name] = s.data;
        sigs.push({ name: s.name, data: s.data });
      }
      prevSheetsByNameRef.current = { sigs, map };
      return map;
    }, [sheets]);

    // Compute all formulas on active sheet once per data commit
    const computedValues = useMemo(() => {
      if (!enableFormulas) return data;
      return computeSheetValues(data, sheetsByName, activeSheet.name, namedRanges);
    }, [enableFormulas, data, sheetsByName, activeSheet.name, namedRanges]);
    const latestDataRef = useRef<CellGrid>(data);
    const latestComputedRef = useRef<Record<string, string>>(computedValues);
    const onSelectCellRef = useRef(onSelectCell);
    latestDataRef.current = data;
    latestComputedRef.current = computedValues;
    onSelectCellRef.current = onSelectCell;

    const selectionBounds = useMemo(
      () => getSelectionBounds(selectedCell, selectionEnd),
      [selectedCell, selectionEnd]
    );

    const selectedParsed = useMemo(() => parseCellId(selectedCell), [selectedCell]);

    // --- Freeze panes + AutoFilter: rows shown in the scrolling list ---
    const freezeCount = Math.min(
      Math.max(0, activeSheet.freezeRows || 0),
      Math.max(0, currentRows - 1),
    );
    const frozenRowNums = useMemo(
      () => Array.from({ length: freezeCount }, (_, i) => i + 1),
      [freezeCount],
    );
    const displayedRowNums = useMemo(() => {
      const rest = rowIndices.slice(freezeCount);
      const f = activeSheet.filterState;
      if (!f || !f.text.trim()) return rest;
      const letter = colIndexToLetter(Math.max(0, f.colIndex));
      const q = f.text.trim().toLowerCase();
      return rest.filter((r) =>
        String(computedValues[`${letter}${r}`] ?? data[`${letter}${r}`] ?? '')
          .toLowerCase()
          .includes(q),
      );
    }, [rowIndices, freezeCount, activeSheet.filterState, computedValues, data]);
    const displayedOffsets = useMemo(() => {
      const offs = new Array<number>(displayedRowNums.length + 1);
      offs[0] = 0;
      for (let i = 0; i < displayedRowNums.length; i++) {
        const rn = displayedRowNums[i];
        offs[i + 1] = offs[i] + (scaledRowHeights[rn - 1] ?? scaledCellHeight);
      }
      return offs;
    }, [displayedRowNums, scaledRowHeights, scaledCellHeight]);
    const displayedTotalHeight = displayedOffsets[displayedRowNums.length] ?? 0;
    const frozenTotalHeight = rowOffsets[freezeCount] ?? 0;

    useEffect(() => {
      const nextRowWin = computeVisibleOffsetWindow(
        displayedOffsets,
        scrollYRef.current,
        gridSize.height,
        displayedRowNums.length,
        OVERSCAN_ROWS
      );
      setRowWindow((prev) =>
        prev.start === nextRowWin.start && prev.end === nextRowWin.end ? prev : nextRowWin
      );
    }, [gridSize.height, displayedOffsets, displayedRowNums.length]);

    const localPresenceSnapshot = useMemo<CollaboratorPresence>(
      () => ({
        user: user || {
          id: localPresenceTabIdRef.current,
          name: `Tab ${instanceIdRef.current.slice(-4)}`,
          color: resolvedAccent,
        },
        tabId: localPresenceTabIdRef.current,
        sheetId: activeSheetId,
        selectedCell,
        selectionEnd,
        editingCell: editingCell || undefined,
        updatedAt: Date.now(),
      }),
      [user, resolvedAccent, activeSheetId, selectedCell, selectionEnd, editingCell]
    );
    const localPresenceRef = useRef<CollaboratorPresence>(localPresenceSnapshot);
    localPresenceRef.current = localPresenceSnapshot;

    useEffect(() => {
      onPresenceChangeRef.current?.(localPresenceSnapshot);
      if (persistKey && enableMultiTabSync) {
        broadcastTabPresence(persistKey, localPresenceSnapshot);
      }
    }, [localPresenceSnapshot, persistKey, enableMultiTabSync]);

    const { collaboratorsByCell, collaboratorsBySheet } = useMemo(() => {
      const byCell: Record<string, CollaboratorPresence[]> = {};
      const bySheet: Record<string, CollaboratorPresence[]> = {};
      const seenKey = new Set<string>();
      const all = [...(collaborators || []), ...Object.values(tabPresences)];
      const now = Date.now();
      for (const c of all) {
        if (!c || !c.user) continue;
        if (c.tabId && c.tabId === localPresenceTabIdRef.current) continue;
        if (!c.tabId && user?.id && c.user.id === user.id) continue;
        if (c.updatedAt && now - c.updatedAt > 60000) continue;
        const dedup = c.tabId || c.user.id;
        if (seenKey.has(dedup)) continue;
        seenKey.add(dedup);
        const sId = c.sheetId || activeSheetId;
        if (!bySheet[sId]) bySheet[sId] = [];
        bySheet[sId].push(c);
        if (sId === activeSheetId && c.selectedCell) {
          if (!byCell[c.selectedCell]) byCell[c.selectedCell] = [];
          byCell[c.selectedCell].push(c);
        }
      }
      return { collaboratorsByCell: byCell, collaboratorsBySheet: bySheet };
    }, [collaborators, tabPresences, activeSheetId, user?.id]);

    useEffect(() => {
      rowHeaderScrollRef.current?.scrollTo({ y: scrollYRef.current, animated: false });
    }, [zoom, activeSheetId]);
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
        const curUndo = undoMapRef.current;
        const stack = curUndo[sheetId] || [];
        const nextUndo = {
          ...curUndo,
          [sheetId]: [
            ...stack.slice(-49),
            {
              data: { ...snapshot.data },
              formats: { ...snapshot.formats },
              colWidths: snapshot.colWidths ? { ...snapshot.colWidths } : undefined,
              rowHeights: snapshot.rowHeights ? { ...snapshot.rowHeights } : undefined,
            },
          ],
        };
        const nextRedo = { ...redoMapRef.current, [sheetId]: [] };
        undoMapRef.current = nextUndo;
        redoMapRef.current = nextRedo;
        setUndoMap(nextUndo);
        setRedoMap(nextRedo);
      },
      []
    );

    const emitLocalOperation = useCallback((opWithoutBase: Record<string, any>) => {
      if (applyingRemoteRef.current || !onOperationRef.current) return;
      const op = {
        ...opWithoutBase,
        actorId: user?.id || localPresenceTabIdRef.current,
        timestamp: Date.now(),
      } as unknown as WorkbookOperation;
      onOperationRef.current(op);
    }, [user?.id]);

    const commitSheetsSync = useCallback(
      (
        nextSheets: SheetData[],
        nextActiveId?: string,
        opts: { isRemote?: boolean; skipPersist?: boolean } = {}
      ) => {
        const safeSheets = nextSheets.length > 0 ? nextSheets : sheetsRef.current;
        let resolvedActiveId = nextActiveId ?? activeSheetIdRef.current;
        if (!safeSheets.some((s) => s.id === resolvedActiveId)) {
          resolvedActiveId = safeSheets[0].id;
        }
        sheetsRef.current = safeSheets;
        activeSheetIdRef.current = resolvedActiveId;
        if (!opts.isRemote && !opts.skipPersist) {
          hasLocalEditRef.current = true;
          pendingSaveRef.current = true;
        }
        setSheets(safeSheets);
        setActiveSheetId(resolvedActiveId);
      },
      []
    );

    const updateSheetById = useCallback(
      (sheetId: string, updater: (sheet: SheetData) => SheetData, recordUndo = false) => {
        const curSheets = sheetsRef.current;
        const target = curSheets.find((s) => s.id === sheetId);
        if (!target) return;
        if (recordUndo) {
          pushUndoSnapshot(target.id, {
            data: target.data,
            formats: target.formats,
            colWidths: target.colWidths,
            rowHeights: target.rowHeights,
            mergedCells: target.mergedCells,
            conditionalFormats: target.conditionalFormats,
            dataValidations: target.dataValidations,
            freezeRows: target.freezeRows,
            filterState: target.filterState,
            sheetProtection: target.sheetProtection,
          });
        }
        const next = updater(target);
        if (next === target) return;
        const nextSheets = curSheets.map((s) => (s.id === sheetId ? next : s));
        const contentMutated =
          next.data !== target.data ||
          next.formats !== target.formats ||
          next.colWidths !== target.colWidths ||
          next.rowHeights !== target.rowHeights ||
          next.rowCount !== target.rowCount ||
          next.colCount !== target.colCount ||
          next.name !== target.name ||
          next.tabColor !== target.tabColor ||
          next.mergedCells !== target.mergedCells ||
          next.conditionalFormats !== target.conditionalFormats ||
          next.dataValidations !== target.dataValidations ||
          next.freezeRows !== target.freezeRows ||
          next.filterState !== target.filterState ||
          next.sheetProtection !== target.sheetProtection;

        commitSheetsSync(nextSheets, undefined, { skipPersist: !contentMutated });

        if (next.data !== target.data || next.formats !== target.formats) {
          onChangeRef.current?.(next.data, next);
          if (!applyingRemoteRef.current && onOperationRef.current) {
            const changedCells: Record<string, string | null> = {};
            const changedFormats: Record<string, CellFormat | null> = {};
            const allDataKeys = new Set([...Object.keys(target.data), ...Object.keys(next.data)]);
            for (const k of allDataKeys) {
              if ((target.data[k] || '') !== (next.data[k] || '')) {
                changedCells[k] = next.data[k] ?? null;
              }
            }
            const allFmtKeys = new Set([...Object.keys(target.formats), ...Object.keys(next.formats)]);
            for (const k of allFmtKeys) {
              if (target.formats[k] !== next.formats[k]) {
                changedFormats[k] = next.formats[k] ?? null;
              }
            }
            if (Object.keys(changedCells).length > 0 || Object.keys(changedFormats).length > 0) {
              emitLocalOperation({
                type: 'set_cells',
                sheetId: next.id,
                cells: changedCells,
                formats: Object.keys(changedFormats).length > 0 ? changedFormats : undefined,
              });
            }
          }
        }
      },
      [commitSheetsSync, emitLocalOperation, pushUndoSnapshot]
    );

    const updateActiveSheet = useCallback(
      (updater: (sheet: SheetData) => SheetData, recordUndo = false) => {
        const curId = activeSheetIdRef.current;
        const target = sheetsRef.current.find((s) => s.id === curId) || sheetsRef.current[0];
        if (!target) return;
        updateSheetById(target.id, updater, recordUndo);
      },
      [updateSheetById]
    );

    const writeCellValueWithStickyColor = useCallback(
      (s: SheetData, cellId: string, val: string): SheetData => {
        const existing = s.data[cellId] || '';
        const stickyColor = stickyTextColorRef.current;
        const curFmt = s.formats[cellId];
        const cellBg = curFmt?.bgColor || (themeModeRef.current === 'dark' ? '#18181b' : '#ffffff');
        const applySticky =
          Boolean(stickyColor) &&
          val !== '' &&
          !curFmt?.textColor &&
          stickyColor!.toLowerCase() !== cellBg.toLowerCase();
        if (existing === val && !applySticky) return s;
        const nextData = { ...s.data };
        if (val === '') delete nextData[cellId];
        else nextData[cellId] = val;
        if (!applySticky) {
          return { ...s, data: nextData };
        }
        return {
          ...s,
          data: nextData,
          formats: {
            ...s.formats,
            [cellId]: { ...(curFmt || {}), textColor: stickyColor! },
          },
        };
      },
      []
    );

    const setCellValueDirect = useCallback(
      (cellId: string, val: string, withUndo = true, bypassLock = false) => {
        if (readOnlyRef.current) return;
        if (!bypassLock) {
          const sheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
          if (sheet && isCellLockedOnSheet(sheet, cellId)) return;
        }
        updateActiveSheet((s) => writeCellValueWithStickyColor(s, cellId, val), withUndo);
      },
      [updateActiveSheet, writeCellValueWithStickyColor]
    );

    const commitPendingEdits = useCallback((keepEditing: boolean | unknown = false) => {
      const stayEditing = keepEditing === true;
      const origin = formulaPointRef.current;
      if (!stayEditing) {
        formulaPointRef.current = null;
      }

      const commitTargetDraft = (targetSheetId: string, targetCell: string, val: string) => {
        const targetSheet = sheetsRef.current.find((s) => s.id === targetSheetId);
        if (
          !targetSheet ||
          readOnlyRef.current ||
          isCellLockedOnSheet(targetSheet, targetCell) ||
          getCellValidationError(targetSheet.dataValidations?.[targetCell] as CellValidation, val)
        ) {
          return;
        }
        updateSheetById(targetSheetId, (s) => writeCellValueWithStickyColor(s, targetCell, val), true);
      };

      if (editingCellRef.current) {
        commitTargetDraft(
          origin?.originSheetId || activeSheetIdRef.current,
          origin?.targetCellId || editingCellRef.current,
          inlineTextRef.current
        );
        if (!stayEditing) {
          editingCellRef.current = null;
          setEditingCell(null);
          inlineTextRef.current = '';
          setInlineText('');
        }
      }
      if (formulaDraftRef.current !== null) {
        const targetSheetId = origin?.originSheetId || activeSheetIdRef.current;
        const targetSheet = sheetsRef.current.find((s) => s.id === targetSheetId);
        commitTargetDraft(
          targetSheetId,
          origin?.targetCellId || targetSheet?.selectedCell || selectedCell,
          formulaDraftRef.current
        );
        if (!stayEditing) {
          formulaDraftRef.current = null;
          setFormulaDraft(null);
        }
      }
    }, [selectedCell, updateSheetById, writeCellValueWithStickyColor]);

    const updateStickyTextColor = useCallback((color: string | null) => {
      stickyTextColorRef.current = color;
      setStickyTextColor(color);
    }, []);

    const beginFormatModalPreserveEdit = useCallback(() => {
      if (Platform.OS === 'web') return;
      if (editingCellRef.current) {
        pendingEditRestoreRef.current = { kind: 'inline', cellId: editingCellRef.current };
        suppressBlurExitRef.current = true;
      } else if (isFormulaBarFocusedRef.current) {
        const curActive = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
        pendingEditRestoreRef.current = {
          kind: 'formula',
          cellId: curActive?.selectedCell || 'A1',
        };
        suppressBlurExitRef.current = true;
      }
    }, []);

    const restoreEditFocusIfPending = useCallback(() => {
      if (Platform.OS === 'web') return;
      const pending = pendingEditRestoreRef.current;
      pendingEditRestoreRef.current = null;
      setTimeout(() => {
        suppressBlurExitRef.current = false;
        if (!pending) return;
        if (
          activePopoverRef.current !== 'none' ||
          toolModalRef.current !== null ||
          contextMenuRef.current !== null
        ) {
          return;
        }
        if (pending.kind === 'inline') {
          if (!editingCellRef.current) {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            const val = curSheet?.data[pending.cellId] || '';
            inlineTextRef.current = val;
            setInlineText(val);
            editingCellRef.current = pending.cellId;
            setEditingCell(pending.cellId);
          }
          setTimeout(() => inlineInputRef.current?.focus?.(), 30);
        } else if (pending.kind === 'formula') {
          formulaInputRef.current?.focus?.();
        }
      }, 80);
    }, []);

    const scrollToCellIfNeeded = useCallback(
      (cellId: string) => {
        const parsed = parseCellId(cellId);
        if (!parsed) return;

        // Vertical scroll check over displayed (non-frozen, filtered) rows
        const dispIdx = displayedRowNums.indexOf(parsed.row);
        if (dispIdx >= 0) {
          const targetTop = displayedOffsets[dispIdx] ?? 0;
          const rowH = scaledRowHeights[parsed.row - 1] ?? scaledCellHeight;
          const targetBottom = targetTop + rowH;
          const curY = scrollYRef.current;
          const viewH = Math.max(40, gridSize.height - scaledCellHeight - frozenTotalHeight);

          if (targetTop < curY || targetBottom > curY + viewH) {
            const nextY = targetTop < curY ? targetTop : Math.max(0, targetBottom - viewH);
            scrollYRef.current = nextY;
            flatListRef.current?.scrollToOffset({ offset: nextY, animated: false });
            rowHeaderScrollRef.current?.scrollTo({ y: nextY, animated: false });

            setRowWindow(
              computeVisibleOffsetWindow(
                displayedOffsets,
                nextY,
                gridSize.height,
                displayedRowNums.length,
                OVERSCAN_ROWS
              )
            );
          }
        }

        // Horizontal scroll check: respects custom colWidths
        const colIdx = Math.max(0, Math.min(currentCols - 1, parsed.colIndex));
        const targetLeft = colOffsets[colIdx] ?? 0;
        const colW = scaledColWidths[colIdx] ?? scaledCellWidth;
        const targetRight = targetLeft + colW;
        const curX = scrollXRef.current;
        const viewW = gridSize.width;

        if (targetLeft < curX || targetRight > curX + viewW) {
          const nextX = targetLeft < curX ? targetLeft : Math.max(0, targetRight - viewW);
          scrollXRef.current = nextX;
          horizontalScrollRef.current?.scrollTo({ x: nextX, animated: false });

          setColWindow(
            computeVisibleOffsetWindow(colOffsets, nextX, viewW, currentCols, OVERSCAN_COLS)
          );
        }
      },
      [
        currentRows,
        currentCols,
        scaledCellHeight,
        scaledCellWidth,
        scaledRowHeights,
        colOffsets,
        scaledColWidths,
        gridSize.height,
        gridSize.width,
        displayedRowNums,
        displayedOffsets,
        frozenTotalHeight,
      ]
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
        if (onSelectCellRef.current) {
          const raw = latestDataRef.current[cellId] || '';
          const comp = latestComputedRef.current[cellId] ?? raw;
          onSelectCellRef.current(cellId, raw, comp);
        }
      },
      [updateActiveSheet, scrollToCellIfNeeded]
    );

    const [screenMetricTick, setScreenMetricTick] = useState(0);

    const measureContainerBottom = useCallback(() => {
      if (Platform.OS === 'web') return;
      containerRef.current?.measureInWindow?.((_x: number, y: number, _w: number, h: number) => {
        if (typeof y === 'number' && typeof h === 'number' && h > 0) {
          const nextBottom = y + h;
          setContainerBottom((prev) => (prev !== null && Math.abs(prev - nextBottom) < 2 ? prev : nextBottom));
        }
      });
    }, []);

    useEffect(() => {
      if (Platform.OS === 'web') return;
      const sub = Dimensions.addEventListener?.('change', () => {
        setScreenMetricTick((t) => t + 1);
        requestAnimationFrame(() => measureContainerBottom());
      });
      return () => sub?.remove?.();
    }, [measureContainerBottom]);

    const effectiveBottomInset = useMemo(() => {
      if (typeof bottomInset === 'number') return Math.max(0, bottomInset);
      if (Platform.OS === 'web' || keyboardHeight > 0) return 0;
      const scrH = Dimensions.get('screen').height;
      const winH = Dimensions.get('window').height;
      if (Platform.OS === 'android') {
        // React Native's DeviceInfoModule only skips subtracting system bars when its
        // isEdgeToEdgeFeatureFlagOn flag is enabled. On Expo Go / Android 15 edge-to-edge,
        // DecorFitsSystemWindows=false lets our root extend behind the nav bar while winH
        // still excludes statusBars + navBars, and measureInWindow only excludes top bars.
        const winExcludesSystemBars = scrH - winH > 12;
        if (containerBottom === null) {
          return winExcludesSystemBars ? 0 : 48;
        }
        if (winExcludesSystemBars) {
          const overlap = containerBottom - winH;
          return overlap > 6 ? Math.min(64, Math.ceil(overlap)) : 0;
        }
        return scrH - containerBottom < 20 ? 48 : 0;
      }
      if (Platform.OS === 'ios') {
        if (containerBottom !== null && containerBottom < scrH - 20) return 0;
        return 20;
      }
      return 0;
    }, [bottomInset, keyboardHeight, containerBottom, screenMetricTick]);

    useEffect(() => {
      if (Platform.OS === 'web') return;
      const showEvt = Platform.OS === 'ios' ? 'keyboardWillShow' : 'keyboardDidShow';
      const hideEvt = Platform.OS === 'ios' ? 'keyboardWillHide' : 'keyboardDidHide';
      const subShow = Keyboard.addListener(showEvt, (ev) => {
        setKeyboardHeight(ev?.endCoordinates?.height || 0);
      });
      const subHide = Keyboard.addListener(hideEvt, () => {
        setKeyboardHeight(0);
        if (
          !suppressBlurExitRef.current &&
          activePopoverRef.current === 'none' &&
          toolModalRef.current === null &&
          contextMenuRef.current === null &&
          !pendingEditRestoreRef.current
        ) {
          if (
            editingCellRef.current ||
            formulaDraftRef.current !== null ||
            isFormulaBarFocusedRef.current
          ) {
            commitPendingEdits();
            formulaInputRef.current?.blur?.();
            isFormulaBarFocusedRef.current = false;
            setIsFormulaBarFocused(false);
          }
        }
      });
      return () => {
        subShow.remove();
        subHide.remove();
      };
    }, [commitPendingEdits]);

    useEffect(() => {
      if (Platform.OS === 'web' || keyboardHeight <= 0) return;
      const target = editingCell || selectedCell;
      if (target) {
        const timer = setTimeout(() => scrollToCellIfNeeded(target), 60);
        return () => clearTimeout(timer);
      }
    }, [keyboardHeight, editingCell, selectedCell, scrollToCellIfNeeded]);

    const handleUndo = useCallback(() => {
      if (readOnlyRef.current) return;
      commitPendingEdits();
      const sheetId = activeSheetIdRef.current;
      const curSheet = sheetsRef.current.find((s) => s.id === sheetId);
      const stack = undoMapRef.current[sheetId] || [];
      if (!curSheet || stack.length === 0) return;
      const previous = stack[stack.length - 1];
      const nextUndo = { ...undoMapRef.current, [sheetId]: stack.slice(0, -1) };
      const nextRedo = {
        ...redoMapRef.current,
        [sheetId]: [
          ...(redoMapRef.current[sheetId] || []),
          {
            data: { ...curSheet.data },
            formats: { ...curSheet.formats },
            colWidths: curSheet.colWidths ? { ...curSheet.colWidths } : undefined,
            rowHeights: curSheet.rowHeights ? { ...curSheet.rowHeights } : undefined,
            mergedCells: curSheet.mergedCells,
            conditionalFormats: curSheet.conditionalFormats,
            dataValidations: curSheet.dataValidations,
            freezeRows: curSheet.freezeRows,
            filterState: curSheet.filterState,
            sheetProtection: curSheet.sheetProtection,
          },
        ],
      };
      undoMapRef.current = nextUndo;
      redoMapRef.current = nextRedo;
      setUndoMap(nextUndo);
      setRedoMap(nextRedo);
      updateSheetById(sheetId, (s) => ({
        ...s,
        data: previous.data,
        formats: previous.formats,
        colWidths: previous.colWidths,
        rowHeights: previous.rowHeights,
        mergedCells: previous.mergedCells,
        conditionalFormats: previous.conditionalFormats,
        dataValidations: previous.dataValidations,
        freezeRows: previous.freezeRows,
        filterState: previous.filterState,
        sheetProtection: previous.sheetProtection,
      }));
    }, [commitPendingEdits, updateSheetById]);

    const handleRedo = useCallback(() => {
      if (readOnlyRef.current) return;
      commitPendingEdits();
      const sheetId = activeSheetIdRef.current;
      const curSheet = sheetsRef.current.find((s) => s.id === sheetId);
      const stack = redoMapRef.current[sheetId] || [];
      if (!curSheet || stack.length === 0) return;
      const next = stack[stack.length - 1];
      const nextRedo = { ...redoMapRef.current, [sheetId]: stack.slice(0, -1) };
      const nextUndo = {
        ...undoMapRef.current,
        [sheetId]: [
          ...(undoMapRef.current[sheetId] || []),
          {
            data: { ...curSheet.data },
            formats: { ...curSheet.formats },
            colWidths: curSheet.colWidths ? { ...curSheet.colWidths } : undefined,
            rowHeights: curSheet.rowHeights ? { ...curSheet.rowHeights } : undefined,
            mergedCells: curSheet.mergedCells,
            conditionalFormats: curSheet.conditionalFormats,
            dataValidations: curSheet.dataValidations,
            freezeRows: curSheet.freezeRows,
            filterState: curSheet.filterState,
            sheetProtection: curSheet.sheetProtection,
          },
        ],
      };
      undoMapRef.current = nextUndo;
      redoMapRef.current = nextRedo;
      setUndoMap(nextUndo);
      setRedoMap(nextRedo);
      updateSheetById(sheetId, (s) => ({
        ...s,
        data: next.data,
        formats: next.formats,
        colWidths: next.colWidths,
        rowHeights: next.rowHeights,
        mergedCells: next.mergedCells,
        conditionalFormats: next.conditionalFormats,
        dataValidations: next.dataValidations,
        freezeRows: next.freezeRows,
        filterState: next.filterState,
        sheetProtection: next.sheetProtection,
      }));
    }, [commitPendingEdits, updateSheetById]);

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

    // Open a compact tool dropdown anchored under its toolbar button (not a center modal).
    // Keyboard: the global menu controller handles ArrowUp/ArrowDown + Enter + Escape
    // whenever activePopover is a tool popover and a menu controller is registered.
    const closeTool = useCallback(() => {
      setToolModal(null);
      setToolError('');
      setActivePopover('none');
      setPopoverAnchor(null);
      restoreEditFocusIfPending();
    }, [restoreEditFocusIfPending]);

    const openTool = useCallback(
      (
        kind:
          | 'find'
          | 'filter'
          | 'freeze'
          | 'conditional'
          | 'validation'
          | 'note'
          | 'named'
          | 'chart'
          | 'protect'
          | 'font',
        e?: any,
      ) => {
        if (kind !== 'font') {
          pendingEditRestoreRef.current = null;
          suppressBlurExitRef.current = false;
        }
        setToolError('');
        setToolModal(kind);
        setActivePopover(('tool' + kind.charAt(0).toUpperCase() + kind.slice(1)) as any);
        if (Platform.OS === 'web') {
          const rect = e?.currentTarget?.getBoundingClientRect?.();
          if (rect) {
            setPopoverAnchor({
              x: Math.max(8, rect.left),
              y: rect.bottom + 4,
              placement: 'below',
            });
          } else {
            const cRect = (containerRef.current as any)?.getBoundingClientRect?.();
            if (cRect) {
              setPopoverAnchor({ x: cRect.left + 8, y: cRect.top + 56, placement: 'below' });
            } else {
              setPopoverAnchor({ x: 8, y: 56, placement: 'below' });
            }
          }
        } else {
          setPopoverAnchor({ x: 8, y: 56, placement: 'below' });
        }
      },
      [],
    );

    const scrollMenuHighlightIntoView = useCallback((idx: number) => {
      const info = menuItemPosRef.current[idx];
      const scroller = menuScrollRef.current;
      if (!info || !scroller) return;
      const viewH = menuScrollViewportHRef.current || 260;
      const curY = menuScrollOffsetRef.current;
      if (info.y < curY) {
        const nextY = Math.max(0, info.y - 6);
        menuScrollOffsetRef.current = nextY;
        scroller.scrollTo({ y: nextY, animated: false });
      } else if (info.y + info.h > curY + viewH) {
        const nextY = Math.max(0, info.y + info.h - viewH + 6);
        menuScrollOffsetRef.current = nextY;
        scroller.scrollTo({ y: nextY, animated: false });
      }
    }, []);

    // Reset focus index & scroll tracking when opening a dropdown/menu
    useEffect(() => {
      menuScrollOffsetRef.current = 0;
      menuItemPosRef.current = {};
      menuSubGridYRef.current = 0;
      if (contextMenu) {
        setMenuFocusIdx(-1);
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
        setMenuFocusIdx(-1);
      }
    }, [activePopover, contextMenu, importOpenMenu]); // eslint-disable-line react-hooks/exhaustive-deps

    // Global Web keyboard controller for all open dropdowns & context menus
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      if ((activePopover === 'none' && !contextMenu) || renamingSheetId) return;

      const g = globalThis as any;
      const onWindowKeyDown = (e: any) => {
        const ctrl = menuControllerRef.current;
        if (!ctrl) return;

        const key: string = e.key;
        const activeEl = g.document?.activeElement;
        const activeTag = activeEl?.tagName?.toUpperCase?.();
        const isTypingInInput =
          activeTag === 'INPUT' ||
          activeTag === 'TEXTAREA' ||
          activeTag === 'SELECT' ||
          Boolean(activeEl?.isContentEditable);
        if (isTypingInInput && key !== 'Escape') return;

        const total = ctrl.actions.length;
        const cols = ctrl.cols || 1;

        if (key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          ctrl.close();
          return;
        }

        if (total === 0) {
          if (activePopover === 'importModal') return;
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

        const rawCur = menuFocusIdxRef.current;
        const cur = rawCur < 0 ? -1 : Math.min(total - 1, rawCur);
        let next = cur;
        let handled = false;

        if (key === 'ArrowDown') {
          handled = true;
          if (cur < 0) {
            next = 0;
          } else if (cols === 1) {
            next = (cur + 1) % total;
          } else {
            next = cur + cols < total ? cur + cols : cur % cols;
          }
        } else if (key === 'ArrowUp') {
          handled = true;
          if (cur < 0) {
            next = total - 1;
          } else if (cols === 1) {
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
            next = cur < 0 ? 0 : (cur + 1) % total;
          }
        } else if (key === 'ArrowLeft') {
          if (cols > 1) {
            handled = true;
            next = cur < 0 ? total - 1 : (cur - 1 + total) % total;
          }
        } else if (key === 'PageDown') {
          handled = true;
          next = cur < 0 ? 0 : Math.min(total - 1, cur + (cols > 1 ? cols * 3 : 6));
        } else if (key === 'PageUp') {
          handled = true;
          next = cur < 0 ? total - 1 : Math.max(0, cur - (cols > 1 ? cols * 3 : 6));
        } else if (key === 'Home') {
          handled = true;
          next = 0;
        } else if (key === 'End') {
          handled = true;
          next = total - 1;
        } else if (key === 'Enter' || key === ' ') {
          if (cur >= 0) {
            e.preventDefault();
            e.stopPropagation();
            ctrl.actions[cur]?.();
          }
          return;
        }

        if (handled) {
          e.preventDefault();
          e.stopPropagation();
          menuFocusIdxRef.current = next;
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
        setTooltipWidth(null);
        return;
      }
      const initialRect = targetEl.getBoundingClientRect();
      const estW = Math.min(
        320,
        Math.max(
          72,
          tip.label.length * 6.8 + (tip.shortcut ? tip.shortcut.length * 6.6 + 22 : 0) + 24
        )
      );
      tooltipTimerRef.current = setTimeout(() => {
        const g = globalThis as any;
        const winH = g.window?.innerHeight || 800;
        const btnRect =
          targetEl?.isConnected !== false && targetEl?.getBoundingClientRect
            ? targetEl.getBoundingClientRect()
            : initialRect;
        const centerX = btnRect.left + btnRect.width / 2;
        const top =
          btnRect.bottom + 6 <= winH - 36
            ? btnRect.bottom + 6
            : Math.max(8, btnRect.top - 34);
        setTooltipWidth(null);
        setTooltip({ label: tip.label, shortcut: tip.shortcut, x: centerX, y: top, estW });
      }, 160);
    }, []);

    // --- Clipboard (Cut / Copy / Paste / Paste Values) ---

    const handleCopyOrCutSelection = useCallback(
      (isCut: boolean) => {
        if (isCut && readOnly) return;
        commitPendingEdits();
        if (isCut) {
          const sheet = sheetsRef.current.find((x) => x.id === activeSheetIdRef.current);
          const ids = getSelectedCellIds(selectedCell, selectionEnd);
          if (sheet && ids.length > 0 && ids.every((id) => isCellLockedOnSheet(sheet, id))) return;
        }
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
            for (const id of ids) {
              if (!isCellLockedOnSheet(s, id)) delete nextData[id];
            }
            return { ...s, data: nextData };
          }, true);
        }
      },
      [readOnly, commitPendingEdits, selectionBounds, selectedParsed, data, computedValues, formats, selectedCell, selectionEnd, updateActiveSheet]
    );

    const applyPastedGrid = useCallback(
      (
        rawGrid: string[][],
        fmtGrid: (CellFormat | undefined)[][] | null,
        valuesOnly: boolean,
        sourceOrigin?: { colIndex: number; row: number } | null
      ) => {
        if (readOnly) return;
        commitPendingEdits();
        const anchor = selectedParsed || { colIndex: 0, row: 1 };
        const pRows = rawGrid.length;
        const pCols = rawGrid.reduce((m, r) => Math.max(m, r.length), 0);
        if (pRows === 0 || pCols === 0) return;

        const dCol = sourceOrigin ? anchor.colIndex - sourceOrigin.colIndex : 0;
        const dRow = sourceOrigin ? anchor.row - sourceOrigin.row : 0;

        updateActiveSheet((s) => {
          const nextData = { ...s.data };
          const nextFormats = { ...s.formats };
          const neededRows = Math.max(s.rowCount ?? rows, anchor.row + pRows - 1);
          const neededCols = Math.max(s.colCount ?? defaultColCount, anchor.colIndex + pCols);

          for (let rOff = 0; rOff < pRows; rOff++) {
            for (let cOff = 0; cOff < rawGrid[rOff].length; cOff++) {
              const targetId = `${colIndexToLetter(anchor.colIndex + cOff)}${anchor.row + rOff}`;
              if (isCellLockedOnSheet(s, targetId)) continue;
              let val = rawGrid[rOff][cOff] ?? '';
              if (!valuesOnly && sourceOrigin && val.startsWith('=') && (dCol !== 0 || dRow !== 0)) {
                val = shiftFormulaByOffset(val, dCol, dRow, true);
              }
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
          const srcOrigin =
            !internal.isCut && internal.sourceBounds
              ? { colIndex: internal.sourceBounds.minCol, row: internal.sourceBounds.minRow }
              : null;
          applyPastedGrid(
            valuesOnly ? internal.computedValues : internal.rawValues,
            valuesOnly ? null : internal.formats,
            valuesOnly,
            srcOrigin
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
            s.colCount ?? defaultColCount,
            s.name
          );
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            rowCount: res.rowCount,
            colCount: res.colCount,
            mergedCells: dropMergedCellsIntersecting(s.mergedCells, [
              sourceBounds,
              {
                minCol: destCol,
                maxCol: destCol + (sourceBounds.maxCol - sourceBounds.minCol),
                minRow: destRow,
                maxRow: destRow + (sourceBounds.maxRow - sourceBounds.minRow),
              },
            ]),
            selectedCell: res.newSelectedCell,
            selectionEnd: res.newSelectionEnd,
          };
        }, true);
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    const shiftNamedRangesWith = useCallback((fn: (ref: string, sheetName?: string) => string) => {
      const cur = namedRangesRef.current;
      if (!cur || Object.keys(cur).length === 0) return;
      const sheetName = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current)?.name;
      const next: Record<string, string> = {};
      let changed = false;
      for (const [k, v] of Object.entries(cur)) {
        const nv = fn(v, sheetName);
        next[k] = nv;
        if (nv !== v) changed = true;
      }
      if (changed) {
        namedRangesRef.current = next;
        setNamedRanges(next);
        pendingSaveRef.current = true;
      }
    }, []);

    const commitRowBlockMove = useCallback(
      (startRow: number, count: number, destRow: number) => {
        if (readOnly) return;
        commitPendingEdits();
        let movedDest = destRow;
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          const totalC = s.colCount ?? defaultColCount;
          const res = moveRowsInGrid(
            s.data,
            s.formats,
            totalR,
            startRow,
            count,
            destRow,
            s.rowHeights,
            s.name
          );
          movedDest = res.newStartRow;
          const lastCol = colIndexToLetter(totalC - 1);
          const newEndRow = res.newStartRow + count - 1;
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            rowHeights: res.rowHeights,
            mergedCells: adjustMergedCellsForMoveRows(
              s.mergedCells,
              startRow,
              count,
              destRow,
              totalR
            ),
            ...shiftSheetMetaMove(s, 'row', startRow, count, res.newStartRow, totalR),
            selectedCell: `A${res.newStartRow}`,
            selectionEnd: `${lastCol}${newEndRow}`,
          };
        }, true);
        shiftNamedRangesWith((ref, sheetName) =>
          shiftNamedRangeRef(ref, sheetName, (b) => {
            const totalR2 =
              sheetsRef.current.find((x) => x.id === activeSheetIdRef.current)?.rowCount ?? rows;
            const lo = mapIndexForMove(b.minRow, startRow, count, movedDest, 1, totalR2);
            const hi = mapIndexForMove(b.maxRow, startRow, count, movedDest, 1, totalR2);
            return { ...b, minRow: Math.min(lo, hi), maxRow: Math.max(lo, hi) };
          }),
        );
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    const commitColBlockMove = useCallback(
      (startCol: number, count: number, destCol: number) => {
        if (readOnly) return;
        commitPendingEdits();
        let movedDestCol = destCol;
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          const totalC = s.colCount ?? defaultColCount;
          const res = moveColsInGrid(
            s.data,
            s.formats,
            totalC,
            startCol,
            count,
            destCol,
            s.colWidths,
            s.name
          );
          movedDestCol = res.newStartCol;
          const startL = colIndexToLetter(res.newStartCol);
          const endL = colIndexToLetter(res.newStartCol + count - 1);
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            colWidths: res.colWidths,
            mergedCells: adjustMergedCellsForMoveCols(
              s.mergedCells,
              startCol,
              count,
              destCol,
              totalC
            ),
            ...shiftSheetMetaMove(s, 'col', startCol, count, res.newStartCol, totalC),
            selectedCell: `${startL}1`,
            selectionEnd: `${endL}${totalR}`,
          };
        }, true);
        shiftNamedRangesWith((ref, sheetName) =>
          shiftNamedRangeRef(ref, sheetName, (b) => {
            const totalC2 =
              sheetsRef.current.find((x) => x.id === activeSheetIdRef.current)?.colCount ??
              defaultColCount;
            const lo = mapIndexForMove(b.minCol, startCol, count, movedDestCol, 0, totalC2);
            const hi = mapIndexForMove(b.maxCol, startCol, count, movedDestCol, 0, totalC2);
            return { ...b, minCol: Math.min(lo, hi), maxCol: Math.max(lo, hi) };
          }),
        );
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    // --- Column Width & Row Height Resize Helpers ---

    const setColWidthsBase = useCallback(
      (colIndices: number[], baseWidth: number | null) => {
        if (readOnly || colIndices.length === 0) return;
        const clamped = baseWidth === null ? null : Math.round(Math.max(44, Math.min(640, baseWidth)));
        updateActiveSheet((s) => {
          const nextWidths = { ...(s.colWidths || {}) };
          for (const cIdx of colIndices) {
            if (clamped === null || clamped === cellWidth) {
              delete nextWidths[cIdx];
            } else {
              nextWidths[cIdx] = clamped;
            }
          }
          return {
            ...s,
            colWidths: Object.keys(nextWidths).length > 0 ? nextWidths : undefined,
          };
        }, true);
      },
      [readOnly, cellWidth, updateActiveSheet]
    );

    const setRowHeightsBase = useCallback(
      (rowNums: number[], baseHeight: number | null) => {
        if (readOnly || rowNums.length === 0) return;
        const clamped = baseHeight === null ? null : Math.round(Math.max(24, Math.min(320, baseHeight)));
        updateActiveSheet((s) => {
          const nextHeights = { ...(s.rowHeights || {}) };
          for (const rNum of rowNums) {
            if (clamped === null || clamped === cellHeight) {
              delete nextHeights[rNum];
            } else {
              nextHeights[rNum] = clamped;
            }
          }
          return {
            ...s,
            rowHeights: Object.keys(nextHeights).length > 0 ? nextHeights : undefined,
          };
        }, true);
      },
      [readOnly, cellHeight, updateActiveSheet]
    );

    const computeAutoFitColWidth = useCallback(
      (colIdx: number): number => {
        const colLetter = colIndexToLetter(colIdx);
        let maxPx = Math.max(64, colLetter.length * 10 + 36);
        for (const [key, raw] of Object.entries(data)) {
          if (!raw) continue;
          const p = parseCellId(key);
          if (!p || p.colIndex !== colIdx) continue;
          const fmt = formats[key];
          const comp = computedValues[key] ?? raw;
          const text = comp ? formatDisplayValue(comp, fmt) : '';
          if (!text) continue;
          const fontBoost = (fmt?.fontSize ?? 12) / 12;
          const boldBoost = fmt?.bold ? 1.08 : 1;
          const est = Math.round(text.length * 7.8 * fontBoost * boldBoost + 24);
          if (est > maxPx) maxPx = est;
        }
        return Math.max(56, Math.min(480, maxPx));
      },
      [data, formats, computedValues]
    );

    const handleAutoFitCols = useCallback(
      (colIndices: number[]) => {
        if (readOnly || colIndices.length === 0) return;
        updateActiveSheet((s) => {
          const nextWidths = { ...(s.colWidths || {}) };
          for (const cIdx of colIndices) {
            nextWidths[cIdx] = computeAutoFitColWidth(cIdx);
          }
          return { ...s, colWidths: nextWidths };
        }, true);
      },
      [readOnly, computeAutoFitColWidth, updateActiveSheet]
    );

    const handleStartColResize = useCallback(
      (colIndex: number, clientX: number) => {
        if (readOnly) return;
        commitPendingEdits();
        setContextMenu(null);
        const startWidth = activeSheet.colWidths?.[colIndex] ?? cellWidth;
        moveDragRef.current = {
          kind: 'col-resize',
          colIndex,
          startX: clientX,
          startWidth,
          currentWidth: startWidth,
        };
        const z = zoom / 100;
        const pos = Math.max(
          20,
          (colOffsets[colIndex] ?? 0) + Math.round(startWidth * z) - scrollXRef.current
        );
        setResizeGuide({ kind: 'col', pos, sizePx: startWidth });
      },
      [readOnly, commitPendingEdits, activeSheet.colWidths, cellWidth, zoom, colOffsets]
    );

    const handleStartRowResize = useCallback(
      (rowNum: number, clientY: number) => {
        if (readOnly) return;
        commitPendingEdits();
        setContextMenu(null);
        const startHeight = activeSheet.rowHeights?.[rowNum] ?? cellHeight;
        moveDragRef.current = {
          kind: 'row-resize',
          rowNum,
          startY: clientY,
          startHeight,
          currentHeight: startHeight,
        };
        const z = zoom / 100;
        const pos = Math.max(
          scaledCellHeight + 12,
          (rowOffsets[rowNum - 1] ?? 0) +
            Math.round(startHeight * z) -
            scrollYRef.current +
            scaledCellHeight
        );
        setResizeGuide({ kind: 'row', pos, sizePx: startHeight });
      },
      [
        readOnly,
        commitPendingEdits,
        activeSheet.rowHeights,
        cellHeight,
        zoom,
        scaledCellHeight,
        rowOffsets,
      ]
    );

    // --- Fill Handle Autofill & Row / Col Insert, Delete, Clear, Sort, Stats ---

    const commitAutofillRange = useCallback(
      (sourceBounds: RangeBounds, targetBounds: RangeBounds) => {
        if (readOnlyRef.current) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const res = computeAutofillGrid(s.data, s.formats, sourceBounds, targetBounds);
          const startId = `${colIndexToLetter(targetBounds.minCol)}${targetBounds.minRow}`;
          const endId = `${colIndexToLetter(targetBounds.maxCol)}${targetBounds.maxRow}`;
          return {
            ...s,
            data: res.data,
            formats: res.formats,
            rowCount: Math.max(s.rowCount ?? rows, targetBounds.maxRow),
            colCount: Math.max(s.colCount ?? defaultColCount, targetBounds.maxCol + 1),
            selectedCell: startId,
            selectionEnd: startId === endId ? undefined : endId,
          };
        }, true);
      },
      [commitPendingEdits, updateActiveSheet, rows, defaultColCount]
    );

    const applyCrossSheetRefShift = useCallback(
      (mutatedSheetId: string, axis: 'row' | 'col', atIndex: number, delta: number) => {
        const curSheets = sheetsRef.current;
        if (curSheets.length <= 1 || delta === 0) return;
        const mutated = curSheets.find((s) => s.id === mutatedSheetId);
        if (!mutated) return;
        const shifted = shiftFormulaReferencesInWorkbook(curSheets, mutatedSheetId, axis, atIndex, delta);
        const nextSheets = shifted.map((s) =>
          s.id === mutatedSheetId ? curSheets.find((c) => c.id === mutatedSheetId) || s : s
        );
        if (nextSheets.some((s, idx) => s !== curSheets[idx])) {
          commitSheetsSync(nextSheets);
        }
      },
      [commitSheetsSync]
    );

    const handleInsertRowsAt = useCallback(
      (atRow1Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        const n = Math.max(1, Math.floor(count));
        updateActiveSheet((s) => {
          const res = insertRowsInGrid(
            s.data,
            s.formats,
            s.rowCount ?? rows,
            atRow1Based,
            n,
            s.rowHeights,
            s.name
          );
          return {
            ...s,
            ...res,
            mergedCells: adjustMergedCellsForInsertRows(s.mergedCells, atRow1Based, n),
            ...shiftSheetMetaInsert(s, 'row', atRow1Based, n),
          };
        }, true);
        applyCrossSheetRefShift(targetId, 'row', atRow1Based, n);
        shiftNamedRangesWith((ref, sheetName) =>
          shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForInsert(b, 'row', atRow1Based, n)),
        );
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, applyCrossSheetRefShift]
    );

    const handleDeleteRowsRange = useCallback(
      (startRow1Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        let actualDelta = 0;
        updateActiveSheet((s) => {
          const totalR = s.rowCount ?? rows;
          if (totalR <= 1) return s;
          const res = deleteRowsInGrid(
            s.data,
            s.formats,
            totalR,
            startRow1Based,
            count,
            s.rowHeights,
            s.name
          );
          actualDelta = res.rowCount - totalR;
          const safeRow = Math.min(startRow1Based, res.rowCount);
          const col = selectedParsed?.col || 'A';
          return {
            ...s,
            ...res,
            mergedCells: adjustMergedCellsForDeleteRows(
              s.mergedCells,
              startRow1Based,
              Math.max(1, totalR - res.rowCount)
            ),
            ...shiftSheetMetaDelete(s, 'row', startRow1Based, Math.max(1, totalR - res.rowCount)),
            selectedCell: `${col}${safeRow}`,
            selectionEnd: undefined,
          };
        }, true);
        if (actualDelta < 0) {
          applyCrossSheetRefShift(targetId, 'row', startRow1Based, actualDelta);
          const delCount = -actualDelta;
          shiftNamedRangesWith((ref, sheetName) =>
            shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForDelete(b, 'row', startRow1Based, delCount)),
          );
        }
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, selectedParsed, applyCrossSheetRefShift]
    );

    const handleInsertColsAt = useCallback(
      (atCol0Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        const n = Math.max(1, Math.floor(count));
        updateActiveSheet((s) => {
          const res = insertColsInGrid(
            s.data,
            s.formats,
            s.colCount ?? defaultColCount,
            atCol0Based,
            n,
            s.colWidths,
            s.name
          );
          return {
            ...s,
            ...res,
            mergedCells: adjustMergedCellsForInsertCols(s.mergedCells, atCol0Based, n),
            ...shiftSheetMetaInsert(s, 'col', atCol0Based, n),
          };
        }, true);
        applyCrossSheetRefShift(targetId, 'col', atCol0Based, n);
        shiftNamedRangesWith((ref, sheetName) =>
          shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForInsert(b, 'col', atCol0Based, n)),
        );
      },
      [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount, applyCrossSheetRefShift]
    );

    const handleDeleteColsRange = useCallback(
      (startCol0Based: number, count: number) => {
        if (readOnly) return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        let actualDelta = 0;
        updateActiveSheet((s) => {
          const totalC = s.colCount ?? defaultColCount;
          if (totalC <= 1) return s;
          const res = deleteColsInGrid(
            s.data,
            s.formats,
            totalC,
            startCol0Based,
            count,
            s.colWidths,
            s.name
          );
          actualDelta = res.colCount - totalC;
          const safeCol = colIndexToLetter(Math.min(startCol0Based, res.colCount - 1));
          const row = selectedParsed?.row || 1;
          return {
            ...s,
            ...res,
            mergedCells: adjustMergedCellsForDeleteCols(
              s.mergedCells,
              startCol0Based,
              Math.max(1, totalC - res.colCount)
            ),
            ...shiftSheetMetaDelete(s, 'col', startCol0Based, Math.max(1, totalC - res.colCount)),
            selectedCell: `${safeCol}${row}`,
            selectionEnd: undefined,
          };
        }, true);
        if (actualDelta < 0) {
          applyCrossSheetRefShift(targetId, 'col', startCol0Based, actualDelta);
          const delCount = -actualDelta;
          shiftNamedRangesWith((ref, sheetName) =>
            shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForDelete(b, 'col', startCol0Based, delCount)),
          );
        }
      },
      [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount, selectedParsed, applyCrossSheetRefShift]
    );

    const handleClearSelectedCells = useCallback(() => {
      if (readOnly) return;
      commitPendingEdits();
      const ids = getSelectedCellIds(selectedCell, selectionEnd);
      updateActiveSheet((s) => {
        const nextData = { ...s.data };
        for (const id of ids) {
          if (!isCellLockedOnSheet(s, id)) delete nextData[id];
        }
        return { ...s, data: nextData };
      }, true);
    }, [readOnly, commitPendingEdits, selectedCell, selectionEnd, updateActiveSheet]);

    const handleSortColumn = useCallback(
      (col0Based: number, direction: 'asc' | 'desc') => {
        if (readOnly) return;
        commitPendingEdits();
        updateActiveSheet((s) => {
          const sorted = sortSheetByColumn(s.data, s.formats, col0Based, direction, computedValues, {
            rowHeights: s.rowHeights,
            sheetName: s.name,
          });
          // Sorting reorders rows/cells, which would strand merges on wrong content — clear them (like Excel).
          return { ...s, ...sorted, mergedCells: undefined, dataValidations: undefined };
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
      colOffsets,
      rowOffsets,
      freezeCount,
      frozenTotalHeight,
      displayedRowNums,
      displayedOffsets,
      displayedTotalHeight,
      gridSize,
      zoomScale,
      scaledCellHeight,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
      focusGridContainer,
      commitAutofillRange,
      commitCellRangeMove,
      commitRowBlockMove,
      commitColBlockMove,
      setColWidthsBase,
      setRowHeightsBase,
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
      colOffsets,
      rowOffsets,
      freezeCount,
      frozenTotalHeight,
      displayedRowNums,
      displayedOffsets,
      displayedTotalHeight,
      gridSize,
      zoomScale,
      scaledCellHeight,
      activePopover,
      commitPendingEdits,
      selectCellTarget,
      setCellValueDirect,
      updateActiveSheet,
      focusGridContainer,
      commitAutofillRange,
      commitCellRangeMove,
      commitRowBlockMove,
      commitColBlockMove,
      setColWidthsBase,
      setRowHeightsBase,
    };

    const tryUpdateFormulaPointRef = useCallback((startCellId: string, endCellId?: string): boolean => {
      const origin = formulaPointRef.current;
      const isInline = Boolean(editingCellRef.current);
      const curText = isInline ? inlineTextRef.current : (formulaDraftRef.current ?? '');
      if (!curText.startsWith('=')) return false;

      if (!origin) {
        // Only engage formula pointing if formula ends right after an operator or '(' or ',' or ';'
        if (!/[=(,;:+\-*/^&<>]\s*$/.test(curText)) return false;
      }

      const curActiveSheet =
        sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
      const baseOrigin = origin || {
        originSheetId: curActiveSheet.id,
        originSheetName: curActiveSheet.name,
        targetCellId: editingCellRef.current || curActiveSheet.selectedCell || 'A1',
        baseFormula: curText,
        viaFormulaBar: !isInline,
        lastInsertedLen: 0,
      };
      if (
        !origin &&
        baseOrigin.originSheetId === curActiveSheet.id &&
        startCellId === baseOrigin.targetCellId &&
        (!endCellId || endCellId === startCellId)
      ) {
        return false;
      }

      const prefix =
        curActiveSheet.id !== baseOrigin.originSheetId ? formatSheetPrefix(curActiveSheet.name) : '';
      const refStr =
        endCellId && endCellId !== startCellId
          ? `${prefix}${formatSelectionLabel(startCellId, endCellId)}`
          : `${prefix}${startCellId}`;
      const nextText = baseOrigin.baseFormula + refStr;
      formulaPointRef.current = { ...baseOrigin, lastInsertedLen: refStr.length };

      if (baseOrigin.viaFormulaBar) {
        formulaDraftRef.current = nextText;
        setFormulaDraft(nextText);
      } else {
        inlineTextRef.current = nextText;
        setInlineText(nextText);
      }
      return true;
    }, []);

    const computeAutofillTargetBounds = useCallback(
      (src: RangeBounds, hoverCol: number, hoverRow: number): RangeBounds => {
        const dDown = Math.max(0, hoverRow - src.maxRow);
        const dUp = Math.max(0, src.minRow - hoverRow);
        const dRight = Math.max(0, hoverCol - src.maxCol);
        const dLeft = Math.max(0, src.minCol - hoverCol);
        const maxV = Math.max(dDown, dUp);
        const maxH = Math.max(dRight, dLeft);
        if (maxV === 0 && maxH === 0) return { ...src };
        if (maxV >= maxH) {
          return {
            minCol: src.minCol,
            maxCol: src.maxCol,
            minRow: dUp >= dDown ? Math.max(1, hoverRow) : src.minRow,
            maxRow: dUp >= dDown ? src.maxRow : hoverRow,
          };
        }
        return {
          minCol: dLeft >= dRight ? Math.max(0, hoverCol) : src.minCol,
          maxCol: dLeft >= dRight ? src.maxCol : hoverCol,
          minRow: src.minRow,
          maxRow: src.maxRow,
        };
      },
      []
    );

    const stopDragLoops = useCallback(() => {
      if (autoScrollRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(autoScrollRafRef.current);
      }
      autoScrollRafRef.current = null;
      if (dragMoveRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(dragMoveRafRef.current);
      }
      dragMoveRafRef.current = null;
      autoScrollLastTsRef.current = 0;
    }, []);
    const stopDragLoopsRef = useRef(stopDragLoops);
    stopDragLoopsRef.current = stopDragLoops;

    const clearDragVisuals = useCallback(() => {
      dragOverlayRef.current?.setPreview(null);
      nameBoxRef.current?.setDragLabel(null);
      if (dragOverlayActiveRef.current) {
        dragOverlayActiveRef.current = false;
        setIsDragOverlayActive(false);
      }
    }, []);
    const clearDragVisualsRef = useRef(clearDragVisuals);
    clearDragVisualsRef.current = clearDragVisuals;

    const refreshWebPaneOrigin = useCallback(() => {
      if (Platform.OS !== 'web') return;
      const rect = gridRightPaneRef.current?.getBoundingClientRect?.();
      if (rect) {
        gridPaneOriginRef.current = { x: rect.left, y: rect.top };
      }
    }, []);

    const resolveGridCoordsAtPoint = useCallback((px: number, py: number) => {
      const st = stateRef.current;
      const origin = gridPaneOriginRef.current;
      const headerH = st.scaledCellHeight || 32;
      const frozenH = st.frozenTotalHeight || 0;
      const relX = Math.max(0, px - origin.x + scrollXRef.current);
      const colIdx = Math.max(
        0,
        Math.min(st.currentCols - 1, findOffsetIndex(st.colOffsets, relX))
      );

      const localYFromBodyTop = py - (origin.y + headerH);
      let rowNum: number;
      if (st.freezeCount > 0 && localYFromBodyTop >= 0 && localYFromBodyTop < frozenH) {
        const fIdx = findOffsetIndex(st.rowOffsets, localYFromBodyTop);
        rowNum = Math.max(1, Math.min(st.freezeCount, fIdx + 1));
      } else {
        const scrollBodyTop = origin.y + headerH + frozenH;
        const relY = py - scrollBodyTop + scrollYRef.current;
        if (relY < 0 && st.freezeCount > 0) {
          rowNum = 1;
        } else if (st.displayedRowNums.length > 0) {
          const dispIdx = Math.max(
            0,
            Math.min(
              st.displayedRowNums.length - 1,
              findOffsetIndex(st.displayedOffsets, Math.max(0, relY))
            )
          );
          rowNum = st.displayedRowNums[dispIdx] ?? 1;
        } else {
          rowNum = Math.max(
            1,
            Math.min(st.currentRows, findOffsetIndex(st.rowOffsets, Math.max(0, relY)) + 1)
          );
        }
      }
      return { colIdx, rowNum };
    }, []);

    const applyPointerDragUpdate = useCallback(
      (px: number, py: number) => {
        refreshWebPaneOrigin();
        const st = stateRef.current;
        const { colIdx, rowNum } = resolveGridCoordsAtPoint(px, py);

        const moveDrag = moveDragRef.current;
        if (moveDrag) {
          if (moveDrag.kind === 'autofill') {
            const nextTarget = computeAutofillTargetBounds(moveDrag.sourceBounds, colIdx, rowNum);
            moveDrag.targetBounds = nextTarget;
            if (!dragOverlayActiveRef.current) {
              dragOverlayActiveRef.current = true;
              setIsDragOverlayActive(true);
            }
            const label = formatSelectionLabel(
              `${colIndexToLetter(nextTarget.minCol)}${nextTarget.minRow}`,
              `${colIndexToLetter(nextTarget.maxCol)}${nextTarget.maxRow}`
            );
            dragOverlayRef.current?.setPreview(
              {
                mode: 'autofill',
                anchorCol: moveDrag.sourceBounds.minCol,
                anchorRow: moveDrag.sourceBounds.minRow,
                focusCol: moveDrag.sourceBounds.maxCol,
                focusRow: moveDrag.sourceBounds.maxRow,
                autofillBounds: nextTarget,
                pillText: `Fill ${label}`,
              },
              scrollXRef.current,
              scrollYRef.current
            );
            nameBoxRef.current?.setDragLabel(label);
            return;
          }
          if (moveDrag.kind === 'cell') {
            const nextDestCol = Math.max(0, colIdx - moveDrag.grabOffsetCol);
            const nextDestRow = Math.max(1, rowNum - moveDrag.grabOffsetRow);
            if (nextDestCol !== moveDrag.destCol || nextDestRow !== moveDrag.destRow) {
              moveDrag.destCol = nextDestCol;
              moveDrag.destRow = nextDestRow;
              const w = moveDrag.sourceBounds.maxCol - moveDrag.sourceBounds.minCol;
              const h = moveDrag.sourceBounds.maxRow - moveDrag.sourceBounds.minRow;
              setDropPreviewBounds({
                minCol: nextDestCol,
                maxCol: nextDestCol + w,
                minRow: nextDestRow,
                maxRow: nextDestRow + h,
              });
            }
            return;
          }
          if (moveDrag.kind === 'row') {
            const maxStart = Math.max(1, st.currentRows - moveDrag.count + 1);
            const clamped = Math.max(1, Math.min(maxStart, rowNum));
            if (clamped !== moveDrag.destRow) {
              moveDrag.destRow = clamped;
              setDropRowTarget(clamped);
            }
            return;
          }
          if (moveDrag.kind === 'col') {
            const maxStart = Math.max(0, st.currentCols - moveDrag.count);
            const clamped = Math.max(0, Math.min(maxStart, colIdx));
            if (clamped !== moveDrag.destCol) {
              moveDrag.destCol = clamped;
              setDropColTarget(clamped);
            }
            return;
          }
        }

        const selDrag = activeSelectionDragRef.current;
        if (!selDrag) return;

        if (selDrag.kind === 'cell') {
          const hoverCellId = `${colIndexToLetter(colIdx)}${rowNum}`;
          const focusChanged = hoverCellId !== selDrag.focusId;
          selDrag.focusCol = colIdx;
          selDrag.focusRow = rowNum;
          selDrag.focusId = hoverCellId;
          if (hoverCellId !== selDrag.anchorId) {
            selDrag.moved = true;
            if (touchSelectingRef.current) touchDragMovedRef.current = true;
            if (isDraggingRef.current) dragMovedRef.current = true;
          }
          if (!selDrag.moved && !touchSelectingRef.current) return;
          if (!dragOverlayActiveRef.current) {
            dragOverlayActiveRef.current = true;
            setIsDragOverlayActive(true);
          }
          const label = formatSelectionLabel(selDrag.anchorId, selDrag.focusId);
          dragOverlayRef.current?.setPreview(
            {
              mode: 'cell',
              anchorCol: selDrag.anchorCol,
              anchorRow: selDrag.anchorRow,
              focusCol: selDrag.focusCol,
              focusRow: selDrag.focusRow,
              pillText: touchSelectingRef.current ? `Selecting ${label}` : null,
            },
            scrollXRef.current,
            scrollYRef.current
          );
          if (selDrag.formulaMode) {
            if (focusChanged) {
              tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
            }
          } else {
            nameBoxRef.current?.setDragLabel(label);
          }
          return;
        }

        if (selDrag.kind === 'row') {
          selDrag.focusRow = rowNum;
          if (rowNum !== selDrag.anchorRow) {
            selDrag.moved = true;
            dragMovedRef.current = true;
          }
          if (!selDrag.moved) return;
          if (!dragOverlayActiveRef.current) {
            dragOverlayActiveRef.current = true;
            setIsDragOverlayActive(true);
          }
          const minR = Math.min(selDrag.anchorRow, selDrag.focusRow);
          const maxR = Math.max(selDrag.anchorRow, selDrag.focusRow);
          const firstCol = st.colLetters[0] || 'A';
          const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
          dragOverlayRef.current?.setPreview(
            {
              mode: 'row',
              anchorCol: 0,
              anchorRow: minR,
              focusCol: Math.max(0, st.currentCols - 1),
              focusRow: maxR,
            },
            scrollXRef.current,
            scrollYRef.current
          );
          nameBoxRef.current?.setDragLabel(`${firstCol}${minR}:${lastCol}${maxR}`);
          return;
        }

        if (selDrag.kind === 'col') {
          selDrag.focusCol = colIdx;
          if (colIdx !== selDrag.anchorCol) {
            selDrag.moved = true;
            dragMovedRef.current = true;
          }
          if (!selDrag.moved) return;
          if (!dragOverlayActiveRef.current) {
            dragOverlayActiveRef.current = true;
            setIsDragOverlayActive(true);
          }
          const minC = Math.min(selDrag.anchorCol, selDrag.focusCol);
          const maxC = Math.max(selDrag.anchorCol, selDrag.focusCol);
          dragOverlayRef.current?.setPreview(
            {
              mode: 'col',
              anchorCol: minC,
              anchorRow: 1,
              focusCol: maxC,
              focusRow: st.currentRows,
            },
            scrollXRef.current,
            scrollYRef.current
          );
          nameBoxRef.current?.setDragLabel(
            `${colIndexToLetter(minC)}1:${colIndexToLetter(maxC)}${st.currentRows}`
          );
        }
      },
      [refreshWebPaneOrigin, resolveGridCoordsAtPoint, computeAutofillTargetBounds, tryUpdateFormulaPointRef]
    );

    const computeEdgeScrollVelocity = useCallback((px: number, py: number) => {
      const selDrag = activeSelectionDragRef.current;
      const moveDrag = moveDragRef.current;
      if (!selDrag && (!moveDrag || moveDrag.kind === 'col-resize' || moveDrag.kind === 'row-resize')) {
        return { vx: 0, vy: 0, maxX: 0, maxY: 0, viewW: 0, bodyViewH: 0 };
      }

      const kind = moveDrag ? moveDrag.kind : selDrag!.kind;
      const allowX = kind !== 'row';
      const allowY = kind !== 'col';

      const st = stateRef.current;
      const origin = gridPaneOriginRef.current;
      const viewW = Math.max(40, st.gridSize.width);
      const headerH = st.scaledCellHeight || 32;
      const frozenH = st.frozenTotalHeight || 0;
      const bodyTop = origin.y + headerH;
      const scrollBodyTop = bodyTop + frozenH;
      const bodyViewH = Math.max(40, st.gridSize.height - headerH - frozenH);
      const bodyBottom = origin.y + Math.max(headerH + frozenH + 40, st.gridSize.height);
      const totalColsW = st.colOffsets[st.currentCols] ?? st.currentCols * scaledCellWidthRef.current;
      const maxX = Math.max(0, totalColsW - viewW);
      const maxY = Math.max(0, st.displayedTotalHeight + 28 - bodyViewH);

      const EDGE_ZONE = Platform.OS === 'web' ? 28 : 34;
      const startPtr = dragStartPointerRef.current;
      const calcSpeed = (penetration: number) => {
        const t = Math.max(0, Math.min(1, penetration / 56));
        return 4 + t * t * 24;
      };

      let vx = 0;
      if (allowX && maxX > 0) {
        const rightTrigger = origin.x + viewW - EDGE_ZONE;
        const leftTrigger = origin.x + EDGE_ZONE;
        if (px >= rightTrigger && scrollXRef.current < maxX) {
          const allowRight =
            !startPtr ||
            startPtr.px < rightTrigger ||
            px > origin.x + viewW - 6 ||
            px - startPtr.px >= 6;
          if (allowRight) vx = calcSpeed(px - rightTrigger);
        } else if (px <= leftTrigger && scrollXRef.current > 0) {
          const allowLeft =
            !startPtr ||
            startPtr.px > leftTrigger ||
            px < origin.x + 6 ||
            startPtr.px - px >= 6;
          if (allowLeft) vx = -calcSpeed(leftTrigger - px);
        }
      }

      let vy = 0;
      if (allowY && maxY > 0) {
        const bottomTrigger = bodyBottom - EDGE_ZONE;
        const anchorRow = selDrag && selDrag.kind !== 'col' ? selDrag.anchorRow : 999;
        const topTrigger =
          st.freezeCount > 0 && anchorRow <= st.freezeCount
            ? bodyTop + 8
            : scrollBodyTop + EDGE_ZONE;
        if (py >= bottomTrigger && scrollYRef.current < maxY) {
          const allowDown =
            !startPtr ||
            startPtr.py < bottomTrigger ||
            py > bodyBottom - 6 ||
            py - startPtr.py >= 6;
          if (allowDown) vy = calcSpeed(py - bottomTrigger);
        } else if (py <= topTrigger && scrollYRef.current > 0) {
          const allowUp =
            !startPtr ||
            startPtr.py > topTrigger ||
            py < topTrigger - 12 ||
            startPtr.py - py >= 6;
          if (allowUp) vy = -calcSpeed(topTrigger - py);
        }
      }

      return { vx, vy, maxX, maxY, viewW, bodyViewH };
    }, []);

    const ensureAutoScrollLoop = useCallback(() => {
      if (autoScrollRafRef.current !== null || typeof requestAnimationFrame !== 'function') return;
      const ptr = dragPointerRef.current;
      if (!ptr) return;
      refreshWebPaneOrigin();
      const initialVel = computeEdgeScrollVelocity(ptr.px, ptr.py);
      if (initialVel.vx === 0 && initialVel.vy === 0) return;

      const tick = (ts: number) => {
        const curPtr = dragPointerRef.current;
        if (!curPtr || (!activeSelectionDragRef.current && !moveDragRef.current)) {
          autoScrollRafRef.current = null;
          autoScrollLastTsRef.current = 0;
          return;
        }
        refreshWebPaneOrigin();
        const { vx, vy, maxX, maxY, viewW, bodyViewH } = computeEdgeScrollVelocity(curPtr.px, curPtr.py);
        if (vx === 0 && vy === 0) {
          autoScrollRafRef.current = null;
          autoScrollLastTsRef.current = 0;
          return;
        }

        const prevTs = autoScrollLastTsRef.current || ts;
        autoScrollLastTsRef.current = ts;
        const dt = ts - prevTs;
        const scale = dt > 0 ? Math.max(0.25, Math.min(3, dt / 16.67)) : 1;
        const st = stateRef.current;
        let scrolled = false;

        if (vx !== 0) {
          const nextX = Math.max(0, Math.min(maxX, scrollXRef.current + vx * scale));
          if (Math.abs(nextX - scrollXRef.current) > 0.25) {
            scrollXRef.current = nextX;
            horizontalScrollRef.current?.scrollTo({ x: nextX, animated: false });
            const nextColWin = computeVisibleOffsetWindow(
              st.colOffsets,
              nextX,
              viewW,
              st.currentCols,
              OVERSCAN_COLS
            );
            if (
              nextColWin.start < colWindowRef.current.start + 1 ||
              nextColWin.end > colWindowRef.current.end - 1
            ) {
              setColWindow((prev) =>
                prev.start === nextColWin.start && prev.end === nextColWin.end ? prev : nextColWin
              );
            }
            scrolled = true;
          }
        }

        if (vy !== 0) {
          const nextY = Math.max(0, Math.min(maxY, scrollYRef.current + vy * scale));
          if (Math.abs(nextY - scrollYRef.current) > 0.25) {
            scrollYRef.current = nextY;
            flatListRef.current?.scrollToOffset({ offset: nextY, animated: false });
            rowHeaderScrollRef.current?.scrollTo({ y: nextY, animated: false });
            const firstVis = findOffsetIndex(st.displayedOffsets, nextY);
            const lastVis = findOffsetIndex(st.displayedOffsets, nextY + bodyViewH);
            if (firstVis < rowWindowRef.current.start + 3 || lastVis > rowWindowRef.current.end - 3) {
              const nextRowWin = computeVisibleOffsetWindow(
                st.displayedOffsets,
                nextY,
                st.gridSize.height,
                st.displayedRowNums.length,
                OVERSCAN_ROWS
              );
              setRowWindow((prev) =>
                prev.start === nextRowWin.start && prev.end === nextRowWin.end ? prev : nextRowWin
              );
            }
            scrolled = true;
          }
        }

        applyPointerDragUpdate(curPtr.px, curPtr.py);
        if (scrolled) {
          dragOverlayRef.current?.syncScroll(scrollXRef.current, scrollYRef.current);
        }
        autoScrollRafRef.current = requestAnimationFrame(tick);
      };

      autoScrollLastTsRef.current = 0;
      autoScrollRafRef.current = requestAnimationFrame(tick);
    }, [refreshWebPaneOrigin, computeEdgeScrollVelocity, applyPointerDragUpdate]);
    const ensureAutoScrollLoopRef = useRef(ensureAutoScrollLoop);
    ensureAutoScrollLoopRef.current = ensureAutoScrollLoop;

    const schedulePointerDragUpdate = useCallback(() => {
      const ptr = dragPointerRef.current;
      if (!ptr) return;
      if (typeof requestAnimationFrame !== 'function') {
        applyPointerDragUpdate(ptr.px, ptr.py);
        return;
      }
      if (dragMoveRafRef.current !== null) return;
      dragMoveRafRef.current = requestAnimationFrame(() => {
        dragMoveRafRef.current = null;
        const latest = dragPointerRef.current;
        if (latest) {
          applyPointerDragUpdate(latest.px, latest.py);
        }
      });
    }, [applyPointerDragUpdate]);
    const schedulePointerDragUpdateRef = useRef(schedulePointerDragUpdate);
    schedulePointerDragUpdateRef.current = schedulePointerDragUpdate;

    const commitSelectionDrag = useCallback(() => {
      const selDrag = activeSelectionDragRef.current;
      activeSelectionDragRef.current = null;
      clearDragVisuals();
      if (!selDrag) return;
      const st = stateRef.current;
      if (selDrag.kind === 'cell') {
        if (selDrag.moved) {
          if (selDrag.formulaMode) {
            tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
          } else {
            st.updateActiveSheet((s) => ({
              ...s,
              selectedCell: selDrag.anchorId,
              selectionEnd: selDrag.focusId === selDrag.anchorId ? undefined : selDrag.focusId,
            }));
          }
        }
      } else if (selDrag.kind === 'row') {
        if (selDrag.moved) {
          const firstCol = st.colLetters[0] || 'A';
          const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
          const minR = Math.min(selDrag.anchorRow, selDrag.focusRow);
          const maxR = Math.max(selDrag.anchorRow, selDrag.focusRow);
          st.updateActiveSheet((s) => ({
            ...s,
            selectedCell: `${firstCol}${minR}`,
            selectionEnd: `${lastCol}${maxR}`,
          }));
        }
      } else if (selDrag.kind === 'col') {
        if (selDrag.moved) {
          const minC = Math.min(selDrag.anchorCol, selDrag.focusCol);
          const maxC = Math.max(selDrag.anchorCol, selDrag.focusCol);
          st.updateActiveSheet((s) => ({
            ...s,
            selectedCell: `${colIndexToLetter(minC)}1`,
            selectionEnd: `${colIndexToLetter(maxC)}${st.currentRows}`,
          }));
        }
      }
    }, [clearDragVisuals, tryUpdateFormulaPointRef]);
    const commitSelectionDragRef = useRef(commitSelectionDrag);
    commitSelectionDragRef.current = commitSelectionDrag;

    const handleStartFillHandle = useCallback(
      (
        _cellId: string,
        point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
      ) => {
        const st = stateRef.current;
        if (st.readOnly || st.editingCell) return;
        const b =
          st.selectionBounds ||
          (() => {
            const p = parseCellId(st.selectedCell);
            return p ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row } : null;
          })();
        if (!b) return;
        setContextMenu(null);
        const px = Platform.OS === 'web' ? (point?.clientX ?? point?.pageX) : point?.pageX;
        const py = Platform.OS === 'web' ? (point?.clientY ?? point?.pageY) : point?.pageY;
        if (Platform.OS === 'web') {
          refreshWebPaneOrigin();
        } else if (typeof px === 'number' && typeof py === 'number') {
          const cornerRelX = (st.colOffsets[b.maxCol + 1] ?? 0) - scrollXRef.current;
          const headerH = st.scaledCellHeight || 32;
          let cornerRelY: number;
          if (st.freezeCount > 0 && b.maxRow <= st.freezeCount) {
            cornerRelY = headerH + (st.rowOffsets[b.maxRow] ?? 0);
          } else {
            const dispIdx = findFirstGe(st.displayedRowNums, b.maxRow);
            cornerRelY =
              headerH +
              st.frozenTotalHeight +
              (st.displayedOffsets[dispIdx + 1] ?? 0) -
              scrollYRef.current;
          }
          gridPaneOriginRef.current = { x: px - cornerRelX, y: py - cornerRelY };
        } else {
          gridRightPaneRef.current?.measureInWindow?.((rx: number, ry: number) => {
            gridPaneOriginRef.current = { x: rx, y: ry };
          });
        }
        if (typeof px === 'number' && typeof py === 'number') {
          dragStartPointerRef.current = { px, py };
          dragPointerRef.current = { px, py };
        } else {
          dragStartPointerRef.current = null;
          dragPointerRef.current = null;
        }
        moveDragRef.current = {
          kind: 'autofill',
          sourceBounds: b,
          targetBounds: b,
        };
        if (Platform.OS !== 'web') {
          setIsTouchSelecting(true);
        }
        dragOverlayActiveRef.current = true;
        setIsDragOverlayActive(true);
        const label = formatSelectionLabel(
          `${colIndexToLetter(b.minCol)}${b.minRow}`,
          `${colIndexToLetter(b.maxCol)}${b.maxRow}`
        );
        dragOverlayRef.current?.setPreview(
          {
            mode: 'autofill',
            anchorCol: b.minCol,
            anchorRow: b.minRow,
            focusCol: b.maxCol,
            focusRow: b.maxRow,
            autofillBounds: b,
            pillText: `Fill ${label}`,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        nameBoxRef.current?.setDragLabel(label);
        suppressNextPressRef.current = true;
        setTimeout(() => {
          suppressNextPressRef.current = false;
        }, 350);
        st.focusGridContainer();
      },
      [refreshWebPaneOrigin]
    );

    const handleCellMouseDown = useCallback(
      (
        cellId: string,
        shiftKey: boolean,
        startMove: boolean,
        clickCount = 1,
        point?: { clientX?: number; clientY?: number }
      ) => {
        // Compatibility mousedown right after a long-press release on this cell
        // must not dismiss the just-opened context menu.
        if (menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800 && lastMenuCellIdRef.current === cellId) return;
        const st = stateRef.current;
        setContextMenu(null);
        if (st.activePopover !== 'none') setActivePopover('none');
        refreshWebPaneOrigin();
        const pt =
          point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;

        // Excel formula pointing on click or shift-range while typing =SUM(
        if (!startMove && tryUpdateFormulaPointRef(cellId)) {
          const parsedAnchor = parseCellId(cellId);
          dragAnchorRef.current = cellId;
          isDraggingRef.current = true;
          dragMovedRef.current = false;
          lastDragHoverRef.current = cellId;
          dragStartPointerRef.current = pt;
          dragPointerRef.current = pt;
          if (parsedAnchor) {
            activeSelectionDragRef.current = {
              kind: 'cell',
              anchorCol: parsedAnchor.colIndex,
              anchorRow: parsedAnchor.row,
              anchorId: cellId,
              focusCol: parsedAnchor.colIndex,
              focusRow: parsedAnchor.row,
              focusId: cellId,
              moved: false,
              formulaMode: true,
            };
          }
          suppressNextPressRef.current = true;
          return;
        }

        if (st.editingCell && st.editingCell !== cellId) {
          st.commitPendingEdits();
        } else if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
          st.commitPendingEdits();
        }

        // Format Painter must run here: the normal mouse path below sets
        // suppressNextPressRef, which would otherwise block the press handler.
        if (painterFormatRef.current && !st.readOnly) {
          const painted = painterFormatRef.current;
          painterFormatRef.current = null;
          setPainterFormat(null);
          st.updateActiveSheet(
            (s) => ({
              ...s,
              formats: {
                ...s.formats,
                [cellId]: { ...(s.formats[cellId] || {}), ...painted },
              },
            }),
            true,
          );
          st.selectCellTarget(cellId, false, false);
          suppressNextPressRef.current = true;
          st.focusGridContainer();
          return;
        }

        // Clicking a covered merged cell selects its anchor (mouse path).
        {
          const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
          const mergedHit = (curSheet?.mergedCells || []).find((m) => {
            const b = parseRangeLabel(`${m.start}:${m.end}`);
            return b && isCellInBounds(cellId, b) && m.start !== cellId;
          });
          if (mergedHit) {
            st.selectCellTarget(mergedHit.start, false, false);
            suppressNextPressRef.current = true;
            st.focusGridContainer();
            return;
          }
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
            dragStartPointerRef.current = pt;
            dragPointerRef.current = pt;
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
          clickCount >= 2 ||
          (lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 420);

        lastTapRef.current = { cellId, time: now };

        if (isDoubleTap && !st.readOnly) {
          const val = st.data[cellId] || '';
          inlineTextRef.current = val;
          setInlineText(val);
          editingCellRef.current = cellId;
          setEditingCell(cellId);
          suppressNextPressRef.current = true;
          return;
        }

        const parsedAnchor = parseCellId(cellId);
        dragAnchorRef.current = cellId;
        isDraggingRef.current = true;
        dragMovedRef.current = false;
        lastDragHoverRef.current = cellId;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        if (parsedAnchor) {
          activeSelectionDragRef.current = {
            kind: 'cell',
            anchorCol: parsedAnchor.colIndex,
            anchorRow: parsedAnchor.row,
            anchorId: cellId,
            focusCol: parsedAnchor.colIndex,
            focusRow: parsedAnchor.row,
            focusId: cellId,
            moved: false,
            formulaMode: false,
          };
        }

        st.selectCellTarget(cellId, false, false);
        suppressNextPressRef.current = true;
        st.focusGridContainer();
      },
      [refreshWebPaneOrigin, tryUpdateFormulaPointRef]
    );

    const handleCellMouseEnter = useCallback((cellId: string) => {
      // On desktop Web, window mousemove + rAF coordinate mapping handles cell/autofill/move drags
      // including edge auto-scrolling. Keep this fallback only for synthetic events without pointer coords.
      if (dragPointerRef.current) return;
      if (moveDragRef.current && moveDragRef.current.kind === 'autofill') {
        const parsed = parseCellId(cellId);
        if (!parsed) return;
        const drag = moveDragRef.current;
        const nextTarget = computeAutofillTargetBounds(
          drag.sourceBounds,
          parsed.colIndex,
          parsed.row
        );
        drag.targetBounds = nextTarget;
        if (!dragOverlayActiveRef.current) {
          dragOverlayActiveRef.current = true;
          setIsDragOverlayActive(true);
        }
        const label = formatSelectionLabel(
          `${colIndexToLetter(nextTarget.minCol)}${nextTarget.minRow}`,
          `${colIndexToLetter(nextTarget.maxCol)}${nextTarget.maxRow}`
        );
        dragOverlayRef.current?.setPreview(
          {
            mode: 'autofill',
            anchorCol: drag.sourceBounds.minCol,
            anchorRow: drag.sourceBounds.minRow,
            focusCol: drag.sourceBounds.maxCol,
            focusRow: drag.sourceBounds.maxRow,
            autofillBounds: nextTarget,
            pillText: `Fill ${label}`,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        nameBoxRef.current?.setDragLabel(label);
        return;
      }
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
      const selDrag = activeSelectionDragRef.current;
      const parsed = parseCellId(cellId);
      if (selDrag && selDrag.kind === 'cell' && parsed) {
        selDrag.focusCol = parsed.colIndex;
        selDrag.focusRow = parsed.row;
        selDrag.focusId = cellId;
        selDrag.moved = cellId !== selDrag.anchorId;
        if (!dragOverlayActiveRef.current) {
          dragOverlayActiveRef.current = true;
          setIsDragOverlayActive(true);
        }
        const label = formatSelectionLabel(selDrag.anchorId, selDrag.focusId);
        dragOverlayRef.current?.setPreview(
          {
            mode: 'cell',
            anchorCol: selDrag.anchorCol,
            anchorRow: selDrag.anchorRow,
            focusCol: selDrag.focusCol,
            focusRow: selDrag.focusRow,
            pillText: null,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        if (selDrag.formulaMode) {
          tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
        } else {
          nameBoxRef.current?.setDragLabel(label);
        }
      }
    }, [computeAutofillTargetBounds, tryUpdateFormulaPointRef]);

    const handleCellTouchHoldStart = useCallback(
      (
        cellId: string,
        point?: { pageX?: number; pageY?: number; clientX?: number; clientY?: number; locationX?: number; locationY?: number }
      ) => {
        const px = Platform.OS === 'web' ? (point?.clientX ?? point?.pageX) : point?.pageX;
        const py = Platform.OS === 'web' ? (point?.clientY ?? point?.pageY) : point?.pageY;
        touchHoldPointRef.current = typeof px === 'number' && typeof py === 'number' ? { x: px, y: py } : null;
        if (isDraggingRef.current) return;
        const st = stateRef.current;
        if (st.editingCell) return;

        setContextMenu(null);
        if (st.activePopover !== 'none') setActivePopover('none');
        if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
          st.commitPendingEdits();
        }

        const parsedAnchor = parseCellId(cellId);
        if (!parsedAnchor) return;

        if (Platform.OS === 'web') {
          refreshWebPaneOrigin();
        } else if (
          typeof px === 'number' &&
          typeof py === 'number' &&
          typeof point?.locationX === 'number' &&
          typeof point?.locationY === 'number'
        ) {
          // Calibrate directly in ReactRootView pageX/pageY space (immune to Android statusBar measureInWindow shift).
          const cellRelX = (st.colOffsets[parsedAnchor.colIndex] ?? 0) - scrollXRef.current;
          const headerH = st.scaledCellHeight || 32;
          let cellRelY: number;
          if (st.freezeCount > 0 && parsedAnchor.row <= st.freezeCount) {
            cellRelY = headerH + (st.rowOffsets[parsedAnchor.row - 1] ?? 0);
          } else {
            const dispIdx = findFirstGe(st.displayedRowNums, parsedAnchor.row);
            cellRelY =
              headerH +
              st.frozenTotalHeight +
              (st.displayedOffsets[dispIdx] ?? 0) -
              scrollYRef.current;
          }
          gridPaneOriginRef.current = {
            x: px - (cellRelX + point.locationX),
            y: py - (cellRelY + point.locationY),
          };
        } else {
          gridRightPaneRef.current?.measureInWindow?.((rx: number, ry: number) => {
            gridPaneOriginRef.current = { x: rx, y: ry };
          });
        }

        touchSelectingRef.current = true;
        touchAnchorRef.current = cellId;
        // Consume the release press now: on web the cell's onPress can fire BEFORE
        // the container's onTouchEnd that opens the context menu, which would
        // otherwise clear the just-opened menu (and start an edit).
        suppressNextPressRef.current = true;
        touchDragMovedRef.current = false;
        lastDragHoverRef.current = cellId;
        if (typeof px === 'number' && typeof py === 'number') {
          dragStartPointerRef.current = { px, py };
          dragPointerRef.current = { px, py };
        } else {
          dragStartPointerRef.current = null;
          dragPointerRef.current = null;
        }
        activeSelectionDragRef.current = {
          kind: 'cell',
          anchorCol: parsedAnchor.colIndex,
          anchorRow: parsedAnchor.row,
          anchorId: cellId,
          focusCol: parsedAnchor.colIndex,
          focusRow: parsedAnchor.row,
          focusId: cellId,
          moved: false,
          formulaMode: false,
        };
        setIsTouchSelecting(true);
        dragOverlayActiveRef.current = true;
        setIsDragOverlayActive(true);
        dragOverlayRef.current?.setPreview(
          {
            mode: 'cell',
            anchorCol: parsedAnchor.colIndex,
            anchorRow: parsedAnchor.row,
            focusCol: parsedAnchor.colIndex,
            focusRow: parsedAnchor.row,
            pillText: `Selecting ${cellId}`,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        nameBoxRef.current?.setDragLabel(cellId);
        st.selectCellTarget(cellId, false, false);
      },
      [refreshWebPaneOrigin]
    );

    const handleGridTouchMove = useCallback(
      (e: any) => {
        const isAutofill = moveDragRef.current?.kind === 'autofill';
        if (!isAutofill && (!touchSelectingRef.current || !touchAnchorRef.current)) return;
        const touch = e?.nativeEvent?.touches?.[0] || e?.nativeEvent;
        if (!touch) return;
        const px = Platform.OS === 'web' ? (touch.clientX ?? touch.pageX) : touch.pageX;
        const py = Platform.OS === 'web' ? (touch.clientY ?? touch.pageY) : touch.pageY;
        if (typeof px !== 'number' || typeof py !== 'number') return;

        dragPointerRef.current = { px, py };
        if (!dragStartPointerRef.current) {
          dragStartPointerRef.current = { px, py };
        }
        schedulePointerDragUpdate();
        ensureAutoScrollLoop();
      },
      [schedulePointerDragUpdate, ensureAutoScrollLoop]
    );

    const handleRowMouseDown = useCallback(
      (
        rowNum: number,
        startMove: boolean,
        shiftKey = false,
        point?: { clientX?: number; clientY?: number }
      ) => {
        const st = stateRef.current;
        setContextMenu(null);
        refreshWebPaneOrigin();
        const pt =
          point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;
        if (startMove && !st.readOnly && st.selectionBounds) {
          const count = st.selectionBounds.maxRow - st.selectionBounds.minRow + 1;
          dragStartPointerRef.current = pt;
          dragPointerRef.current = pt;
          moveDragRef.current = {
            kind: 'row',
            startRow: st.selectionBounds.minRow,
            count,
            destRow: st.selectionBounds.minRow,
          };
          setDropRowTarget(st.selectionBounds.minRow);
          suppressNextPressRef.current = true;
          return;
        }
        if (shiftKey) {
          const anchorRow = rowDragAnchorRef.current ?? st.selectionBounds?.minRow ?? rowNum;
          const firstCol = st.colLetters[0] || 'A';
          const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
          st.updateActiveSheet((s) => ({
            ...s,
            selectedCell: `${firstCol}${Math.min(anchorRow, rowNum)}`,
            selectionEnd: `${lastCol}${Math.max(anchorRow, rowNum)}`,
          }));
          suppressNextPressRef.current = true;
          return;
        }
        isDraggingRef.current = true;
        rowDragAnchorRef.current = rowNum;
        dragMovedRef.current = false;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        activeSelectionDragRef.current = {
          kind: 'row',
          anchorRow: rowNum,
          focusRow: rowNum,
          moved: false,
        };
      },
      [refreshWebPaneOrigin]
    );

    const handleRowMouseEnter = useCallback((rowNum: number) => {
      if (dragPointerRef.current) return;
      if (moveDragRef.current && moveDragRef.current.kind === 'row') {
        const drag = moveDragRef.current;
        const maxStart = Math.max(1, stateRef.current.currentRows - drag.count + 1);
        const clamped = Math.max(1, Math.min(maxStart, rowNum));
        if (clamped !== drag.destRow) {
          drag.destRow = clamped;
          setDropRowTarget(clamped);
        }
        return;
      }
      if (isDraggingRef.current && rowDragAnchorRef.current !== null) {
        const anchorRow = rowDragAnchorRef.current;
        const st = stateRef.current;
        dragMovedRef.current = true;
        if (!dragOverlayActiveRef.current) {
          dragOverlayActiveRef.current = true;
          setIsDragOverlayActive(true);
        }
        const minR = Math.min(anchorRow, rowNum);
        const maxR = Math.max(anchorRow, rowNum);
        const firstCol = st.colLetters[0] || 'A';
        const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
        activeSelectionDragRef.current = { kind: 'row', anchorRow, focusRow: rowNum, moved: true };
        dragOverlayRef.current?.setPreview(
          {
            mode: 'row',
            anchorCol: 0,
            anchorRow: minR,
            focusCol: Math.max(0, st.currentCols - 1),
            focusRow: maxR,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        nameBoxRef.current?.setDragLabel(`${firstCol}${minR}:${lastCol}${maxR}`);
      }
    }, []);

    const handleColMouseDown = useCallback(
      (
        colIndex: number,
        startMove: boolean,
        shiftKey = false,
        point?: { clientX?: number; clientY?: number }
      ) => {
        const st = stateRef.current;
        setContextMenu(null);
        refreshWebPaneOrigin();
        const pt =
          point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;
        if (startMove && !st.readOnly && st.selectionBounds) {
          const count = st.selectionBounds.maxCol - st.selectionBounds.minCol + 1;
          dragStartPointerRef.current = pt;
          dragPointerRef.current = pt;
          moveDragRef.current = {
            kind: 'col',
            startCol: st.selectionBounds.minCol,
            count,
            destCol: st.selectionBounds.minCol,
          };
          setDropColTarget(st.selectionBounds.minCol);
          suppressNextPressRef.current = true;
          return;
        }
        if (shiftKey) {
          const anchorCol = colDragAnchorRef.current ?? st.selectionBounds?.minCol ?? colIndex;
          const minC = Math.min(anchorCol, colIndex);
          const maxC = Math.max(anchorCol, colIndex);
          st.updateActiveSheet((s) => ({
            ...s,
            selectedCell: `${colIndexToLetter(minC)}1`,
            selectionEnd: `${colIndexToLetter(maxC)}${st.currentRows}`,
          }));
          suppressNextPressRef.current = true;
          return;
        }
        isDraggingRef.current = true;
        colDragAnchorRef.current = colIndex;
        dragMovedRef.current = false;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        activeSelectionDragRef.current = {
          kind: 'col',
          anchorCol: colIndex,
          focusCol: colIndex,
          moved: false,
        };
      },
      [refreshWebPaneOrigin]
    );

    const handleColMouseEnter = useCallback((colIndex: number) => {
      if (dragPointerRef.current) return;
      if (moveDragRef.current && moveDragRef.current.kind === 'col') {
        const drag = moveDragRef.current;
        const maxStart = Math.max(0, stateRef.current.currentCols - drag.count);
        const clamped = Math.max(0, Math.min(maxStart, colIndex));
        if (clamped !== drag.destCol) {
          drag.destCol = clamped;
          setDropColTarget(clamped);
        }
        return;
      }
      if (isDraggingRef.current && colDragAnchorRef.current !== null) {
        const anchorCol = colDragAnchorRef.current;
        const st = stateRef.current;
        const minC = Math.min(anchorCol, colIndex);
        const maxC = Math.max(anchorCol, colIndex);
        dragMovedRef.current = true;
        if (!dragOverlayActiveRef.current) {
          dragOverlayActiveRef.current = true;
          setIsDragOverlayActive(true);
        }
        activeSelectionDragRef.current = {
          kind: 'col',
          anchorCol,
          focusCol: colIndex,
          moved: true,
        };
        dragOverlayRef.current?.setPreview(
          {
            mode: 'col',
            anchorCol: minC,
            anchorRow: 1,
            focusCol: maxC,
            focusRow: st.currentRows,
          },
          scrollXRef.current,
          scrollYRef.current
        );
        nameBoxRef.current?.setDragLabel(
          `${colIndexToLetter(minC)}1:${colIndexToLetter(maxC)}${st.currentRows}`
        );
      }
    }, []);

    const handleGridTouchEnd = useCallback(
      (e: any) => {
        // Prevent the compatibility mouse/click sequence after a touch-select or
        // autofill drag: the just-opened context menu (from the long-press
        // contextmenu event) sits under the release point and the compat click
        // would otherwise activate its first item (e.g. Cut) and clear the cell.
        if (touchSelectingRef.current || moveDragRef.current?.kind === 'autofill') {
          if (e?.cancelable) e.preventDefault?.();
        }
        stopDragLoops();
        dragPointerRef.current = null;
        dragStartPointerRef.current = null;

        if (moveDragRef.current && moveDragRef.current.kind === 'autofill') {
          const drag = moveDragRef.current;
          moveDragRef.current = null;
          clearDragVisuals();
          setIsTouchSelecting(false);
          setAutofillPreviewBounds(null);
          if (
            drag.targetBounds.minCol !== drag.sourceBounds.minCol ||
            drag.targetBounds.maxCol !== drag.sourceBounds.maxCol ||
            drag.targetBounds.minRow !== drag.sourceBounds.minRow ||
            drag.targetBounds.maxRow !== drag.sourceBounds.maxRow
          ) {
            stateRef.current.commitAutofillRange(drag.sourceBounds, drag.targetBounds);
          }
          return;
        }
        if (!touchSelectingRef.current) return;
        const moved = touchDragMovedRef.current || Boolean(activeSelectionDragRef.current?.moved);
        const anchor = touchAnchorRef.current;
        const holdPoint = touchHoldPointRef.current as { x: number; y: number } | null;

        touchSelectingRef.current = false;
        touchAnchorRef.current = null;
        touchHoldPointRef.current = null;
        touchDragMovedRef.current = false;
        lastDragHoverRef.current = null;
        setIsTouchSelecting(false);
        commitSelectionDrag();

        suppressNextPressRef.current = true;
        setTimeout(() => {
          suppressNextPressRef.current = false;
        }, 350);

        if (!moved && anchor) {
          const st = stateRef.current;
          st.commitPendingEdits();
          const parsed = parseCellId(anchor);
          if (parsed) {
            // Web (mobile browsers): anchor the menu at the long-press point.
            // Native keeps the centered placement (0,0 clamped by the renderer).
            const hold = holdPoint;
            const isWebHold = Platform.OS === 'web';
            setContextMenu({
              kind: 'cell',
              x: isWebHold && hold ? hold.x : 0,
              y: isWebHold && hold ? hold.y : 0,
              targetRow: parsed.row,
              targetCol: parsed.colIndex,
            });
            menuOpenedAtRef.current = Date.now();
            menuOpenedViaTouchRef.current = true;
            lastMenuCellIdRef.current = anchor;
          }
        }
      },
      [stopDragLoops, clearDragVisuals, commitSelectionDrag]
    );

    const handleOpenCellContextMenu = useCallback(
      (cellId: string, clientX: number, clientY: number, viaTouch?: boolean) => {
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
        menuOpenedAtRef.current = Date.now();
        menuOpenedViaTouchRef.current = !!viaTouch;
        lastMenuCellIdRef.current = cellId;
      },
      []
    );

    const handleOpenColMenu = useCallback(
      (col: string, colIndex: number, clientX: number, clientY: number, viaTouch?: boolean) => {
        // RN Web fires onPress after onLongPress on release; consume it so the
        // header press doesn't immediately dismiss this menu. Touch-web only:
        // native mobile doesn't emit a compat press and desktop right-click must not suppress.
        if (viaTouch && Platform.OS === 'web') {
          suppressNextPressRef.current = true;
          setTimeout(() => {
            suppressNextPressRef.current = false;
          }, 350);
        }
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
        menuOpenedAtRef.current = Date.now();
        menuOpenedViaTouchRef.current = !!viaTouch;
      },
      []
    );

    const handleOpenRowMenu = useCallback((rowNum: number, clientX: number, clientY: number, viaTouch?: boolean) => {
      if (viaTouch && Platform.OS === 'web') {
        suppressNextPressRef.current = true;
        setTimeout(() => {
          suppressNextPressRef.current = false;
        }, 350);
      }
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
      menuOpenedAtRef.current = Date.now();
      menuOpenedViaTouchRef.current = !!viaTouch;
    }, []);

    const handlePressCell = useCallback((cellId: string, shiftKey: boolean) => {
      if (suppressNextPressRef.current || dragMovedRef.current) {
        suppressNextPressRef.current = false;
        return;
      }
      // Compatibility press right after a long-press release on this cell (web touch) must
      // not dismiss the just-opened context menu (or start an edit).
      if (
        Platform.OS === 'web' &&
        menuOpenedViaTouchRef.current &&
        Date.now() - menuOpenedAtRef.current < 800 &&
        lastMenuCellIdRef.current === cellId
      ) {
        return;
      }
      setContextMenu(null);
      const st = stateRef.current;
      if (st.activePopover !== 'none') setActivePopover('none');

      if (tryUpdateFormulaPointRef(cellId)) {
        if (Platform.OS !== 'web' && isFormulaBarFocusedRef.current) {
          setTimeout(() => formulaInputRef.current?.focus?.(), 20);
        }
        st.focusGridContainer();
        return;
      }

      // Format Painter: apply copied format to the tapped cell, then stop.
      if (painterFormatRef.current && !st.readOnly) {
        const painted = painterFormatRef.current;
        painterFormatRef.current = null;
        setPainterFormat(null);
        st.updateActiveSheet(
          (s) => ({
            ...s,
            formats: {
              ...s.formats,
              [cellId]: { ...(s.formats[cellId] || {}), ...painted },
            },
          }),
          true,
        );
        st.selectCellTarget(cellId, false, false);
        st.focusGridContainer();
        return;
      }

      // Tapping a covered merged cell selects its anchor instead.
      {
        const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
        const mergedHit = (curSheet?.mergedCells || []).find((m) => {
          const b = parseRangeLabel(`${m.start}:${m.end}`);
          return b && isCellInBounds(cellId, b) && m.start !== cellId;
        });
        if (mergedHit) {
          st.selectCellTarget(mergedHit.start, false, false);
          st.focusGridContainer();
          return;
        }
      }

      const wasInlineEditingOther = Boolean(st.editingCell && st.editingCell !== cellId);
      const wasFormulaFocusedOther = Boolean(
        Platform.OS !== 'web' && isFormulaBarFocusedRef.current && st.selectedCell !== cellId
      );

      if (wasInlineEditingOther) {
        if (Platform.OS !== 'web') {
          suppressBlurExitRef.current = true;
          setTimeout(() => {
            suppressBlurExitRef.current = false;
          }, 260);
        }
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

      const editLocked = (() => {
        const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
        return curSheet ? isCellLockedOnSheet(curSheet, cellId) : false;
      })();

      if (
        (alreadySelected || isSecondTap || (Platform.OS !== 'web' && wasInlineEditingOther)) &&
        !st.readOnly &&
        !editLocked
      ) {
        if (Platform.OS !== 'web' && wasInlineEditingOther) {
          st.selectCellTarget(cellId, false, false);
        }
        const val = st.data[cellId] || '';
        inlineTextRef.current = val;
        setInlineText(val);
        editingCellRef.current = cellId;
        setEditingCell(cellId);
        return;
      }

      st.selectCellTarget(cellId, false, false);
      if (wasFormulaFocusedOther) {
        const val = st.data[cellId] || '';
        formulaDraftRef.current = val;
        setFormulaDraft(val);
        setTimeout(() => formulaInputRef.current?.focus?.(), 20);
      }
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
        formulaPointRef.current = null;
        editingCellRef.current = null;
        setEditingCell(null);
        inlineTextRef.current = '';
        setInlineText('');
        st.focusGridContainer();
        return;
      }

      if (Platform.OS !== 'web') {
        suppressBlurExitRef.current = true;
        setTimeout(() => {
          suppressBlurExitRef.current = false;
        }, 260);
      }

      st.commitPendingEdits();
      const parsed = parseCellId(current);
      if (parsed) {
        let nextCellId: string | null = null;
        if (key === 'Enter') {
          const nextRow = shiftKey
            ? Math.max(1, parsed.row - 1)
            : Math.min(st.currentRows, parsed.row + 1);
          nextCellId = `${parsed.col}${nextRow}`;
        } else if (key === 'Tab') {
          const nextCol = shiftKey
            ? Math.max(0, parsed.colIndex - 1)
            : Math.min(st.currentCols - 1, parsed.colIndex + 1);
          nextCellId = `${colIndexToLetter(nextCol)}${parsed.row}`;
        }
        if (nextCellId) {
          st.selectCellTarget(nextCellId, false, true);
          if (Platform.OS !== 'web' && !st.readOnly) {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            const locked = curSheet ? isCellLockedOnSheet(curSheet, nextCellId) : false;
            if (!locked) {
              const nextVal = curSheet?.data[nextCellId] || '';
              inlineTextRef.current = nextVal;
              setInlineText(nextVal);
              editingCellRef.current = nextCellId;
              setEditingCell(nextCellId);
              setTimeout(() => inlineInputRef.current?.focus?.(), 30);
              return;
            }
          }
        }
      }
      st.focusGridContainer();
    }, []);

    const handleBlurInline = useCallback(() => {
      if (formulaPointRef.current) return;
      if (
        Platform.OS !== 'web' &&
        (suppressBlurExitRef.current ||
          activePopoverRef.current !== 'none' ||
          toolModalRef.current !== null ||
          contextMenuRef.current !== null)
      ) {
        stateRef.current.commitPendingEdits(true);
        return;
      }
      stateRef.current.commitPendingEdits();
    }, []);

    const handlePressColHeader = useCallback((col: string, shiftKey = false) => {
      if (suppressNextPressRef.current) {
        suppressNextPressRef.current = false;
        return;
      }
      const st = stateRef.current;
      st.commitPendingEdits();
      if (shiftKey && st.selectionBounds) {
        const colIdx = colLetterToIndex(col);
        const minC = Math.min(st.selectionBounds.minCol, colIdx);
        const maxC = Math.max(st.selectionBounds.maxCol, colIdx);
        st.updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${colIndexToLetter(minC)}1`,
          selectionEnd: `${colIndexToLetter(maxC)}${st.currentRows}`,
        }));
      } else {
        st.updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${col}1`,
          selectionEnd: `${col}${st.currentRows}`,
        }));
      }
      st.focusGridContainer();
    }, []);

    const handlePressRowHeader = useCallback((rowNum: number, shiftKey = false) => {
      if (suppressNextPressRef.current) {
        suppressNextPressRef.current = false;
        return;
      }
      const st = stateRef.current;
      st.commitPendingEdits();
      const firstCol = st.colLetters[0] || 'A';
      const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
      if (shiftKey && st.selectionBounds) {
        const minR = Math.min(st.selectionBounds.minRow, rowNum);
        const maxR = Math.max(st.selectionBounds.maxRow, rowNum);
        st.updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${firstCol}${minR}`,
          selectionEnd: `${lastCol}${maxR}`,
        }));
      } else {
        st.updateActiveSheet((s) => ({
          ...s,
          selectedCell: `${firstCol}${rowNum}`,
          selectionEnd: `${lastCol}${rowNum}`,
        }));
      }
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
          const nextCellId = `${parsed.col}${nextRow}`;
          selectCellTarget(nextCellId, false, true);
          if (Platform.OS !== 'web') {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            const nextVal = curSheet?.data[nextCellId] || '';
            formulaDraftRef.current = nextVal;
            setFormulaDraft(nextVal);
            setTimeout(() => formulaInputRef.current?.focus?.(), 20);
            return;
          }
        }
        focusGridContainer();
      },
      [commitPendingEdits, selectedCell, currentRows, selectCellTarget, focusGridContainer]
    );

    // --- Export & Import Engine (CSV, TSV, AOA, Excel XML, Lossless JSON) ---

    const buildLiveComputedContext = useCallback(() => {
      const liveSheets = sheetsRef.current;
      const liveActiveId = activeSheetIdRef.current;
      const liveActive = liveSheets.find((s) => s.id === liveActiveId) || liveSheets[0];
      const liveSheetsByName: Record<string, CellGrid> = {};
      for (const s of liveSheets) liveSheetsByName[s.name] = s.data;
      const computedBySheetId: Record<string, Record<string, string>> = {};
      for (const s of liveSheets) {
        if (!enableFormulas) {
          computedBySheetId[s.id] = s.data;
        } else if (s.id === activeSheet.id && s.data === activeSheet.data && liveSheets.length === sheets.length) {
          computedBySheetId[s.id] = computedValues;
        } else {
          computedBySheetId[s.id] = computeSheetValues(
        s.data,
        liveSheetsByName,
        s.name,
        namedRangesRef.current,
      );
        }
      }
      return { liveSheets, liveActive, liveActiveId: liveActive.id, computedBySheetId };
    }, [enableFormulas, activeSheet.id, activeSheet.data, sheets.length, computedValues]);

    const generateCSV = useCallback(
      (options?: ExportDelimitedOptions) => {
        const ctx = buildLiveComputedContext();
        return exportDelimitedCSV(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, options);
      },
      [buildLiveComputedContext]
    );

    const generateTSV = useCallback(
      (options?: ExportDelimitedOptions) => {
        const ctx = buildLiveComputedContext();
        return exportDelimitedTSV(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, options);
      },
      [buildLiveComputedContext]
    );

    const generateAOA = useCallback(
      (options?: ExportAOAOptions) => {
        const ctx = buildLiveComputedContext();
        return sheetToAOA(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, {
          ...options,
          rowCount: ctx.liveActive.rowCount ?? rows,
          colCount: ctx.liveActive.colCount ?? defaultColCount,
        });
      },
      [buildLiveComputedContext, rows, defaultColCount]
    );

    const generateWorkbookSnapshot = useCallback((): WorkbookExportData => {
      const liveSheets = sheetsRef.current;
      const liveActive = liveSheets.find((s) => s.id === activeSheetIdRef.current) || liveSheets[0];
      return {
        version: 1,
        app: 'rn-bahi',
        exportedAt: new Date().toISOString(),
        activeSheetId: liveActive.id,
        sheets: liveSheets,
        namedRanges: { ...namedRangesRef.current },
      };
    }, []);

    const generateJSON = useCallback(
      (pretty = true) => {
        const liveSheets = sheetsRef.current;
        const liveActive = liveSheets.find((s) => s.id === activeSheetIdRef.current) || liveSheets[0];
        return serializeWorkbookJSON(liveSheets, liveActive.id, pretty);
      },
      []
    );

    const generateExcelXML = useCallback(() => {
      const ctx = buildLiveComputedContext();
      return serializeWorkbookExcelXML(ctx.liveSheets, ctx.computedBySheetId);
    }, [buildLiveComputedContext]);

    const generateXLSX = useCallback(
      (options?: ExportXLSXOptions): Uint8Array => {
        const ctx = buildLiveComputedContext();
        return serializeWorkbookXLSX(ctx.liveSheets, ctx.computedBySheetId, {
          ...options,
          activeSheetId: options?.activeSheetId ?? ctx.liveActiveId,
        });
      },
      [buildLiveComputedContext]
    );

    const generatePDF = useCallback(
      (options?: ExportPDFOptions): Uint8Array => {
        const ctx = buildLiveComputedContext();
        return serializeWorkbookPDF(ctx.liveSheets, ctx.computedBySheetId, {
          ...options,
          activeSheetId: options?.activeSheetId ?? ctx.liveActiveId,
        });
      },
      [buildLiveComputedContext]
    );

    const triggerWebDownload = useCallback(
      (content: string | Uint8Array, filename: string, mime: string): boolean => {
        if (Platform.OS !== 'web') return false;
        try {
          const g = globalThis as any;
          const doc = g.document;
          if (doc && g.Blob && g.URL) {
            const blob = new g.Blob([content], { type: mime });
            const url = g.URL.createObjectURL(blob);
            const link = doc.createElement('a');
            link.href = url;
            link.download = filename;
            doc.body.appendChild(link);
            link.click();
            doc.body.removeChild(link);
            setTimeout(() => {
              try {
                g.URL.revokeObjectURL(url);
              } catch {
                // ignore
              }
            }, 1000);
            return true;
          }
        } catch {
          // Fall back to preview modal
        }
        return false;
      },
      []
    );

    const handleExportFormat = useCallback(
      async (format: ExportFormat, forcePreview = false) => {
        commitPendingEdits();
        const safeName = (activeSheet.name || 'Sheet').replace(/[^a-zA-Z0-9_-]+/g, '_');
        let content: string | Uint8Array = '';
        let filename = `${safeName}.csv`;
        let mime = 'text/csv;charset=utf-8;';
        let title = `CSV Export (${activeSheet.name})`;

        if (format === 'xlsx') {
          content = generateXLSX();
          filename = 'workbook.xlsx';
          mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
          title = 'Excel Workbook (.xlsx)';
        } else if (format === 'pdf') {
          content = generatePDF({ title: activeSheet.name || 'rn-bahi Workbook' });
          filename = `${safeName || 'workbook'}.pdf`;
          mime = 'application/pdf';
          title = `PDF Document (${activeSheet.name})`;
        } else if (format === 'csv') {
          content = generateCSV({ includeFormulas: false });
          filename = `${safeName}.csv`;
          mime = 'text/csv;charset=utf-8;';
          title = `CSV Export (${activeSheet.name})`;
        } else if (format === 'csv-formulas') {
          content = generateCSV({ includeFormulas: true });
          filename = `${safeName}-formulas.csv`;
          mime = 'text/csv;charset=utf-8;';
          title = `CSV Formulas (${activeSheet.name})`;
        } else if (format === 'tsv') {
          content = generateTSV({ includeFormulas: false });
          filename = `${safeName}.tsv`;
          mime = 'text/tab-separated-values;charset=utf-8;';
          title = `TSV Export (${activeSheet.name})`;
        } else if (format === 'excel-xml') {
          content = generateExcelXML();
          filename = 'workbook.xls';
          mime = 'application/vnd.ms-excel;charset=utf-8;';
          title = 'Excel Workbook (.xls XML)';
        } else {
          content = generateJSON(true);
          filename = 'workbook.json';
          mime = 'application/json;charset=utf-8;';
          title = 'JSON Workbook (Lossless)';
        }

        const payload: ExportFilePayload = {
          format,
          content,
          filename,
          mimeType: mime,
          sheetName: activeSheet.name,
        };
        onExport?.(payload);

        if (!forcePreview && triggerWebDownload(content, filename, mime)) {
          setActivePopover('none');
          focusGridContainer();
          return;
        }

        if (!forcePreview && onExportFile) {
          try {
            const handled = await onExportFile(payload);
            if (handled === true) {
              setActivePopover('none');
              focusGridContainer();
              return;
            }
          } catch {
            // Fall through to preview modal
          }
        }

        setCsvExportText(
          typeof content === 'string'
            ? content
            : `${format === 'pdf' ? 'PDF document' : 'Excel workbook'} (${filename}, ${content.byteLength} bytes) ready.\n\nPass onExportFile on native mobile (e.g. expo-file-system + expo-sharing) or export from a browser to download binary files directly.`
        );
        setExportPreviewMeta({ title, filename, mime });
        setExportCopyFeedback(false);
        setActivePopover('csvModal');
      },
      [
        commitPendingEdits,
        activeSheet.name,
        generateXLSX,
        generatePDF,
        generateCSV,
        generateTSV,
        generateExcelXML,
        generateJSON,
        onExport,
        onExportFile,
        triggerWebDownload,
        focusGridContainer,
      ]
    );

    const shiftSheetPayload = useCallback(
      (
        srcData: CellGrid,
        srcFormats: CellFormatMap,
        rowOffset: number,
        colOffset: number
      ): { data: CellGrid; formats: CellFormatMap; maxRow: number; maxCol: number } => {
        const nextData: CellGrid = {};
        const nextFormats: CellFormatMap = {};
        let maxRow = Math.max(1, rowOffset + 1);
        let maxCol = Math.max(1, colOffset + 1);

        for (const [k, v] of Object.entries(srcData)) {
          const p = parseCellId(k);
          if (!p) continue;
          const r = p.row + rowOffset;
          const c = p.colIndex + colOffset;
          const id = `${colIndexToLetter(c)}${r}`;
          nextData[id] = v;
          if (r > maxRow) maxRow = r;
          if (c + 1 > maxCol) maxCol = c + 1;
        }
        for (const [k, fmt] of Object.entries(srcFormats)) {
          const p = parseCellId(k);
          if (!p) continue;
          const r = p.row + rowOffset;
          const c = p.colIndex + colOffset;
          const id = `${colIndexToLetter(c)}${r}`;
          nextFormats[id] = fmt;
          if (r > maxRow) maxRow = r;
          if (c + 1 > maxCol) maxCol = c + 1;
        }
        return { data: nextData, formats: nextFormats, maxRow, maxCol };
      },
      []
    );

    const applyGridToActiveSheet = useCallback(
      (
        importedData: CellGrid,
        importedFormats: CellFormatMap,
        neededRows: number,
        neededCols: number,
        options: ImportSheetOptions = {},
        format: ImportFormat = 'csv'
      ) => {
        if (readOnly) return;
        commitPendingEdits();
        const startRow = Math.max(1, options.startRow ?? 1);
        const startCol = Math.max(0, options.startCol ?? 0);
        const shouldReplace =
          options.replaceExisting ?? (startRow === 1 && startCol === 0);

        updateActiveSheet((s) => {
          const nextData = shouldReplace
            ? { ...importedData }
            : { ...s.data, ...importedData };
          const nextFormats = shouldReplace
            ? { ...importedFormats }
            : { ...s.formats, ...importedFormats };
          return {
            ...s,
            data: nextData,
            formats: nextFormats,
            rowCount: Math.max(s.rowCount ?? rows, neededRows),
            colCount: Math.max(s.colCount ?? defaultColCount, neededCols),
            selectedCell: shouldReplace ? 'A1' : `${colIndexToLetter(startCol)}${startRow}`,
            selectionEnd: undefined,
          };
        }, true);

        onImport?.({
          format,
          sheetCount: 1,
          rowCount: neededRows,
          colCount: neededCols,
        });
      },
      [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount, onImport]
    );

    const applyParsedResult = useCallback(
      (
        parsed: ParsedSheetResult,
        mode: ImportTargetMode,
        sheetOpts: ImportSheetOptions = {},
        appendWorkbook = false
      ) => {
        if (readOnly || parsed.sheets.length === 0) return;
        commitPendingEdits();
        const first = parsed.sheets[0];

        if (mode === 'replace-sheet') {
          applyGridToActiveSheet(
            first.data,
            first.formats || {},
            first.rowCount,
            first.colCount,
            { replaceExisting: true },
            parsed.format
          );
          return;
        }

        if (mode === 'append-sheet') {
          const hasAnyExisting = Object.keys(activeSheet.data).some((k) => Boolean(activeSheet.data[k]));
          const existingBounds = hasAnyExisting ? getPopulatedBounds(activeSheet.data) : { maxRow: 0, maxCol: 1 };
          const startRow = hasAnyExisting ? existingBounds.maxRow + 1 : 1;
          const shifted = shiftSheetPayload(
            first.data,
            first.formats || {},
            startRow - 1,
            0
          );
          applyGridToActiveSheet(
            shifted.data,
            shifted.formats,
            shifted.maxRow,
            shifted.maxCol,
            { startRow, startCol: 0, replaceExisting: false },
            parsed.format
          );
          return;
        }

        if (mode === 'at-selection') {
          const startRow = Math.max(1, sheetOpts.startRow ?? selectedParsed?.row ?? 1);
          const startCol = Math.max(0, sheetOpts.startCol ?? selectedParsed?.colIndex ?? 0);
          const shifted = shiftSheetPayload(
            first.data,
            first.formats || {},
            startRow - 1,
            startCol
          );
          applyGridToActiveSheet(
            shifted.data,
            shifted.formats,
            shifted.maxRow,
            shifted.maxCol,
            { startRow, startCol, replaceExisting: false },
            parsed.format
          );
          return;
        }

        if (mode === 'new-sheet' || (mode === 'replace-workbook' && appendWorkbook)) {
          const prev = sheetsRef.current;
          const ts = Date.now();
          const existingNames = new Set(prev.map((s) => s.name.toLowerCase()));
          const renamePairs: Array<{ oldName: string; newName: string }> = [];
          const added: SheetData[] = parsed.sheets.map((imp, idx) => {
            const baseName = imp.name || `Imported${prev.length + idx + 1}`;
            let candidate = baseName;
            let suffix = 2;
            while (existingNames.has(candidate.toLowerCase())) {
              candidate = `${baseName} (${suffix++})`;
            }
            existingNames.add(candidate.toLowerCase());
            if (candidate !== baseName) {
              renamePairs.push({ oldName: baseName, newName: candidate });
            }
            return {
              id: `sheet-${ts}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
              name: candidate,
              data: { ...(imp.data || {}) },
              formats: { ...(imp.formats || {}) },
              rowCount: Math.max(rows, imp.rowCount || 1),
              colCount: Math.max(defaultColCount, imp.colCount || 1),
              colWidths: imp.colWidths ? { ...imp.colWidths } : undefined,
              rowHeights: imp.rowHeights ? { ...imp.rowHeights } : undefined,
              tabColor: imp.tabColor,
              mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
              freezeRows: imp.freezeRows,
              filterState: imp.filterState ?? undefined,
              conditionalFormats:
                imp.conditionalFormats && imp.conditionalFormats.length > 0
                  ? imp.conditionalFormats
                  : undefined,
              dataValidations:
                imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                  ? imp.dataValidations
                  : undefined,
              sheetProtection: imp.sheetProtection,
              selectedCell: 'A1',
            };
          });
          if (renamePairs.length > 0) {
            for (const s of added) {
              for (const [k, raw] of Object.entries(s.data)) {
                if (typeof raw === 'string' && raw.startsWith('=')) {
                  let updated = raw;
                  for (const rp of renamePairs) {
                    updated = renameSheetInFormula(updated, rp.oldName, rp.newName);
                  }
                  s.data[k] = updated;
                }
              }
            }
          }
          const createdFirstId = added[0]?.id;
          commitSheetsSync([...prev, ...added], createdFirstId);
          for (const ns of added) {
            emitLocalOperation({ type: 'add_sheet', sheet: ns });
          }

          const maxR = Math.max(...parsed.sheets.map((s) => s.rowCount || 1));
          const maxC = Math.max(...parsed.sheets.map((s) => s.colCount || 1));
          onImport?.({
            format: parsed.format,
            sheetCount: parsed.sheets.length,
            rowCount: maxR,
            colCount: maxC,
          });
          return;
        }

        if (mode === 'create-new') {
          const tsNew = Date.now();
          const usedNew = new Set<string>();
          const freshSheets: SheetData[] = parsed.sheets.map((imp, idx) => {
            const baseName = imp.name || `Sheet${idx + 1}`;
            let candidate = baseName;
            let suffix = 2;
            while (usedNew.has(candidate.toLowerCase())) {
              candidate = `${baseName} (${suffix++})`;
            }
            usedNew.add(candidate.toLowerCase());
            return {
              id: `sheet-${tsNew}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
              name: candidate,
              data: imp.data || {},
              formats: imp.formats || {},
              rowCount: Math.max(rows, imp.rowCount || 1),
              colCount: Math.max(defaultColCount, imp.colCount || 1),
              tabColor: imp.tabColor,
              mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
              freezeRows: imp.freezeRows,
              filterState: imp.filterState ?? undefined,
              conditionalFormats:
                imp.conditionalFormats && imp.conditionalFormats.length > 0
                  ? imp.conditionalFormats
                  : undefined,
              dataValidations:
                imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                  ? imp.dataValidations
                  : undefined,
              sheetProtection: imp.sheetProtection,
              selectedCell: 'A1',
            };
          });
          undoMapRef.current = {};
          redoMapRef.current = {};
          commitSheetsSync(freshSheets, freshSheets[0].id);
          setUndoMap({});
          setRedoMap({});
          emitLocalOperation({
            type: 'replace_workbook',
            sheets: freshSheets,
            activeSheetId: freshSheets[0].id,
          });
          onImport?.({
            format: parsed.format,
            sheetCount: freshSheets.length,
            rowCount: Math.max(...freshSheets.map((s) => s.rowCount || 1)),
            colCount: Math.max(...freshSheets.map((s) => s.colCount || 1)),
          });
          return;
        }

        // 'replace-workbook'
        const ts = Date.now();
        const usedNames = new Set<string>();
        const nextSheets: SheetData[] = parsed.sheets.map((imp, idx) => {
          const baseName = imp.name || `Sheet${idx + 1}`;
          let candidate = baseName;
          let suffix = 2;
          while (usedNames.has(candidate.toLowerCase())) {
            candidate = `${baseName} (${suffix++})`;
          }
          usedNames.add(candidate.toLowerCase());
          return {
            id: `sheet-${ts}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            name: candidate,
            data: imp.data || {},
            formats: imp.formats || {},
            rowCount: Math.max(rows, imp.rowCount || 1),
            colCount: Math.max(defaultColCount, imp.colCount || 1),
            tabColor: imp.tabColor,
            mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
            freezeRows: imp.freezeRows,
            filterState: imp.filterState ?? undefined,
            conditionalFormats:
              imp.conditionalFormats && imp.conditionalFormats.length > 0
                ? imp.conditionalFormats
                : undefined,
            dataValidations:
              imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                ? imp.dataValidations
                : undefined,
            sheetProtection: imp.sheetProtection,
            selectedCell: 'A1',
          };
        });

        const matchByName = parsed.activeSheetName
          ? nextSheets.find((s) => s.name === parsed.activeSheetName)
          : undefined;
        const nextActiveId = (matchByName || nextSheets[0]).id;
        undoMapRef.current = {};
        redoMapRef.current = {};
        commitSheetsSync(nextSheets, nextActiveId);
        setUndoMap({});
        setRedoMap({});
        emitLocalOperation({
          type: 'replace_workbook',
          sheets: nextSheets,
          activeSheetId: nextActiveId,
        });

        const maxR = Math.max(...nextSheets.map((s) => s.rowCount || 1));
        const maxC = Math.max(...nextSheets.map((s) => s.colCount || 1));
        onImport?.({
          format: parsed.format,
          sheetCount: nextSheets.length,
          rowCount: maxR,
          colCount: maxC,
        });
      },
      [
        readOnly,
        commitPendingEdits,
        applyGridToActiveSheet,
        activeSheet.data,
        selectedParsed,
        shiftSheetPayload,
        rows,
        defaultColCount,
        onImport,
      ]
    );

    const isBinaryImportPayload = useCallback(
      (name: string, data: string | ArrayBuffer | Uint8Array): boolean => {
        if (typeof data === 'string') return false;
        const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
        if (
          bytes.length >= 4 &&
          ((bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) ||
            (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0))
        ) {
          return true;
        }
        return /\.(xlsx|xlsm|xlsb|ods)$/i.test(name);
      },
      []
    );

    const decodeImportText = useCallback((raw: ArrayBuffer | Uint8Array): string => {
      const bytes = raw instanceof Uint8Array ? raw : new Uint8Array(raw);
      const TD = (globalThis as any).TextDecoder;
      if (typeof TD === 'function') {
        try {
          return new TD('utf-8').decode(bytes);
        } catch {
          // fall through to manual UTF-8 decoder
        }
      }
      let out = '';
      let i = 0;
      while (i < bytes.length) {
        const b1 = bytes[i++];
        if (b1 < 0x80) {
          out += String.fromCharCode(b1);
        } else if (b1 >= 0xc0 && b1 < 0xe0 && i < bytes.length) {
          const b2 = bytes[i++];
          out += String.fromCharCode(((b1 & 0x1f) << 6) | (b2 & 0x3f));
        } else if (b1 >= 0xe0 && b1 < 0xf0 && i + 1 < bytes.length) {
          const b2 = bytes[i++];
          const b3 = bytes[i++];
          out += String.fromCharCode(((b1 & 0x0f) << 12) | ((b2 & 0x3f) << 6) | (b3 & 0x3f));
        } else if (b1 >= 0xf0 && i + 2 < bytes.length) {
          const b2 = bytes[i++];
          const b3 = bytes[i++];
          const b4 = bytes[i++];
          const cp =
            (((b1 & 0x07) << 18) | ((b2 & 0x3f) << 12) | ((b3 & 0x3f) << 6) | (b4 & 0x3f)) - 0x10000;
          out += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
        } else {
          out += String.fromCharCode(b1);
        }
      }
      return out;
    }, []);

    const resolveImportDelimiter = useCallback(
      (mode: SeparatorMode, customVal: string): string | undefined => {
        if (mode === 'tab') return '\t';
        if (mode === 'comma') return ',';
        if (mode === 'semicolon') return ';';
        if (mode === 'custom') return customVal || ',';
        return undefined;
      },
      []
    );

    const stageImportFileAndOpenDialog = useCallback(
      (name: string, payloadData: string | ArrayBuffer | Uint8Array) => {
        commitPendingEdits();
        const isBinary = isBinaryImportPayload(name, payloadData);
        const normalizedData = isBinary
          ? payloadData
          : typeof payloadData === 'string'
            ? payloadData
            : decodeImportText(payloadData);
        try {
          const preview = parseSpreadsheetInput(normalizedData, name);
          const first = preview.sheets[0];
          const isDelimited =
            isDelimitedImportFormat(name) ||
            preview.format === 'csv' ||
            preview.format === 'tsv' ||
            preview.format === 'txt';
          const totalCells = preview.sheets.reduce((sum, s) => sum + Object.keys(s.data).length, 0);
          setStagedImportFile({
            name,
            data: normalizedData,
            isBinary,
            isDelimited,
            detectedFormat: preview.format,
            sheetCount: preview.sheets.length,
            rowCount: first?.rowCount || 1,
            colCount: first?.colCount || 1,
            cellCount: totalCells,
          });
          setImportTargetMode('replace-workbook');
          setImportSeparatorMode(preview.format === 'tsv' && name.toLowerCase().endsWith('.tsv') ? 'tab' : 'auto');
          setImportCustomSeparator('|');
          setImportConvertText(true);
          setImportOpenMenu('none');
          setImportError(null);
          setActivePopover('importModal');
        } catch (err: any) {
          setStagedImportFile({
            name,
            data: normalizedData,
            isBinary,
            isDelimited: isDelimitedImportFormat(name),
            detectedFormat: 'csv',
            sheetCount: 1,
            rowCount: 1,
            colCount: 1,
            cellCount: 0,
          });
          setImportTargetMode('replace-workbook');
          setImportSeparatorMode('auto');
          setImportConvertText(true);
          setImportOpenMenu('none');
          setImportError(err?.message || 'Could not inspect selected file.');
          setActivePopover('importModal');
        }
      },
      [commitPendingEdits, isBinaryImportPayload, decodeImportText]
    );

    const handleConfirmStagedImport = useCallback(() => {
      if (readOnly || !stagedImportFile) return;
      try {
        const delim = stagedImportFile.isDelimited
          ? resolveImportDelimiter(importSeparatorMode, importCustomSeparator)
          : undefined;
        const parsed = parseSpreadsheetInput(stagedImportFile.data, stagedImportFile.name, {
          delimiter: delim,
          convertText: stagedImportFile.isDelimited ? importConvertText : true,
        });
        applyParsedResult(parsed, importTargetMode);
        setImportError(null);
        setStagedImportFile(null);
        setImportOpenMenu('none');
        setActivePopover('none');
        focusGridContainer();
      } catch (err: any) {
        setImportError(err?.message || 'Could not import selected file.');
      }
    }, [
      readOnly,
      stagedImportFile,
      resolveImportDelimiter,
      importSeparatorMode,
      importCustomSeparator,
      importConvertText,
      importTargetMode,
      applyParsedResult,
      focusGridContainer,
    ]);

    const handleWebFileSelected = useCallback(
      async (file: any) => {
        if (!file || readOnly) return;
        try {
          const name = String(file.name || 'workbook');
          if (typeof file.arrayBuffer === 'function') {
            const buf: ArrayBuffer = await file.arrayBuffer();
            stageImportFileAndOpenDialog(name, buf);
            return;
          }
          const g = globalThis as any;
          if (g.FileReader) {
            const reader = new g.FileReader();
            const likelyBinary = /\.(xlsx|xlsm|xlsb|xls|ods)$/i.test(name);
            reader.onload = () => {
              if (reader.result instanceof ArrayBuffer || typeof reader.result === 'string') {
                stageImportFileAndOpenDialog(name, reader.result);
              } else {
                setImportError('Unsupported file result.');
                setActivePopover('importModal');
              }
            };
            reader.onerror = () => {
              setImportError('Failed to read selected file.');
              setActivePopover('importModal');
            };
            if (likelyBinary) {
              reader.readAsArrayBuffer(file);
            } else {
              reader.readAsText(file);
            }
          }
        } catch {
          setImportError('Failed to read selected file.');
          setActivePopover('importModal');
        }
      },
      [readOnly, stageImportFileAndOpenDialog]
    );

    const handleMobilePickImportFile = useCallback(async () => {
      if (readOnly) return;
      if (!onPickImportFile) {
        setStagedImportFile(null);
        setImportError(
          'Pass onPickImportFile prop (e.g. expo-document-picker + expo-file-system) to pick files from device storage.'
        );
        setActivePopover('importModal');
        return;
      }
      try {
        const picked: ImportFilePayload | null = await onPickImportFile();
        if (!picked) return;
        stageImportFileAndOpenDialog(picked.name || 'workbook', picked.data);
      } catch (err: any) {
        setStagedImportFile(null);
        setImportError(err?.message || 'Failed to pick file from device storage.');
        setActivePopover('importModal');
      }
    }, [readOnly, onPickImportFile, stageImportFileAndOpenDialog]);

    // --- Toggle Theme ---

    const handleToggleTheme = useCallback(() => {
      const next: ThemeMode = darkMode ? 'light' : 'dark';
      setThemeMode(next);
      onThemeChange?.(next);
    }, [darkMode, onThemeChange]);

    // --- Hide / show the top toolbar (grid then takes the freed space) ---
    const handleToggleToolbarHidden = useCallback(() => {
      const next = !toolbarHidden;
      if (next) {
        // Close anything anchored to the toolbar so no orphan popover stays open.
        setActivePopover('none');
        setShowFormulasHelp(false);
        setToolModal(null);
      }
      setToolbarHidden(next);
      onToolbarHiddenChange?.(next);
    }, [toolbarHidden, onToolbarHiddenChange]);

    // --- Imperative Ref API ---

    const applyRemoteOperationsImpl = useCallback(
      (opsInput: WorkbookOperation | WorkbookOperation[]) => {
        const ops = Array.isArray(opsInput) ? opsInput : [opsInput];
        if (ops.length === 0) return;
        applyingRemoteRef.current = true;
        try {
          let nextSheets = [...sheetsRef.current];
          let nextActiveId = activeSheetIdRef.current;

          for (const op of ops) {
            if (!op) continue;
            if (op.type === 'set_cells') {
              nextSheets = nextSheets.map((s) => {
                if (s.id !== op.sheetId) return s;
                const nextData = { ...s.data };
                const nextFormats = { ...s.formats };
                for (const [cid, val] of Object.entries(op.cells || op.data || {})) {
                  if (val === null || val === '') delete nextData[cid];
                  else nextData[cid] = val;
                }
                if (op.formats) {
                  for (const [cid, fmt] of Object.entries(op.formats)) {
                    if (fmt === null) delete nextFormats[cid];
                    else nextFormats[cid] = { ...(nextFormats[cid] || {}), ...fmt };
                  }
                }
                return { ...s, data: nextData, formats: nextFormats };
              });
            } else if (op.type === 'clear_cells') {
              nextSheets = nextSheets.map((s) => {
                if (s.id !== op.sheetId) return s;
                if (op.clearAll) {
                  return { ...s, data: {}, formats: op.clearFormats ? {} : s.formats };
                }
                const nextData = { ...s.data };
                const nextFormats = { ...s.formats };
                for (const cid of op.cellIds || op.cells || []) {
                  delete nextData[cid];
                  if (op.clearFormats) delete nextFormats[cid];
                }
                return { ...s, data: nextData, formats: nextFormats };
              });
            } else if (op.type === 'set_sheet_meta') {
              const prevSheet = nextSheets.find((s) => s.id === op.sheetId);
              const oldName = prevSheet?.name;
              const nextName = op.name ?? op.meta?.name;
              nextSheets = nextSheets.map((s) => {
                if (s.id !== op.sheetId) return s;
                return {
                  ...s,
                  ...(op.meta || {}),
                  ...(op.name !== undefined ? { name: op.name } : {}),
                  ...(op.tabColor !== undefined ? { tabColor: op.tabColor ?? undefined } : {}),
                  ...(op.rowCount !== undefined ? { rowCount: op.rowCount } : {}),
                  ...(op.colCount !== undefined ? { colCount: op.colCount } : {}),
                  ...(op.colWidths !== undefined ? { colWidths: op.colWidths } : {}),
                  ...(op.rowHeights !== undefined ? { rowHeights: op.rowHeights } : {}),
                };
              });
              if (nextName !== undefined && oldName && oldName !== nextName) {
                nextSheets = nextSheets.map((s) => {
                  const nd: CellGrid = {};
                  let changed = false;
                  for (const [k, raw] of Object.entries(s.data)) {
                    if (typeof raw === 'string' && raw.startsWith('=')) {
                      const renamed = renameSheetInFormula(raw, oldName, nextName);
                      if (renamed !== raw) changed = true;
                      nd[k] = renamed;
                    } else {
                      nd[k] = raw;
                    }
                  }
                  return changed ? { ...s, data: nd } : s;
                });
              }
            } else if (op.type === 'add_sheet') {
              const incomingId =
                op.sheet?.id ||
                op.sheetId ||
                `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
              if (!nextSheets.some((s) => s.id === incomingId)) {
                const insertIdx =
                  typeof op.index === 'number'
                    ? Math.max(0, Math.min(nextSheets.length, op.index))
                    : nextSheets.length;
                const copy = [...nextSheets];
                const baseSheet = op.sheet;
                copy.splice(insertIdx, 0, {
                  id: incomingId,
                  name: baseSheet?.name || op.name || `Sheet${nextSheets.length + 1}`,
                  data: { ...(baseSheet?.data || {}) },
                  formats: { ...(baseSheet?.formats || {}) },
                  rowCount: baseSheet?.rowCount ?? rows,
                  colCount: baseSheet?.colCount ?? defaultColCount,
                  colWidths: baseSheet?.colWidths ? { ...baseSheet.colWidths } : undefined,
                  rowHeights: baseSheet?.rowHeights ? { ...baseSheet.rowHeights } : undefined,
                  tabColor: baseSheet?.tabColor ?? op.tabColor,
                  selectedCell: baseSheet?.selectedCell || 'A1',
                });
                nextSheets = copy;
              }
            } else if (op.type === 'delete_sheet') {
              if (nextSheets.length > 1) {
                const idx = nextSheets.findIndex((s) => s.id === op.sheetId);
                nextSheets = nextSheets.filter((s) => s.id !== op.sheetId);
                if (nextActiveId === op.sheetId) {
                  nextActiveId = (nextSheets[Math.max(0, idx - 1)] || nextSheets[0]).id;
                }
              }
            } else if (op.type === 'reorder_sheets') {
              const byId = new Map(nextSheets.map((s) => [s.id, s]));
              const reordered: SheetData[] = [];
              for (const id of op.sheetIds || []) {
                const s = byId.get(id);
                if (s) {
                  reordered.push(s);
                  byId.delete(id);
                }
              }
              for (const rem of byId.values()) reordered.push(rem);
              if (reordered.length > 0) nextSheets = reordered;
            } else if (op.type === 'replace_workbook' && Array.isArray(op.sheets) && op.sheets.length > 0) {
              nextSheets = op.sheets.map((s) => ({
                ...s,
                data: { ...(s.data || {}) },
                formats: { ...(s.formats || {}) },
              }));
              if (op.activeSheetId && nextSheets.some((s) => s.id === op.activeSheetId)) {
                nextActiveId = op.activeSheetId;
              } else if (!nextSheets.some((s) => s.id === nextActiveId)) {
                nextActiveId = nextSheets[0].id;
              }
            }
          }

          commitSheetsSync(nextSheets, nextActiveId, { isRemote: true, skipPersist: true });
        } finally {
          setTimeout(() => {
            applyingRemoteRef.current = false;
          }, 0);
        }
      },
      [commitSheetsSync]
    );

    useImperativeHandle(ref, () => ({
      getCellValue: (cellId: string) => {
        const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
        return cur?.data[cellId] || '';
      },
      getComputedValue: (cellId: string) => {
        const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
        const map: Record<string, CellGrid> = {};
        for (const s of sheetsRef.current) map[s.name] = s.data;
        const d = cur?.data || {};
        return enableFormulas
          ? computedValues[cellId] ??
            evaluateFormula(d[cellId] || '', d, {
              sheetsByName: map,
              currentSheetName: cur?.name,
              namedRanges: namedRangesRef.current,
            })
          : d[cellId] || '';
      },
      setCellValue: (cellId: string, val: string) => {
        setCellValueDirect(cellId, val, true, true);
      },
      setSheetCellValue: (sheetId: string, cellId: string, val: string) => {
        if (readOnlyRef.current) return;
        updateSheetById(
          sheetId,
          (s) => {
            const existing = s.data[cellId] || '';
            if (existing === val) return s;
            const nextData = { ...s.data };
            if (val === '') delete nextData[cellId];
            else nextData[cellId] = val;
            return { ...s, data: nextData };
          },
          true
        );
      },
      getCellFormat: (cellId: string) => formats[cellId] || {},
      setCellFormat: (cellId: string, fmt: Partial<CellFormat>) => {
        if (readOnlyRef.current) return;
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
      getData: () => {
        const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
        return cur?.data || data;
      },
      setData: (newData: CellGrid) => {
        if (readOnlyRef.current) return;
        updateActiveSheet((s) => ({ ...s, data: newData }), true);
      },
      selectCell: (cellId: string) => {
        selectCellTarget(cellId, false, true);
      },
      clear: () => {
        if (readOnlyRef.current) return;
        updateActiveSheet((s) => ({ ...s, data: {}, formats: {} }), true);
      },
      undo: handleUndo,
      redo: handleRedo,
      addRows: handleAddRows,
      addColumns: handleAddColumns,
      getSheets: () => sheetsRef.current,
      setActiveSheet: (idOrName: string) => {
        const target = sheetsRef.current.find(
          (s) => s.id === idOrName || s.name.toLowerCase() === idOrName.toLowerCase()
        );
        if (target) {
          commitPendingEdits();
          activeSheetIdRef.current = target.id;
          setActiveSheetId(target.id);
        }
      },
      addSheet: (name?: string) => {
        if (readOnlyRef.current) return;
        handleAddSheet(name);
      },
      applyRemoteOperations: applyRemoteOperationsImpl,
      getDefinedNames: () => ({ ...namedRangesRef.current }),
      setDefinedName: (name: string, ref: string) => {
        if (readOnlyRef.current) return;
        const key = (name || '').trim();
        const value = (ref || '').trim();
        if (!key || !value) return;
        const next = { ...namedRangesRef.current, [key]: value };
        namedRangesRef.current = next;
        setNamedRanges(next);
        pendingSaveRef.current = true;
      },
      removeDefinedName: (name: string) => {
        if (readOnlyRef.current) return;
        const next = { ...namedRangesRef.current };
        delete next[name];
        namedRangesRef.current = next;
        setNamedRanges(next);
        pendingSaveRef.current = true;
      },
      getPresence: () => localPresenceRef.current,
      exportXLSX: generateXLSX,
      exportPDF: generatePDF,
      exportCSV: generateCSV,
      exportTSV: generateTSV,
      exportJSON: generateJSON,
      exportExcelXML: generateExcelXML,
      exportAOA: generateAOA,
      exportWorkbook: generateWorkbookSnapshot,
      importXLSX: (
        binaryOrBase64: ArrayBuffer | Uint8Array | string,
        options?: ImportWorkbookOptions
      ) => {
        if (readOnlyRef.current) return;
        const parsed = parseWorkbookXLSX(binaryOrBase64, 'xlsx');
        applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
      },
      importCSV: (csvText: string, options?: ImportSheetOptions) => {
        if (readOnlyRef.current) return;
        const parsed = detectAndParseSpreadsheet(csvText, 'csv');
        const hasOffset = (options?.startRow ?? 1) > 1 || (options?.startCol ?? 0) > 0;
        applyParsedResult(
          parsed,
          hasOffset || options?.replaceExisting === false ? 'at-selection' : 'replace-sheet',
          options
        );
      },
      importTSV: (tsvText: string, options?: ImportSheetOptions) => {
        if (readOnlyRef.current) return;
        const parsed = detectAndParseSpreadsheet(tsvText, 'tsv');
        const hasOffset = (options?.startRow ?? 1) > 1 || (options?.startCol ?? 0) > 0;
        applyParsedResult(
          parsed,
          hasOffset || options?.replaceExisting === false ? 'at-selection' : 'replace-sheet',
          options
        );
      },
      importAOA: (
        aoaRows: (string | number | boolean | null | undefined)[][],
        options?: ImportSheetOptions
      ) => {
        if (readOnlyRef.current) return;
        const startRow = Math.max(1, options?.startRow ?? 1);
        const startCol = Math.max(0, options?.startCol ?? 0);
        const gridRes = aoaToCellGrid(aoaRows, { startRow, startCol });
        applyGridToActiveSheet(
          gridRes.data,
          {},
          gridRes.rowCount,
          gridRes.colCount,
          options,
          'aoa'
        );
      },
      importJSON: (jsonTextOrWorkbook: string | unknown, options?: ImportWorkbookOptions) => {
        if (readOnlyRef.current) return;
        const parsed = parseWorkbookJSON(jsonTextOrWorkbook);
        applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
      },
      importWorkbook: (workbook: WorkbookExportData, options?: ImportWorkbookOptions) => {
        if (readOnlyRef.current) return;
        if (workbook.namedRanges) {
          namedRangesRef.current = { ...workbook.namedRanges };
          setNamedRanges({ ...workbook.namedRanges });
          pendingSaveRef.current = true;
        }
        const parsed = parseWorkbookJSON(workbook);
        applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
      },
      importExcelXML: (xmlText: string, options?: ImportWorkbookOptions) => {
        if (readOnlyRef.current) return;
        const parsed = parseWorkbookExcelXML(xmlText);
        applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
      },
    }));

    // --- Formatting Actions ---

    const applyFormatToSelection = useCallback(
      (updater: (prevFmt: CellFormat) => CellFormat) => {
        if (readOnly) return;
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        commitPendingEdits(keepEditing);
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
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        commitPendingEdits(keepEditing);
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
                // Clear adjoining outer neighbor cell border flags so shared edges vanish cleanly
                if (isTop && r > 1) {
                  const topN = `${colL}${r - 1}`;
                  if (nextFormats[topN]?.borderBottom) {
                    const cp = { ...nextFormats[topN] };
                    delete cp.borderBottom;
                    if (cp.border === 'box' || cp.border === 'all') delete cp.border;
                    nextFormats[topN] = cp;
                  }
                }
                if (isBottom) {
                  const botN = `${colL}${r + 1}`;
                  if (nextFormats[botN]?.borderTop) {
                    const cp = { ...nextFormats[botN] };
                    delete cp.borderTop;
                    if (cp.border === 'box' || cp.border === 'all') delete cp.border;
                    nextFormats[botN] = cp;
                  }
                }
                if (isLeft && c > 0) {
                  const leftN = `${colIndexToLetter(c - 1)}${r}`;
                  if (nextFormats[leftN]?.borderRight) {
                    const cp = { ...nextFormats[leftN] };
                    delete cp.borderRight;
                    if (cp.border === 'box' || cp.border === 'all') delete cp.border;
                    nextFormats[leftN] = cp;
                  }
                }
                if (isRight) {
                  const rightN = `${colIndexToLetter(c + 1)}${r}`;
                  if (nextFormats[rightN]?.borderLeft) {
                    const cp = { ...nextFormats[rightN] };
                    delete cp.borderLeft;
                    if (cp.border === 'box' || cp.border === 'all') delete cp.border;
                    nextFormats[rightN] = cp;
                  }
                }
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
                const keepLegacy = prev.border === 'all' ? 'all' : undefined;
                nextFormats[id] = {
                  ...prev,
                  border: mode === 'box' ? keepLegacy : mode,
                  borderColor: colorToUse ?? prev.borderColor,
                  borderTop: prev.borderTop || (prev.border === 'all') || addTop || undefined,
                  borderBottom: prev.borderBottom || (prev.border === 'all') || addBottom || undefined,
                  borderLeft: prev.borderLeft || (prev.border === 'all') || addLeft || undefined,
                  borderRight: prev.borderRight || (prev.border === 'all') || addRight || undefined,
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
      updateStickyTextColor(null);
      const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
      if (keepEditing) commitPendingEdits(true);
      const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
      updateActiveSheet((s) => {
        const nextFormats = { ...s.formats };
        for (const id of targetIds) {
          delete nextFormats[id];
        }
        return { ...s, formats: nextFormats };
      }, true);
    }, [readOnly, selectedCell, selectionEnd, updateActiveSheet, updateStickyTextColor, commitPendingEdits]);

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
          editingCellRef.current = selectedCell;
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

    // --- Compact Tools: AutoSum, Duplicates, Table, Wrap, Merge, Sparkline, Find ---

    const handleAutoSum = useCallback(() => {
      if (readOnly) return;
      commitPendingEdits();
      const bounds =
        selectionBounds ||
        (() => {
          const p = parseCellId(selectedCell);
          return p
            ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }
            : null;
        })();
      if (!bounds) return;
      const isMulti = bounds.maxCol > bounds.minCol || bounds.maxRow > bounds.minRow;
      if (isMulti) {
        const rangeStr = formatSelectionLabel(selectedCell, selectionEnd);
        let targetCell: string | null = null;
        if (bounds.minCol === bounds.maxCol && bounds.maxRow < currentRows) {
          targetCell = `${colIndexToLetter(bounds.minCol)}${bounds.maxRow + 1}`;
        } else if (bounds.minRow === bounds.maxRow && bounds.maxCol < currentCols - 1) {
          targetCell = `${colIndexToLetter(bounds.maxCol + 1)}${bounds.minRow}`;
        } else if (bounds.maxRow < currentRows) {
          targetCell = `${colIndexToLetter(bounds.minCol)}${bounds.maxRow + 1}`;
        } else if (bounds.maxCol < currentCols - 1) {
          targetCell = `${colIndexToLetter(bounds.maxCol + 1)}${bounds.minRow}`;
        }
        if (!targetCell) return;
        setCellValueDirect(targetCell, `=SUM(${rangeStr})`, true);
        selectCellTarget(targetCell, false, true);
        return;
      }
      // Single cell: sum contiguous numbers above, else to the left.
      const p = parseCellId(selectedCell);
      if (!p) return;
      const isNumCell = (c: number, r: number) => {
        const v = computedValues[`${colIndexToLetter(c)}${r}`] ?? data[`${colIndexToLetter(c)}${r}`] ?? '';
        return v !== '' && parseSpreadsheetNumber(String(v)) !== null;
      };
      let startRow = p.row;
      while (startRow - 1 >= 1 && isNumCell(p.colIndex, startRow - 1)) startRow--;
      let formula: string | null = null;
      if (startRow < p.row) {
        formula = `=SUM(${p.col}${startRow}:${p.col}${p.row - 1})`;
      } else {
        let startCol = p.colIndex;
        while (startCol - 1 >= 0 && isNumCell(startCol - 1, p.row)) startCol--;
        if (startCol < p.colIndex) {
          formula = `=SUM(${colIndexToLetter(startCol)}${p.row}:${colIndexToLetter(p.colIndex - 1)}${p.row})`;
        }
      }
      if (!formula) return;
      if (!data[selectedCell]) {
        setCellValueDirect(selectedCell, formula, true);
        selectCellTarget(selectedCell, false, false);
      } else if (p.row < currentRows) {
        const below = `${p.col}${p.row + 1}`;
        setCellValueDirect(below, formula, true);
        selectCellTarget(below, false, true);
      } else if (p.colIndex < currentCols - 1) {
        const right = `${colIndexToLetter(p.colIndex + 1)}${p.row}`;
        setCellValueDirect(right, formula, true);
        selectCellTarget(right, false, true);
      }
    }, [
      readOnly, commitPendingEdits, selectionBounds, selectionEnd, selectedCell,
      currentRows, currentCols, computedValues, data, setCellValueDirect, selectCellTarget,
    ]);

    const handleRemoveDuplicates = useCallback(() => {
      if (readOnly) return;
      commitPendingEdits();
      let bounds = selectionBounds;
      if (!bounds || (bounds.minCol === bounds.maxCol && bounds.minRow === bounds.maxRow)) {
        const p = parseCellId(selectedCell);
        if (!p) return;
        bounds =
          findCurrentRegionBounds(
            data,
            { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row },
            currentCols,
            currentRows,
          ) || bounds;
      }
      if (!bounds) return;
      const seen = new Set<string>();
      const uniqueRows: string[][] = [];
      for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
        const rowVals: string[] = [];
        for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
          const id = `${colIndexToLetter(c)}${r}`;
          rowVals.push(data[id] ?? '');
        }
        const key = rowVals.join('\u0001');
        if (!seen.has(key)) {
          seen.add(key);
          uniqueRows.push(rowVals);
        }
      }
      updateActiveSheet((s) => {
        const nextData = { ...s.data };
        for (let i = 0; i <= bounds!.maxRow - bounds!.minRow; i++) {
          const r = bounds!.minRow + i;
          for (let j = 0; j <= bounds!.maxCol - bounds!.minCol; j++) {
            const id = `${colIndexToLetter(bounds!.minCol + j)}${r}`;
            const v = uniqueRows[i]?.[j] ?? '';
            if (v === '') delete nextData[id];
            else nextData[id] = v;
          }
        }
        return { ...s, data: nextData };
      }, true);
    }, [readOnly, commitPendingEdits, selectionBounds, selectedCell, data, currentCols, currentRows, updateActiveSheet]);

    const handleFormatAsTable = useCallback(() => {
      if (readOnly) return;
      commitPendingEdits();
      let bounds = selectionBounds;
      if (!bounds || (bounds.minCol === bounds.maxCol && bounds.minRow === bounds.maxRow)) {
        const p = parseCellId(selectedCell);
        if (!p) return;
        bounds =
          findCurrentRegionBounds(
            data,
            { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row },
            currentCols,
            currentRows,
          ) || bounds;
      }
      if (!bounds) return;
      const b = bounds;
      updateActiveSheet((s) => {
        const nextFormats = { ...s.formats };
        for (let r = b.minRow; r <= b.maxRow; r++) {
          for (let c = b.minCol; c <= b.maxCol; c++) {
            const id = `${colIndexToLetter(c)}${r}`;
            const isHeader = r === b.minRow;
            const isAlt = !isHeader && (r - b.minRow) % 2 === 1;
            nextFormats[id] = {
              ...(nextFormats[id] || {}),
              bold: isHeader ? true : nextFormats[id]?.bold,
              bgColor: isHeader ? resolvedAccent : isAlt ? palette.selectedRangeBg : nextFormats[id]?.bgColor,
              textColor: isHeader ? '#ffffff' : nextFormats[id]?.textColor,
              border: 'all',
              borderColor: '#94a3b8',
            };
          }
        }
        return { ...s, formats: nextFormats };
      }, true);
    }, [readOnly, commitPendingEdits, selectionBounds, selectedCell, data, currentCols, currentRows, updateActiveSheet, resolvedAccent, palette]);

    const handleToggleWrap = useCallback(() => {
      if (readOnly) return;
      const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
      if (keepEditing) commitPendingEdits(true);
      const turningOn = !formats[selectedCell]?.wrapText;
      const ids = getSelectedCellIds(selectedCell, selectionEnd);
      updateActiveSheet((s) => {
        const nextFormats = { ...s.formats };
        const nextRowHeights = s.rowHeights ? { ...s.rowHeights } : undefined;
        const rowHeightNeeds = new Map<number, number>();
        for (const id of ids) {
          const prev = nextFormats[id] || {};
          const nextFmt = { ...prev };
          if (turningOn) nextFmt.wrapText = true;
          else delete nextFmt.wrapText;
          nextFormats[id] = nextFmt;
          if (turningOn) {
            const parsed = parseCellId(id);
            if (!parsed) continue;
            const text = String(
              computedValues[id] ?? s.data[id] ?? '',
            );
            if (!text) continue;
            const colW = s.colWidths?.[parsed.colIndex] ?? cellWidth;
            const fontPx = (prev.fontSize ?? 12) * 1.3;
            const charsPerLine = Math.max(4, Math.floor(colW / Math.max(4, fontPx * 0.62)));
            const lines = Math.max(1, Math.ceil(text.length / charsPerLine));
            if (lines > 1) {
              const needed = Math.min(
                200,
                Math.max(s.rowHeights?.[parsed.row] ?? cellHeight, lines * (fontPx + 8)),
              );
              rowHeightNeeds.set(
                parsed.row,
                Math.max(rowHeightNeeds.get(parsed.row) || 0, needed),
              );
            }
          }
        }
        let mergedHeights = nextRowHeights;
        if (rowHeightNeeds.size > 0) {
          mergedHeights = { ...(s.rowHeights || {}) };
          rowHeightNeeds.forEach((h, r) => {
            mergedHeights![r] = h;
          });
        }
        return { ...s, formats: nextFormats, rowHeights: mergedHeights };
      }, true);
    }, [readOnly, formats, selectedCell, selectionEnd, computedValues, cellWidth, cellHeight, updateActiveSheet, commitPendingEdits]);

    const handleToggleMerge = useCallback(() => {
      if (readOnly) return;
      const bounds = selectionBounds;
      if (!bounds) return;
      const tl = `${colIndexToLetter(bounds.minCol)}${bounds.minRow}`;
      const br = `${colIndexToLetter(bounds.maxCol)}${bounds.maxRow}`;
      updateActiveSheet((s) => {
        const existing = s.mergedCells || [];
        const anchorIdx = existing.findIndex((m) => m.start === tl);
        if (anchorIdx >= 0) {
          return { ...s, mergedCells: existing.filter((_, i) => i !== anchorIdx) };
        }
        const filtered = existing.filter((m) => {
          const mb = parseRangeLabel(`${m.start}:${m.end}`);
          if (!mb) return true;
          const overlaps = !(
            mb.maxCol < bounds.minCol || mb.minCol > bounds.maxCol ||
            mb.maxRow < bounds.minRow || mb.minRow > bounds.maxRow
          );
          return !overlaps;
        });
        const nextData = { ...s.data };
        const nextFormats = { ...s.formats };
        for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
          for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
            const id = `${colIndexToLetter(c)}${r}`;
            if (id !== tl) {
              delete nextData[id];
              delete nextFormats[id];
            }
          }
        }
        return { ...s, mergedCells: [...filtered, { start: tl, end: br }], data: nextData, formats: nextFormats };
      }, true);
    }, [readOnly, selectionBounds, updateActiveSheet]);

    const handleSparkline = useCallback(() => {
      if (readOnly) return;
      let rangeLabel: string | null = null;
      const bounds = selectionBounds;
      if (bounds && (bounds.maxCol > bounds.minCol || bounds.maxRow > bounds.minRow)) {
        rangeLabel = formatSelectionLabel(selectedCell, selectionEnd);
      } else {
        const p = parseCellId(selectedCell);
        if (!p) return;
        let startCol = p.colIndex;
        while (
          startCol - 1 >= 0 &&
          ((data[`${colIndexToLetter(startCol - 1)}${p.row}`] || '') !== '' ||
            (computedValues[`${colIndexToLetter(startCol - 1)}${p.row}`] || '') !== '')
        ) startCol--;
        if (startCol < p.colIndex) {
          rangeLabel = `${colIndexToLetter(startCol)}${p.row}:${colIndexToLetter(p.colIndex - 1)}${p.row}`;
        } else {
          let startRow = p.row;
          while (
            startRow - 1 >= 1 &&
            ((data[`${p.col}${startRow - 1}`] || '') !== '' ||
              (computedValues[`${p.col}${startRow - 1}`] || '') !== '')
          ) startRow--;
          if (startRow < p.row) {
            rangeLabel = `${p.col}${startRow}:${p.col}${p.row - 1}`;
          }
        }
      }
      if (!rangeLabel) return;
      const anchor = selectedCell;
      updateActiveSheet((s) => ({
        ...s,
        formats: {
          ...s.formats,
          [anchor]: { ...(s.formats[anchor] || {}), sparkline: rangeLabel!, sparklineType: 'column' as const },
        },
      }), true);
    }, [readOnly, selectionBounds, selectionEnd, selectedCell, data, computedValues, updateActiveSheet]);

    const findMatches = useCallback(
      (query: string) => {
        const q = query.trim().toLowerCase();
        if (!q) return [] as string[];
        const hits: string[] = [];
        for (const [id, v] of Object.entries(data)) {
          const hay = `${v ?? ''} ${computedValues[id] ?? ''}`.toLowerCase();
          if (hay.includes(q)) hits.push(id);
        }
        hits.sort((a, b) => {
          const pa = parseCellId(a);
          const pb = parseCellId(b);
          if (!pa || !pb) return 0;
          return pa.row !== pb.row ? pa.row - pb.row : pa.colIndex - pb.colIndex;
        });
        return hits;
      },
      [data, computedValues],
    );

    const handleFindNext = useCallback(() => {
      const hits = findMatches(findText);
      if (hits.length === 0) return;
      const cur = parseCellId(selectedCell);
      let nextId = hits[0];
      if (cur) {
        const after = hits.find((id) => {
          const p = parseCellId(id);
          return p && (p.row > cur.row || (p.row === cur.row && p.colIndex > cur.colIndex));
        });
        if (after) nextId = after;
      }
      selectCellTarget(nextId, false, true);
    }, [findMatches, findText, selectedCell, selectCellTarget]);

    const handleReplace = useCallback(
      (all: boolean) => {
        if (readOnly) return;
        const q = findText.trim();
        if (!q) return;
        // Find is case-insensitive (see findMatches), so replace must be too.
        const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const re = new RegExp(escaped, 'gi');
        if (all) {
          const hits = findMatches(q);
          if (hits.length === 0) return;
          updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (const id of hits) {
              if (isCellLockedOnSheet(s, id)) continue;
              const v = nextData[id];
              if (typeof v === 'string') nextData[id] = v.replace(re, () => replaceText);
            }
            return { ...s, data: nextData };
          }, true);
          return;
        }
        const curVal = data[selectedCell] || '';
        if (new RegExp(escaped, 'i').test(curVal)) {
          setCellValueDirect(selectedCell, curVal.replace(re, () => replaceText), true);
        } else {
          handleFindNext();
        }
      },
      [readOnly, findText, replaceText, findMatches, updateActiveSheet, data, selectedCell, setCellValueDirect, handleFindNext],
    );

    const openNoteModal = useCallback(
      (e?: any) => {
        const fmt = formats[selectedCell];
        setNoteText(fmt?.comment || '');
        setLinkText(fmt?.hyperlink || '');
        openTool('note', e);
      },
      [formats, selectedCell, openTool],
    );

    const openNamedModal = useCallback(
      (e?: any) => {
        setNamedName('');
        const label = formatSelectionLabel(selectedCell, selectionEnd);
        setNamedRefText(`${formatSheetPrefix(activeSheet.name)}${label}`);
        openTool('named', e);
      },
      [selectedCell, selectionEnd, activeSheet.name, openTool],
    );

    const openValidationModal = useCallback(
      (e?: any) => {
      const existing = activeSheet.dataValidations?.[selectedCell];
      if (existing) {
        setValType(existing.type);
        setValOptions((existing.options || []).join(', '));
        setValMin(typeof existing.min === 'number' ? String(existing.min) : '');
        setValMax(typeof existing.max === 'number' ? String(existing.max) : '');
      } else {
        setValType('list');
        setValOptions('');
        setValMin('');
        setValMax('');
      }
        openTool('validation', e);
      },
      [activeSheet.dataValidations, selectedCell, openTool],
    );

    // --- Sheet Tab Management ---

    const handleAddSheet = useCallback(
      (customName?: string) => {
        if (readOnlyRef.current) return;
        commitPendingEdits();
        setActivePopover('none');
        const prev = sheetsRef.current;
        let index = prev.length + 1;
        let candidate = (customName || `Sheet${index}`).trim() || `Sheet${index}`;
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
        commitSheetsSync([...prev, newSheet], newSheet.id);
        emitLocalOperation({ type: 'add_sheet', sheet: newSheet });
      },
      [commitPendingEdits, commitSheetsSync, emitLocalOperation, rows, defaultColCount]
    );

    const handleSwitchSheet = useCallback(
      (sheetId: string) => {
        // A tab long-press opens the sheet menu; the release press that follows
        // (RN Web fires onPress after onLongPress) must not switch/close it.
        if (Platform.OS === 'web' && Date.now() - sheetLongPressAtRef.current < 800) return;
        if (sheetId === activeSheetIdRef.current) return;
        const activeFormula = editingCellRef.current
          ? inlineTextRef.current
          : (formulaDraftRef.current ?? '');
        const isPointingFormula =
          activeFormula.startsWith('=') &&
          (Boolean(formulaPointRef.current) || /[=(,;:+\-*/^&<>]\s*$/.test(activeFormula));
        if (isPointingFormula && !formulaPointRef.current) {
          const curActive =
            sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
          formulaPointRef.current = {
            originSheetId: curActive.id,
            originSheetName: curActive.name,
            targetCellId: editingCellRef.current || curActive.selectedCell || 'A1',
            baseFormula: activeFormula,
            viaFormulaBar: !editingCellRef.current,
            lastInsertedLen: 0,
          };
        } else if (!isPointingFormula) {
          commitPendingEdits();
        }
        setActivePopover('none');
        activeSheetIdRef.current = sheetId;
        setActiveSheetId(sheetId);
      },
      [commitPendingEdits]
    );

    const handleDuplicateSheet = useCallback((sheetId: string) => {
      if (readOnlyRef.current) return;
      commitPendingEdits();
      setActivePopover('none');
      const prev = sheetsRef.current;
      const src = prev.find((s) => s.id === sheetId);
      if (!src) return;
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
        colWidths: src.colWidths ? { ...src.colWidths } : undefined,
        rowHeights: src.rowHeights ? { ...src.rowHeights } : undefined,
        selectedCell: src.selectedCell || 'A1',
      };
      commitSheetsSync([...prev, newSheet], newSheet.id);
      emitLocalOperation({ type: 'add_sheet', sheet: newSheet });
    }, [commitPendingEdits, commitSheetsSync, emitLocalOperation, rows, defaultColCount]);

    const handleDeleteSheet = useCallback(
      (sheetId: string) => {
        if (readOnlyRef.current) return;
        commitPendingEdits();
        setActivePopover('none');
        const prev = sheetsRef.current;
        if (prev.length <= 1) return;
        const idx = prev.findIndex((s) => s.id === sheetId);
        const filtered = prev.filter((s) => s.id !== sheetId);
        let nextActiveId = activeSheetIdRef.current;
        if (activeSheetIdRef.current === sheetId) {
          const fallback = filtered[Math.max(0, idx - 1)] || filtered[0];
          nextActiveId = fallback.id;
        }
        commitSheetsSync(filtered, nextActiveId);
        emitLocalOperation({ type: 'delete_sheet', sheetId });
      },
      [commitPendingEdits, commitSheetsSync, emitLocalOperation]
    );

    const handleMoveSheet = useCallback((sheetId: string, delta: -1 | 1) => {
      if (readOnlyRef.current) return;
      setActivePopover('none');
      setShowSheetColorPicker(false);
      const prev = sheetsRef.current;
      const idx = prev.findIndex((s) => s.id === sheetId);
      if (idx === -1) return;
      const nextIdx = idx + delta;
      if (nextIdx < 0 || nextIdx >= prev.length) return;
      const next = [...prev];
      const [item] = next.splice(idx, 1);
      next.splice(nextIdx, 0, item);
      commitSheetsSync(next);
      emitLocalOperation({ type: 'reorder_sheets', sheetIds: next.map((s) => s.id) });
    }, [commitSheetsSync, emitLocalOperation]);

    const handleSetSheetColor = useCallback((sheetId: string, color?: string) => {
      if (readOnlyRef.current) return;
      const prev = sheetsRef.current;
      const next = prev.map((s) => (s.id === sheetId ? { ...s, tabColor: color } : s));
      commitSheetsSync(next);
      emitLocalOperation({ type: 'set_sheet_meta', sheetId, tabColor: color ?? null });
      setShowSheetColorPicker(false);
      setActivePopover('none');
    }, [commitSheetsSync, emitLocalOperation]);

    const handleCommitRename = useCallback(() => {
      if (!renamingSheetId || readOnlyRef.current) {
        setRenamingSheetId(null);
        return;
      }
      const trimmed = renameText.trim();
      const prev = sheetsRef.current;
      const target = prev.find((s) => s.id === renamingSheetId);
      if (trimmed && target && trimmed !== target.name) {
        const collision = prev.some(
          (s) => s.id !== renamingSheetId && s.name.toLowerCase() === trimmed.toLowerCase()
        );
        if (!collision) {
          const oldName = target.name;
          const next = prev.map((s) => {
            const nextData: CellGrid = {};
            let dataChanged = false;
            for (const [k, raw] of Object.entries(s.data)) {
              if (typeof raw === 'string' && raw.startsWith('=')) {
                const updated = renameSheetInFormula(raw, oldName, trimmed);
                if (updated !== raw) dataChanged = true;
                nextData[k] = updated;
              } else {
                nextData[k] = raw;
              }
            }
            if (s.id === renamingSheetId) {
              return { ...s, name: trimmed, data: dataChanged ? nextData : s.data };
            }
            return dataChanged ? { ...s, data: nextData } : s;
          });
          commitSheetsSync(next);
          emitLocalOperation({ type: 'set_sheet_meta', sheetId: renamingSheetId, name: trimmed });
        }
      }
      setRenamingSheetId(null);
    }, [renamingSheetId, renameText, commitSheetsSync, emitLocalOperation]);

    const handleClearSheetById = useCallback(
      (sheetId: string) => {
        if (readOnlyRef.current) return;
        commitPendingEdits();
        updateSheetById(sheetId, (s) => ({ ...s, data: {}, formats: {} }), true);
      },
      [commitPendingEdits, updateSheetById]
    );

    // --- Name Box Navigation ---

    const handleNameBoxSubmit = useCallback((rawInput: string) => {
      setIsNameBoxFocused(false);
      commitPendingEdits();
      const val = rawInput.trim().toUpperCase();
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
      }
    }, [
      commitPendingEdits,
      currentRows,
      currentCols,
      updateActiveSheet,
      scrollToCellIfNeeded,
      focusGridContainer,
      selectCellTarget,
    ]);

    // --- Web Keyboard Navigation ---

    const handleWebKeyDown = useCallback(
      (e: any) => {
        if (Platform.OS !== 'web') return;
        if (isComposingRef.current || e?.isComposing || e?.keyCode === 229) return;
        if (editingCell && formulaPointRef.current) {
          if (e.key === 'Enter' || e.key === 'Tab') {
            e.preventDefault();
            e.stopPropagation?.();
            commitPendingEdits();
            const originCell = parseCellId(selectedCell);
            if (originCell) {
              const nextR = e.key === 'Enter' ? (e.shiftKey ? Math.max(1, originCell.row - 1) : Math.min(currentRows, originCell.row + 1)) : originCell.row;
              const nextC = e.key === 'Tab' ? (e.shiftKey ? Math.max(0, originCell.colIndex - 1) : Math.min(currentCols - 1, originCell.colIndex + 1)) : originCell.colIndex;
              selectCellTarget(`${colIndexToLetter(nextC)}${nextR}`, false, true);
            }
            return;
          }
          if (e.key === 'Escape') {
            e.preventDefault();
            e.stopPropagation?.();
            formulaPointRef.current = null;
            editingCellRef.current = null;
            setEditingCell(null);
            inlineTextRef.current = '';
            setInlineText('');
            return;
          }
        }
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
        if (ctrl && key.toLowerCase() === 'a') {
          e.preventDefault();
          e.stopPropagation?.();
          const lastColLetter = colIndexToLetter(Math.max(0, currentCols - 1));
          const fullSheetEnd = `${lastColLetter}${currentRows}`;
          const curBounds =
            selectionBounds ||
            (() => {
              const p = parseCellId(selectedCell);
              return p
                ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }
                : { minCol: 0, maxCol: 0, minRow: 1, maxRow: 1 };
            })();

          const region = findCurrentRegionBounds(data, curBounds, currentCols, currentRows);
          const alreadyMatchesRegion =
            region !== null &&
            curBounds.minCol === region.minCol &&
            curBounds.maxCol === region.maxCol &&
            curBounds.minRow === region.minRow &&
            curBounds.maxRow === region.maxRow;

          if (region && !alreadyMatchesRegion) {
            const startId = `${colIndexToLetter(region.minCol)}${region.minRow}`;
            const endId = `${colIndexToLetter(region.maxCol)}${region.maxRow}`;
            updateActiveSheet((s) => ({
              ...s,
              selectedCell: startId,
              selectionEnd: startId === endId ? undefined : endId,
            }));
          } else {
            updateActiveSheet((s) => ({
              ...s,
              selectedCell: 'A1',
              selectionEnd: fullSheetEnd === 'A1' ? undefined : fullSheetEnd,
            }));
          }
          return;
        }
        if (ctrl && !shift && (key.toLowerCase() === 'f' || key.toLowerCase() === 'h')) {
          e.preventDefault();
          e.stopPropagation?.();
          openTool('find', undefined);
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
        if (ctrl && shift && key.toLowerCase() === 'h') {
          e.preventDefault();
          if (showToolbar && showToolbarToggle) {
            handleToggleToolbarHidden();
          }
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

        const jumpEdge = (dCol: number, dRow: number) => {
          const isFilled = (c: number, r: number) => Boolean(data[`${colIndexToLetter(c)}${r}`]);
          let c = anchor.colIndex;
          let r = anchor.row;
          const stepCol = c + dCol;
          const stepRow = r + dRow;
          if (stepCol < 0 || stepCol >= currentCols || stepRow < 1 || stepRow > currentRows) {
            return { c, r };
          }
          const inBlock = isFilled(c, r) && isFilled(stepCol, stepRow);
          c = stepCol;
          r = stepRow;
          while (true) {
            const nc = c + dCol;
            const nr = r + dRow;
            if (nc < 0 || nc >= currentCols || nr < 1 || nr > currentRows) break;
            if (inBlock) {
              if (!isFilled(nc, nr)) break;
            } else if (isFilled(c, r)) {
              break;
            }
            c = nc;
            r = nr;
          }
          return { c, r };
        };

        if (key === 'ArrowUp') {
          e.preventDefault();
          if (ctrl) nextRow = jumpEdge(0, -1).r;
          else nextRow = Math.max(1, anchor.row - 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'ArrowDown') {
          e.preventDefault();
          if (ctrl) nextRow = jumpEdge(0, 1).r;
          else nextRow = Math.min(currentRows, anchor.row + 1);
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
          if (ctrl) nextCol = jumpEdge(-1, 0).c;
          else nextCol = Math.max(0, anchor.colIndex - 1);
          selectCellTarget(`${colIndexToLetter(nextCol)}${nextRow}`, shift, true);
          return;
        }
        if (key === 'ArrowRight' || key === 'Tab') {
          e.preventDefault();
          if (key === 'ArrowRight' && ctrl) {
            nextCol = jumpEdge(1, 0).c;
          } else {
            nextCol =
              key === 'Tab' && shift
                ? Math.max(0, anchor.colIndex - 1)
                : Math.min(currentCols - 1, anchor.colIndex + 1);
          }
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
          editingCellRef.current = selectedCell;
          setEditingCell(selectedCell);
          return;
        }
        if (key === 'Backspace' || key === 'Delete') {
          if (readOnly) return;
          e.preventDefault();
          const ids = getSelectedCellIds(selectedCell, selectionEnd);
          updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (const id of ids) {
              if (!isCellLockedOnSheet(s, id)) delete nextData[id];
            }
            return { ...s, data: nextData };
          }, true);
          return;
        }
        if (!ctrl && !e.altKey && key.length === 1 && !readOnly) {
          e.preventDefault();
          inlineTextRef.current = key;
          setInlineText(key);
          editingCellRef.current = selectedCell;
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
        handleToggleToolbarHidden,
        showToolbar,
        showToolbarToggle,
        selectionBounds,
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

    // Mobile web: stop the browser from hijacking touch drags on the grid as
    // overscroll/pull-to-refresh/history navigation (a long drag-select on a
    // phone browser would otherwise navigate away from the page on release).
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      const doc = (globalThis as any).document;
      if (!doc?.head) return;
      const styleEl = doc.createElement('style');
      styleEl.id = 'rn-bahi-overscroll-fix';
      styleEl.textContent = 'html,body{overscroll-behavior:none!important}';
      doc.head.appendChild(styleEl);
      return () => {
        try {
          styleEl.remove();
        } catch {
          // ignore
        }
      };
    }, []);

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
        const containerNode = containerRef.current;
        const isWithinInstance =
          instanceFocusedRef.current ||
          (containerNode &&
            (containerNode === activeEl || containerNode.contains?.(activeEl)));
        if (!isWithinInstance) {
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

    const totalColsWidth = colOffsets[currentCols] ?? currentCols * scaledCellWidth;
    const totalRowsHeight = rowOffsets[currentRows] ?? currentRows * scaledCellHeight;
    const headerLeftSpacer = colOffsets[colWindow.start] ?? 0;
    const slicedHeaderCols = useMemo(
      () => colLetters.slice(colWindow.start, colWindow.end + 1),
      [colLetters, colWindow.start, colWindow.end]
    );

    const visibleRowIndices = useMemo(
      () => displayedRowNums.slice(rowWindow.start, rowWindow.end + 1),
      [displayedRowNums, rowWindow.start, rowWindow.end]
    );
    const rowHeaderTopSpacer = displayedOffsets[rowWindow.start] ?? 0;
    const rowHeaderBottomSpacer = Math.max(
      0,
      displayedTotalHeight - (displayedOffsets[rowWindow.end + 1] ?? displayedTotalHeight)
    );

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
          namedRanges,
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

    const mergedInfoByCell = useMemo(() => {
      const merged = activeSheet.mergedCells;
      if (!merged || merged.length === 0) return EMPTY_MERGED_INFO_MAP;
      const map = new Map<string, MergedCellMeta>();
      for (const m of merged) {
        const b = parseRangeLabel(`${m.start}:${m.end}`);
        if (!b) continue;
        let spanW = 0;
        for (let c = b.minCol; c <= b.maxCol; c++) spanW += scaledColWidths[c] ?? 108;
        let spanH = 0;
        for (let r = b.minRow; r <= b.maxRow; r++) {
          spanH += scaledRowHeights[r - 1] ?? scaledCellHeight;
        }
        const anchorId = `${colIndexToLetter(b.minCol)}${b.minRow}`;
        for (let c = b.minCol; c <= b.maxCol; c++) {
          for (let r = b.minRow; r <= b.maxRow; r++) {
            const id = `${colIndexToLetter(c)}${r}`;
            map.set(id, {
              covered: id !== anchorId,
              anchor: id === anchorId,
              spanW,
              spanH,
            });
          }
        }
      }
      return map;
    }, [activeSheet.mergedCells, scaledColWidths, scaledRowHeights, scaledCellHeight]);

    const conditionalBounds = useMemo(() => {
      const rules = activeSheet.conditionalFormats;
      if (!rules || rules.length === 0) return EMPTY_CONDITIONAL_BOUNDS;
      return rules.map((rule) => ({
        rule,
        bounds: parseRangeLabel(rule.range),
      }));
    }, [activeSheet.conditionalFormats]);

    const rangeStats = useMemo(() => {
      if (!selectionEnd || selectionEnd === selectedCell) return null;
      const pa = parseCellId(selectedCell);
      const pb = parseCellId(selectionEnd);
      if (!pa || !pb) return null;
      const b: RangeBounds = {
        minCol: Math.min(pa.colIndex, pb.colIndex),
        maxCol: Math.max(pa.colIndex, pb.colIndex),
        minRow: Math.min(pa.row, pb.row),
        maxRow: Math.max(pa.row, pb.row),
      };
      const area = (b.maxCol - b.minCol + 1) * (b.maxRow - b.minRow + 1);
      if (area <= 1 || area > 5000) return null;

      let sum = 0;
      let numCount = 0;
      const accumVal = (raw: string | undefined) => {
        if (!raw) return;
        const trimmed = String(raw).trim();
        if (
          !trimmed ||
          !(
            /^[+-]?[$₹€£¥]?[\d,.]+%?$/.test(trimmed) ||
            /^\([$₹€£¥]?[\d,.]+%?\)$/.test(trimmed)
          )
        ) {
          return;
        }
        const n = Number(trimmed.replace(/[($₹€£¥,%\s)]/g, ''));
        if (!isNaN(n) && isFinite(n)) {
          const neg = trimmed.startsWith('(') && trimmed.endsWith(')');
          sum += neg ? -n : n;
          numCount++;
        }
      };

      const dataKeys = Object.keys(data);
      const compKeys = Object.keys(computedValues);
      if (dataKeys.length + compKeys.length < area * 0.5) {
        const visited = compKeys.length > 0 ? new Set<string>() : null;
        for (let i = 0; i < compKeys.length; i++) {
          const id = compKeys[i];
          if (isCellInBounds(id, b)) {
            visited?.add(id);
            accumVal(computedValues[id] ?? data[id]);
          }
        }
        for (let i = 0; i < dataKeys.length; i++) {
          const id = dataKeys[i];
          if (visited?.has(id)) continue;
          if (isCellInBounds(id, b)) {
            accumVal(computedValues[id] ?? data[id]);
          }
        }
      } else {
        for (let r = b.minRow; r <= b.maxRow; r++) {
          for (let c = b.minCol; c <= b.maxCol; c++) {
            const id = `${colIndexToLetter(c)}${r}`;
            accumVal(computedValues[id] ?? data[id]);
          }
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
        const suppressStaticSel = isDragOverlayActive;
        const selectedCol =
          !suppressStaticSel && selectedParsed && selectedParsed.row === rowNum
            ? selectedParsed.colIndex
            : -1;
        const isMultiRange =
          !suppressStaticSel &&
          selectionBounds !== null &&
          (selectionBounds.maxCol > selectionBounds.minCol ||
            selectionBounds.maxRow > selectionBounds.minRow);
        const rangeCornerCol =
          !suppressStaticSel && selectionBounds && selectionBounds.maxRow === rowNum
            ? selectionBounds.maxCol
            : -1;
        const inDrop =
          dropPreviewBounds !== null &&
          rowNum >= dropPreviewBounds.minRow &&
          rowNum <= dropPreviewBounds.maxRow;
        const inAutofill =
          !suppressStaticSel &&
          autofillPreviewBounds !== null &&
          rowNum >= autofillPreviewBounds.minRow &&
          rowNum <= autofillPreviewBounds.maxRow;
        const editingCol =
          editingParsed && editingParsed.row === rowNum ? editingParsed.colIndex : -1;
        const rowEditingText = editingCol !== -1 ? inlineText : '';

        const inRange =
          !suppressStaticSel &&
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
            colWidths={scaledColWidths}
            showFormulas={showFormulas}
            conditionalBounds={conditionalBounds}
            mergedInfoByCell={mergedInfoByCell}
            isCompact={isCompact}
            leftSpacerWidth={headerLeftSpacer}
            cellHeight={scaledRowHeights[rowNum - 1] ?? scaledCellHeight}
            data={data}
            computedValues={computedValues}
            formats={formats}
            selectedCol={selectedCol}
            isMultiRange={isMultiRange}
            rangeCornerCol={rangeCornerCol}
            editingCol={editingCol}
            editingText={rowEditingText}
            stickyTextColor={editingCol !== -1 ? stickyTextColor : null}
            inlineInputRef={editingCol !== -1 ? inlineInputRef : undefined}
            rangeMinCol={inRange && selectionBounds ? selectionBounds.minCol : -1}
            rangeMaxCol={inRange && selectionBounds ? selectionBounds.maxCol : -1}
            rangeRowEdgeMask={rangeRowEdgeMask}
            readOnly={readOnly}
            collaboratorsByCell={collaboratorsByCell}
            dropMinCol={inDrop && dropPreviewBounds ? dropPreviewBounds.minCol : -1}
            dropMaxCol={inDrop && dropPreviewBounds ? dropPreviewBounds.maxCol : -1}
            autofillMinCol={inAutofill && autofillPreviewBounds ? autofillPreviewBounds.minCol : -1}
            autofillMaxCol={inAutofill && autofillPreviewBounds ? autofillPreviewBounds.maxCol : -1}
            zoomScale={zoomScale}
            palette={palette}
            onPressCell={handlePressCell}
            onCellMouseDown={handleCellMouseDown}
            onCellMouseEnter={handleCellMouseEnter}
            onStartFillHandle={handleStartFillHandle}
            onCellTouchHoldStart={handleCellTouchHoldStart}
            onOpenCellContextMenu={handleOpenCellContextMenu}
            onChangeInline={handleChangeInline}
            onInlineKeyAction={handleInlineKeyAction}
            onBlurInline={handleBlurInline}
          />
        );
      },
      [
        isDragOverlayActive,
        colWindow.start,
        colWindow.end,
        colLetters,
        scaledColWidths,
        headerLeftSpacer,
        scaledRowHeights,
        scaledCellHeight,
        data,
        computedValues,
        formats,
        selectedParsed,
        editingParsed,
        inlineText,
        stickyTextColor,
        selectionBounds,
        readOnly,
        collaboratorsByCell,
        dropPreviewBounds,
        autofillPreviewBounds,
        zoomScale,
        palette,
        handlePressCell,
        handleCellMouseDown,
        handleCellMouseEnter,
        handleStartFillHandle,
        handleCellTouchHoldStart,
        handleOpenCellContextMenu,
        handleChangeInline,
        handleInlineKeyAction,
        handleBlurInline,
        showFormulas,
        conditionalBounds,
        mergedInfoByCell,
        isCompact,
      ]
    );

    const getRowLayout = useCallback(
      (_: ArrayLike<number> | null | undefined, index: number) => {
        const rn = displayedRowNums[index];
        return {
          length: (rn ? scaledRowHeights[rn - 1] : undefined) ?? scaledCellHeight,
          offset: displayedOffsets[index] ?? index * scaledCellHeight,
          index,
        };
      },
      [scaledRowHeights, displayedRowNums, displayedOffsets, scaledCellHeight]
    );

    // --- Advanced tools, grouped into named dropdowns (Format / Insert / Data / Tools).
    // Basics (undo, B/I/U, alignment, colors, borders…) stay as direct flat buttons.
    type ToolbarMenuTool = {
      label: string;
      group: 'format' | 'insert' | 'data' | 'tools';
      shortcut?: string;
      active?: boolean;
      disabled?: boolean;
      onPress: (e?: any) => void;
      node: React.ReactNode;
    };
    type ToolbarMenuGroup = {
      key: 'formatMenu' | 'insertMenu' | 'dataMenu' | 'utilsMenu';
      label: string;
      tools: ToolbarMenuTool[];
    };
    const extraTools: ToolbarMenuTool[] = [
      {
        label: 'AutoSum (SUM of selection)',
        group: 'data',
        onPress: handleAutoSum,
        disabled: readOnly,
        node: <SigmaIcon color={palette.toolbarIcon} size={18} />, 
      },
      {
        label: 'Show formulas instead of results',
        group: 'tools',
        shortcut: 'fx',
        active: showFormulas,
        onPress: () => setShowFormulas((v) => !v),
        node: (
          <Text
            style={[
              styles.toolTextTiny,
              { color: showFormulas ? palette.toolbarActiveText : palette.toolbarIcon },
            ]}
          >
            fx
          </Text>
        ),
      },
      {
        label: 'Remove duplicates',
        group: 'data',
        disabled: readOnly,
        onPress: handleRemoveDuplicates,
        node: <RemoveDuplicatesIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'Format as table',
        group: 'insert',
        disabled: readOnly,
        onPress: handleFormatAsTable,
        node: <TableIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'Date format',
        group: 'format',
        active: formats[selectedCell]?.numberFormat === 'date',
        disabled: readOnly,
        onPress: () =>
          applyFormatToSelection((f) => ({
            ...f,
            numberFormat: f.numberFormat === 'date' ? 'general' : 'date',
          })),
        node: (
          <CalendarIcon
            color={
              formats[selectedCell]?.numberFormat === 'date'
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
            size={18}
          />
        ),
      },
      {
        label: 'Find & replace',
        group: 'tools',
        shortcut: 'Ctrl+F',
        onPress: (e?: any) => openTool('find', e),
        node: <SearchIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'AutoFilter',
        group: 'data',
        active: Boolean(activeSheet.filterState?.text),
        onPress: (e?: any) => {
          setFilterModalText(activeSheet.filterState?.text || '');
          openTool('filter', e);
        },
        node: (
          <FilterIcon
            color={activeSheet.filterState?.text ? palette.toolbarActiveText : palette.toolbarIcon}
          />
        ),
      },
      {
        label: 'Freeze panes (top rows)',
        group: 'data',
        active: freezeCount > 0,
        onPress: (e?: any) => openTool('freeze', e),
        node: <FreezeIcon color={freezeCount > 0 ? palette.toolbarActiveText : palette.toolbarIcon} />,
      },
      {
        label: 'Wrap text',
        group: 'format',
        active: Boolean(formats[selectedCell]?.wrapText),
        disabled: readOnly,
        onPress: handleToggleWrap,
        node: (
          <WrapIcon
            color={formats[selectedCell]?.wrapText ? palette.toolbarActiveText : palette.toolbarIcon}
          />
        ),
      },
      {
        label: 'Merge cells',
        group: 'format',
        active: (activeSheet.mergedCells || []).some((m) => m.start === selectedCell),
        disabled: readOnly,
        onPress: handleToggleMerge,
        node: (
          <MergeIcon
            color={
              (activeSheet.mergedCells || []).some((m) => m.start === selectedCell)
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
          />
        ),
      },
      {
        label: 'Conditional formatting',
        group: 'format',
        active: (activeSheet.conditionalFormats || []).length > 0,
        disabled: readOnly,
        onPress: (e?: any) => openTool('conditional', e),
        node: (
          <ConditionalIcon
            color={
              (activeSheet.conditionalFormats || []).length > 0
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
            size={18}
          />
        ),
      },
      {
        label: 'Data validation / dropdown',
        group: 'insert',
        active: Boolean(activeSheet.dataValidations?.[selectedCell]),
        disabled: readOnly,
        onPress: openValidationModal,
        node: (
          <CheckboxIcon
            checked={Boolean(activeSheet.dataValidations?.[selectedCell])}
            color={
              activeSheet.dataValidations?.[selectedCell]
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
            size={18}
          />
        ),
      },
      {
        label: 'Comment, note & link',
        group: 'insert',
        active: Boolean(formats[selectedCell]?.comment || formats[selectedCell]?.hyperlink),
        onPress: openNoteModal,
        node: (
          <CommentIcon
            color={
              formats[selectedCell]?.comment || formats[selectedCell]?.hyperlink
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
            size={18}
          />
        ),
      },
      {
        label: 'Named ranges (defined names)',
        group: 'data',
        onPress: openNamedModal,
        node: <AtSignIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'Chart from selection',
        group: 'insert',
        onPress: (e?: any) => {
          setChartSelectionLabel(formatSelectionLabel(selectedCell, selectionEnd));
          setChartType('bar');
          openTool('chart', e);
        },
        node: <BarChartIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'Sparkline (from selection)',
        group: 'insert',
        disabled: readOnly,
        onPress: handleSparkline,
        node: <SparklineIcon color={palette.toolbarIcon} size={18} />,
      },
      {
        label: 'Format painter (tap cell, then tap target)',
        group: 'format',
        active: Boolean(painterFormat),
        disabled: readOnly,
        onPress: () => {
          if (painterFormatRef.current) {
            painterFormatRef.current = null;
            setPainterFormat(null);
          } else {
            const copied = formats[selectedCell] ? { ...formats[selectedCell] } : {};
            painterFormatRef.current = copied;
            setPainterFormat(copied);
          }
        },
        node: (
          <PaintBrushIcon
            color={painterFormat ? palette.toolbarActiveText : palette.toolbarIcon}
            size={18}
          />
        ),
      },
      {
        label: 'Font',
        group: 'format',
        active: Boolean(formats[selectedCell]?.fontFamily),
        disabled: readOnly,
        onPress: (e?: any) => openTool('font', e),
        node: (
          <Text
            style={[
              styles.toolText,
              {
                fontFamily: 'serif',
                color: formats[selectedCell]?.fontFamily
                  ? palette.toolbarActiveText
                  : palette.toolbarIcon,
              },
            ]}
          >
            A
          </Text>
        ),
      },
      {
        label: 'Protect sheet / lock cells',
        group: 'tools',
        active: Boolean(activeSheet.sheetProtection?.locked),
        disabled: readOnly,
        onPress: (e?: any) => openTool('protect', e),
        node: (
          <LockIcon
            color={
              activeSheet.sheetProtection?.locked
                ? palette.toolbarActiveText
                : palette.toolbarIcon
            }
            size={18}
          />
        ),
      },
    ];

    const toolbarGroups: ToolbarMenuGroup[] = [
      {
        key: 'formatMenu',
        label: 'Format',
        tools: [
          {
            label: 'Clear formatting',
            group: 'format',
            shortcut: 'Ctrl+\\',
            disabled: readOnly,
            onPress: () => clearFormattingOnSelection(),
            node: <EraserIcon color={palette.toolbarIcon} size={18} />,
          },
          ...extraTools.filter((t) => t.group === 'format'),
        ],
      },
      {
        key: 'insertMenu',
        label: 'Insert',
        tools: extraTools.filter((t) => t.group === 'insert'),
      },
      {
        key: 'dataMenu',
        label: 'Data',
        tools: [
          {
            label: 'Add 10 rows',
            group: 'data',
            disabled: readOnly,
            onPress: () => handleAddRows(10),
            node: <AddRowIcon color={palette.toolbarIcon} size={18} />,
          },
          {
            label: 'Add 1 column',
            group: 'data',
            disabled: readOnly,
            onPress: () => handleAddColumns(1),
            node: <AddColumnIcon color={palette.toolbarIcon} size={18} />,
          },
          ...extraTools.filter((t) => t.group === 'data'),
        ],
      },
      {
        key: 'utilsMenu',
        label: 'Tools',
        tools: extraTools.filter((t) => t.group === 'tools'),
      },
    ];

    // Rect of the open group button, so a menu item's tool dropdown (Find, Chart, …)
    // anchors under the group button in the toolbar, not under the menu row.
    const groupAnchorRectRef = useRef<{ left: number; bottom: number } | null>(null);
    const runToolbarMenuTool = useCallback((tool: ToolbarMenuTool) => {
      if (tool.disabled) return;
      setActivePopover('none');
      const rect = groupAnchorRectRef.current;
      const evt: any = rect
        ? {
            currentTarget: {
              getBoundingClientRect: () => ({
                left: rect.left,
                bottom: rect.bottom,
                right: rect.left + 90,
                top: rect.bottom - 34,
                width: 90,
                height: 34,
                x: rect.left,
                y: rect.bottom - 34,
              }),
            },
          }
        : undefined;
      tool.onPress(evt);
      restoreEditFocusIfPending();
    }, [restoreEditFocusIfPending]);

    // --- Horizontal scrollers (toolbar / chips): wheel + mouse-drag sliding on web ---
    const toolbarScrollRef = useRef<any>(null);
    const toolbarScrollXRef = useRef(0);
    const toolbarDragRef = useRef({ down: false, startX: 0, startScroll: 0, moved: false });
    const suppressToolbarClickRef = useRef(false);
    const chipsScrollRef = useRef<any>(null);
    const chipsScrollXRef = useRef(0);

    const scrollHorizontalByWheel = useCallback(
      (e: any, scrollRef: React.RefObject<any>, offsetRef: React.MutableRefObject<number>) => {
        if (Platform.OS !== 'web') return;
        const dx = e?.deltaX || 0;
        const dy = e?.deltaY || 0;
        const d = Math.abs(dx) > Math.abs(dy) ? dx : dy;
        if (!d) return;
        e.preventDefault?.();
        scrollRef.current?.scrollTo?.({ x: Math.max(0, offsetRef.current + d), animated: false });
      },
      [],
    );

    const toolbarNativeAttachedRef = useRef(false);

    const handleToolbarWheel = useCallback(
      (e: any) => {
        if (toolbarNativeAttachedRef.current) return;
        scrollHorizontalByWheel(e, toolbarScrollRef, toolbarScrollXRef);
      },
      [scrollHorizontalByWheel],
    );
    const handleChipsWheel = useCallback(
      (e: any) => scrollHorizontalByWheel(e, chipsScrollRef, chipsScrollXRef),
      [scrollHorizontalByWheel],
    );

    const handleToolbarMouseDown = (e: any) => {
      if (toolbarNativeAttachedRef.current) return;
      if (Platform.OS !== 'web' || e?.button !== 0) return;
      toolbarDragRef.current = {
        down: true,
        startX: e.clientX || 0,
        startScroll: toolbarScrollXRef.current,
        moved: false,
      };
    };
    const handleToolbarMouseMove = (e: any) => {
      if (toolbarNativeAttachedRef.current) return;
      const drag = toolbarDragRef.current;
      if (!drag.down) return;
      const dx = (e.clientX || 0) - drag.startX;
      if (Math.abs(dx) > 4) drag.moved = true;
      if (drag.moved) {
        handleShowTooltip(null);
        toolbarScrollRef.current?.scrollTo?.({
          x: Math.max(0, drag.startScroll - dx),
          animated: false,
        });
      }
    };
    const handleToolbarMouseUp = () => {
      const drag = toolbarDragRef.current;
      if (drag.down && drag.moved) suppressToolbarClickRef.current = true;
      drag.down = false;
    };
    const handleToolbarClickCapture = (e: any) => {
      if (suppressToolbarClickRef.current) {
        suppressToolbarClickRef.current = false;
        e.preventDefault?.();
        e.stopPropagation?.();
      }
    };

    // Native DOM wheel + drag-to-scroll for the toolbar on web.
    // (RN Web's ScrollView does not reliably forward onWheel/mouse props,
    //  so attach directly to the underlying scroll element when available.)
    useEffect(() => {
      if (Platform.OS !== 'web') return;
      const comp: any = toolbarScrollRef.current;
      const node = comp?.getNativeScrollRef?.() || comp;
      let el: any =
        node && node.nodeType === 1 ? node : node?.current && node.current.nodeType === 1 ? node.current : null;
      // getNativeScrollRef may return the content container (not scrollable);
      // walk up a couple of levels to the actual scroller. Never escape to
      // <body>/<html> — that would hijack wheel scrolling for the whole page.
      for (let i = 0; i < 3 && el; i++) {
        const cs = globalThis.getComputedStyle?.(el);
        if ((cs?.overflowX === 'auto' || cs?.overflowX === 'scroll') && el.scrollWidth > el.clientWidth + 1) break;
        el = el.parentElement;
      }
      const docEl = (globalThis as any).document?.documentElement;
      const bodyEl = (globalThis as any).document?.body;
      if (!el?.addEventListener || el === docEl || el === bodyEl) return;
      const elCs = globalThis.getComputedStyle?.(el);
      if (!((elCs?.overflowX === 'auto' || elCs?.overflowX === 'scroll') && el.scrollWidth > el.clientWidth + 1)) return;
      toolbarNativeAttachedRef.current = true;

      const onWheelNative = (e: WheelEvent) => {
        const d = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
        if (!d) return;
        e.preventDefault();
        el.scrollLeft += d;
        toolbarScrollXRef.current = el.scrollLeft;
      };
      let dragging = false;
      let dragStartX = 0;
      let dragStartScroll = 0;
      let dragMoved = false;
      const onMouseDownNative = (e: MouseEvent) => {
        if (e.button !== 0) return;
        dragging = true;
        dragMoved = false;
        dragStartX = e.clientX;
        dragStartScroll = el.scrollLeft;
      };
      const onMouseMoveNative = (e: MouseEvent) => {
        if (!dragging) return;
        const dx = e.clientX - dragStartX;
        if (Math.abs(dx) > 4) dragMoved = true;
        if (dragMoved) {
          handleShowTooltip(null);
          el.scrollLeft = Math.max(0, dragStartScroll - dx);
          toolbarScrollXRef.current = el.scrollLeft;
        }
      };
      const onMouseUpNative = () => {
        if (dragging && dragMoved) suppressToolbarClickRef.current = true;
        dragging = false;
      };
      const onClickCaptureNative = (e: Event) => {
        if (suppressToolbarClickRef.current) {
          suppressToolbarClickRef.current = false;
          e.preventDefault();
          e.stopPropagation();
        }
      };
      // Touch drag-to-scroll for the toolbar (compat mouse events do not fire
      // mousemove during a touch drag, so mouse handlers alone never scroll
      // the toolbar on phones — basics/tools stay unreachable by swipe).
      let touchDragging = false;
      let touchStartX = 0;
      let touchStartScroll = 0;
      const onTouchStartNative = (e: TouchEvent) => {
        const t = e.touches?.[0];
        if (!t) return;
        touchDragging = true;
        dragMoved = false;
        touchStartX = t.clientX;
        touchStartScroll = el.scrollLeft;
      };
      const onTouchMoveNative = (e: TouchEvent) => {
        if (!touchDragging) return;
        const t = e.touches?.[0];
        if (!t) return;
        const dx = t.clientX - touchStartX;
        if (Math.abs(dx) > 6) dragMoved = true;
        if (dragMoved) {
          e.preventDefault();
          handleShowTooltip(null);
          el.scrollLeft = Math.max(0, touchStartScroll - dx);
          toolbarScrollXRef.current = el.scrollLeft;
        }
      };
      const onTouchEndNative = () => {
        if (touchDragging && dragMoved) suppressToolbarClickRef.current = true;
        touchDragging = false;
      };

      el.addEventListener('wheel', onWheelNative, { passive: false });
      el.addEventListener('mousedown', onMouseDownNative);
      globalThis.addEventListener?.('mousemove', onMouseMoveNative);
      globalThis.addEventListener?.('mouseup', onMouseUpNative);
      el.addEventListener('click', onClickCaptureNative, { capture: true });
      el.addEventListener('touchstart', onTouchStartNative, { passive: true });
      el.addEventListener('touchmove', onTouchMoveNative, { passive: false });
      el.addEventListener('touchend', onTouchEndNative);
      el.addEventListener('touchcancel', onTouchEndNative);
      return () => {
        toolbarNativeAttachedRef.current = false;
        el.removeEventListener('wheel', onWheelNative);
        el.removeEventListener('mousedown', onMouseDownNative);
        globalThis.removeEventListener?.('mousemove', onMouseMoveNative);
        globalThis.removeEventListener?.('mouseup', onMouseUpNative);
        el.removeEventListener('click', onClickCaptureNative, { capture: true });
        el.removeEventListener('touchstart', onTouchStartNative);
        el.removeEventListener('touchmove', onTouchMoveNative);
        el.removeEventListener('touchend', onTouchEndNative);
        el.removeEventListener('touchcancel', onTouchEndNative);
      };
    }, [handleShowTooltip]);

    const webWrapperProps: any =
      Platform.OS === 'web'
        ? {
            tabIndex: 0,
            onFocus: () => {
              instanceFocusedRef.current = true;
            },
            onBlur: (e: any) => {
              const related = e?.relatedTarget;
              const node = containerRef.current;
              if (!node || !related || !node.contains?.(related)) {
                instanceFocusedRef.current = false;
              }
            },
            onMouseDown: () => {
              instanceFocusedRef.current = true;
            },
          }
        : {};

    return (
      <KeyboardAvoidingView
        behavior={Platform.OS === 'ios' ? 'padding' : undefined}
        style={[
          styles.container,
          { backgroundColor: palette.bg },
          style,
        ]}
      >
        <View
          ref={containerRef}
          collapsable={false}
          onLayout={Platform.OS !== 'web' ? measureContainerBottom : undefined}
          style={[
            { flex: 1 },
            Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
          ]}
          {...webWrapperProps}
        >
        {/* 1. Vicharhub + Google Sheets Hybrid Top Formatting Toolbar */}
        {showToolbar && !(toolbarHidden && showToolbarToggle) && (
          <View
            style={[
              styles.toolbarBar,
              isCompact && { paddingHorizontal: 6, gap: 4 },
              {
                backgroundColor: palette.toolbarBg,
                borderBottomColor: 'transparent',
              },
            ]}
          >
            <ScrollView
              ref={toolbarScrollRef}
              horizontal
              keyboardShouldPersistTaps="always"
              showsHorizontalScrollIndicator={false}
              scrollEventThrottle={16}
              onScroll={(e: any) => {
                toolbarScrollXRef.current = e.nativeEvent.contentOffset.x;
              }}
              contentContainerStyle={[
                styles.toolbarScrollContent,
                isCompact && { gap: 3, paddingRight: 8 },
              ]}
              style={[
                { flex: 1, overflow: 'hidden' },
                Platform.OS === 'web' ? ({ cursor: 'grab' } as any) : undefined,
              ]}
              {...(Platform.OS === 'web'
                ? ({
                    onWheel: handleToolbarWheel,
                    onMouseDown: handleToolbarMouseDown,
                    onMouseMove: handleToolbarMouseMove,
                    onMouseUp: handleToolbarMouseUp,
                    onClickCapture: handleToolbarClickCapture,
                  } as any)
                : {})}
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
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                  !canUndo && styles.toolDisabled,
                ]}
              >
                <UndoIcon color={palette.toolbarIcon} size={18} />
              </ToolButton>
              <ToolButton
                label="Redo"
                shortcut="Ctrl+Y"
                onPress={handleRedo}
                disabled={!canRedo}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                  !canRedo && styles.toolDisabled,
                ]}
              >
                <RedoIcon color={palette.toolbarIcon} size={18} />
              </ToolButton>

              {/* Formulas Guide & Insert — kept near the front so it is always visible without sliding the toolbar */}
              <ToolButton
                label="Formulas guide"
                onPress={() => {
                  if (showFormulasHelp) {
                    setFormulaSearch('');
                    setFormulaCategory('All');
                  }
                  setShowFormulasHelp((v) => !v);
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor: showFormulasHelp
                      ? palette.toolbarActiveBg
                      : 'transparent',
                    borderColor: showFormulasHelp ? resolvedAccent : 'transparent',
                  },
                ]}
              >
                <SigmaIcon
                  color={showFormulasHelp ? palette.toolbarActiveText : resolvedAccent}
                  size={18}
                />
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
                      : 'transparent',
                    borderColor: activeFormat.bold
                      ? resolvedAccent
                      : 'transparent',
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
                      : 'transparent',
                    borderColor: activeFormat.italic
                      ? resolvedAccent
                      : 'transparent',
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
                      : 'transparent',
                    borderColor: activeFormat.strikethrough
                      ? resolvedAccent
                      : 'transparent',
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

              <ToolButton
                label="Underline"
                shortcut="Ctrl+U"
                onPress={() =>
                  applyFormatToSelection((f) => ({ ...f, underline: !f.underline }))
                }
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor: activeFormat.underline
                      ? palette.toolbarActiveBg
                      : 'transparent',
                    borderColor: activeFormat.underline
                      ? resolvedAccent
                      : 'transparent',
                  },
                ]}
              >
                <Text
                  style={[
                    styles.toolText,
                    {
                      textDecorationLine: 'underline',
                      color: activeFormat.underline
                        ? palette.toolbarActiveText
                        : palette.toolbarIcon,
                    },
                  ]}
                >
                  U
                </Text>
              </ToolButton>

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
                          : 'transparent',
                        borderColor: isActive ? resolvedAccent : 'transparent',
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
                    currencySymbol: f.numberFormat === 'currency' ? undefined : '₹',
                  }))
                }
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activeFormat.numberFormat === 'currency'
                        ? palette.toolbarActiveBg
                        : 'transparent',
                    borderColor:
                      activeFormat.numberFormat === 'currency'
                        ? resolvedAccent
                        : 'transparent',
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
                        : 'transparent',
                    borderColor:
                      activeFormat.numberFormat === 'percent'
                        ? resolvedAccent
                        : 'transparent',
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
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <DecimalDecreaseIcon color={palette.toolbarIcon} size={18} />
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
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <DecimalIncreaseIcon color={palette.toolbarIcon} size={18} />
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Font Size - [10] + */}
              <View
                style={[
                  styles.fontSizeGroup,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <ToolButton
                  label="Decrease font size"
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.max(7, (f.fontSize ?? 12) - 1),
                    }))
                  }
                  onShowTooltip={handleShowTooltip}
                  style={styles.fontSizeStepBtn}
                >
                  <MinusIcon color={palette.toolbarIcon} size={14} />
                </ToolButton>
                <View style={[styles.fontSizeValBox, { borderColor: palette.toolbarDivider }]}>
                  <Text style={[styles.fontSizeNum, { color: palette.toolbarIcon }]}>
                    {activeFormat.fontSize ?? 12}
                  </Text>
                </View>
                <ToolButton
                  label="Increase font size"
                  onPress={() =>
                    applyFormatToSelection((f) => ({
                      ...f,
                      fontSize: Math.min(24, (f.fontSize ?? 12) + 1),
                    }))
                  }
                  onShowTooltip={handleShowTooltip}
                  style={styles.fontSizeStepBtn}
                >
                  <PlusIcon color={palette.toolbarIcon} size={14} />
                </ToolButton>
              </View>

              {/* Text Color, Fill Color, Borders, Clear Format */}
              <ToolButton
                label="Text color"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  if (activePopover !== 'textColor') beginFormatModalPreserveEdit();
                  setActivePopover(activePopover === 'textColor' ? 'none' : 'textColor');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <View style={styles.colorBtnInner}>
                  <Text style={[styles.toolText, { color: palette.toolbarIcon }]}>A</Text>
                  <View
                    style={[
                      styles.colorUnderline,
                      {
                        backgroundColor:
                          activeFormat.textColor || stickyTextColor || palette.cellText,
                      },
                    ]}
                  />
                </View>
              </ToolButton>

              <ToolButton
                label="Fill color"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  if (activePopover !== 'fillColor') beginFormatModalPreserveEdit();
                  setActivePopover(activePopover === 'fillColor' ? 'none' : 'fillColor');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <View style={styles.colorBtnInner}>
                  <FillIcon color={palette.toolbarIcon} size={16} />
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
                  if (activePopover !== 'borders') beginFormatModalPreserveEdit();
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
                        : 'transparent',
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
                        : 'transparent',
                  },
                ]}
              >
                <BorderDiagramIcon
                  type="all"
                  color={
                    activePopover === 'borders' ||
                    Boolean(
                      activeFormat.borderTop ||
                        activeFormat.borderBottom ||
                        activeFormat.borderLeft ||
                        activeFormat.borderRight ||
                        (activeFormat.border && activeFormat.border !== 'none')
                    )
                      ? palette.toolbarActiveText
                      : palette.toolbarIcon
                  }
                  faintColor={palette.toolbarDivider}
                />
              </ToolButton>

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Grouped advanced tools — named dropdowns (like Sheets: Format / Insert / Data / Tools).
                  Basics stay as direct flat buttons above; these menus keep the bar uncluttered. */}
              {toolbarGroups.map((group) => {
                const isMenuOpen = activePopover === group.key;
                const hasActiveTool = group.tools.some((t) => t.active);
                return (
                  <ToolButton
                    key={group.key}
                    label={group.label}
                    onPress={(e: any) => {
                      if (Platform.OS === 'web') {
                        const rect = e?.currentTarget?.getBoundingClientRect?.();
                        groupAnchorRectRef.current = rect
                          ? { left: rect.left, bottom: rect.bottom }
                          : null;
                      }
                      capturePopoverAnchor(e, 'below');
                      if (!isMenuOpen) beginFormatModalPreserveEdit();
                      setActivePopover(isMenuOpen ? 'none' : group.key);
                    }}
                    onShowTooltip={handleShowTooltip}
                    style={[
                      styles.toolGroupBtn,
                      {
                        backgroundColor: isMenuOpen
                          ? palette.toolbarActiveBg
                          : 'transparent',
                        borderColor: 'transparent',
                      },
                    ]}
                  >
                    <Text
                      style={[
                        styles.toolGroupLabel,
                        {
                          color: isMenuOpen
                            ? palette.toolbarActiveText
                            : palette.toolbarIcon,
                        },
                      ]}
                    >
                      {group.label}
                    </Text>
                    {hasActiveTool && !isMenuOpen ? (
                      <View
                        style={[
                          styles.toolGroupActiveDot,
                          { backgroundColor: resolvedAccent },
                        ]}
                      />
                    ) : null}
                    <ChevronDownIcon
                      color={isMenuOpen ? palette.toolbarActiveText : palette.toolbarIcon}
                      size={12}
                    />
                  </ToolButton>
                );
              })}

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
                  styles.toolBtn,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <Text style={[styles.toolTextTiny, { color: palette.toolbarIcon }]}>{zoom}%</Text>
              </ToolButton>

              {/* Add rows/columns live in the Data menu (keeps the bar fitting on one row) */}

              <View style={[styles.toolDivider, { backgroundColor: palette.toolbarDivider }]} />

              {/* Import File (Directly opens computer/device file chooser, then opens Import file dialog) */}
              {!readOnly &&
                (Platform.OS === 'web' ? (
                  <View
                    style={[
                      styles.toolBtn,
                      {
                        position: 'relative',
                        overflow: 'hidden',
                        backgroundColor:
                          activePopover === 'importModal'
                            ? palette.toolbarActiveBg
                            : 'transparent',
                        borderColor:
                          activePopover === 'importModal' ? resolvedAccent : 'transparent',
                      },
                    ]}
                    {...({
                      onMouseEnter: (e: any) =>
                        handleShowTooltip(
                          { label: 'Import file (Excel, CSV, TSV, TXT, HTML, JSON, XML)', x: 0, y: 0 },
                          e?.currentTarget
                        ),
                      onMouseLeave: () => handleShowTooltip(null),
                    } as any)}
                  >
                    {React.createElement('input' as any, {
                      type: 'file',
                      accept:
                        '.xlsx,.xlsm,.xlsb,.xls,.ods,.csv,.tsv,.txt,.json,.xml,.html,.htm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv,text/tab-separated-values,text/plain,text/html,application/json,text/xml',
                      title: 'Import file from your computer',
                      onClick: () => {
                        handleShowTooltip(null);
                        commitPendingEdits();
                      },
                      onChange: (evt: any) => {
                        const picked = evt?.target?.files?.[0];
                        if (picked) {
                          handleWebFileSelected(picked);
                        }
                        try {
                          evt.target.value = '';
                        } catch {
                          // ignore
                        }
                      },
                      style: {
                        position: 'absolute',
                        top: 0,
                        left: 0,
                        width: '100%',
                        height: '100%',
                        opacity: 0,
                        cursor: 'pointer',
                        zIndex: 2,
                      },
                    })}
                    <UploadIcon
                      color={
                        activePopover === 'importModal'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon
                      }
                      size={18}
                    />
                  </View>
                ) : (
                  <ToolButton
                    label="Import file (Excel, CSV, TSV, TXT, HTML, JSON, XML)"
                    onPress={handleMobilePickImportFile}
                    onShowTooltip={handleShowTooltip}
                    style={[
                      styles.toolBtn,
                      {
                        backgroundColor:
                          activePopover === 'importModal'
                            ? palette.toolbarActiveBg
                            : 'transparent',
                        borderColor:
                          activePopover === 'importModal' ? resolvedAccent : 'transparent',
                      },
                    ]}
                  >
                    <UploadIcon
                      color={
                        activePopover === 'importModal'
                          ? palette.toolbarActiveText
                          : palette.toolbarIcon
                      }
                      size={18}
                    />
                  </ToolButton>
                ))}

              {/* Export Menu */}
              <ToolButton
                label="Export (Excel, PDF, CSV, TSV, XML, JSON)"
                onPress={(e) => {
                  capturePopoverAnchor(e, 'below');
                  setActivePopover(activePopover === 'exportMenu' ? 'none' : 'exportMenu');
                }}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  {
                    backgroundColor:
                      activePopover === 'exportMenu'
                        ? palette.toolbarActiveBg
                        : 'transparent',
                    borderColor:
                      activePopover === 'exportMenu' ? resolvedAccent : 'transparent',
                  },
                ]}
              >
                <DownloadIcon
                  color={
                    activePopover === 'exportMenu'
                      ? palette.toolbarActiveText
                      : palette.toolbarIcon
                  }
                  size={18}
                />
              </ToolButton>

            </ScrollView>

            {(showToolbarToggle || showThemeToggle) && (
              <View
                style={[
                  styles.toolDivider,
                  {
                    backgroundColor: palette.toolbarDivider,
                    marginHorizontal: isCompact ? 1 : 3,
                  },
                ]}
              />
            )}

            {/* Hide toolbar — grid takes the whole space; restore pill appears when hidden */}
            {showToolbarToggle && (
              <ToolButton
                label="Hide toolbar"
                shortcut="Ctrl+Shift+H"
                onPress={handleToggleToolbarHidden}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.toolBtn,
                  { backgroundColor: 'transparent', borderColor: 'transparent' },
                ]}
              >
                <HideToolbarIcon color={palette.toolbarIcon} size={18} />
              </ToolButton>
            )}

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
                    backgroundColor: 'transparent',
                    borderColor: 'transparent',
                  },
                ]}
              >
                {darkMode ? (
                  <SunIcon color="#f59e0b" size={18} />
                ) : (
                  <MoonIcon color="#334155" bg={'transparent'} size={18} />
                )}
              </ToolButton>
            )}
          </View>
        )}

        {/* Floating restore pill — shown only when BOTH toolbar and formulaBar are hidden (otherwise inline in formulaBar) */}
        {showToolbar && showToolbarToggle && toolbarHidden && !showFormulaBar && (
          <ToolButton
            label="Show toolbar"
            shortcut="Ctrl+Shift+H"
            onPress={handleToggleToolbarHidden}
            onShowTooltip={handleShowTooltip}
            style={[
              styles.toolbarRestorePill,
              {
                bottom: (showSheetTabs ? (isCompact ? 92 : 54) : 12) + effectiveBottomInset,
                backgroundColor: palette.toolbarBtnBg,
                borderColor: palette.toolbarBorder,
              },
            ]}
          >
            <ShowToolbarIcon color={palette.toolbarIcon} size={16} />
            <Text style={[styles.toolbarRestorePillText, { color: palette.toolbarIcon }]}>
              Toolbar
            </Text>
          </ToolButton>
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
                {`Supported Formulas (${filteredFormulaCatalog.length}/${FORMULA_CATALOG.length}) — scroll to see all, tap any to insert`}
              </Text>
              <TouchableOpacity
                onPress={() => {
                  setHoveredFormulaName(null);
                  setFormulaSearch('');
                  setFormulaCategory('All');
                  setShowFormulasHelp(false);
                }}
                style={styles.helpCloseBtn}
              >
                <CloseIcon color={palette.mutedText} size={15} />
              </TouchableOpacity>
            </View>
            <TextInput
              value={formulaSearch}
              onChangeText={setFormulaSearch}
              placeholder="Search formulas… e.g. SUM, LOOKUP, DATE"
              placeholderTextColor={palette.mutedText}
              autoCapitalize="none"
              autoCorrect={false}
              style={[
                styles.formulaSearchInput,
                {
                  backgroundColor: palette.toolbarBtnBg,
                  borderColor: palette.helpBorder,
                  color: palette.cellText,
                },
              ]}
            />
            <ScrollView
              ref={chipsScrollRef}
              horizontal
              keyboardShouldPersistTaps="handled"
              showsHorizontalScrollIndicator={false}
              scrollEventThrottle={16}
              onScroll={(e: any) => {
                chipsScrollXRef.current = e.nativeEvent.contentOffset.x;
              }}
              contentContainerStyle={styles.formulaCategoryRow}
              style={{ marginBottom: 8 }}
              {...(Platform.OS === 'web' ? ({ onWheel: handleChipsWheel } as any) : {})}
            >
              {['All', ...FORMULA_CATEGORIES].map((cat) => {
                const isActiveCat = formulaCategory === cat;
                return (
                  <TouchableOpacity
                    key={cat}
                    onPress={() => setFormulaCategory(cat)}
                    style={[
                      styles.formulaCategoryChip,
                      {
                        backgroundColor: isActiveCat
                          ? resolvedAccent
                          : palette.toolbarBtnBg,
                        borderColor: isActiveCat ? resolvedAccent : palette.helpBorder,
                      },
                    ]}
                  >
                    <Text
                      style={{
                        color: isActiveCat ? '#ffffff' : palette.cellText,
                        fontSize: 11.5,
                        fontWeight: '700',
                      }}
                    >
                      {cat}
                    </Text>
                  </TouchableOpacity>
                );
              })}
            </ScrollView>
            <ScrollView
              style={styles.formulasHelpList}
              contentContainerStyle={styles.formulasHelpScroll}
              keyboardShouldPersistTaps="handled"
              showsVerticalScrollIndicator
              nestedScrollEnabled
              {...(Platform.OS === 'web'
                ? ({ onMouseLeave: () => setHoveredFormulaName(null) } as any)
                : {})}
            >
              {filteredFormulaCatalog.length === 0 && (
                <Text style={[styles.formulaHelpEmpty, { color: palette.mutedText }]}>
                  {`No formulas match "${formulaSearch.trim()}"`}
                </Text>
              )}
              {filteredFormulaCatalog.map((item) => {
                const isHovered = hoveredFormulaName === item.name;
                return (
                  <TouchableOpacity
                    key={item.name}
                    onPress={() => {
                      setHoveredFormulaName(null);
                      handleInsertFunction(item.name);
                    }}
                    {...(Platform.OS === 'web'
                      ? ({
                          onMouseEnter: () => setHoveredFormulaName(item.name),
                          onMouseLeave: () =>
                            setHoveredFormulaName((cur) => (cur === item.name ? null : cur)),
                        } as any)
                      : {})}
                    style={[
                      styles.formulaHelpChip,
                      {
                        backgroundColor: isHovered
                          ? palette.toolbarActiveBg
                          : palette.toolbarBtnBg,
                        borderColor: isHovered ? resolvedAccent : palette.helpBorder,
                      },
                      Platform.OS === 'web' &&
                        ({
                          outlineStyle: 'none',
                          outlineWidth: 0,
                          cursor: 'pointer',
                        } as any),
                    ]}
                  >
                    <Text
                      style={[
                        styles.formulaHelpSig,
                        { color: isHovered ? palette.toolbarActiveText : resolvedAccent },
                      ]}
                    >
                      ={item.signature}
                    </Text>
                    <Text
                      style={[
                        styles.formulaHelpDesc,
                        { color: isHovered ? palette.toolbarActiveText : palette.mutedText },
                      ]}
                    >
                      {item.description}
                    </Text>
                  </TouchableOpacity>
                );
              })}
            </ScrollView>
          </View>
        )}

        {/* 2. Vicharhub-Style Formula Bar (Coordinate Badge + fx + Input) */}
        {showFormulaBar && (
          <View
            style={[
              styles.formulaBar,
              isCompact && { paddingHorizontal: 8 },
              {
                backgroundColor: palette.formulaBarBg,
                borderBottomColor: palette.border,
              },
            ]}
          >
            <NameBoxField
              ref={nameBoxRef}
              selectionLabel={formatSelectionLabel(selectedCell, selectionEnd)}
              isFocused={isNameBoxFocused}
              isCompact={isCompact}
              palette={palette}
              onFocusChange={setIsNameBoxFocused}
              onSubmitAddress={handleNameBoxSubmit}
            />

            <Text
              style={[
                styles.fxLabel,
                { color: palette.mutedText },
                isCompact && { width: 22, fontSize: 13 },
              ]}
            >
              fx
            </Text>

            <View
              style={[
                styles.formulaInputBox,
                isCompact && { paddingHorizontal: 6 },
                {
                  backgroundColor: 'transparent',
                  borderBottomColor: isFormulaBarFocused ? resolvedAccent : 'transparent',
                },
              ]}
            >
              <TextInput
                ref={formulaInputRef}
                value={displayedFormulaBarValue}
                onChangeText={handleFormulaBarChange}
                blurOnSubmit={Platform.OS === 'web'}
                {...(Platform.OS === 'web'
                  ? ({
                      onCompositionStart: () => {
                        isComposingRef.current = true;
                      },
                      onCompositionEnd: () => {
                        isComposingRef.current = false;
                      },
                    } as any)
                  : {})}
                onFocus={() => {
                  if (formulaDraftRef.current === null) {
                    const raw = data[selectedCell] || '';
                    formulaDraftRef.current = raw;
                    setFormulaDraft(raw);
                  }
                  isFormulaBarFocusedRef.current = true;
                  setIsFormulaBarFocused(true);
                }}
                onKeyPress={(e: any) => {
                  const ne = e?.nativeEvent;
                  if (isComposingRef.current || ne?.isComposing || ne?.keyCode === 229) return;
                  const key = ne?.key;
                  if (key === 'Enter') {
                    e?.preventDefault?.();
                    e?.stopPropagation?.();
                    formulaEnterHandledRef.current = true;
                    handleFormulaBarSubmit(Boolean(ne?.shiftKey));
                  } else if (key === 'Escape') {
                    e?.preventDefault?.();
                    e?.stopPropagation?.();
                    formulaEnterHandledRef.current = true;
                    formulaPointRef.current = null;
                    formulaDraftRef.current = null;
                    setFormulaDraft(null);
                    editingCellRef.current = null;
                    setEditingCell(null);
                    isFormulaBarFocusedRef.current = false;
                    setIsFormulaBarFocused(false);
                    focusGridContainer();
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
                  } else if (!formulaPointRef.current) {
                    if (
                      Platform.OS !== 'web' &&
                      (suppressBlurExitRef.current ||
                        activePopoverRef.current !== 'none' ||
                        toolModalRef.current !== null ||
                        contextMenuRef.current !== null)
                    ) {
                      commitPendingEdits(true);
                      return;
                    }
                    commitPendingEdits();
                  }
                  isFormulaBarFocusedRef.current = false;
                  setIsFormulaBarFocused(false);
                }}
                editable={!readOnly}
                placeholder={
                  isCompact
                    ? 'Enter text or =SUM(A1:A5)'
                    : 'Enter text, numbers, or formulas (e.g. =SUM(A1:A5))'
                }
                placeholderTextColor={palette.mutedText}
                autoCapitalize="none"
                autoCorrect={false}
                returnKeyType="next"
                style={[
                  styles.formulaInput,
                  { color: palette.cellText },
                  isCompact && Platform.OS === 'web' && { fontSize: 16 },
                  Platform.OS === 'android' &&
                    ({ textAlignVertical: 'center', includeFontPadding: false } as any),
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

            {Platform.OS !== 'web' && (editingCell !== null || isFormulaBarFocused) && (
              <TouchableOpacity
                onPress={() => {
                  pendingEditRestoreRef.current = null;
                  suppressBlurExitRef.current = false;
                  commitPendingEdits();
                  formulaInputRef.current?.blur?.();
                  isFormulaBarFocusedRef.current = false;
                  setIsFormulaBarFocused(false);
                  Keyboard.dismiss();
                }}
                accessibilityLabel="Done editing"
                style={[
                  styles.formulaDoneBtn,
                  { backgroundColor: resolvedAccent },
                ]}
              >
                <CheckIcon color="#ffffff" size={15} />
              </TouchableOpacity>
            )}

            {showToolbar && showToolbarToggle && toolbarHidden && (
              <ToolButton
                label="Show toolbar"
                shortcut="Ctrl+Shift+H"
                onPress={handleToggleToolbarHidden}
                onShowTooltip={handleShowTooltip}
                style={[
                  styles.formulaRestoreBtn,
                  {
                    backgroundColor: palette.toolbarBg,
                    borderColor: palette.toolbarBorder,
                  },
                ]}
              >
                <ShowToolbarIcon color={palette.toolbarIcon} size={15} />
                <Text style={[styles.toolbarRestorePillText, { color: palette.toolbarIcon }]}>
                  Toolbar
                </Text>
              </ToolButton>
            )}
          </View>
        )}

        {/* Validation picker bar: only appears when the selected cell has a list/checkbox rule */}
        {(() => {
          const validation = activeSheet.dataValidations?.[selectedCell];
          if (
            !validation ||
            (validation.type !== 'list' && validation.type !== 'checkbox') ||
            readOnly
          ) {
            return null;
          }
          const chipStyle = {
            backgroundColor: palette.toolbarBtnBg,
            borderColor: palette.helpBorder,
          };
          if (validation.type === 'checkbox') {
            const isChecked = /^true$/i.test((data[selectedCell] || '').trim());
            return (
              <View
                style={[
                  styles.validationBar,
                  { backgroundColor: palette.helpBg, borderBottomColor: palette.helpBorder },
                ]}
              >
                <TouchableOpacity
                  style={[
                    styles.formulaCategoryChip,
                    chipStyle,
                    { flexDirection: 'row', alignItems: 'center', gap: 6 },
                  ]}
                  onPress={() => setCellValueDirect(selectedCell, isChecked ? 'FALSE' : 'TRUE', true)}
                >
                  <CheckboxIcon checked={isChecked} color={palette.cellText} size={15} />
                  <Text style={{ color: palette.cellText, fontSize: 12, fontWeight: '700' }}>
                    {isChecked ? 'TRUE' : 'FALSE'}
                  </Text>
                </TouchableOpacity>
              </View>
            );
          }
          return (
            <ScrollView
              horizontal
              keyboardShouldPersistTaps="always"
              showsHorizontalScrollIndicator={false}
              style={[
                styles.validationBar,
                { backgroundColor: palette.helpBg, borderBottomColor: palette.helpBorder },
              ]}
              contentContainerStyle={styles.formulaCategoryRow}
            >
              {(validation.options || []).map((opt) => (
                <TouchableOpacity
                  key={opt}
                  style={[styles.formulaCategoryChip, chipStyle]}
                  onPress={() => setCellValueDirect(selectedCell, opt, true)}
                >
                  <Text style={{ color: palette.cellText, fontSize: 12, fontWeight: '700' }}>
                    {opt}
                  </Text>
                </TouchableOpacity>
              ))}
            </ScrollView>
          );
        })()}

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

            {freezeCount > 0 &&
              frozenRowNums.map((rowNum) => (
                <RowHeaderCell
                  key={`frozen-header-${rowNum}`}
                  rowNum={rowNum}
                  width={scaledHeaderWidth}
                  height={scaledRowHeights[rowNum - 1] ?? scaledCellHeight}
                  isActive={
                    !isDragOverlayActive &&
                    selectionBounds !== null &&
                    rowNum >= selectionBounds.minRow &&
                    rowNum <= selectionBounds.maxRow
                  }
                  isPrimaryRow={!isDragOverlayActive && selectedParsed?.row === rowNum}
                  isDropRowTarget={dropRowTarget === rowNum}
                  palette={palette}
                  onPressRow={handlePressRowHeader}
                  onRowMouseDown={handleRowMouseDown}
                  onRowMouseEnter={handleRowMouseEnter}
                  onStartRowResize={handleStartRowResize}
                  onResetRowHeight={(r) => setRowHeightsBase([r], null)}
                  onOpenRowMenu={handleOpenRowMenu}
                />
              ))}

            <ScrollView
              ref={rowHeaderScrollRef}
              scrollEnabled={false}
              keyboardShouldPersistTaps="always"
              showsVerticalScrollIndicator={false}
              contentContainerStyle={styles.gridVerticalPadding}
            >
              {rowHeaderTopSpacer > 0 && <View style={{ height: rowHeaderTopSpacer }} />}
              {visibleRowIndices.map((rowNum) => (
                <RowHeaderCell
                  key={rowNum}
                  rowNum={rowNum}
                  width={scaledHeaderWidth}
                  height={scaledRowHeights[rowNum - 1] ?? scaledCellHeight}
                  isActive={
                    !isDragOverlayActive &&
                    selectionBounds !== null &&
                    rowNum >= selectionBounds.minRow &&
                    rowNum <= selectionBounds.maxRow
                  }
                  isPrimaryRow={!isDragOverlayActive && selectedParsed?.row === rowNum}
                  isDropRowTarget={dropRowTarget === rowNum}
                  palette={palette}
                  onPressRow={handlePressRowHeader}
                  onRowMouseDown={handleRowMouseDown}
                  onRowMouseEnter={handleRowMouseEnter}
                  onStartRowResize={handleStartRowResize}
                  onResetRowHeight={(r) => setRowHeightsBase([r], null)}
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
            style={[
              styles.horizontalScroll,
              Platform.OS === 'web' && isTouchSelecting && ({ touchAction: 'none', userSelect: 'none' } as any),
            ]}
            onTouchMove={handleGridTouchMove}
            onTouchEnd={handleGridTouchEnd}
            onTouchCancel={handleGridTouchEnd}
          >
          <ScrollView
            ref={horizontalScrollRef}
            horizontal
            keyboardShouldPersistTaps="always"
            scrollEnabled={!isTouchSelecting}
            showsHorizontalScrollIndicator={true}
            bounces={false}
            scrollEventThrottle={16}
            onScroll={(e) => {
              const x = e.nativeEvent.contentOffset.x;
              scrollXRef.current = x;
              dragOverlayRef.current?.syncScroll(x, scrollYRef.current);
              const nextWin = computeVisibleOffsetWindow(
                colOffsets,
                x,
                gridSize.width,
                currentCols,
                OVERSCAN_COLS
              );
              if (nextWin.start !== colWindow.start || nextWin.end !== colWindow.end) {
                setColWindow(nextWin);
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
                      width={scaledColWidths[colIdx] ?? scaledCellWidth}
                      height={scaledCellHeight}
                      isActive={
                        !isDragOverlayActive &&
                        selectionBounds !== null &&
                        colIdx >= selectionBounds.minCol &&
                        colIdx <= selectionBounds.maxCol
                      }
                      isPrimaryCol={!isDragOverlayActive && selectedParsed?.colIndex === colIdx}
                      isDropColTarget={dropColTarget === colIdx}
                      palette={palette}
                      onPressCol={handlePressColHeader}
                      onColMouseDown={handleColMouseDown}
                      onColMouseEnter={handleColMouseEnter}
                      onStartColResize={handleStartColResize}
                      onAutoFitCol={(cIdx) => handleAutoFitCols([cIdx])}
                      onOpenColMenu={handleOpenColMenu}
                    />
                  );
                })}
              </View>

              {freezeCount > 0 &&
                frozenRowNums.map((rn) => (
                  <View key={`frozen-row-${rn}`}>{renderGridRow({ item: rn })}</View>
                ))}

              <FlatList
                ref={flatListRef}
                scrollEnabled={!isTouchSelecting}
                data={displayedRowNums}
                keyExtractor={(item) => String(item)}
                renderItem={renderGridRow}
                getItemLayout={getRowLayout}
                initialNumToRender={24}
                maxToRenderPerBatch={12}
                updateCellsBatchingPeriod={16}
                windowSize={5}
                keyboardShouldPersistTaps="always"
                removeClippedSubviews={false}
                showsVerticalScrollIndicator={true}
                bounces={false}
                contentContainerStyle={styles.gridVerticalPadding}
                onScroll={(e) => {
                  const y = e.nativeEvent.contentOffset.y;
                  scrollYRef.current = y;
                  dragOverlayRef.current?.syncScroll(scrollXRef.current, y);
                  rowHeaderScrollRef.current?.scrollTo({
                    y,
                    animated: false,
                  });
                  const firstVisible = findOffsetIndex(displayedOffsets, y);
                  const lastVisible = findOffsetIndex(displayedOffsets, y + Math.max(40, gridSize.height));
                  if (firstVisible < rowWindow.start + 4 || lastVisible > rowWindow.end - 4) {
                    const nextWin = computeVisibleOffsetWindow(
                      displayedOffsets,
                      y,
                      gridSize.height,
                      displayedRowNums.length,
                      OVERSCAN_ROWS
                    );
                    if (nextWin.start !== rowWindow.start || nextWin.end !== rowWindow.end) {
                      setRowWindow(nextWin);
                    }
                  }
                }}
                scrollEventThrottle={16}
                onScrollToIndexFailed={() => {}}
              />
            </View>
          </ScrollView>

            {/* Full-height column move drop guide across header & cells */}
            {dropColTarget !== null &&
              moveDragRef.current?.kind === 'col' &&
              (() => {
                const drag = moveDragRef.current;
                const edgeColIdx =
                  dropColTarget > drag.startCol
                    ? Math.min(currentCols, dropColTarget + drag.count)
                    : dropColTarget;
                const leftPos = (colOffsets[edgeColIdx] ?? 0) - scrollXRef.current;
                return (
                  <View
                    pointerEvents="none"
                    style={{
                      position: 'absolute',
                      top: 0,
                      bottom: 0,
                      left: Math.max(0, leftPos - 1.5),
                      width: 3.5,
                      backgroundColor: palette.selectionBorder,
                      zIndex: 60,
                    }}
                  />
                );
              })()}

            {/* Live column / row resize guide bar + pixel width/height badge */}
            {resizeGuide && resizeGuide.kind === 'col' && (
              <View
                pointerEvents="none"
                style={{
                  position: 'absolute',
                  top: 0,
                  bottom: 0,
                  left: Math.max(0, resizeGuide.pos - 1),
                  width: 2,
                  backgroundColor: palette.selectionBorder,
                  zIndex: 65,
                }}
              >
                <View
                  style={{
                    position: 'absolute',
                    top: 6,
                    left: 6,
                    backgroundColor: '#18181b',
                    paddingHorizontal: 7,
                    paddingVertical: 3,
                    borderRadius: 5,
                    borderWidth: 1,
                    borderColor: '#3f3f46',
                  }}
                >
                  <Text style={{ color: '#fafafa', fontSize: 11, fontWeight: '700' }}>
                    {resizeGuide.sizePx} px
                  </Text>
                </View>
              </View>
            )}
          </View>

          {/* Full-width row move or row-resize horizontal guide bar across row headers & cells */}
          {dropRowTarget !== null &&
            moveDragRef.current?.kind === 'row' &&
            (() => {
              const drag = moveDragRef.current;
              const edgeRowIdx =
                dropRowTarget > drag.startRow
                  ? Math.min(currentRows, dropRowTarget - 1 + drag.count)
                  : dropRowTarget - 1;
              const topPos = (rowOffsets[edgeRowIdx] ?? 0) - scrollYRef.current + scaledCellHeight;
              return (
                <View
                  pointerEvents="none"
                  style={{
                    position: 'absolute',
                    left: 0,
                    right: 0,
                    top: Math.max(scaledCellHeight, topPos - 1.5),
                    height: 3.5,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 60,
                  }}
                />
              );
            })()}

          {resizeGuide && resizeGuide.kind === 'row' && (
            <View
              pointerEvents="none"
              style={{
                position: 'absolute',
                left: 0,
                right: 0,
                top: Math.max(scaledCellHeight, resizeGuide.pos - 1),
                height: 2,
                backgroundColor: palette.selectionBorder,
                zIndex: 65,
              }}
            >
              <View
                style={{
                  position: 'absolute',
                  left: scaledHeaderWidth + 8,
                  top: 4,
                  backgroundColor: '#18181b',
                  paddingHorizontal: 7,
                  paddingVertical: 3,
                  borderRadius: 5,
                  borderWidth: 1,
                  borderColor: '#3f3f46',
                }}
              >
                <Text style={{ color: '#fafafa', fontSize: 11, fontWeight: '700' }}>
                  {resizeGuide.sizePx} px
                </Text>
              </View>
            </View>
          )}
          <DragSelectionOverlay
            ref={dragOverlayRef}
            colOffsets={colOffsets}
            rowOffsets={rowOffsets}
            displayedRowNums={displayedRowNums}
            displayedOffsets={displayedOffsets}
            freezeCount={freezeCount}
            frozenTotalHeight={frozenTotalHeight}
            headerWidth={scaledHeaderWidth}
            colHeaderHeight={scaledCellHeight}
            gridWidth={gridSize.width}
            gridHeight={gridSize.height}
            palette={palette}
            accentColor={resolvedAccent}
          />
          {isTouchSelecting && !isDragOverlayActive && (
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
              !isCompact && effectiveBottomInset > 0 && {
                height: 46 + effectiveBottomInset,
                paddingBottom: effectiveBottomInset,
              },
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
                      {readOnly ? `Read-only · ${currentRows}×${currentCols}` : `${currentRows}×${currentCols}`}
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
                  {!readOnly && (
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
                  )}
                </View>

                {/* Mobile Tier 2: Full-width Touch Sheet Tabs Dock */}
                <View
                  style={[
                    styles.sheetCompactTabRow,
                    {
                      paddingBottom: Math.max(
                        Platform.OS === 'web' ? 10 : 12,
                        effectiveBottomInset + (Platform.OS === 'android' && effectiveBottomInset > 0 ? 6 : 0)
                      ),
                    },
                  ]}
                >
                  {!readOnly && (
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
                    <PlusIcon color={palette.sheetTabActiveText} size={16} />
                  </TouchableOpacity>
                  )}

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
                    <ListIcon color={palette.sheetTabActiveText} size={16} />
                  </TouchableOpacity>

                  <ScrollView
                    horizontal
                    keyboardShouldPersistTaps="handled"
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
                          onPress={() => {
                            if (isActive) {
                              setMenuSheetId(sheet.id);
                              setPopoverAnchor(null);
                              setShowSheetColorPicker(false);
                              setActivePopover(activePopover === 'sheetMenu' ? 'none' : 'sheetMenu');
                              return;
                            }
                            handleSwitchSheet(sheet.id);
                          }}
                          onLongPress={() => {
                            sheetLongPressAtRef.current = Date.now();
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
                          {...(Platform.OS === 'web'
                            ? ({
                                onMouseDown: (e: any) => {
                                  if (e?.button === 2) {
                                    e?.preventDefault?.();
                                    const rect = e?.currentTarget?.getBoundingClientRect?.();
                                    setPopoverAnchor(
                                      rect
                                        ? { x: rect.left, y: rect.top - 4, placement: 'above' }
                                        : { x: e?.clientX ?? 120, y: e?.clientY ?? 640, placement: 'above' },
                                    );
                                    setMenuSheetId(sheet.id);
                                    setShowSheetColorPicker(false);
                                    setActivePopover('sheetMenu');
                                  }
                                },
                              } as any)
                            : {})}
                        >
                          <TableIcon color={tabDotColor} size={13} />
                          {collaboratorsBySheet[sheet.id] &&
                            collaboratorsBySheet[sheet.id].length > 0 && (
                              <View
                                style={{
                                  width: 7,
                                  height: 7,
                                  borderRadius: 4,
                                  backgroundColor:
                                    collaboratorsBySheet[sheet.id][0].user.color || '#ec4899',
                                  marginRight: 4,
                                }}
                              />
                            )}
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
                              <ChevronDownIcon color={palette.sheetTabActiveText} size={11} />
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
                  {!readOnly && (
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
                    <PlusIcon color={palette.sheetTabActiveText} size={16} />
                  </TouchableOpacity>
                  )}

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
                    <ListIcon color={palette.sheetTabActiveText} size={16} />
                  </TouchableOpacity>

                  <ScrollView
                    horizontal
                    keyboardShouldPersistTaps="handled"
                    showsHorizontalScrollIndicator={false}
                    contentContainerStyle={styles.sheetTabsScroll}
                  >
                    {sheets.map((sheet) => {
                      const isActive = sheet.id === activeSheet.id;
                      const tabDotColor =
                        sheet.tabColor || (isActive ? palette.emeraldAccent : palette.mutedText);
                      const openSheetMenuFromEvent = (e: any) => {
                        const rect = e?.currentTarget?.getBoundingClientRect?.();
                        setPopoverAnchor(
                          rect
                            ? { x: rect.left, y: rect.top - 4, placement: 'above' }
                            : { x: e?.clientX ?? 120, y: e?.clientY ?? 640, placement: 'above' }
                        );
                        setMenuSheetId(sheet.id);
                        setShowSheetColorPicker(false);
                        setActivePopover('sheetMenu');
                      };
                      // NOTE: TouchableOpacity drops onContextMenu on web (its press
                      // responder overrides it), so right-click is handled via onMouseDown.
                      const webTabProps: any =
                        Platform.OS === 'web'
                          ? {
                              onContextMenu: (e: any) => {
                                e?.preventDefault?.();
                                e?.stopPropagation?.();
                                openSheetMenuFromEvent(e);
                              },
                              onMouseDown: (e: any) => {
                                if (e?.button === 2) {
                                  e?.preventDefault?.();
                                  openSheetMenuFromEvent(e);
                                }
                              },
                            }
                          : {};
                      return (
                        <TouchableOpacity
                          key={sheet.id}
                          onPress={() => handleSwitchSheet(sheet.id)}
                          onLongPress={() => {
                            sheetLongPressAtRef.current = Date.now();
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
                          <TableIcon color={tabDotColor} size={13} />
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
                              <ChevronDownIcon color={palette.sheetTabActiveText} size={11} />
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

                  {!readOnly ? (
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
                  ) : (
                    <Text style={[styles.adderLabel, { color: palette.mutedText }]}>
                      Read-only · {currentRows}×{currentCols}
                    </Text>
                  )}
                </View>
              </>
            )}
          </View>
        )}

        {/* Popovers / Anchored Dropdowns (Keyboard-navigable & Scrollable).
            Tool dropdowns (tool*) render their own anchored layer below and
            intentionally skip this Modal shell so it cannot block their clicks. */}
        {activePopover !== 'none' &&
          !activePopover.startsWith('tool') &&
          (() => {
            const closePopover = () => {
              // Ignore the compatibility click that follows a tab long-press
              // release on mobile web (it lands on this backdrop and would dismiss instantly).
              if (
                Platform.OS === 'web' &&
                (Date.now() - sheetLongPressAtRef.current < 800 ||
                  (menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800))
              )
                return;
              setShowSheetColorPicker(false);
              setImportOpenMenu('none');
              setStagedImportFile(null);
              setActivePopover('none');
              restoreEditFocusIfPending();
              focusGridContainer();
            };

            const isBottomDocked = activePopover === 'sheetMenu' || activePopover === 'sheetList';
            const isWebAnchored =
              Platform.OS === 'web' &&
              popoverAnchor !== null &&
              activePopover !== 'csvModal' &&
              activePopover !== 'importModal' &&
              activePopover !== 'colStats' &&
              activePopover !== 'resizeModal';

            const winW =
              Platform.OS === 'web' ? (globalThis as any).window?.innerWidth || 1000 : windowWidth;
            const winH =
              Platform.OS === 'web' ? (globalThis as any).window?.innerHeight || 720 : windowHeight;

            const isGroupMenu =
              activePopover === 'formatMenu' ||
              activePopover === 'insertMenu' ||
              activePopover === 'dataMenu' ||
              activePopover === 'utilsMenu';
            const estCardW =
              activePopover === 'borders'
                ? 304
                : activePopover === 'textColor' || activePopover === 'fillColor'
                  ? 284
                  : activePopover === 'exportMenu'
                    ? 258
                    : isGroupMenu
                      ? 282
                      : activePopover === 'sheetList'
                        ? 236
                        : activePopover === 'sheetMenu'
                          ? 216
                          : 184;

            const estCardH =
              activePopover === 'borders' || activePopover === 'textColor' || activePopover === 'fillColor'
                ? 300
                : activePopover === 'exportMenu'
                  ? 360
                  : isGroupMenu
                    ? 340
                    : 260;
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
                      top: Math.max(8, Math.min(winH - estCardH - 12, popoverAnchor.y)),
                    }
                : null;

            return (
              <Modal
                transparent
                animationType="fade"
                visible={true}
                onRequestClose={closePopover}
              >
                <KeyboardAvoidingView
                  behavior={Platform.OS === 'ios' ? 'padding' : undefined}
                  style={{ flex: 1 }}
                >
                <Pressable
                  style={[
                    isWebAnchored ? styles.contextBackdrop : styles.modalBackdrop,
                    !isWebAnchored &&
                      isBottomDocked && {
                        justifyContent: 'flex-end',
                        paddingBottom: (isCompact ? 104 : 68) + effectiveBottomInset,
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
                            keyboardShouldPersistTaps="handled"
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
                              disabled={readOnly}
                              onPress={() => {
                                setActivePopover('none');
                                if (!readOnly && menuSheetId) {
                                  handleClearSheetById(menuSheetId);
                                }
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
                                {showSheetColorPicker ? (
                                  <ChevronDownIcon color={palette.mutedText} size={12} />
                                ) : (
                                  <ChevronRightIcon color={palette.mutedText} size={12} />
                                )}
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
                        activePopover === 'importModal' && styles.importDialogCard,
                        webFixedCardStyle,
                        Platform.OS === 'web' &&
                          ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                      ]}
                      onPress={(e) => {
                        e.stopPropagation();
                        if (activePopover === 'importModal' && importOpenMenu !== 'none') {
                          setImportOpenMenu('none');
                        }
                      }}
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
                                keyboardShouldPersistTaps="handled"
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
                                      <View style={{ width: 16, alignItems: 'center' }}>
                                        {isActive ? (
                                          <CheckIcon
                                            color={
                                              isFocused
                                                ? palette.toolbarActiveText
                                                : resolvedAccent
                                            }
                                            size={13}
                                          />
                                        ) : null}
                                      </View>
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
                          const curColor =
                            propKey === 'textColor'
                              ? activeFormat.textColor || stickyTextColor
                              : activeFormat.bgColor;
                          const selectColorSwatch = (hex: string) => {
                            if (activePopover === 'textColor') {
                              const defBg = darkMode ? '#18181b' : '#ffffff';
                              updateStickyTextColor(
                                hex.toLowerCase() === defBg.toLowerCase() ? null : hex
                              );
                            }
                            applyFormatToSelection((f) => ({ ...f, [propKey]: hex }));
                            setActivePopover('none');
                            restoreEditFocusIfPending();
                            focusGridContainer();
                          };
                          const resetAction = () => {
                            if (activePopover === 'textColor') {
                              updateStickyTextColor(null);
                            }
                            applyFormatToSelection((f) => ({ ...f, [propKey]: undefined }));
                            setActivePopover('none');
                            restoreEditFocusIfPending();
                            focusGridContainer();
                          };
                          menuControllerRef.current = {
                            cols: 8,
                            actions: [
                              ...PALETTE_COLORS.map((hex) => () => selectColorSwatch(hex)),
                              resetAction,
                            ],
                            close: closePopover,
                          };
                          const resetIdx = PALETTE_COLORS.length;
                          const colorBoxW = isCompact ? Math.min(284, winW - 44) : 256;
                          return (
                            <View style={{ width: colorBoxW }}>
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
                                keyboardShouldPersistTaps="handled"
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
                                <View style={[styles.paletteGrid, isCompact && { gap: 7 }]}>
                                  {PALETTE_COLORS.map((hex, idx) => {
                                    const isFocused = menuFocusIdx === idx;
                                    const isActiveSwatch = Boolean(
                                      curColor && curColor.toLowerCase() === hex.toLowerCase()
                                    );
                                    return (
                                      <TouchableOpacity
                                        key={hex}
                                        onPress={() => selectColorSwatch(hex)}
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
                                          isCompact && { width: 28, height: 28, borderRadius: 6 },
                                          {
                                            backgroundColor: hex,
                                            borderColor:
                                              isFocused || isActiveSwatch
                                                ? resolvedAccent
                                                : palette.border,
                                            borderWidth: isFocused || isActiveSwatch ? 2.5 : 0.5,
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
                                keyboardShouldPersistTaps="handled"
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
                                        <TableIcon
                                          color={
                                            s.tabColor ||
                                            (isCurrent ? palette.emeraldAccent : palette.mutedText)
                                          }
                                          size={13}
                                        />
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
                                        <CheckIcon
                                          color={
                                            isFocused ? palette.toolbarActiveText : resolvedAccent
                                          }
                                          size={13}
                                        />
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
                            restoreEditFocusIfPending();
                            focusGridContainer();
                          };
                          menuControllerRef.current = {
                            cols: 5,
                            actions: [
                              ...BORDER_PRESETS.map((p) => () => {
                                applyBorderToSelection(p.type);
                                setActivePopover('none');
                                restoreEditFocusIfPending();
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
                            <View style={{ width: Math.min(276, winW - 56) }}>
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
                                keyboardShouldPersistTaps="handled"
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
                                          restoreEditFocusIfPending();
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

                      {(activePopover === 'formatMenu' ||
                        activePopover === 'insertMenu' ||
                        activePopover === 'dataMenu' ||
                        activePopover === 'utilsMenu') &&
                        (() => {
                          const group = toolbarGroups.find((g) => g.key === activePopover);
                          if (!group) return null;
                          menuControllerRef.current = {
                            cols: 1,
                            actions: group.tools.map((tool) => () => runToolbarMenuTool(tool)),
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: Math.min(250, winW - 56) }}>
                              <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                {group.label}
                              </Text>
                              <ScrollView
                                ref={menuScrollRef}
                                keyboardShouldPersistTaps="handled"
                                style={{ maxHeight: Math.min(320, winH - 120) }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                                {...(Platform.OS === 'web'
                                  ? ({ onMouseLeave: () => setMenuFocusIdx(-1) } as any)
                                  : {})}
                              >
                                {group.tools.map((tool, idx) => {
                                  const isFocused = menuFocusIdx === idx;
                                  return (
                                    <View
                                      key={tool.label}
                                      onLayout={(e) => {
                                        menuItemPosRef.current[idx] = {
                                          y: e.nativeEvent.layout.y,
                                          h: e.nativeEvent.layout.height,
                                        };
                                      }}
                                    >
                                      <TouchableOpacity
                                        disabled={tool.disabled}
                                        onPress={() => runToolbarMenuTool(tool)}
                                        {...(Platform.OS === 'web'
                                          ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                          : {})}
                                        style={[
                                          styles.contextMenuItem,
                                          isCompact && { minHeight: 44 },
                                          isFocused && {
                                            backgroundColor: palette.toolbarActiveBg,
                                          },
                                          tool.disabled && { opacity: 0.45 },
                                        ]}
                                        activeOpacity={0.65}
                                      >
                                        <View style={styles.contextMenuLeft}>
                                          <View style={{ width: 22, alignItems: 'center' }}>
                                            {tool.node}
                                          </View>
                                          <Text
                                            style={[
                                              styles.contextMenuLabel,
                                              {
                                                color: tool.disabled
                                                  ? palette.mutedText
                                                  : isFocused
                                                    ? palette.toolbarActiveText
                                                    : palette.cellText,
                                              },
                                            ]}
                                          >
                                            {tool.label}
                                          </Text>
                                        </View>
                                        {tool.active ? (
                                          <CheckIcon
                                            color={
                                              isFocused
                                                ? palette.toolbarActiveText
                                                : resolvedAccent
                                            }
                                            size={14}
                                          />
                                        ) : Platform.OS === 'web' && tool.shortcut ? (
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
                                            {tool.shortcut}
                                          </Text>
                                        ) : null}
                                      </TouchableOpacity>
                                    </View>
                                  );
                                })}
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {activePopover === 'exportMenu' &&
                        (() => {
                          const options: Array<{
                            key: string;
                            title: string;
                            sub: string;
                            dividerBefore?: boolean;
                            onRun: () => void;
                          }> = [
                            {
                              key: 'xlsx',
                              title: 'Excel Workbook (.xlsx)',
                              sub: 'SheetJS · All sheets & formulas',
                              onRun: () => handleExportFormat('xlsx', false),
                            },
                            {
                              key: 'pdf',
                              title: 'PDF Document (.pdf)',
                              sub: 'Printable multi-page ledger table',
                              onRun: () => handleExportFormat('pdf', false),
                            },
                            {
                              key: 'csv',
                              title: 'CSV (.csv)',
                              sub: 'RFC 4180 · Excel / Google Sheets',
                              onRun: () => handleExportFormat('csv', false),
                            },
                            {
                              key: 'csv-formulas',
                              title: 'CSV with Formulas (.csv)',
                              sub: 'Preserves =SUM(...) formulas',
                              onRun: () => handleExportFormat('csv-formulas', false),
                            },
                            {
                              key: 'tsv',
                              title: 'TSV (.tsv)',
                              sub: 'Tab-separated clipboard & database',
                              onRun: () => handleExportFormat('tsv', false),
                            },
                            {
                              key: 'excel-xml',
                              title: 'Excel XML (.xls)',
                              sub: 'SpreadsheetML with cell styles',
                              onRun: () => handleExportFormat('excel-xml', false),
                            },
                            {
                              key: 'json',
                              title: 'JSON Workbook (.json)',
                              sub: 'Lossless full multi-sheet state',
                              onRun: () => handleExportFormat('json', false),
                            },
                            {
                              key: 'preview-csv',
                              title: 'Preview / Copy CSV',
                              sub: 'Inspect or copy CSV text',
                              dividerBefore: true,
                              onRun: () => handleExportFormat('csv', true),
                            },
                            {
                              key: 'preview-json',
                              title: 'Preview / Copy JSON',
                              sub: 'Inspect or copy workbook JSON',
                              onRun: () => handleExportFormat('json', true),
                            },
                          ];

                          menuControllerRef.current = {
                            cols: 1,
                            actions: options.map((o) => o.onRun),
                            close: closePopover,
                          };

                          return (
                            <View style={{ width: Math.min(244, winW - 56) }}>
                              <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                Export Data
                              </Text>
                              <ScrollView
                                ref={menuScrollRef}
                                keyboardShouldPersistTaps="handled"
                                style={{ maxHeight: Math.min(340, winH - 110) }}
                                onLayout={(e) => {
                                  menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                }}
                                onScroll={(e) => {
                                  menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                }}
                                scrollEventThrottle={16}
                                showsVerticalScrollIndicator={true}
                                {...(Platform.OS === 'web'
                                  ? ({ onMouseLeave: () => setMenuFocusIdx(-1) } as any)
                                  : {})}
                              >
                                {options.map((opt, idx) => {
                                  const isFocused = menuFocusIdx === idx;
                                  return (
                                    <View
                                      key={opt.key}
                                      onLayout={(e) => {
                                        menuItemPosRef.current[idx] = {
                                          y: e.nativeEvent.layout.y,
                                          h: e.nativeEvent.layout.height,
                                        };
                                      }}
                                    >
                                      {opt.dividerBefore && (
                                        <View
                                          style={[
                                            styles.exportDivider,
                                            { backgroundColor: palette.border },
                                          ]}
                                        />
                                      )}
                                      <TouchableOpacity
                                        onPress={opt.onRun}
                                        {...(Platform.OS === 'web'
                                          ? ({ onMouseEnter: () => setMenuFocusIdx(idx) } as any)
                                          : {})}
                                        style={[
                                          styles.exportOptionRow,
                                          isFocused && {
                                            backgroundColor: palette.toolbarActiveBg,
                                          },
                                          Platform.OS === 'web' &&
                                            ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                                        ]}
                                      >
                                        <Text
                                          style={[
                                            styles.exportOptionTitle,
                                            {
                                              color: isFocused
                                                ? palette.toolbarActiveText
                                                : palette.cellText,
                                            },
                                          ]}
                                        >
                                          {opt.title}
                                        </Text>
                                        <Text
                                          style={[
                                            styles.exportOptionSub,
                                            { color: palette.mutedText },
                                          ]}
                                        >
                                          {opt.sub}
                                        </Text>
                                      </TouchableOpacity>
                                    </View>
                                  );
                                })}
                              </ScrollView>
                            </View>
                          );
                        })()}

                      {activePopover === 'importModal' &&
                        (() => {
                          const modalW = Math.min(440, winW - 64);
                          const isNativeMobile = Platform.OS !== 'web';
                          const isDelimited = stagedImportFile?.isDelimited ?? false;
                          const isWorkbookOrRich =
                            stagedImportFile !== null &&
                            !isDelimited &&
                            stagedImportFile.detectedFormat !== 'aoa';

                          const locationOptions: Array<{
                            key: ImportTargetMode;
                            label: string;
                            desc: string;
                            disabled?: boolean;
                          }> = [
                            {
                              key: 'create-new',
                              label: 'Create new spreadsheet',
                              desc: 'Start fresh and clear undo history.',
                            },
                            {
                              key: 'new-sheet',
                              label: 'Insert new sheet(s)',
                              desc: 'Add imported data as new tab(s) here.',
                            },
                            {
                              key: 'replace-workbook',
                              label: 'Replace spreadsheet',
                              desc: 'Overwrite all existing tabs with this file.',
                            },
                            {
                              key: 'replace-sheet',
                              label: 'Replace current sheet',
                              desc: 'Clear active tab and load starting at A1.',
                              disabled: isWorkbookOrRich,
                            },
                            {
                              key: 'append-sheet',
                              label: 'Append to current sheet',
                              desc: 'Add imported rows below existing rows.',
                              disabled: isWorkbookOrRich,
                            },
                            {
                              key: 'at-selection',
                              label: 'Replace data at selected cell',
                              desc: `Insert cells starting at ${selectedCell}.`,
                              disabled: isWorkbookOrRich,
                            },
                          ];

                          const separatorOptions: Array<{
                            key: SeparatorMode;
                            label: string;
                            desc: string;
                          }> = [
                            {
                              key: 'auto',
                              label: 'Detect automatically',
                              desc: 'Detects comma, tab, semicolon, or pipe.',
                            },
                            {
                              key: 'tab',
                              label: 'Tab',
                              desc: 'Splits columns at tab characters (\\t).',
                            },
                            {
                              key: 'comma',
                              label: 'Comma',
                              desc: 'Standard comma-separated values (,).',
                            },
                            {
                              key: 'semicolon',
                              label: 'Semicolon',
                              desc: 'European semicolon-separated values (;).',
                            },
                            {
                              key: 'custom',
                              label: 'Custom',
                              desc: 'Use your own separator character.',
                            },
                          ];

                          const selectedLocObj =
                            locationOptions.find((o) => o.key === importTargetMode) ||
                            locationOptions[2];
                          const selectedSepObj =
                            separatorOptions.find((o) => o.key === importSeparatorMode) ||
                            separatorOptions[0];

                          const locationNavIndexByKey: Record<string, number> = {};
                          const locationActions: Array<() => void> = [];
                          locationOptions.forEach((opt) => {
                            if (!opt.disabled) {
                              locationNavIndexByKey[opt.key] = locationActions.length;
                              locationActions.push(() => {
                                setImportTargetMode(opt.key);
                                setImportOpenMenu('none');
                              });
                            }
                          });

                          const separatorActions: Array<() => void> = separatorOptions.map(
                            (opt) => () => {
                              setImportSeparatorMode(opt.key);
                              setImportOpenMenu('none');
                            }
                          );

                          menuControllerRef.current = {
                            cols: 1,
                            actions:
                              importOpenMenu === 'location'
                                ? locationActions
                                : importOpenMenu === 'separator'
                                  ? separatorActions
                                  : [],
                            close:
                              importOpenMenu !== 'none'
                                ? () => setImportOpenMenu('none')
                                : closePopover,
                          };

                          const formatShortDesc = !stagedImportFile
                            ? 'Select a file from your device to configure import options.'
                            : isDelimited
                              ? `Text table (${stagedImportFile.rowCount} rows × ${stagedImportFile.colCount} cols) — Choose where to place data and how columns are separated.`
                              : stagedImportFile.detectedFormat === 'html'
                                ? `HTML table (${stagedImportFile.sheetCount} table${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Imports structured web tables cleanly into sheets.`
                                : stagedImportFile.detectedFormat === 'json' ||
                                    stagedImportFile.detectedFormat === 'aoa'
                                  ? `JSON data (${stagedImportFile.sheetCount} sheet${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Restores sheets, records, and cell formats.`
                                  : `Workbook (${stagedImportFile.sheetCount} sheet${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Imports multi-sheet tabs, formulas, and formats.`;

                          return (
                            <ScrollView
                              nestedScrollEnabled={true}
                              keyboardShouldPersistTaps="handled"
                              showsVerticalScrollIndicator={isNativeMobile}
                              style={
                                isNativeMobile
                                  ? { width: modalW, maxHeight: Math.min(540, winH - 96) }
                                  : { width: modalW, overflow: 'visible' }
                              }
                              contentContainerStyle={{ overflow: 'visible' }}
                            >
                              {/* Header */}
                              <View style={styles.gsModalHeader}>
                                <Text style={[styles.gsModalTitle, { color: palette.cellText }]}>
                                  Import file
                                </Text>
                                <TouchableOpacity
                                  onPress={closePopover}
                                  hitSlop={{ top: 10, bottom: 10, left: 10, right: 10 }}
                                >
                                  <CloseIcon color={palette.mutedText} size={17} />
                                </TouchableOpacity>
                              </View>

                              {/* File Name + Short Format Summary */}
                              {stagedImportFile ? (
                                <View style={{ marginBottom: 14 }}>
                                  <Text style={[styles.gsFieldLabel, { color: palette.mutedText }]}>
                                    File
                                  </Text>
                                  <Text
                                    numberOfLines={1}
                                    style={[styles.gsFileName, { color: palette.cellText }]}
                                  >
                                    {stagedImportFile.name}
                                  </Text>
                                  <Text style={[styles.gsShortDesc, { color: palette.mutedText }]}>
                                    {formatShortDesc}
                                  </Text>
                                </View>
                              ) : null}

                              {/* Dropdown Controls Row (Anchored overlay on Web, clip-free inline flow on Mobile) */}
                              {stagedImportFile && (
                                <View
                                  style={[
                                    styles.gsDropdownRow,
                                    {
                                      flexDirection: isCompact ? 'column' : 'row',
                                      zIndex: importOpenMenu !== 'none' ? 80 : 5,
                                    },
                                  ]}
                                >
                                  {/* Column 1: Import location */}
                                  <View
                                    style={[
                                      isCompact ? { width: '100%' } : { flex: 1 },
                                      {
                                        position: 'relative',
                                        zIndex: importOpenMenu === 'location' ? 90 : 10,
                                      },
                                    ]}
                                  >
                                    <Text style={[styles.gsFieldLabel, { color: palette.mutedText }]}>
                                      Import location
                                    </Text>
                                    <TouchableOpacity
                                      activeOpacity={0.8}
                                      onPress={(e: any) => {
                                        e?.stopPropagation?.();
                                        setImportOpenMenu((prev) =>
                                          prev === 'location' ? 'none' : 'location'
                                        );
                                      }}
                                      {...(Platform.OS === 'web'
                                        ? ({
                                            onKeyDown: (ev: any) => {
                                              if (
                                                ev.key === 'ArrowDown' ||
                                                ev.key === 'Enter' ||
                                                ev.key === ' '
                                              ) {
                                                ev.preventDefault();
                                                ev.stopPropagation();
                                                setImportOpenMenu('location');
                                                if (ev.key === 'ArrowDown') {
                                                  requestAnimationFrame(() => setMenuFocusIdx(0));
                                                }
                                              }
                                            },
                                          } as any)
                                        : {})}
                                      style={[
                                        styles.gsSelectTrigger,
                                        {
                                          backgroundColor: palette.inputBg,
                                          borderColor:
                                            importOpenMenu === 'location'
                                              ? resolvedAccent
                                              : palette.border,
                                        },
                                        Platform.OS === 'web' &&
                                          ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                                      ]}
                                    >
                                      <Text
                                        numberOfLines={1}
                                        style={[styles.gsSelectTriggerText, { color: palette.cellText }]}
                                      >
                                        {selectedLocObj.label}
                                      </Text>
                                      <View style={{ marginLeft: 6 }}>
                                        <ChevronDownIcon color={palette.mutedText} size={12} />
                                      </View>
                                    </TouchableOpacity>
                                    <Text style={[styles.gsHelperMini, { color: palette.mutedText }]}>
                                      {selectedLocObj.desc}
                                    </Text>

                                    {importOpenMenu === 'location' && (
                                      <View
                                        style={[
                                          styles.gsDropdownMenu,
                                          isNativeMobile && {
                                            position: 'relative',
                                            top: 0,
                                            marginTop: 6,
                                            width: '100%',
                                            elevation: 4,
                                          },
                                          {
                                            backgroundColor: palette.popoverBg,
                                            borderColor: palette.border,
                                            minWidth: isNativeMobile ? undefined : Math.min(270, modalW),
                                          },
                                        ]}
                                      >
                                        <ScrollView
                                          ref={menuScrollRef}
                                          nestedScrollEnabled={true}
                                          keyboardShouldPersistTaps="handled"
                                          style={{ maxHeight: 240 }}
                                          onLayout={(e) => {
                                            menuScrollViewportHRef.current =
                                              e.nativeEvent.layout.height;
                                          }}
                                          onScroll={(e) => {
                                            menuScrollOffsetRef.current =
                                              e.nativeEvent.contentOffset.y;
                                          }}
                                          scrollEventThrottle={16}
                                          showsVerticalScrollIndicator={true}
                                          {...(Platform.OS === 'web'
                                            ? ({ onMouseLeave: () => setMenuFocusIdx(-1) } as any)
                                            : {})}
                                        >
                                          {locationOptions.map((opt) => {
                                            const active = importTargetMode === opt.key;
                                            const navIdx = locationNavIndexByKey[opt.key];
                                            const isFocused =
                                              navIdx !== undefined && menuFocusIdx === navIdx;
                                            return (
                                              <TouchableOpacity
                                                key={opt.key}
                                                disabled={opt.disabled}
                                                onPress={(e: any) => {
                                                  e?.stopPropagation?.();
                                                  setImportTargetMode(opt.key);
                                                  setImportOpenMenu('none');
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
                                                  ? ({
                                                      onMouseEnter: () => setMenuFocusIdx(navIdx),
                                                    } as any)
                                                  : {})}
                                                style={[
                                                  styles.gsDropdownItem,
                                                  isFocused && {
                                                    backgroundColor: palette.toolbarActiveBg,
                                                  },
                                                  opt.disabled && { opacity: 0.42 },
                                                  Platform.OS === 'web' &&
                                                    ({
                                                      outlineStyle: 'none',
                                                      outlineWidth: 0,
                                                    } as any),
                                                ]}
                                              >
                                                <View
                                                  style={{
                                                    flexDirection: 'row',
                                                    alignItems: 'center',
                                                    justifyContent: 'space-between',
                                                  }}
                                                >
                                                  <Text
                                                    style={[
                                                      styles.gsDropdownItemTitle,
                                                      {
                                                        color: isFocused
                                                          ? palette.toolbarActiveText
                                                          : palette.cellText,
                                                        fontWeight: active ? '700' : '600',
                                                      },
                                                    ]}
                                                  >
                                                    {opt.label}
                                                  </Text>
                                                  {active && !opt.disabled ? (
                                                    <View style={{ marginLeft: 8 }}>
                                                      <CheckIcon
                                                        color={
                                                          isFocused
                                                            ? palette.toolbarActiveText
                                                            : resolvedAccent
                                                        }
                                                        size={13}
                                                      />
                                                    </View>
                                                  ) : null}
                                                </View>
                                                <Text
                                                  style={[
                                                    styles.gsDropdownItemDesc,
                                                    { color: palette.mutedText },
                                                  ]}
                                                >
                                                  {opt.disabled
                                                    ? 'Available for single-sheet CSV, TSV, or TXT files.'
                                                    : opt.desc}
                                                </Text>
                                              </TouchableOpacity>
                                            );
                                          })}
                                        </ScrollView>
                                      </View>
                                    )}
                                  </View>

                                  {/* Column 2: Separator type (Shown ONLY for CSV / TSV / TXT) */}
                                  {isDelimited && (
                                    <View
                                      style={[
                                        isCompact ? { width: '100%' } : { flex: 1 },
                                        {
                                          position: 'relative',
                                          zIndex: importOpenMenu === 'separator' ? 90 : 10,
                                        },
                                      ]}
                                    >
                                      <Text style={[styles.gsFieldLabel, { color: palette.mutedText }]}>
                                        Separator type
                                      </Text>
                                      <TouchableOpacity
                                        activeOpacity={0.8}
                                        onPress={(e: any) => {
                                          e?.stopPropagation?.();
                                          setImportOpenMenu((prev) =>
                                            prev === 'separator' ? 'none' : 'separator'
                                          );
                                        }}
                                        {...(Platform.OS === 'web'
                                          ? ({
                                              onKeyDown: (ev: any) => {
                                                if (
                                                  ev.key === 'ArrowDown' ||
                                                  ev.key === 'Enter' ||
                                                  ev.key === ' '
                                                ) {
                                                  ev.preventDefault();
                                                  ev.stopPropagation();
                                                  setImportOpenMenu('separator');
                                                  if (ev.key === 'ArrowDown') {
                                                    requestAnimationFrame(() => setMenuFocusIdx(0));
                                                  }
                                                }
                                              },
                                            } as any)
                                          : {})}
                                        style={[
                                          styles.gsSelectTrigger,
                                          {
                                            backgroundColor: palette.inputBg,
                                            borderColor:
                                              importOpenMenu === 'separator'
                                                ? resolvedAccent
                                                : palette.border,
                                          },
                                          Platform.OS === 'web' &&
                                            ({ outlineStyle: 'none', outlineWidth: 0 } as any),
                                        ]}
                                      >
                                        <Text
                                          numberOfLines={1}
                                          style={[
                                            styles.gsSelectTriggerText,
                                            { color: palette.cellText },
                                          ]}
                                        >
                                          {selectedSepObj.label}
                                        </Text>
                                        <View style={{ marginLeft: 6 }}>
                                          <ChevronDownIcon color={palette.mutedText} size={12} />
                                        </View>
                                      </TouchableOpacity>
                                      <Text style={[styles.gsHelperMini, { color: palette.mutedText }]}>
                                        {selectedSepObj.desc}
                                      </Text>

                                      {importOpenMenu === 'separator' && (
                                        <View
                                          style={[
                                            styles.gsDropdownMenu,
                                            isNativeMobile && {
                                              position: 'relative',
                                              top: 0,
                                              marginTop: 6,
                                              width: '100%',
                                              elevation: 4,
                                            },
                                            {
                                              backgroundColor: palette.popoverBg,
                                              borderColor: palette.border,
                                              minWidth: isNativeMobile ? undefined : Math.min(230, modalW),
                                            },
                                          ]}
                                        >
                                          <ScrollView
                                            ref={menuScrollRef}
                                            nestedScrollEnabled={true}
                                            keyboardShouldPersistTaps="handled"
                                            style={{ maxHeight: 240 }}
                                            onLayout={(e) => {
                                              menuScrollViewportHRef.current =
                                                e.nativeEvent.layout.height;
                                            }}
                                            onScroll={(e) => {
                                              menuScrollOffsetRef.current =
                                                e.nativeEvent.contentOffset.y;
                                            }}
                                            scrollEventThrottle={16}
                                            showsVerticalScrollIndicator={true}
                                            {...(Platform.OS === 'web'
                                              ? ({ onMouseLeave: () => setMenuFocusIdx(-1) } as any)
                                              : {})}
                                          >
                                            {separatorOptions.map((opt, idx) => {
                                              const active = importSeparatorMode === opt.key;
                                              const isFocused = menuFocusIdx === idx;
                                              return (
                                                <TouchableOpacity
                                                  key={opt.key}
                                                  onPress={(e: any) => {
                                                    e?.stopPropagation?.();
                                                    setImportSeparatorMode(opt.key);
                                                    setImportOpenMenu('none');
                                                  }}
                                                  onLayout={(e) => {
                                                    menuItemPosRef.current[idx] = {
                                                      y: e.nativeEvent.layout.y,
                                                      h: e.nativeEvent.layout.height,
                                                    };
                                                  }}
                                                  {...(Platform.OS === 'web'
                                                    ? ({
                                                        onMouseEnter: () => setMenuFocusIdx(idx),
                                                      } as any)
                                                    : {})}
                                                  style={[
                                                    styles.gsDropdownItem,
                                                    isFocused && {
                                                      backgroundColor: palette.toolbarActiveBg,
                                                    },
                                                    Platform.OS === 'web' &&
                                                      ({
                                                        outlineStyle: 'none',
                                                        outlineWidth: 0,
                                                      } as any),
                                                  ]}
                                                >
                                                  <View
                                                    style={{
                                                      flexDirection: 'row',
                                                      alignItems: 'center',
                                                      justifyContent: 'space-between',
                                                    }}
                                                  >
                                                    <Text
                                                      style={[
                                                        styles.gsDropdownItemTitle,
                                                        {
                                                          color: isFocused
                                                            ? palette.toolbarActiveText
                                                            : palette.cellText,
                                                          fontWeight: active ? '700' : '600',
                                                        },
                                                      ]}
                                                    >
                                                      {opt.label}
                                                    </Text>
                                                    {active ? (
                                                      <View style={{ marginLeft: 8 }}>
                                                        <CheckIcon
                                                          color={
                                                            isFocused
                                                              ? palette.toolbarActiveText
                                                              : resolvedAccent
                                                          }
                                                          size={13}
                                                        />
                                                      </View>
                                                    ) : null}
                                                  </View>
                                                  <Text
                                                    style={[
                                                      styles.gsDropdownItemDesc,
                                                      { color: palette.mutedText },
                                                    ]}
                                                  >
                                                    {opt.desc}
                                                  </Text>
                                                </TouchableOpacity>
                                              );
                                            })}
                                          </ScrollView>
                                        </View>
                                      )}
                                    </View>
                                  )}
                                </View>
                              )}

                              {/* Custom Separator Input (only when Delimited + Custom) */}
                              {stagedImportFile && isDelimited && importSeparatorMode === 'custom' && (
                                <View style={{ marginBottom: 12, zIndex: 1 }}>
                                  <Text style={[styles.gsFieldLabel, { color: palette.mutedText }]}>
                                    Custom separator character
                                  </Text>
                                  <TextInput
                                    value={importCustomSeparator}
                                    onChangeText={setImportCustomSeparator}
                                    placeholder="e.g. | or ~"
                                    placeholderTextColor={palette.mutedText}
                                    maxLength={4}
                                    style={[
                                      styles.renameInput, isCompact && { fontSize: 16 },
                                      {
                                        marginBottom: 0,
                                        width: 140,
                                        backgroundColor: palette.inputBg,
                                        borderColor: palette.border,
                                        color: palette.cellText,
                                      },
                                    ]}
                                  />
                                </View>
                              )}

                              {/* Checkbox: Convert text to numbers, dates, and formulas (Delimited only) */}
                              {stagedImportFile && isDelimited && (
                                <TouchableOpacity
                                  activeOpacity={0.75}
                                  onPress={() => setImportConvertText((v) => !v)}
                                  style={[styles.gsCheckboxRow, { zIndex: 1 }]}
                                >
                                  <View
                                    style={[
                                      styles.gsCheckboxBox,
                                      {
                                        backgroundColor: importConvertText
                                          ? '#15803d'
                                          : 'transparent',
                                        borderColor: importConvertText
                                          ? '#15803d'
                                          : palette.border,
                                      },
                                    ]}
                                  >
                                    {importConvertText ? (
                                      <CheckIcon color="#ffffff" size={12} />
                                    ) : null}
                                  </View>
                                  <View style={{ flex: 1 }}>
                                    <Text style={[styles.gsCheckboxLabel, { color: palette.cellText }]}>
                                      Convert text to numbers, dates, and formulas
                                    </Text>
                                    <Text style={[styles.gsHelperMini, { color: palette.mutedText, marginTop: 2 }]}>
                                      Parses numeric values, currencies, percents, and =formulas automatically.
                                    </Text>
                                  </View>
                                </TouchableOpacity>
                              )}

                              {importError ? (
                                <Text
                                  style={{
                                    color: palette.errorText,
                                    fontSize: 12,
                                    fontWeight: '600',
                                    marginTop: 6,
                                  }}
                                >
                                  {importError}
                                </Text>
                              ) : null}

                                {/* Footer Action Row matching Google Sheets */}
                              <View style={[styles.gsModalFooter, { zIndex: 1 }]}>
                                {stagedImportFile ? (
                                  <TouchableOpacity
                                    onPress={handleConfirmStagedImport}
                                    style={[
                                      styles.gsImportPrimaryBtn,
                                      { backgroundColor: darkMode ? '#16a34a' : '#137333' },
                                    ]}
                                  >
                                    <Text style={styles.gsImportPrimaryText}>
                                      Import data
                                    </Text>
                                  </TouchableOpacity>
                                ) : importError && Platform.OS !== 'web' && onPickImportFile ? (
                                  <TouchableOpacity
                                    onPress={handleMobilePickImportFile}
                                    style={[
                                      styles.gsImportPrimaryBtn,
                                      { backgroundColor: darkMode ? '#16a34a' : '#137333' },
                                    ]}
                                  >
                                    <Text style={styles.gsImportPrimaryText}>
                                      Choose file
                                    </Text>
                                  </TouchableOpacity>
                                ) : null}
                                <TouchableOpacity
                                  onPress={closePopover}
                                  style={[
                                    styles.gsCancelBtn,
                                    {
                                      borderColor: palette.border,
                                      backgroundColor: palette.inputBg,
                                    },
                                  ]}
                                >
                                  <Text style={{ color: darkMode ? '#4ade80' : '#137333', fontWeight: '600', fontSize: 13 }}>
                                    Cancel
                                  </Text>
                                </TouchableOpacity>
                              </View>
                            </ScrollView>
                          );
                        })()}

                      {activePopover === 'csvModal' &&
                        (() => {
                          menuControllerRef.current = {
                            cols: 1,
                            actions: [],
                            close: closePopover,
                          };
                          const modalW = Math.min(360, winW - 32);
                          return (
                            <View style={{ width: modalW, maxHeight: 400 }}>
                              <View style={styles.popoverHeaderRow}>
                                <Text style={[styles.popoverTitle, { color: palette.cellText, marginBottom: 0 }]}>
                                  {exportPreviewMeta.title}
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
                              <View style={styles.previewActionRow}>
                                {Platform.OS === 'web' && (
                                  <TouchableOpacity
                                    onPress={async () => {
                                      try {
                                        const nav = (globalThis as any).navigator;
                                        if (nav?.clipboard?.writeText) {
                                          await nav.clipboard.writeText(csvExportText);
                                          setExportCopyFeedback(true);
                                          setTimeout(() => setExportCopyFeedback(false), 1800);
                                        }
                                      } catch {
                                        // ignore clipboard denial
                                      }
                                    }}
                                    style={[
                                      styles.previewActionBtn,
                                      {
                                        backgroundColor: palette.inputBg,
                                        borderColor: palette.border,
                                      },
                                    ]}
                                  >
                                    <Text style={{ color: palette.cellText, fontSize: 12, fontWeight: '600' }}>
                                      {exportCopyFeedback ? 'Copied!' : 'Copy Text'}
                                    </Text>
                                  </TouchableOpacity>
                                )}
                                {Platform.OS === 'web' && (
                                  <TouchableOpacity
                                    onPress={() =>
                                      triggerWebDownload(
                                        csvExportText,
                                        exportPreviewMeta.filename,
                                        exportPreviewMeta.mime
                                      )
                                    }
                                    style={[
                                      styles.previewActionBtn,
                                      {
                                        backgroundColor: resolvedAccent,
                                        borderColor: resolvedAccent,
                                      },
                                    ]}
                                  >
                                    <Text style={{ color: '#ffffff', fontSize: 12, fontWeight: '700' }}>
                                      Download {exportPreviewMeta.filename}
                                    </Text>
                                  </TouchableOpacity>
                                )}
                              </View>
                            </View>
                          );
                        })()}

                      {activePopover === 'resizeModal' &&
                        resizeModalState &&
                        (() => {
                          const applyResize = () => {
                            const n = parseInt(resizeModalState.valueText, 10);
                            if (!isNaN(n) && n > 0) {
                              if (resizeModalState.kind === 'col') {
                                setColWidthsBase(resizeModalState.indices, n);
                              } else {
                                setRowHeightsBase(resizeModalState.indices, n);
                              }
                            }
                            setActivePopover('none');
                            setResizeModalState(null);
                            focusGridContainer();
                          };
                          menuControllerRef.current = {
                            cols: 1,
                            actions: [],
                            close: closePopover,
                          };
                          return (
                            <View style={{ width: Math.min(280, winW - 56) }}>
                              <Text style={[styles.popoverTitle, { color: palette.cellText }]}>
                                {resizeModalState.title}
                              </Text>
                              <Text style={[styles.gsFieldLabel, { color: palette.mutedText }]}>
                                {resizeModalState.kind === 'col'
                                  ? 'Column width in pixels (44 – 640)'
                                  : 'Row height in pixels (24 – 320)'}
                              </Text>
                              <TextInput
                                autoFocus
                                keyboardType="number-pad"
                                value={resizeModalState.valueText}
                                onChangeText={(t) =>
                                  setResizeModalState((prev) =>
                                    prev ? { ...prev, valueText: t.replace(/[^0-9]/g, '') } : prev
                                  )
                                }
                                onSubmitEditing={applyResize}
                                style={[
                                  styles.renameInput, isCompact && { fontSize: 16 },
                                  {
                                    backgroundColor: palette.inputBg,
                                    borderColor: resolvedAccent,
                                    color: palette.cellText,
                                  },
                                ]}
                              />
                              <View
                                style={{
                                  flexDirection: 'row',
                                  justifyContent: 'space-between',
                                  alignItems: 'center',
                                  gap: 6,
                                }}
                              >
                                <TouchableOpacity
                                  onPress={() => {
                                    if (resizeModalState.kind === 'col') {
                                      handleAutoFitCols(resizeModalState.indices);
                                    } else {
                                      setRowHeightsBase(resizeModalState.indices, null);
                                    }
                                    setActivePopover('none');
                                    setResizeModalState(null);
                                    focusGridContainer();
                                  }}
                                  style={[
                                    styles.previewActionBtn,
                                    {
                                      borderColor: palette.border,
                                      backgroundColor: palette.toolbarBtnBg,
                                    },
                                  ]}
                                >
                                  <Text style={{ color: palette.cellText, fontSize: 12, fontWeight: '600' }}>
                                    {resizeModalState.kind === 'col' ? 'Fit to data' : 'Reset'}
                                  </Text>
                                </TouchableOpacity>
                                <View style={{ flexDirection: 'row', gap: 6 }}>
                                  <TouchableOpacity onPress={closePopover} style={styles.renameCancelBtn}>
                                    <Text style={{ color: palette.mutedText, fontWeight: '600' }}>Cancel</Text>
                                  </TouchableOpacity>
                                  <TouchableOpacity
                                    onPress={applyResize}
                                    style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }]}
                                  >
                                    <Text style={{ color: '#ffffff', fontWeight: '700' }}>OK</Text>
                                  </TouchableOpacity>
                                </View>
                              </View>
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
                            <View style={{ width: Math.min(264, winW - 56) }}>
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
                </KeyboardAvoidingView>
              </Modal>
            );
          })()}

        {/* Context Menu / Column Dropdown Menu (Positioned at mouse on Web, touch sheet on Mobile) */}
        {contextMenu && (
          <Modal
            transparent
            animationType="fade"
            visible={true}
            onRequestClose={() => {
              if (Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800) return;
              setContextMenu(null);
            }}
          >
            <Pressable
              style={[
                styles.contextBackdrop,
                Platform.OS !== 'web' && styles.modalBackdrop,
              ]}
              onPress={() => {
                // Compatibility click right after a long-press release lands on
                // this backdrop; don't let it dismiss the just-opened menu on web.
                if (Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800) return;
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
                      icon: BahiMenuIconName;
                      label: string;
                      shortcut?: string;
                      danger?: boolean;
                      onSelect: () => void;
                    }
                > = [
                  {
                    type: 'item',
                    icon: 'cut',
                    label: 'Cut',
                    shortcut: 'Ctrl+X',
                    onSelect: () => handleCopyOrCutSelection(true),
                  },
                  {
                    type: 'item',
                    icon: 'copy',
                    label: 'Copy',
                    shortcut: 'Ctrl+C',
                    onSelect: () => handleCopyOrCutSelection(false),
                  },
                  {
                    type: 'item',
                    icon: 'paste',
                    label: 'Paste',
                    shortcut: 'Ctrl+V',
                    onSelect: () => handlePasteSelection(false),
                  },
                  {
                    type: 'item',
                    icon: 'pasteValues',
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
                      icon: 'insert',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                      onSelect: () => handleInsertColsAt(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                      onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                    },
                    ...(b.minCol > 0
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveLeft' as const,
                            label: `Move ${colRangeStr} left`,
                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol - 1),
                          },
                        ]
                      : []),
                    ...(b.maxCol < currentCols - 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveRight' as const,
                            label: `Move ${colRangeStr} right`,
                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol + 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: 'delete',
                      label: `Delete ${colRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: 'clear',
                      label: `Clear ${colRangeStr}`,
                      onSelect: handleClearSelectedCells,
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: 'sortAsc',
                      label: 'Sort sheet A to Z',
                      onSelect: () => handleSortColumn(contextMenu.targetCol, 'asc'),
                    },
                    {
                      type: 'item',
                      icon: 'sortDesc',
                      label: 'Sort sheet Z to A',
                      onSelect: () => handleSortColumn(contextMenu.targetCol, 'desc'),
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: 'resizeHorizontal',
                      label: `Resize ${colRangeStr}...`,
                      onSelect: () => {
                        const colsList: number[] = [];
                        for (let c = b.minCol; c <= b.maxCol; c++) colsList.push(c);
                        const curBaseW = activeSheet.colWidths?.[b.minCol] ?? cellWidth;
                        setResizeModalState({
                          kind: 'col',
                          indices: colsList,
                          title: `Resize ${colRangeStr}`,
                          defaultPx: cellWidth,
                          valueText: String(curBaseW),
                        });
                        setActivePopover('resizeModal');
                      },
                    },
                    {
                      type: 'item',
                      icon: 'autoFit',
                      label: `Auto-fit ${colRangeStr}`,
                      onSelect: () => {
                        const colsList: number[] = [];
                        for (let c = b.minCol; c <= b.maxCol; c++) colsList.push(c);
                        handleAutoFitCols(colsList);
                      },
                    },
                    {
                      type: 'item',
                      icon: 'stats',
                      label: 'Column stats',
                      onSelect: () => handleShowColStats(contextMenu.targetCol),
                    }
                  );
                } else if (contextMenu.kind === 'row') {
                  menuItems.push(
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                      onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                      onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                    },
                    ...(b.minRow > 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveUp' as const,
                            label: `Move ${rowRangeStr} up`,
                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow - 1),
                          },
                        ]
                      : []),
                    ...(b.maxRow < currentRows
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveDown' as const,
                            label: `Move ${rowRangeStr} down`,
                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow + 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: 'delete',
                      label: `Delete ${rowRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: 'resizeVertical',
                      label: `Resize ${rowRangeStr}...`,
                      onSelect: () => {
                        const rowsList: number[] = [];
                        for (let r = b.minRow; r <= b.maxRow; r++) rowsList.push(r);
                        const curBaseH = activeSheet.rowHeights?.[b.minRow] ?? cellHeight;
                        setResizeModalState({
                          kind: 'row',
                          indices: rowsList,
                          title: `Resize ${rowRangeStr}`,
                          defaultPx: cellHeight,
                          valueText: String(curBaseH),
                        });
                        setActivePopover('resizeModal');
                      },
                    },
                    {
                      type: 'item',
                      icon: 'clear',
                      label: `Clear ${rowRangeStr}`,
                      onSelect: handleClearSelectedCells,
                    }
                  );
                } else {
                  menuItems.push(
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                      onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                      onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                    },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                      onSelect: () => handleInsertColsAt(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: 'insert',
                      label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                      onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                    },
                    { type: 'divider' },
                    ...(b.minRow > 1
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveUp' as const,
                            label: 'Move cells up',
                            onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow - 1),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: 'moveDown' as const,
                      label: 'Move cells down',
                      onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow + 1),
                    },
                    ...(b.minCol > 0
                      ? [
                          {
                            type: 'item' as const,
                            icon: 'moveLeft' as const,
                            label: 'Move cells left',
                            onSelect: () => commitCellRangeMove(b, b.minCol - 1, b.minRow),
                          },
                        ]
                      : []),
                    {
                      type: 'item',
                      icon: 'moveRight' as const,
                      label: 'Move cells right',
                      onSelect: () => commitCellRangeMove(b, b.minCol + 1, b.minRow),
                    },
                    { type: 'divider' },
                    {
                      type: 'item',
                      icon: 'delete',
                      label: `Delete ${rowRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                    },
                    {
                      type: 'item',
                      icon: 'delete',
                      label: `Delete ${colRangeStr}`,
                      danger: true,
                      onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                    },
                    {
                      type: 'item',
                      icon: 'clear',
                      label: selRows * selCols > 1 ? 'Clear cells' : 'Clear cell',
                      shortcut: 'Del',
                      onSelect: handleClearSelectedCells,
                    },
                    {
                      type: 'item',
                      icon: 'clearFormatting',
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

                const winW = Platform.OS === 'web' ? ((globalThis as any).window?.innerWidth || 1000) : windowWidth;
                const winH = Platform.OS === 'web' ? ((globalThis as any).window?.innerHeight || 720) : windowHeight;
                // Smart placement: estimate the true menu height, then shift the menu
                // UP whenever it would overflow the bottom of the screen (never off-screen).
                const estHeight = Math.min(
                  winH - 16,
                  menuItems.reduce(
                    (sum, entry) => sum + (entry.type === 'divider' ? 9 : isCompact ? 44 : 34),
                    12
                  )
                );
                const cardW = Platform.OS === 'web' ? 262 : Math.min(300, winW - 32);
                const posX = Math.max(8, Math.min(winW - cardW - 8, contextMenu.x));
                let posY = Math.max(8, contextMenu.y);
                if (posY + estHeight > winH - 8) {
                  posY = Math.max(8, winH - 8 - estHeight);
                }
                const cardMaxH = Math.max(200, Math.min(estHeight, winH - 8 - posY));

                return (
                  <Pressable
                    onPress={(e) => e.stopPropagation()}
                    style={[
                      styles.contextMenuCard,
                      {
                        backgroundColor: palette.popoverBg,
                        borderColor: palette.border,
                      },
                      Platform.OS !== 'web' && {
                        width: cardW,
                        maxHeight: cardMaxH,
                      },
                      Platform.OS === 'web' &&
                        ({
                          position: 'fixed',
                          left: posX,
                          top: posY,
                          maxHeight: cardMaxH,
                          outlineStyle: 'none',
                          outlineWidth: 0,
                        } as any),
                    ]}
                  >
                    <ScrollView
                      nestedScrollEnabled={true}
                      keyboardShouldPersistTaps="handled"
                      style={{ maxHeight: Math.max(160, cardMaxH - 12) }}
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
                              // Ignore the compatibility click that follows a
                              // long-press release on mobile web (menu opened during the hold).
                              if (Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800) return;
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
                              isCompact && { minHeight: 44 },
                              isFocused && { backgroundColor: palette.toolbarActiveBg },
                            ]}
                            activeOpacity={0.65}
                          >
                            <View style={styles.contextMenuLeft}>
                              <View style={styles.contextMenuIcon}>
                                <BahiMenuIcon
                                  name={entry.icon}
                                  size={16}
                                  color={
                                    entry.danger
                                      ? '#ef4444'
                                      : isFocused
                                        ? palette.toolbarActiveText
                                        : palette.mutedText
                                  }
                                />
                              </View>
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
        {Platform.OS === 'web' &&
          tooltip &&
          (() => {
            const g = globalThis as any;
            const winW = g.window?.innerWidth || 1200;
            const w = tooltipWidth ?? tooltip.estW ?? 140;
            const left = Math.max(8, Math.min(winW - w - 8, tooltip.x - w / 2));
            return (
              <View
                pointerEvents="none"
                onLayout={(e) => {
                  const measured = e.nativeEvent.layout.width;
                  if (measured > 0 && Math.abs((tooltipWidth ?? 0) - measured) > 0.5) {
                    setTooltipWidth(measured);
                  }
                }}
                style={[
                  styles.tooltipBox,
                  {
                    position: 'fixed' as any,
                    left,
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
            );
          })()}

        {/* Compact tools modal: Find, Filter, Freeze, Conditional, Validation,
            Note/Link, Named Ranges, Chart, Protect, Font — one modal for all. */}
        {toolModal !== null &&
          (() => {
            // Register keyboard actions (ArrowUp/ArrowDown cycle, Enter activates)
            // in the same visual order as the controls below.
            const navActions: Array<() => void> = [];
            const reg = (fn: () => void) => {
              const i = navActions.length;
              navActions.push(fn);
              return i;
            };
            const navProps = (idx: number): any => ({
              onLayout: (e: any) => {
                if (idx >= 0)
                  menuItemPosRef.current[idx] = {
                    y: e.nativeEvent.layout.y,
                    h: e.nativeEvent.layout.height,
                  };
              },
              ...(Platform.OS === 'web' && idx >= 0
                ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                : {}),
            });
            let idxFindNext = -1,
              idxReplace = -1,
              idxReplaceAll = -1;
            let idxFilterClear = -1,
              idxFilterApply = -1;
            let idxCondApply = -1,
              idxValRemove = -1,
              idxValApply = -1;
            let idxNoteOpen = -1,
              idxNoteSave = -1,
              idxNamedSave = -1;
            let idxProtectToggle = -1,
              idxProtectAllow = -1;
            let freezeBase = -1,
              condOpBase = -1,
              condColorBase = -1,
              condDelBase = -1;
            let valTypeBase = -1,
              namedDelBase = -1,
              chartBase = -1,
              protectDelBase = -1,
              fontBase = -1;

            const applyFilterAction = () => {
              updateActiveSheet(
                (s) => ({
                  ...s,
                  filterState: filterModalText.trim()
                    ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                    : null,
                }),
                true,
              );
              closeTool();
            };
            const applyConditionalAction = () => {
              if (condOperator !== 'duplicate' && !condValue.trim()) {
                setToolError('Enter a value first.');
                return;
              }
              const numericOps = ['gt', 'lt', 'gte', 'lte', 'between'];
              const parsedVal = numericOps.includes(condOperator)
                ? parseSpreadsheetNumber(condValue)
                : null;
              const parsedVal2 =
                condOperator === 'between' ? parseSpreadsheetNumber(condValue2) : null;
              if (numericOps.includes(condOperator) && parsedVal === null) {
                setToolError('Enter a valid number.');
                return;
              }
              if (condOperator === 'between' && parsedVal2 === null) {
                setToolError('Enter the second number.');
                return;
              }
              setToolError('');
              updateActiveSheet(
                (s) => ({
                  ...s,
                  conditionalFormats: [
                    ...(s.conditionalFormats || []),
                    {
                      id: `cf-${Date.now()}`,
                      range: formatSelectionLabel(selectedCell, selectionEnd),
                      operator: condOperator,
                      value: parsedVal ?? condValue,
                      value2: parsedVal2 ?? (condValue2 || undefined),
                      bgColor: condColor,
                      textColor: '#111827',
                    },
                  ],
                }),
                true,
              );
              closeTool();
            };
            const applyValidationAction = () => {
              if (valType === 'list' && !valOptions.trim()) {
                setToolError('Enter list options, separated by commas.');
                return;
              }
              setToolError('');
              const rule: CellValidation = {
                type: valType,
                options:
                  valType === 'list'
                    ? valOptions.split(',').map((o) => o.trim()).filter(Boolean)
                    : undefined,
                min: valMin.trim() ? parseSpreadsheetNumber(valMin) ?? undefined : undefined,
                max: valMax.trim() ? parseSpreadsheetNumber(valMax) ?? undefined : undefined,
              };
              const ids = getSelectedCellIds(selectedCell, selectionEnd);
              updateActiveSheet((s) => {
                const next = { ...(s.dataValidations || {}) };
                for (const id of ids) next[id] = rule;
                return { ...s, dataValidations: next };
              }, true);
              closeTool();
            };
            const saveNoteAction = () => {
              const rawLink = linkText.trim();
              const normalizedLink = !rawLink
                ? undefined
                : /^https?:\/\//i.test(rawLink) || rawLink.startsWith('mailto:')
                  ? rawLink
                  : `https://${rawLink}`;
              updateActiveSheet(
                (s) => ({
                  ...s,
                  formats: {
                    ...s.formats,
                    [selectedCell]: {
                      ...(s.formats[selectedCell] || {}),
                      comment: noteText.trim() || undefined,
                      hyperlink: normalizedLink,
                    },
                  },
                }),
                true,
              );
              closeTool();
            };
            const saveNamedAction = () => {
              const nm = namedName.trim();
              const rf = namedRefText.trim();
              if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(nm) || parseCellId(nm)) {
                setToolError('Enter a valid name (letters, numbers, underscore; not like A1).');
                return;
              }
              if (!rf || !parseRangeLabel(rf)) {
                setToolError('Enter a valid cell or range reference (e.g. Sheet1!$A$1:$A$10).');
                return;
              }
              setToolError('');
              const next = { ...namedRangesRef.current, [nm]: rf };
              namedRangesRef.current = next;
              setNamedRanges(next);
              pendingSaveRef.current = true;
              closeTool();
            };

            if (toolModal === 'find') {
              idxFindNext = reg(() => handleFindNext());
              idxReplace = reg(() => handleReplace(false));
              idxReplaceAll = reg(() => handleReplace(true));
            } else if (toolModal === 'filter') {
              if (activeSheet.filterState?.text) {
                idxFilterClear = reg(() => {
                  updateActiveSheet((s) => ({ ...s, filterState: null }), true);
                  closeTool();
                });
              }
              idxFilterApply = reg(applyFilterAction);
            } else if (toolModal === 'freeze') {
              freezeBase = navActions.length;
              [0, 1, 2, 3].forEach((n) =>
                reg(() => {
                  updateActiveSheet((s) => ({ ...s, freezeRows: n === 0 ? undefined : n }), true);
                  closeTool();
                }),
              );
            } else if (toolModal === 'conditional') {
              condOpBase = navActions.length;
              (['gt', 'lt', 'gte', 'lte', 'eq', 'between', 'contains', 'duplicate'] as const).forEach(
                (op) => reg(() => setCondOperator(op)),
              );
              condColorBase = navActions.length;
              ['#dcfce7', '#fee2e2', '#dbeafe', '#fef9c3', '#f3e8ff', '#e5e7eb'].forEach((c) =>
                reg(() => setCondColor(c)),
              );
              condDelBase = navActions.length;
              (activeSheet.conditionalFormats || []).forEach((rule) =>
                reg(() =>
                  updateActiveSheet(
                    (s) => ({
                      ...s,
                      conditionalFormats: (s.conditionalFormats || []).filter((r) => r.id !== rule.id),
                    }),
                    true,
                  ),
                ),
              );
              idxCondApply = reg(applyConditionalAction);
            } else if (toolModal === 'validation') {
              valTypeBase = navActions.length;
              (['list', 'number', 'date', 'checkbox', 'textLength'] as const).forEach((t) =>
                reg(() => setValType(t)),
              );
              if (activeSheet.dataValidations?.[selectedCell]) {
                idxValRemove = reg(() => {
                  updateActiveSheet((s) => {
                    const next = { ...(s.dataValidations || {}) };
                    delete next[selectedCell];
                    return { ...s, dataValidations: next };
                  }, true);
                  closeTool();
                });
              }
              idxValApply = reg(applyValidationAction);
            } else if (toolModal === 'note') {
              if (linkText.trim()) {
                idxNoteOpen = reg(() => {
                  const raw = linkText.trim();
                  const url =
                    /^https?:\/\//i.test(raw) || raw.startsWith('mailto:') ? raw : `https://${raw}`;
                  Linking.openURL(url).catch(() => setToolError('Could not open this link.'));
                });
              }
              idxNoteSave = reg(saveNoteAction);
            } else if (toolModal === 'named') {
              namedDelBase = navActions.length;
              Object.keys(namedRanges).forEach((name) =>
                reg(() => {
                  const next = { ...namedRangesRef.current };
                  delete next[name];
                  namedRangesRef.current = next;
                  setNamedRanges(next);
                  pendingSaveRef.current = true;
                }),
              );
              idxNamedSave = reg(saveNamedAction);
            } else if (toolModal === 'chart') {
              chartBase = navActions.length;
              reg(() => setChartType('bar'));
              reg(() => setChartType('line'));
            } else if (toolModal === 'protect') {
              idxProtectToggle = reg(() => {
                updateActiveSheet(
                  (s) => ({
                    ...s,
                    sheetProtection: {
                      locked: !(s.sheetProtection?.locked || false),
                      allowedRanges: s.sheetProtection?.allowedRanges || [],
                    },
                  }),
                  true,
                );
                closeTool();
              });
              protectDelBase = navActions.length;
              (activeSheet.sheetProtection?.allowedRanges || []).forEach((range) =>
                reg(() =>
                  updateActiveSheet(
                    (s) => ({
                      ...s,
                      sheetProtection: {
                        locked: s.sheetProtection?.locked || false,
                        allowedRanges: (s.sheetProtection?.allowedRanges || []).filter((r) => r !== range),
                      },
                    }),
                    true,
                  ),
                ),
              );
              idxProtectAllow = reg(() => {
                const range = formatSelectionLabel(selectedCell, selectionEnd);
                updateActiveSheet((s) => {
                  const existing = s.sheetProtection?.allowedRanges || [];
                  return {
                    ...s,
                    sheetProtection: {
                      locked: s.sheetProtection?.locked || false,
                      allowedRanges: existing.includes(range) ? existing : [...existing, range],
                    },
                  };
                }, true);
              });
            } else if (toolModal === 'font') {
              fontBase = navActions.length;
              ([undefined, 'serif', 'sans-serif', 'monospace', 'Georgia'] as const).forEach((v) =>
                reg(() => {
                  applyFormatToSelection((f) => ({ ...f, fontFamily: v as string | undefined }));
                  closeTool();
                }),
              );
            }

            menuControllerRef.current = { cols: 1, actions: navActions, close: closeTool };

            const cardW = Math.min(380, windowWidth - 16);
            const winW2 =
              Platform.OS === 'web'
                ? (globalThis as any).window?.innerWidth || windowWidth
                : windowWidth;
            const winH2 =
              Platform.OS === 'web'
                ? (globalThis as any).window?.innerHeight || windowHeight
                : windowHeight;
            const estH =
              toolModal === 'conditional'
                ? 480
                : toolModal === 'chart'
                  ? 360
                  : toolModal === 'validation'
                    ? 400
                    : 340;
            const anchorX = popoverAnchor?.x ?? 8;
            const anchorY = popoverAnchor?.y ?? 56;
            const maxModalH =
              Platform.OS !== 'web' && keyboardHeight > 0
                ? Math.max(200, winH2 - keyboardHeight - 72)
                : Math.min(500, winH2 - 24);
            const cardLeft =
              Platform.OS === 'web'
                ? Math.max(8, Math.min(Math.max(8, winW2 - cardW - 8), anchorX))
                : Math.max(8, Math.round((winW2 - cardW) / 2));
            const cardTop = Math.max(8, Math.min(Math.max(8, winH2 - Math.min(estH, maxModalH) - (Platform.OS !== 'web' ? keyboardHeight : 0) - 12), anchorY));

            return (
              <>
                <Pressable
                  style={
                    Platform.OS === 'web'
                      ? ({ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, zIndex: 9998 } as any)
                      : { position: 'absolute' as const, top: 0, left: 0, right: 0, bottom: 0, zIndex: 9998 }
                  }
                  onPress={closeTool}
                />
                <View
                  style={[
                    styles.popoverCard,
                    Platform.OS === 'web'
                      ? ({
                          position: 'fixed',
                          left: cardLeft,
                          top: cardTop,
                          width: cardW,
                          zIndex: 9999,
                          maxHeight: maxModalH,
                        } as any)
                      : {
                          position: 'absolute',
                          left: cardLeft,
                          top: cardTop,
                          width: cardW,
                          zIndex: 9999,
                          maxHeight: maxModalH,
                        },
                    { backgroundColor: palette.popoverBg, borderColor: palette.border },
                  ]}
                >
                  <View style={styles.formulasHelpHeader}>
                    <Text style={[styles.popoverTitle, { color: palette.cellText, flex: 1 }]}>
                      {toolModal === 'find'
                        ? 'Find & Replace'
                        : toolModal === 'filter'
                          ? 'AutoFilter'
                          : toolModal === 'freeze'
                            ? 'Freeze Panes'
                            : toolModal === 'conditional'
                              ? 'Conditional Formatting'
                              : toolModal === 'validation'
                                ? 'Data Validation'
                                : toolModal === 'note'
                                  ? 'Comment & Link'
                                  : toolModal === 'named'
                                    ? 'Named Ranges'
                                    : toolModal === 'chart'
                                      ? 'Chart'
                                      : toolModal === 'protect'
                                        ? 'Protect Sheet'
                                        : 'Font'}
                    </Text>
                    <TouchableOpacity
                      onPress={() => {
                        closeTool();
                        setToolError('');
                      }}
                      style={styles.helpCloseBtn}
                    >
                      <CloseIcon color={palette.mutedText} size={15} />
                    </TouchableOpacity>
                  </View>

                  {toolError ? (
                    <Text style={{ color: '#ef4444', fontSize: 12, marginBottom: 8 }}>{toolError}</Text>
                  ) : null}

                  {Platform.OS === 'web' && (
                    <Text style={{ color: palette.mutedText, fontSize: 10.5, marginBottom: 8 }}>
                      Up/Down navigate · Enter select · Esc close
                    </Text>
                  )}
                  <ScrollView
                    ref={menuScrollRef}
                    keyboardShouldPersistTaps="handled"
                    showsVerticalScrollIndicator
                    style={{ flexShrink: 1 }}
                    onLayout={(e) => {
                      menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                    }}
                    onScroll={(e) => {
                      menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                    }}
                    scrollEventThrottle={16}
                  >
                    {toolModal === 'find' && (
                      <View>
                        <TextInput
                          value={findText}
                          onChangeText={setFindText}
                          placeholder="Find…"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <TextInput
                          value={replaceText}
                          onChangeText={setReplaceText}
                          placeholder="Replace with…"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 10 }}>
                          {findText.trim() ? `${findMatches(findText).length} match(es) in this sheet` : 'Type to search this sheet'}
                        </Text>
                        <View style={styles.renameActions}>
                          <TouchableOpacity
                            onPress={handleFindNext}
                            {...navProps(idxFindNext)}
                            style={[styles.renameCancelBtn, menuFocusIdx === idxFindNext && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: palette.cellText, fontWeight: '600' }}>Find next</Text>
                          </TouchableOpacity>
                          <TouchableOpacity
                            onPress={() => handleReplace(false)}
                            {...navProps(idxReplace)}
                            style={[styles.renameCancelBtn, menuFocusIdx === idxReplace && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: palette.cellText, fontWeight: '600' }}>Replace</Text>
                          </TouchableOpacity>
                          <TouchableOpacity
                            onPress={() => handleReplace(true)}
                            {...navProps(idxReplaceAll)}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxReplaceAll && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Replace all</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'filter' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                          {`Show rows where column ${
                            selectedParsed ? colLetters[selectedParsed.colIndex] : '?'
                          } contains:`}
                        </Text>
                        <TextInput
                          value={filterModalText}
                          onChangeText={setFilterModalText}
                          placeholder="Text to match…"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          onSubmitEditing={() => {
                            updateActiveSheet(
                              (s) => ({
                                ...s,
                                filterState: filterModalText.trim()
                                  ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                                  : null,
                              }),
                              true,
                            );
                            closeTool();
                          }}
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <View style={styles.renameActions}>
                          {activeSheet.filterState?.text ? (
                            <TouchableOpacity
                              onPress={() => {
                                updateActiveSheet((s) => ({ ...s, filterState: null }), true);
                                closeTool();
                              }}
                              {...navProps(idxFilterClear)}
                              style={[styles.renameCancelBtn, menuFocusIdx === idxFilterClear && { backgroundColor: palette.toolbarActiveBg }]}
                            >
                              <Text style={{ color: '#ef4444', fontWeight: '600' }}>Clear filter</Text>
                            </TouchableOpacity>
                          ) : (
                            <View />
                          )}
                          <TouchableOpacity
                            onPress={() => {
                              updateActiveSheet(
                                (s) => ({
                                  ...s,
                                  filterState: filterModalText.trim()
                                    ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                                    : null,
                                }),
                                true,
                              );
                              closeTool();
                            }}
                            {...navProps(idxFilterApply)}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxFilterApply && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Apply</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'freeze' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 10 }}>
                          Frozen rows stay visible while you scroll down.
                        </Text>
                        <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: 8 }}>
                          {[
                            { n: 0, label: 'None' },
                            { n: 1, label: 'Top row' },
                            { n: 2, label: 'Top 2 rows' },
                            { n: 3, label: 'Top 3 rows' },
                          ].map(({ n, label }, chipIdx) => {
                            const isActive = freezeCount === n;
                            const navIdx = freezeBase + chipIdx;
                            return (
                              <TouchableOpacity
                                key={label}
                                {...navProps(navIdx)}
                                style={[
                                  styles.formulaCategoryChip,
                                  {
                                    backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                    borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                  },
                                  menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                ]}
                                onPress={() => {
                                  updateActiveSheet((s) => ({ ...s, freezeRows: n === 0 ? undefined : n }), true);
                                  closeTool();
                                }}
                              >
                                <Text style={{ color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }}>
                                  {label}
                                </Text>
                              </TouchableOpacity>
                            );
                          })}
                        </View>
                      </View>
                    )}

                    {toolModal === 'conditional' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                          {`Applies to selection: ${formatSelectionLabel(selectedCell, selectionEnd)}`}
                        </Text>
                        <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
                          {(
                            [
                              ['gt', '>'],
                              ['lt', '<'],
                              ['gte', '≥'],
                              ['lte', '≤'],
                              ['eq', '='],
                              ['between', 'Between'],
                              ['contains', 'Contains'],
                              ['duplicate', 'Duplicate'],
                            ] as Array<[ConditionalFormatRule['operator'], string]>
                          ).map(([op, label], chipIdx) => {
                            const isActive = condOperator === op;
                            const navIdx = condOpBase + chipIdx;
                            return (
                              <TouchableOpacity
                                key={op}
                                {...navProps(navIdx)}
                                style={[
                                  styles.formulaCategoryChip,
                                  {
                                    backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                    borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                  },
                                  menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                ]}
                                onPress={() => setCondOperator(op)}
                              >
                                <Text style={{ color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }}>
                                  {label}
                                </Text>
                              </TouchableOpacity>
                            );
                          })}
                        </View>
                        {condOperator !== 'duplicate' && (
                          <View style={{ flexDirection: 'row', gap: 8 }}>
                            <TextInput
                              value={condValue}
                              onChangeText={setCondValue}
                              placeholder={condOperator === 'contains' ? 'Text…' : 'Value…'}
                              placeholderTextColor={palette.mutedText}
                              keyboardType={condOperator === 'contains' ? undefined : 'numeric'}
                              autoCapitalize="none"
                              autoCorrect={false}
                              style={[styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                            />
                            {condOperator === 'between' && (
                              <TextInput
                                value={condValue2}
                                onChangeText={setCondValue2}
                                placeholder="…and…"
                                placeholderTextColor={palette.mutedText}
                                keyboardType="numeric"
                                autoCapitalize="none"
                                autoCorrect={false}
                                style={[styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                              />
                            )}
                          </View>
                        )}
                        <View style={{ flexDirection: 'row', gap: 8, marginBottom: 10 }}>
                          {['#dcfce7', '#fee2e2', '#dbeafe', '#fef9c3', '#f3e8ff', '#e5e7eb'].map((c, colorIdx) => {
                            const navIdx = condColorBase + colorIdx;
                            return (
                              <TouchableOpacity
                                key={c}
                                {...navProps(navIdx)}
                                onPress={() => setCondColor(c)}
                                style={[
                                  {
                                    width: 28,
                                    height: 28,
                                    borderRadius: 14,
                                    backgroundColor: c,
                                    borderWidth: condColor === c ? 2.5 : 1,
                                    borderColor: condColor === c ? resolvedAccent : palette.helpBorder,
                                  },
                                  menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 3 },
                                ]}
                              />
                            );
                          })}
                        </View>
                        {(activeSheet.conditionalFormats || []).map((rule, ruleIdx) => (
                          <View
                            key={rule.id}
                            style={[
                              styles.toolRuleRow,
                              { borderColor: palette.helpBorder },
                              menuFocusIdx === condDelBase + ruleIdx && { backgroundColor: palette.toolbarActiveBg },
                            ]}
                          >
                            <Text style={{ color: palette.cellText, fontSize: 12, flex: 1 }}>
                              {`${rule.range} ${rule.operator} ${String(rule.value ?? '')}`}
                            </Text>
                            <TouchableOpacity
                              {...navProps(condDelBase + ruleIdx)}
                              onPress={() =>
                                updateActiveSheet(
                                  (s) => ({
                                    ...s,
                                    conditionalFormats: (s.conditionalFormats || []).filter((r) => r.id !== rule.id),
                                  }),
                                  true,
                                )
                              }
                            >
                              <CloseIcon color="#ef4444" size={14} />
                            </TouchableOpacity>
                          </View>
                        ))}
                        <View style={styles.renameActions}>
                          <TouchableOpacity onPress={() => closeTool()} style={styles.renameCancelBtn}>
                            <Text style={{ color: palette.mutedText, fontWeight: '600' }}>Cancel</Text>
                          </TouchableOpacity>
                          <TouchableOpacity
                            {...navProps(idxCondApply)}
                            onPress={() => {
                              if (condOperator !== 'duplicate' && !condValue.trim()) {
                                setToolError('Enter a value first.');
                                return;
                              }
                              const numericOps = ['gt', 'lt', 'gte', 'lte', 'between'];
                              const parsedVal = numericOps.includes(condOperator)
                                ? parseSpreadsheetNumber(condValue)
                                : null;
                              const parsedVal2 =
                                condOperator === 'between' ? parseSpreadsheetNumber(condValue2) : null;
                              if (numericOps.includes(condOperator) && parsedVal === null) {
                                setToolError('Enter a valid number.');
                                return;
                              }
                              if (condOperator === 'between' && parsedVal2 === null) {
                                setToolError('Enter the second number.');
                                return;
                              }
                              setToolError('');
                              updateActiveSheet(
                                (s) => ({
                                  ...s,
                                  conditionalFormats: [
                                    ...(s.conditionalFormats || []),
                                    {
                                      id: `cf-${Date.now()}`,
                                      range: formatSelectionLabel(selectedCell, selectionEnd),
                                      operator: condOperator,
                                      value: parsedVal ?? condValue,
                                      value2: parsedVal2 ?? (condValue2 || undefined),
                                      bgColor: condColor,
                                      textColor: '#111827',
                                    },
                                  ],
                                }),
                                true,
                              );
                              closeTool();
                            }}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxCondApply && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Apply rule</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'validation' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                          {`For: ${formatSelectionLabel(selectedCell, selectionEnd)} — invalid typing is rejected.`}
                        </Text>
                        <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
                          {(
                            [
                              ['list', 'List'],
                              ['number', 'Number'],
                              ['date', 'Date'],
                              ['checkbox', 'Checkbox'],
                              ['textLength', 'Text length'],
                            ] as Array<[CellValidation['type'], string]>
                          ).map(([t, label], chipIdx) => {
                            const isActive = valType === t;
                            const navIdx = valTypeBase + chipIdx;
                            return (
                              <TouchableOpacity
                                key={t}
                                {...navProps(navIdx)}
                                style={[
                                  styles.formulaCategoryChip,
                                  {
                                    backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                    borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                  },
                                  menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                ]}
                                onPress={() => setValType(t)}
                              >
                                <Text style={{ color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }}>
                                  {label}
                                </Text>
                              </TouchableOpacity>
                            );
                          })}
                        </View>
                        {valType === 'list' && (
                          <TextInput
                            value={valOptions}
                            onChangeText={setValOptions}
                            placeholder="Paid, Pending, Failed"
                            placeholderTextColor={palette.mutedText}
                            autoCapitalize="none"
                            autoCorrect={false}
                            style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                          />
                        )}
                        {(valType === 'number' || valType === 'textLength') && (
                          <View style={{ flexDirection: 'row', gap: 8 }}>
                            <TextInput
                              value={valMin}
                              onChangeText={setValMin}
                              placeholder={valType === 'number' ? 'Min…' : 'Min chars…'}
                              placeholderTextColor={palette.mutedText}
                              keyboardType="numeric"
                              autoCapitalize="none"
                              autoCorrect={false}
                              style={[styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                            />
                            <TextInput
                              value={valMax}
                              onChangeText={setValMax}
                              placeholder={valType === 'number' ? 'Max…' : 'Max chars…'}
                              placeholderTextColor={palette.mutedText}
                              keyboardType="numeric"
                              autoCapitalize="none"
                              autoCorrect={false}
                              style={[styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                            />
                          </View>
                        )}
                        {valType === 'date' && (
                          <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                            Accepts dates like 2026-12-14 or 12/14/2026.
                          </Text>
                        )}
                        {valType === 'checkbox' && (
                          <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                            A TRUE/FALSE checkbox bar appears above the grid when this cell is selected.
                          </Text>
                        )}
                        <View style={styles.renameActions}>
                          {activeSheet.dataValidations?.[selectedCell] ? (
                            <TouchableOpacity
                              {...navProps(idxValRemove)}
                              onPress={() => {
                                updateActiveSheet((s) => {
                                  const next = { ...(s.dataValidations || {}) };
                                  delete next[selectedCell];
                                  return { ...s, dataValidations: next };
                                }, true);
                                closeTool();
                              }}
                              style={[styles.renameCancelBtn, menuFocusIdx === idxValRemove && { backgroundColor: palette.toolbarActiveBg }]}
                            >
                              <Text style={{ color: '#ef4444', fontWeight: '600' }}>Remove</Text>
                            </TouchableOpacity>
                          ) : (
                            <View />
                          )}
                          <TouchableOpacity
                            {...navProps(idxValApply)}
                            onPress={() => {
                              if (valType === 'list' && !valOptions.trim()) {
                                setToolError('Enter list options, separated by commas.');
                                return;
                              }
                              setToolError('');
                              const rule: CellValidation = {
                                type: valType,
                                options:
                                  valType === 'list'
                                    ? valOptions.split(',').map((o) => o.trim()).filter(Boolean)
                                    : undefined,
                                min: valMin.trim() ? parseSpreadsheetNumber(valMin) ?? undefined : undefined,
                                max: valMax.trim() ? parseSpreadsheetNumber(valMax) ?? undefined : undefined,
                              };
                              const ids = getSelectedCellIds(selectedCell, selectionEnd);
                              updateActiveSheet((s) => {
                                const next = { ...(s.dataValidations || {}) };
                                for (const id of ids) next[id] = rule;
                                return { ...s, dataValidations: next };
                              }, true);
                              closeTool();
                            }}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxValApply && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Apply</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'note' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                          {`For cell: ${selectedCell}`}
                        </Text>
                        <TextInput
                          value={noteText}
                          onChangeText={setNoteText}
                          placeholder="Comment / note…"
                          placeholderTextColor={palette.mutedText}
                          multiline
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { minHeight: 64, textAlignVertical: 'top', color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <TextInput
                          value={linkText}
                          onChangeText={setLinkText}
                          placeholder="https://… (optional link)"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          keyboardType="url"
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <View style={styles.renameActions}>
                          {linkText.trim() ? (
                            <TouchableOpacity
                              onPress={() => {
                                const raw = linkText.trim();
                                const url = /^https?:\/\//i.test(raw) || raw.startsWith('mailto:') ? raw : `https://${raw}`;
                                Linking.openURL(url).catch(() => setToolError('Could not open this link.'));
                              }}
                              {...navProps(idxNoteOpen)}
                              style={[styles.renameCancelBtn, menuFocusIdx === idxNoteOpen && { backgroundColor: palette.toolbarActiveBg }]}
                            >
                              <Text style={{ color: resolvedAccent, fontWeight: '600' }}>Open link</Text>
                            </TouchableOpacity>
                          ) : (
                            <View />
                          )}
                          <TouchableOpacity
                            {...navProps(idxNoteSave)}
                            onPress={() => {
                              const rawLink = linkText.trim();
                              const normalizedLink = !rawLink
                                ? undefined
                                : /^https?:\/\//i.test(rawLink) || rawLink.startsWith('mailto:')
                                  ? rawLink
                                  : `https://${rawLink}`;
                              updateActiveSheet((s) => ({
                                ...s,
                                formats: {
                                  ...s.formats,
                                  [selectedCell]: {
                                    ...(s.formats[selectedCell] || {}),
                                    comment: noteText.trim() || undefined,
                                    hyperlink: normalizedLink,
                                  },
                                },
                              }), true);
                              closeTool();
                            }}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxNoteSave && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Save</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'named' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 8 }}>
                          Use it in formulas like =SUM(Sales)
                        </Text>
                        <TextInput
                          value={namedName}
                          onChangeText={setNamedName}
                          placeholder="Name e.g. Sales"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        <TextInput
                          value={namedRefText}
                          onChangeText={setNamedRefText}
                          placeholder="Sheet1!$A$1:$A$10"
                          placeholderTextColor={palette.mutedText}
                          autoCapitalize="none"
                          autoCorrect={false}
                          style={[styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }]}
                        />
                        {Object.entries(namedRanges).map(([name, ref], nameIdx) => (
                          <View
                            key={name}
                            style={[
                              styles.toolRuleRow,
                              { borderColor: palette.helpBorder },
                              menuFocusIdx === namedDelBase + nameIdx && { backgroundColor: palette.toolbarActiveBg },
                            ]}
                          >
                            <Text style={{ color: palette.cellText, fontSize: 12, flex: 1 }}>
                              {`${name} = ${ref}`}
                            </Text>
                            <TouchableOpacity
                              {...navProps(namedDelBase + nameIdx)}
                              onPress={() => {
                                const next = { ...namedRangesRef.current };
                                delete next[name];
                                namedRangesRef.current = next;
                                setNamedRanges(next);
                                pendingSaveRef.current = true;
                              }}
                            >
                              <CloseIcon color="#ef4444" size={14} />
                            </TouchableOpacity>
                          </View>
                        ))}
                        <View style={styles.renameActions}>
                          <TouchableOpacity onPress={() => closeTool()} style={styles.renameCancelBtn}>
                            <Text style={{ color: palette.mutedText, fontWeight: '600' }}>Cancel</Text>
                          </TouchableOpacity>
                          <TouchableOpacity
                            {...navProps(idxNamedSave)}
                            onPress={() => {
                              const nm = namedName.trim();
                              const rf = namedRefText.trim();
                              if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(nm) || parseCellId(nm)) {
                                setToolError('Enter a valid name (letters, numbers, underscore; not like A1).');
                                return;
                              }
                              if (!rf || !parseRangeLabel(rf)) {
                                setToolError('Enter a valid cell or range reference (e.g. Sheet1!$A$1:$A$10).');
                                return;
                              }
                              setToolError('');
                              const next = { ...namedRangesRef.current, [nm]: rf };
                              namedRangesRef.current = next;
                              setNamedRanges(next);
                              pendingSaveRef.current = true;
                              closeTool();
                            }}
                            style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxNamedSave && { backgroundColor: palette.toolbarActiveBg }]}
                          >
                            <Text style={{ color: '#ffffff', fontWeight: '600' }}>Save name</Text>
                          </TouchableOpacity>
                        </View>
                      </View>
                    )}

                    {toolModal === 'chart' && (
                      <View>
                        <View style={{ flexDirection: 'row', gap: 8, alignItems: 'center', marginBottom: 10 }}>
                          {(['bar', 'line'] as const).map((t, chartIdx) => {
                            const isActive = chartType === t;
                            const navIdx = chartBase + chartIdx;
                            return (
                              <TouchableOpacity
                                key={t}
                                {...navProps(navIdx)}
                                style={[
                                  styles.formulaCategoryChip,
                                  {
                                    backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                    borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                  },
                                  menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                ]}
                                onPress={() => setChartType(t)}
                              >
                                <Text style={{ color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }}>
                                  {t === 'bar' ? 'Bar' : 'Line'}
                                </Text>
                              </TouchableOpacity>
                            );
                          })}
                          <Text style={{ color: palette.mutedText, fontSize: 12, flex: 1 }}>{chartSelectionLabel}</Text>
                        </View>
                        {(() => {
                          const b = selectionBounds;
                          if (!b) return <Text style={{ color: palette.mutedText, fontSize: 12 }}>Select cells first.</Text>;
                          const vals: Array<{ id: string; value: number }> = [];
                          for (let r = b.minRow; r <= b.maxRow; r++) {
                            for (let c = b.minCol; c <= b.maxCol; c++) {
                              const id = `${colIndexToLetter(c)}${r}`;
                              const n = parseSpreadsheetNumber(computedValues[id] ?? data[id] ?? '');
                              if (n !== null) vals.push({ id, value: n });
                            }
                          }
                          if (vals.length === 0) {
                            return <Text style={{ color: palette.mutedText, fontSize: 12 }}>Select numbers first, then open Chart.</Text>;
                          }
                          const maxAbs = Math.max(...vals.map((v) => Math.abs(v.value)), 1);
                          return (
                            <View>
                              <View
                                style={{
                                  height: 180,
                                  flexDirection: 'row',
                                  alignItems: 'flex-end',
                                  gap: 4,
                                  borderBottomWidth: 1,
                                  borderBottomColor: palette.helpBorder,
                                  paddingHorizontal: 4,
                                }}
                              >
                                {vals.map((v, idx) => {
                                  const pct = Math.max(4, Math.round((Math.abs(v.value) / maxAbs) * 100));
                                  return (
                                    <View key={`${v.id}-${idx}`} style={{ flex: 1, alignItems: 'center', justifyContent: 'flex-end', height: '100%' }}>
                                      {chartType === 'line' && (
                                        <View
                                          style={{
                                            position: 'absolute',
                                            bottom: `${pct}%`,
                                            width: 8,
                                            height: 8,
                                            borderRadius: 4,
                                            backgroundColor: resolvedAccent,
                                          }}
                                        />
                                      )}
                                      <View
                                        style={{
                                          width: '100%',
                                          height: `${pct}%`,
                                          backgroundColor: resolvedAccent,
                                          opacity: chartType === 'line' ? 0.25 : 0.85,
                                          borderTopLeftRadius: 3,
                                          borderTopRightRadius: 3,
                                        }}
                                      />
                                    </View>
                                  );
                                })}
                              </View>
                              <Text style={{ color: palette.mutedText, fontSize: 11, marginTop: 6 }}>
                                {vals.slice(0, 8).map((v) => `${v.id}: ${v.value}`).join('  ·  ')}
                                {vals.length > 8 ? `  ·  +${vals.length - 8} more` : ''}
                              </Text>
                            </View>
                          );
                        })()}
                      </View>
                    )}

                    {toolModal === 'protect' && (
                      <View>
                        <Text style={{ color: palette.mutedText, fontSize: 12, marginBottom: 10 }}>
                          {activeSheet.sheetProtection?.locked
                            ? 'Sheet is locked in this editor: typing in locked cells is blocked. Allowed ranges stay editable.'
                            : 'Sheet is unlocked. Lock it, then allow only some ranges to stay editable.'}
                        </Text>
                        <TouchableOpacity
                          {...navProps(idxProtectToggle)}
                          onPress={() =>
                            updateActiveSheet((s) => ({
                              ...s,
                              sheetProtection: {
                                locked: !(s.sheetProtection?.locked || false),
                                allowedRanges: s.sheetProtection?.allowedRanges || [],
                              },
                            }), true)
                          }
                          style={[styles.renameSaveBtn, { backgroundColor: resolvedAccent, alignSelf: 'flex-start', marginBottom: 10 }, menuFocusIdx === idxProtectToggle && { backgroundColor: palette.toolbarActiveBg }]}
                        >
                          <Text style={{ color: '#ffffff', fontWeight: '600' }}>
                            {activeSheet.sheetProtection?.locked ? 'Unlock sheet' : 'Lock sheet'}
                          </Text>
                        </TouchableOpacity>
                        {(activeSheet.sheetProtection?.allowedRanges || []).map((range, protIdx) => (
                          <View
                            key={range}
                            style={[
                              styles.toolRuleRow,
                              { borderColor: palette.helpBorder },
                              menuFocusIdx === protectDelBase + protIdx && { backgroundColor: palette.toolbarActiveBg },
                            ]}
                          >
                            <Text style={{ color: palette.cellText, fontSize: 12, flex: 1 }}>{range}</Text>
                            <TouchableOpacity
                              {...navProps(protectDelBase + protIdx)}
                              onPress={() =>
                                updateActiveSheet((s) => ({
                                  ...s,
                                  sheetProtection: {
                                    locked: s.sheetProtection?.locked || false,
                                    allowedRanges: (s.sheetProtection?.allowedRanges || []).filter((r) => r !== range),
                                  },
                                }), true)
                              }
                            >
                              <CloseIcon color="#ef4444" size={14} />
                            </TouchableOpacity>
                          </View>
                        ))}
                        <TouchableOpacity
                          {...navProps(idxProtectAllow)}
                          onPress={() => {
                            const range = formatSelectionLabel(selectedCell, selectionEnd);
                            updateActiveSheet((s) => {
                              const existing = s.sheetProtection?.allowedRanges || [];
                              return {
                                ...s,
                                sheetProtection: {
                                  locked: s.sheetProtection?.locked || false,
                                  allowedRanges: existing.includes(range) ? existing : [...existing, range],
                                },
                              };
                            }, true);
                          }}
                          style={[styles.renameCancelBtn, { alignSelf: 'flex-start' }, menuFocusIdx === idxProtectAllow && { backgroundColor: palette.toolbarActiveBg }]}
                        >
                          <Text style={{ color: palette.cellText, fontWeight: '600' }}>
                            {`Allow editing: ${formatSelectionLabel(selectedCell, selectionEnd)}`}
                          </Text>
                        </TouchableOpacity>
                      </View>
                    )}

                    {toolModal === 'font' && (
                      <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: 8 }}>
                        {(
                          [
                            ['Default', undefined],
                            ['Serif', 'serif'],
                            ['Sans', 'sans-serif'],
                            ['Mono', 'monospace'],
                            ['Georgia', 'Georgia'],
                          ] as Array<[string, string | undefined]>
                        ).map(([label, value], fontIdx) => {
                          const isActive = (formats[selectedCell]?.fontFamily || undefined) === value;
                          const navIdx = fontBase + fontIdx;
                          return (
                            <TouchableOpacity
                              key={label}
                              {...navProps(navIdx)}
                              style={[
                                styles.formulaCategoryChip,
                                {
                                  backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                  borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                },
                                menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                              ]}
                              onPress={() => {
                                applyFormatToSelection((f) => ({ ...f, fontFamily: value }));
                                closeTool();
                              }}
                            >
                              <Text
                                style={{
                                  color: isActive ? '#ffffff' : palette.cellText,
                                  fontSize: 13,
                                  fontWeight: '700',
                                  fontFamily: value,
                                }}
                              >
                                {label}
                              </Text>
                            </TouchableOpacity>
                          );
                        })}
                      </View>
                    )}
                  </ScrollView>
                </View>
              </>
            );
          })()}

        {renamingSheetId && (
          <Modal
            transparent
            animationType="fade"
            visible={true}
            onRequestClose={() => setRenamingSheetId(null)}
          >
            <KeyboardAvoidingView
              behavior={Platform.OS === 'ios' ? 'padding' : undefined}
              style={{ flex: 1 }}
            >
            <Pressable
              style={styles.modalBackdrop}
              onPress={() => setRenamingSheetId(null)}
            >
              <Pressable
                style={[
                  styles.popoverCard,
                  {
                    width: Math.min(280, windowWidth - 48),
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
                    styles.renameInput, isCompact && { fontSize: 16 },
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
            </KeyboardAvoidingView>
          </Modal>
        )}
        </View>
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
    borderWidth: 0,
    backgroundColor: 'transparent',
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 6,
  },
  toolGroupBtn: {
    height: 34,
    borderRadius: 7,
    borderWidth: 0,
    backgroundColor: 'transparent',
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'center',
    gap: 5,
    paddingHorizontal: 10,
  },
  toolGroupLabel: {
    fontSize: 13,
    fontWeight: '600',
  },
  toolGroupActiveDot: {
    width: 5,
    height: 5,
    borderRadius: 2.5,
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
    borderWidth: 0,
    backgroundColor: 'transparent',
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
    borderWidth: 0,
    backgroundColor: 'transparent',
    alignItems: 'center',
    justifyContent: 'center',
  },
  themeIconGlyph: {
    fontSize: 17,
    fontWeight: '700',
  },
  toolbarRestorePill: {
    position: 'absolute',
    right: 12,
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    height: 34,
    paddingHorizontal: 12,
    borderRadius: 17,
    borderWidth: 1,
    zIndex: 60,
    elevation: 6,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 2 },
    shadowOpacity: 0.18,
    shadowRadius: 6,
  },
  toolbarRestorePillText: {
    fontSize: 12,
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
    flex: 1,
    marginRight: 8,
  },
  helpCloseBtn: {
    padding: 4,
  },
  formulasHelpList: {
    maxHeight: 260,
  },
  formulasHelpScroll: {
    flexDirection: 'row',
    flexWrap: 'wrap',
    gap: 8,
    paddingBottom: 4,
    paddingRight: 6,
  },
  formulaSearchInput: {
    borderWidth: 1,
    borderRadius: 7,
    paddingHorizontal: 10,
    paddingVertical: 6,
    fontSize: 13,
    marginBottom: 8,
  },
  formulaHelpEmpty: {
    fontSize: 12.5,
    paddingVertical: 12,
    alignSelf: 'stretch',
    textAlign: 'center',
  },
  formulaHelpChip: {
    borderWidth: 1,
    borderRadius: 7,
    paddingHorizontal: 10,
    paddingVertical: 6,
    flexBasis: 200,
    flexGrow: 1,
    maxWidth: 300,
  },
  formulaHelpSig: {
    fontSize: 12,
    fontWeight: '700',
  },
  formulaHelpDesc: {
    fontSize: 11,
    marginTop: 2,
  },
  formulaCategoryRow: {
    flexDirection: 'row',
    gap: 6,
    paddingRight: 8,
    alignItems: 'center',
  },
  formulaCategoryChip: {
    borderWidth: 1,
    borderRadius: 14,
    paddingHorizontal: 10,
    paddingVertical: 5,
  },
  validationBar: {
    borderBottomWidth: 1,
    paddingHorizontal: 10,
    paddingVertical: 6,
    maxHeight: 44,
  },
  toolRuleRow: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
    borderWidth: 1,
    borderRadius: 7,
    paddingHorizontal: 10,
    paddingVertical: 7,
    marginBottom: 6,
  },
  formulaBar: {
    height: 40,
    flexDirection: 'row',
    alignItems: 'center',
    borderBottomWidth: 1,
    paddingHorizontal: 14,
    gap: 0,
  },
  nameBoxContainer: {
    width: 76,
    height: 24,
    borderWidth: 0,
    borderRightWidth: 1,
    borderRightColor: 'transparent',
    alignItems: 'center',
    justifyContent: 'center',
    paddingHorizontal: 2,
    marginRight: 2,
  },
  nameBoxInput: {
    width: '100%',
    fontSize: 13,
    fontWeight: '600',
    textAlign: 'center',
    padding: 0,
  },
  fxLabel: {
    width: 30,
    textAlign: 'center',
    fontSize: 14,
    fontStyle: 'italic',
    fontWeight: '700',
    fontFamily: Platform.OS === 'ios' ? 'Georgia' : 'serif',
  },
  formulaInputBox: {
    flex: 1,
    height: 36,
    borderWidth: 0,
    borderBottomWidth: 1,
    borderBottomColor: 'transparent',
    justifyContent: 'center',
    paddingHorizontal: 8,
  },
  formulaInput: {
    width: '100%',
    fontSize: 13.5,
    padding: 0,
  },
  formulaResultPill: {
    marginLeft: 8,
    paddingHorizontal: 10,
    paddingVertical: 4,
    borderRadius: 12,
    maxWidth: 170,
  },
  formulaResultText: {
    fontSize: 12,
    fontWeight: '700',
  },
  formulaDoneBtn: {
    marginLeft: 6,
    width: 28,
    height: 28,
    borderRadius: 6,
    alignItems: 'center',
    justifyContent: 'center',
  },
  formulaRestoreBtn: {
    marginLeft: 6,
    height: 28,
    paddingHorizontal: 8,
    borderRadius: 6,
    borderWidth: 1,
    flexDirection: 'row',
    alignItems: 'center',
    gap: 4,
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
    borderStyle: 'solid',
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
    borderStyle: 'solid',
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
    borderStyle: 'solid',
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
    borderStyle: 'solid',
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
    width: 9,
    height: 9,
    borderRadius: 4.5,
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
    borderStyle: 'solid',
    opacity: 0.45,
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
  exportOptionRow: {
    paddingHorizontal: 10,
    paddingVertical: 8,
    borderRadius: 6,
  },
  exportOptionTitle: {
    fontSize: 12.5,
    fontWeight: '600',
  },
  exportOptionSub: {
    fontSize: 11,
    marginTop: 1,
  },
  exportDivider: {
    height: 1,
    marginVertical: 5,
  },
  importDialogCard: {
    overflow: 'visible',
    padding: 20,
    borderRadius: 12,
  },
  gsModalHeader: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    marginBottom: 14,
  },
  gsModalTitle: {
    fontSize: 19,
    fontWeight: '600',
  },
  gsFieldLabel: {
    fontSize: 12,
    fontWeight: '600',
    marginBottom: 5,
  },
  gsFileName: {
    fontSize: 14.5,
    fontWeight: '700',
  },
  gsShortDesc: {
    fontSize: 11.5,
    lineHeight: 16,
    marginTop: 4,
  },
  gsDropdownRow: {
    gap: 14,
    marginBottom: 14,
    overflow: 'visible',
  },
  gsSelectTrigger: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
    borderWidth: 1,
    borderRadius: 6,
    paddingHorizontal: 11,
    paddingVertical: 9,
  },
  gsSelectTriggerText: {
    fontSize: 13,
    fontWeight: '500',
    flex: 1,
  },
  gsHelperMini: {
    fontSize: 10.5,
    lineHeight: 14,
    marginTop: 4,
  },
  gsDropdownMenu: {
    position: 'absolute',
    top: 60,
    left: 0,
    borderWidth: 1,
    borderRadius: 8,
    paddingVertical: 4,
    shadowColor: '#000',
    shadowOffset: { width: 0, height: 8 },
    shadowOpacity: 0.22,
    shadowRadius: 16,
    elevation: 20,
    zIndex: 9999,
  },
  gsDropdownItem: {
    paddingHorizontal: 10,
    paddingVertical: 8,
    marginHorizontal: 4,
    borderRadius: 6,
  },
  gsDropdownItemTitle: {
    fontSize: 13,
  },
  gsDropdownItemDesc: {
    fontSize: 10.5,
    marginTop: 2,
  },
  gsCheckboxRow: {
    flexDirection: 'row',
    alignItems: 'flex-start',
    gap: 10,
    marginBottom: 14,
  },
  gsCheckboxBox: {
    width: 18,
    height: 18,
    borderRadius: 4,
    borderWidth: 1.5,
    alignItems: 'center',
    justifyContent: 'center',
    marginTop: 1,
  },
  gsCheckboxLabel: {
    fontSize: 13,
    fontWeight: '500',
  },
  gsModalFooter: {
    flexDirection: 'row',
    justifyContent: 'flex-end',
    alignItems: 'center',
    gap: 10,
    marginTop: 8,
  },
  gsImportPrimaryBtn: {
    paddingHorizontal: 18,
    paddingVertical: 9,
    borderRadius: 6,
  },
  gsImportPrimaryText: {
    color: '#ffffff',
    fontSize: 13.5,
    fontWeight: '600',
  },
  gsCancelBtn: {
    paddingHorizontal: 16,
    paddingVertical: 8.5,
    borderRadius: 6,
    borderWidth: 1,
  },
  previewActionRow: {
    flexDirection: 'row',
    justifyContent: 'flex-end',
    gap: 8,
    marginTop: 10,
  },
  previewActionBtn: {
    paddingHorizontal: 11,
    paddingVertical: 6,
    borderRadius: 6,
    borderWidth: 1,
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
    alignItems: 'center',
    justifyContent: 'center',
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
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 9,
    paddingVertical: 5,
    borderRadius: 6,
    borderWidth: 1,
    zIndex: 9999,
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
