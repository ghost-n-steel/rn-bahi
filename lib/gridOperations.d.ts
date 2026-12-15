import { CellFormat, CellFormatMap, CellGrid, MergedRange, SheetData } from './types';
export interface RangeBounds {
    minCol: number;
    maxCol: number;
    minRow: number;
    maxRow: number;
}
export interface ClipboardPayload {
    rows: number;
    cols: number;
    rawValues: string[][];
    computedValues: string[][];
    formats: (CellFormat | undefined)[][];
    isCut?: boolean;
    sourceBounds?: RangeBounds;
}
export interface ColumnStats {
    colLabel: string;
    totalRows: number;
    nonEmptyCount: number;
    numericCount: number;
    sum: number;
    average: number | null;
    min: number | null;
    max: number | null;
}
export interface ShiftFormulaOptions {
    targetSheetName?: string;
    currentSheetName?: string;
}
/**
 * Shifts cell references inside a formula when rows or columns are inserted/deleted.
 */
export declare function shiftFormulaReferences(formula: string, axis: 'row' | 'col', atIndex: number, // 1-based for row, 0-based for col
delta: number, options?: ShiftFormulaOptions): string;
export declare function remapFormulaCoordinates(formula: string, mapCol: (colIdx: number) => number, mapRow: (rowNum: number) => number, options?: ShiftFormulaOptions & {
    skipAbsolute?: boolean;
}): string;
export declare function shiftFormulaByOffset(formula: string, dCol: number, dRow: number, respectAbsolute?: boolean): string;
export declare function renameSheetInFormula(formula: string, oldSheetName: string, newSheetName: string): string;
export declare function shiftFormulaReferencesInWorkbook(sheets: SheetData[], mutatedSheetId: string, axis: 'row' | 'col', atIndex: number, delta: number): SheetData[];
export declare function insertRowsInGrid(data: CellGrid, formats: CellFormatMap, totalRows: number, atRow1Based: number, count: number, rowHeights?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    rowHeights?: Record<number, number>;
};
export declare function deleteRowsInGrid(data: CellGrid, formats: CellFormatMap, totalRows: number, startRow1Based: number, count: number, rowHeights?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    rowHeights?: Record<number, number>;
};
export declare function insertColsInGrid(data: CellGrid, formats: CellFormatMap, totalCols: number, atCol0Based: number, count: number, colWidths?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    colCount: number;
    colWidths?: Record<number, number>;
};
export declare function deleteColsInGrid(data: CellGrid, formats: CellFormatMap, totalCols: number, startCol0Based: number, count: number, colWidths?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    colCount: number;
    colWidths?: Record<number, number>;
};
/**
 * Excel-style Move Cell / Range: moves values and formatting from `sourceBounds`
 * to `(destCol0Based, destRow1Based)` cleanly, updating formulas and expanding grid bounds if needed.
 */
export declare function moveRangeInGrid(data: CellGrid, formats: CellFormatMap, sourceBounds: RangeBounds, destCol0Based: number, destRow1Based: number, totalRows: number, totalCols: number, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
    newSelectedCell: string;
    newSelectionEnd?: string;
};
/**
 * Excel-style Move Row(s): moves contiguous block `[startRow .. startRow+count-1]`
 * so that its new starting row becomes `destStartRow` (1-based).
 */
export declare function moveRowsInGrid(data: CellGrid, formats: CellFormatMap, totalRows: number, startRow1Based: number, count: number, destStartRow1Based: number, rowHeights?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    newStartRow: number;
    rowHeights?: Record<number, number>;
};
/**
 * Excel-style Move Column(s): moves contiguous block `[startCol .. startCol+count-1]`
 * so that its new starting column becomes `destStartCol` (0-based).
 */
export declare function moveColsInGrid(data: CellGrid, formats: CellFormatMap, totalCols: number, startCol0Based: number, count: number, destStartCol0Based: number, colWidths?: Record<number, number>, sheetName?: string): {
    data: CellGrid;
    formats: CellFormatMap;
    newStartCol: number;
    colWidths?: Record<number, number>;
};
/**
 * Sorts populated rows of the sheet by a target column (A->Z or Z->A), keeping empty rows at bottom.
 */
export declare function sortSheetByColumn(data: CellGrid, formats: CellFormatMap, sortCol0Based: number, direction: 'asc' | 'desc', computedValues: Record<string, string>, options?: {
    hasHeader?: boolean;
    rowHeights?: Record<number, number>;
    sheetName?: string;
}): {
    data: CellGrid;
    formats: CellFormatMap;
    rowHeights?: Record<number, number>;
};
export declare function adjustMergedCellsForInsertRows(merged: MergedRange[] | undefined, atRow1Based: number, count: number): MergedRange[] | undefined;
export declare function adjustMergedCellsForDeleteRows(merged: MergedRange[] | undefined, startRow1Based: number, count: number): MergedRange[] | undefined;
export declare function adjustMergedCellsForInsertCols(merged: MergedRange[] | undefined, atCol0Based: number, count: number): MergedRange[] | undefined;
export declare function adjustMergedCellsForDeleteCols(merged: MergedRange[] | undefined, startCol0Based: number, count: number): MergedRange[] | undefined;
export declare function adjustMergedCellsForMoveRows(merged: MergedRange[] | undefined, startRow1Based: number, count: number, destRow1Based: number, totalRows: number): MergedRange[] | undefined;
export declare function adjustMergedCellsForMoveCols(merged: MergedRange[] | undefined, startCol0Based: number, count: number, destCol0Based: number, totalCols: number): MergedRange[] | undefined;
/** Drop merges intersecting any of the given bounds (used by cell-range moves). */
export declare function dropMergedCellsIntersecting(merged: MergedRange[] | undefined, boundsList: RangeBounds[]): MergedRange[] | undefined;
export declare function buildClipboardPayload(bounds: RangeBounds, data: CellGrid, computedValues: Record<string, string>, formats: CellFormatMap, isCut?: boolean): ClipboardPayload | null;
export declare function payloadToTSV(payload: ClipboardPayload): string;
export declare function parseTSVToGrid(text: string): string[][];
export declare function computeColumnStats(data: CellGrid, computedValues: Record<string, string>, col0Based: number, totalRows: number): ColumnStats;
/**
 * Excel-style Fill-Handle Autofill: extrapolates numeric series, text+number prefixes,
 * weekdays/months, ISO dates, and relative-shifted formulas from `sourceBounds` into `targetBounds`.
 */
export declare function computeAutofillGrid(data: CellGrid, formats: CellFormatMap, sourceBounds: RangeBounds, targetBounds: RangeBounds): {
    data: CellGrid;
    formats: CellFormatMap;
    updatedCells: string[];
};
