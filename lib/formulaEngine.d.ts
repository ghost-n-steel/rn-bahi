import { CellFormat, CellGrid } from './types';
export declare function colIndexToLetter(index: number): string;
export declare function colLetterToIndex(col: string): number;
export interface ParsedCellRef {
    sheetName?: string;
    col: string;
    colIndex: number;
    row: number;
    cellId: string;
}
export declare function parseCellId(raw: string): ParsedCellRef | null;
export declare function parseCellRange(rangeStr: string): string[];
declare class FormulaError {
    code: string;
    constructor(code: string);
    toString(): string;
}
type ScalarValue = number | string | boolean | FormulaError;
export interface FormulaEvalOptions {
    sheetsByName?: Record<string, CellGrid>;
    visited?: Set<string>;
    cache?: Map<string, ScalarValue>;
    currentSheetName?: string;
    currentCellId?: string;
}
export declare function resolveTokens(tokenStr: string, grid: CellGrid): number[];
export declare function evaluateFormula(val: string, grid: CellGrid, depthOrOptions?: number | FormulaEvalOptions): string;
/**
 * Evaluates all formula cells in a sheet with memoization so every cell is computed once.
 * Returns a map of cellId -> computed string.
 */
export declare function computeSheetValues(grid: CellGrid, sheetsByName?: Record<string, CellGrid>, currentSheetName?: string): Record<string, string>;
/**
 * Applies display formatting (currency, percent, decimal precision) to a computed cell value.
 */
export declare function formatDisplayValue(value: string, format?: CellFormat): string;
export {};
