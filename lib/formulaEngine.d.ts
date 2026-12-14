import { CellFormat, CellGrid } from './types';
export declare const MAX_EXCEL_COLS = 16384;
export declare const MAX_EXCEL_ROWS = 1048576;
export declare function normalizeErrorCode(val: unknown): string | null;
export declare function colIndexToLetter(index: number): string;
export declare function colLetterToIndex(col: string): number;
export interface ParsedCellRef {
    sheetName?: string;
    col: string;
    colIndex: number;
    row: number;
    cellId: string;
    absCol?: boolean;
    absRow?: boolean;
}
export interface ExtractedFormulaRef {
    raw: string;
    sheetName?: string;
    startCell: string;
    endCell?: string;
    startIndex: number;
    endIndex: number;
}
export declare function formatSheetPrefix(sheetName: string): string;
export declare function parseCellId(raw: string): ParsedCellRef | null;
export declare function parseCellRange(rangeStr: string): string[];
export declare function extractFormulaReferences(formula: string): ExtractedFormulaRef[];
export declare function parseSpreadsheetNumber(raw: unknown): number | null;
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
    /** Workbook defined names (named ranges), e.g. { SALES: "Sheet1!$A$1:$A$10" } */
    namedRanges?: Record<string, string>;
}
export declare function resolveTokens(tokenStr: string, grid: CellGrid): number[];
export declare function evaluateFormula(val: string, grid: CellGrid, depthOrOptions?: number | FormulaEvalOptions): string;
export declare function computeSheetValues(grid: CellGrid, sheetsByName?: Record<string, CellGrid>, currentSheetName?: string, namedRanges?: Record<string, string>): Record<string, string>;
export declare function formatDisplayValue(value: string, format?: CellFormat): string;
export {};
