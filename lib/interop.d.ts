import { CellFormat, CellFormatMap, CellGrid, CellValidation, ConditionalFormatRule, ExportAOAOptions, ExportDelimitedOptions, ExportPDFOptions, ExportXLSXOptions, ImportFormat, ImportSheetOptions, MergedRange, SheetData, SheetFilterState, SheetProtection } from './types';
export interface ParsedSheetResult {
    format: ImportFormat;
    sheets: Array<{
        name: string;
        data: CellGrid;
        formats: CellFormatMap;
        rowCount: number;
        colCount: number;
        colWidths?: Record<number, number>;
        rowHeights?: Record<number, number>;
        tabColor?: string;
        mergedCells?: MergedRange[];
        freezeRows?: number;
        filterState?: SheetFilterState | null;
        conditionalFormats?: ConditionalFormatRule[];
        dataValidations?: Record<string, CellValidation>;
        sheetProtection?: SheetProtection;
        selectedCell?: string;
        selectionEnd?: string;
    }>;
    activeSheetName?: string;
    detectedDelimiter?: string;
}
export declare function getPopulatedBounds(data: CellGrid, formats?: CellFormatMap): {
    maxRow: number;
    maxCol: number;
};
export declare function sheetToAOA(data: CellGrid, computedValues?: Record<string, string>, options?: ExportAOAOptions & {
    rowCount?: number;
    colCount?: number;
}): string[][];
/**
 * Convert a foreign cell-format object into rn-bahi's `CellFormat` (idempotent).
 *
 * Accepts spreadsheet/JSON payloads that use web/Excel-style keys, e.g.
 * `{ backgroundColor, color, fontWeight, fontStyle, textDecoration, textAlign,
 *    borderTop: '1px solid #94A3B8', numberFormat: '₹#,##,##0.00' }`,
 * or a wrapped cell `{ value, style: { ... } }`, and maps them cleanly:
 * `backgroundColor→bgColor`, `color→textColor`, `fontWeight:'bold'→bold`,
 * `textAlign→align`, border css strings → border flags + `borderColor`, and
 * number-format masks → `numberFormat` (+ `currencySymbol`/`decimals`).
 * App-native keys pass through unchanged. `verticalAlign` and border styles
 * (solid/double/…) have no app equivalent and are dropped (edges still apply).
 */
export declare function normalizeCellFormat(input: unknown): CellFormat;
/**
 * Expand range-keyed formats (e.g. `{ 'B2:C7': {...} }`) into per-cell formats.
 * Single-cell entries win over range entries for the same cell.
 */
export declare function expandRangeFormats(input: CellFormatMap): CellFormatMap;
/**
 * Convert foreign conditional-formatting rules to app `ConditionalFormatRule[]`.
 * Handles doc-style `{ ruleType:'CELL_VALUE', operator:'LESS_THAN', values:[0],
 * style:{ color, backgroundColor, bold } }` and app-shaped rules.
 * `COLOR_SCALE` rules have no app equivalent and are skipped.
 */
export declare function normalizeConditionalFormats(raw: unknown): ConditionalFormatRule[];
/** Convert foreign per-cell validations to app `Record<cellId, CellValidation>` (chip colors etc. dropped). */
export declare function normalizeDataValidations(raw: unknown): Record<string, CellValidation>;
/** Convert foreign merged-range payloads to app `MergedRange[]` (`{start, end}` cell ids). */
export declare function normalizeMergedRanges(raw: unknown): MergedRange[];
export declare function aoaToCellGrid(rows: (string | number | boolean | null | undefined)[][], options?: {
    startRow?: number;
    startCol?: number;
    convertText?: boolean;
}): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
};
export declare function cellGridToRecords(data: CellGrid, computedValues?: Record<string, string>, options?: {
    includeFormulas?: boolean;
}): Record<string, string>[];
export declare function recordsToCellGrid(records: Record<string, unknown>[], headers?: string[]): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
};
export declare function serializeDelimited(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
export declare function exportCSV(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
export declare function exportTSV(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
export declare function detectDelimiter(text: string): string;
export declare function parseDelimitedText(text: string, delimiter?: string): string[][];
export declare function csvToCellGrid(csvText: string, options?: ImportSheetOptions): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
};
export declare function tsvToCellGrid(tsvText: string, options?: ImportSheetOptions): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
};
export declare function parseWorkbookHTML(htmlText: string): ParsedSheetResult;
export declare function serializeWorkbookXLSX(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>, options?: ExportXLSXOptions): Uint8Array;
export declare function parseWorkbookXLSX(input: ArrayBuffer | Uint8Array | string, formatHint?: ImportFormat): ParsedSheetResult;
export declare function serializeWorkbookJSON(sheets: SheetData[], activeSheetId: string, pretty?: boolean): string;
export declare function parseWorkbookJSON(input: string | unknown): ParsedSheetResult;
export declare function serializeWorkbookExcelXML(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>): string;
export declare function parseWorkbookExcelXML(xmlText: string): ParsedSheetResult;
export declare function serializeWorkbookPDF(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>, options?: ExportPDFOptions): Uint8Array;
export declare function detectAndParseSpreadsheet(rawText: string, hintFormat?: ImportFormat, options?: {
    delimiter?: string;
    convertText?: boolean;
}): ParsedSheetResult;
export declare function isDelimitedImportFormat(filenameOrFormat?: string): boolean;
export declare function parseSpreadsheetInput(input: string | ArrayBuffer | Uint8Array, filenameOrHint?: string | ImportFormat, options?: {
    delimiter?: string;
    convertText?: boolean;
}): ParsedSheetResult;
