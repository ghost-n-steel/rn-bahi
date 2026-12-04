import { CellFormatMap, CellGrid, ExportAOAOptions, ExportDelimitedOptions, ExportPDFOptions, ExportXLSXOptions, ImportFormat, ImportSheetOptions, SheetData } from './types';
export interface ParsedSheetResult {
    format: ImportFormat;
    sheets: Array<{
        name: string;
        data: CellGrid;
        formats: CellFormatMap;
        rowCount: number;
        colCount: number;
        tabColor?: string;
    }>;
    activeSheetName?: string;
    detectedDelimiter?: string;
}
export declare function getPopulatedBounds(data: CellGrid): {
    maxRow: number;
    maxCol: number;
};
/**
 * Converts a Bahi CellGrid into a 2D array (`string[][]`), directly compatible
 * with `XLSX.utils.aoa_to_sheet(...)`, CSV writers, and Google Sheets API `values`.
 */
export declare function sheetToAOA(data: CellGrid, computedValues?: Record<string, string>, options?: ExportAOAOptions & {
    rowCount?: number;
    colCount?: number;
}): string[][];
/**
 * Converts a 2D array into a sparse `CellGrid` (+ detected formats when `convertText` is enabled).
 */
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
/**
 * Converts a grid to an array of keyed objects using Row 1 as column headers,
 * matching standard `XLSX.utils.sheet_to_json(ws)` output.
 */
export declare function cellGridToRecords(data: CellGrid, computedValues?: Record<string, string>, options?: {
    includeFormulas?: boolean;
}): Record<string, string>[];
/**
 * Converts an array of keyed objects into a sparse `CellGrid` with a header row.
 */
export declare function recordsToCellGrid(records: Record<string, unknown>[], headers?: string[]): {
    data: CellGrid;
    formats: CellFormatMap;
    rowCount: number;
    colCount: number;
};
export declare function serializeDelimited(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
export declare function exportCSV(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
export declare function exportTSV(data: CellGrid, computedValues?: Record<string, string>, options?: ExportDelimitedOptions): string;
/**
 * Quote-aware delimiter detector across the first 15 non-empty lines.
 * Supports `,`, `\t`, `;`, and `|`.
 */
export declare function detectDelimiter(text: string): string;
/**
 * Custom fast RFC-4180 parser with BOM stripping, quoted multiline values,
 * `""` unescaping, and single- or multi-character custom delimiter support.
 */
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
/**
 * Exports workbook sheets (including live formulas and cached numeric/text values)
 * as a binary `.xlsx`, `.xls`, or `.ods` file (`Uint8Array`) via SheetJS (`@e965/xlsx`).
 */
export declare function serializeWorkbookXLSX(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>, options?: ExportXLSXOptions): Uint8Array;
/**
 * Parses binary or base64 workbooks (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`)
 * into multi-sheet `ParsedSheetResult` via SheetJS (`@e965/xlsx`), preserving formulas.
 */
export declare function parseWorkbookXLSX(input: ArrayBuffer | Uint8Array | string, formatHint?: ImportFormat): ParsedSheetResult;
export declare function serializeWorkbookJSON(sheets: SheetData[], activeSheetId: string, pretty?: boolean): string;
export declare function parseWorkbookJSON(input: string | unknown): ParsedSheetResult;
/**
 * Exports all workbook sheets, formulas, computed values, and core styling
 * as Excel SpreadsheetML 2003 XML (opens cleanly in Microsoft Excel, LibreOffice, and Google Sheets).
 */
export declare function serializeWorkbookExcelXML(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>): string;
/**
 * Parses Excel SpreadsheetML XML (`.xml` / `.xls`) back into multi-sheet `ParsedSheetResult`.
 */
export declare function parseWorkbookExcelXML(xmlText: string): ParsedSheetResult;
/**
 * Generates a valid multi-page PDF 1.4 binary (`Uint8Array`) of the spreadsheet workbook
 * without any native dependencies — ready for instant browser download or mobile sharing.
 */
export declare function serializeWorkbookPDF(sheets: SheetData[], computedBySheetId?: Record<string, Record<string, string>>, options?: ExportPDFOptions): Uint8Array;
export declare function detectAndParseSpreadsheet(rawText: string, hintFormat?: ImportFormat, options?: {
    delimiter?: string;
    convertText?: boolean;
}): ParsedSheetResult;
/**
 * Inspects a file extension/MIME type to tell UI whether it is a delimited text format
 * (which displays Google Sheets Separator Type & Convert Text controls).
 */
export declare function isDelimitedImportFormat(filenameOrFormat?: string): boolean;
/**
 * Accepts either raw text (`string`) or binary bytes (`ArrayBuffer | Uint8Array`)
 * along with an optional filename or format hint (`.xlsx`, `.xls`, `.ods`, `.csv`, `.tsv`, `.txt`, `.json`, `.xml`, `.html`)
 * and routes to SheetJS (`@e965/xlsx`), JSON, XML, HTML, or built-in RFC-4180 delimited parsers automatically.
 */
export declare function parseSpreadsheetInput(input: string | ArrayBuffer | Uint8Array, filenameOrHint?: string | ImportFormat, options?: {
    delimiter?: string;
    convertText?: boolean;
}): ParsedSheetResult;
