import type { StyleProp, ViewStyle } from 'react-native';
export type CellGrid = Record<string, string>;
export type ThemeMode = 'light' | 'dark';
export type TextAlign = 'left' | 'center' | 'right';
export type NumberFormatType = 'general' | 'currency' | 'percent' | 'number' | 'date' | 'datetime' | 'time' | 'accounting' | 'scientific';
export type CellBorderType = 'none' | 'all' | 'box' | 'inner' | 'horizontal' | 'vertical' | 'left' | 'top' | 'right' | 'bottom';
export type ExportFormat = 'xlsx' | 'pdf' | 'csv' | 'csv-formulas' | 'tsv' | 'excel-xml' | 'json';
export type ImportFormat = 'xlsx' | 'xls' | 'ods' | 'csv' | 'tsv' | 'txt' | 'html' | 'json' | 'excel-xml' | 'aoa';
export type ImportTargetMode = 'create-new' | 'new-sheet' | 'replace-workbook' | 'replace-sheet' | 'append-sheet' | 'at-selection';
export type SeparatorMode = 'auto' | 'tab' | 'comma' | 'semicolon' | 'custom';
export interface ImportFilePayload {
    name: string;
    data: string | ArrayBuffer | Uint8Array;
    mimeType?: string;
}
export interface ExportFilePayload {
    format: ExportFormat;
    filename: string;
    mimeType: string;
    sheetName: string;
    content: string | Uint8Array;
}
export interface ExportDelimitedOptions {
    /** Export raw formula strings (e.g. '=SUM(A1:A5)') instead of evaluated values (default: false) */
    includeFormulas?: boolean;
    /** Custom field delimiter (defaults to ',' for CSV, '\t' for TSV) */
    delimiter?: string;
    /** Optional minimum rows to include */
    minRows?: number;
    /** Optional minimum columns to include */
    minCols?: number;
}
export interface ExportAOAOptions {
    /** Export raw formulas instead of computed display values (default: false) */
    includeFormulas?: boolean;
    /** Preserve trailing empty rows/cols up to sheet dimensions (default: false) */
    preserveFullGrid?: boolean;
}
export interface ExportXLSXOptions {
    /** Workbook binary format written by SheetJS (default: 'xlsx') */
    bookType?: 'xlsx' | 'xls' | 'ods';
    /** Export active sheet only instead of all sheets (default: false) */
    activeSheetOnly?: boolean;
    /** Specific active sheet ID to export when activeSheetOnly is true */
    activeSheetId?: string;
}
export interface ExportPDFOptions {
    /** Document title shown in the PDF page header */
    title?: string;
    /** Export only the currently active sheet instead of all sheets (default: false) */
    activeSheetOnly?: boolean;
    /** Specific active sheet ID to export when activeSheetOnly is true */
    activeSheetId?: string;
    /** Use landscape A4 orientation (default: true) */
    landscape?: boolean;
    /** Draw row numbers and column letters (default: true) */
    includeHeaders?: boolean;
}
export interface ImportSheetOptions {
    /** Row index (1-based) to start importing into (default: 1) */
    startRow?: number;
    /** Column index (0-based) to start importing into (default: 0, i.e. 'A') */
    startCol?: number;
    /** Clear existing data & formats before writing (default: true when startRow=1 && startCol=0) */
    replaceExisting?: boolean;
    /** Delimiter override for delimited text imports */
    delimiter?: string;
    /** Automatically convert numeric/currency/percent/formula text into typed ledger values (default: true) */
    convertText?: boolean;
}
export interface ImportWorkbookOptions {
    /** Merge imported sheets into current workbook instead of replacing all sheets (default: false) */
    append?: boolean;
}
export interface CellFormat {
    bold?: boolean;
    italic?: boolean;
    strikethrough?: boolean;
    underline?: boolean;
    textColor?: string;
    bgColor?: string;
    align?: TextAlign;
    fontSize?: number;
    fontFamily?: string;
    wrapText?: boolean;
    hyperlink?: string;
    comment?: string;
    /** Range reference (e.g. 'A1:E1') rendered as an in-cell sparkline. */
    sparkline?: string;
    sparklineType?: 'column' | 'line';
    numberFormat?: NumberFormatType;
    /** Currency symbol used when numberFormat is 'currency'/'accounting' (default: '$', e.g. '₹') */
    currencySymbol?: string;
    decimals?: number;
    border?: CellBorderType;
    borderColor?: string;
    borderTop?: boolean;
    borderBottom?: boolean;
    borderLeft?: boolean;
    borderRight?: boolean;
}
/** A merged cell range. `start` is the anchor (top-left) cell, `end` the bottom-right cell. */
export interface MergedRange {
    start: string;
    end: string;
}
export type ConditionalOperator = 'gt' | 'lt' | 'gte' | 'lte' | 'eq' | 'between' | 'contains' | 'duplicate';
export interface ConditionalFormatRule {
    id: string;
    /** Range label the rule applies to, e.g. 'B2:B50' (same sheet). */
    range: string;
    operator: ConditionalOperator;
    value?: number | string;
    value2?: number | string;
    bgColor?: string;
    textColor?: string;
    bold?: boolean;
}
export interface CellValidation {
    type: 'list' | 'number' | 'date' | 'checkbox' | 'textLength';
    /** For type 'list': comma-separated or explicit options. */
    options?: string[];
    min?: number;
    max?: number;
    message?: string;
}
export interface SheetProtection {
    locked: boolean;
    /** Range labels (e.g. 'B2:B10') that stay editable while locked. */
    allowedRanges?: string[];
}
export interface SheetFilterState {
    colIndex: number;
    text: string;
}
export type CellFormatMap = Record<string, CellFormat>;
export interface SheetData {
    id: string;
    name: string;
    data: CellGrid;
    formats: CellFormatMap;
    rowCount?: number;
    colCount?: number;
    /** Optional custom unscaled column widths keyed by 0-based column index */
    colWidths?: Record<number, number>;
    /** Optional custom unscaled row heights keyed by 1-based row number */
    rowHeights?: Record<number, number>;
    tabColor?: string;
    selectedCell?: string;
    selectionEnd?: string;
    /** Merged cell ranges on this sheet. */
    mergedCells?: MergedRange[];
    /** Conditional formatting rules on this sheet. */
    conditionalFormats?: ConditionalFormatRule[];
    /** Per-cell data validation rules keyed by cell id. */
    dataValidations?: Record<string, CellValidation>;
    /** Number of pinned rows at the top (freeze panes). 0 = none. */
    freezeRows?: number;
    /** Active auto-filter: show only rows whose column contains this text. */
    filterState?: SheetFilterState | null;
    /** Sheet protection / cell locking. */
    sheetProtection?: SheetProtection;
}
export type SheetConfig = SheetData;
export interface WorkbookExportData {
    version: 1;
    app: 'rn-bahi';
    exportedAt: string;
    activeSheetId: string;
    sheets: SheetData[];
    /** Workbook-level defined names (named ranges), e.g. { Sales: "Sheet1!$A$1:$A$10" }. */
    namedRanges?: Record<string, string>;
}
/**
 * Pluggable storage adapter supporting synchronous stores (e.g. MMKV, Web Storage)
 * and asynchronous stores (e.g. @react-native-async-storage/async-storage).
 */
export interface BahiStorageAdapter {
    getItem: (key: string) => string | null | undefined | Promise<string | null | undefined>;
    setItem: (key: string, value: string) => void | Promise<void>;
    removeItem?: (key: string) => void | Promise<void>;
}
/** Identity metadata for local user or remote collaborator */
export interface BahiUser {
    id: string;
    name: string;
    color?: string;
    avatarUrl?: string;
}
/** Live cursor/editing presence for a collaborator on a workbook sheet */
export interface CollaboratorPresence {
    user: BahiUser;
    sheetId: string;
    selectedCell?: string | null;
    selectionEnd?: string | null;
    editingCell?: string | null;
    updatedAt?: number;
    tabId?: string;
}
export type WorkbookOperationType = 'set_cells' | 'clear_cells' | 'set_sheet_meta' | 'add_sheet' | 'delete_sheet' | 'reorder_sheets' | 'replace_workbook';
export interface WorkbookOperationBase {
    opId?: string;
    actorId?: string;
    timestamp?: number;
    rev?: number;
}
export interface SetCellsOperation extends WorkbookOperationBase {
    type: 'set_cells';
    sheetId: string;
    cells?: Record<string, string | null>;
    data?: Record<string, string | null>;
    formats?: Record<string, Partial<CellFormat> | null>;
}
export interface ClearCellsOperation extends WorkbookOperationBase {
    type: 'clear_cells';
    sheetId: string;
    cellIds?: string[];
    cells?: string[];
    clearFormats?: boolean;
    clearAll?: boolean;
}
export interface SetSheetMetaOperation extends WorkbookOperationBase {
    type: 'set_sheet_meta';
    sheetId: string;
    name?: string;
    tabColor?: string | null;
    rowCount?: number;
    colCount?: number;
    colWidths?: Record<number, number>;
    rowHeights?: Record<number, number>;
    meta?: Partial<Omit<SheetData, 'id' | 'data' | 'formats'>>;
}
export interface AddSheetOperation extends WorkbookOperationBase {
    type: 'add_sheet';
    sheet?: SheetData;
    sheetId?: string;
    name?: string;
    tabColor?: string;
    index?: number;
}
export interface DeleteSheetOperation extends WorkbookOperationBase {
    type: 'delete_sheet';
    sheetId: string;
}
export interface ReorderSheetsOperation extends WorkbookOperationBase {
    type: 'reorder_sheets';
    sheetIds: string[];
}
export interface ReplaceWorkbookOperation extends WorkbookOperationBase {
    type: 'replace_workbook';
    sheets: SheetData[];
    activeSheetId?: string;
}
export type WorkbookOperation = SetCellsOperation | ClearCellsOperation | SetSheetMetaOperation | AddSheetOperation | DeleteSheetOperation | ReorderSheetsOperation | ReplaceWorkbookOperation;
export interface BahiSpreadsheetProps {
    /** Initial number of rows per sheet (default: 50) */
    rows?: number;
    /** Initial number of columns or custom column letters (default: 26, i.e. A-Z) */
    columns?: number | string[];
    /** Initial grid state for Sheet1 (e.g. { A1: 'Item', B1: 'Cost' }) */
    initialData?: CellGrid;
    /** Initial multi-sheet workbook state */
    initialSheets?: SheetData[];
    /** Initial workbook defined names (named ranges), e.g. { Sales: "Sheet1!$A$1:$A$10" } */
    initialDefinedNames?: Record<string, string>;
    /** Callback fired whenever any cell value changes on the active sheet */
    onChange?: (data: CellGrid, activeSheet?: SheetData) => void;
    /** Callback fired whenever any sheet in the workbook changes */
    onSheetsChange?: (sheets: SheetData[], activeSheetId: string) => void;
    /** Callback fired when a cell is selected */
    onSelectCell?: (cellId: string, rawValue: string, computedValue: string) => void;
    /** Callback fired when user toggles light/dark theme */
    onThemeChange?: (theme: ThemeMode) => void;
    /** Optional hook notified whenever user triggers an export from the UI */
    onExport?: (payload: ExportFilePayload) => void;
    /** Optional mobile/native save/share handler; return true if handled (e.g. expo-file-system + expo-sharing) */
    onExportFile?: (payload: ExportFilePayload) => Promise<boolean | void> | boolean | void;
    /** Optional mobile/native file picker handler (e.g. expo-document-picker + expo-file-system) */
    onPickImportFile?: () => Promise<ImportFilePayload | null>;
    /** Optional hook notified whenever data/sheets are imported */
    onImport?: (result: {
        format: ImportFormat;
        sheetCount: number;
        rowCount: number;
        colCount: number;
    }) => void;
    /** Enable formula evaluation (SUM, AVG, IF, etc.) (default: true) */
    enableFormulas?: boolean;
    /** Accent color for active cell selection border and highlights (default: '#4f46e5') */
    accentColor?: string;
    /** Width in pixels for individual data cells (default: 108) */
    cellWidth?: number;
    /** Height in pixels for individual rows (default: 32) */
    cellHeight?: number;
    /** Width in pixels for row numbers index column (default: 52) */
    headerWidth?: number;
    /** Show top formatting toolbar (default: true) */
    showToolbar?: boolean;
    /** Show top formula bar (default: true) */
    showFormulaBar?: boolean;
    /** Show bottom sheet tabs bar (default: true) */
    showSheetTabs?: boolean;
    /** Show built-in single-icon Light/Dark theme toggle in toolbar (default: true) */
    showThemeToggle?: boolean;
    /** Show the Hide/Show toolbar toggle button (default: true). No effect when `showToolbar` is false. */
    showToolbarToggle?: boolean;
    /** Start with the formatting toolbar hidden so the grid takes the full space (default: false) */
    initialToolbarHidden?: boolean;
    /** Called whenever the toolbar is hidden or shown via the toggle (or Ctrl+Shift+H on web) */
    onToolbarHiddenChange?: (hidden: boolean) => void;
    /**
     * Storage key to persist workbook across tab switches / remounts.
     * Set to null to disable persistence. (default: 'rn-bahi-workbook-v1')
     */
    persistKey?: string | null;
    /** Custom sync or async storage adapter (e.g. Expo AsyncStorage or MMKV) */
    storageAdapter?: BahiStorageAdapter;
    /** Sync workbook edits and collaborator presence across browser tabs / instances (default: true when persistKey is set) */
    enableMultiTabSync?: boolean;
    /** Local user identity for multi-tab / collaborative presence */
    user?: BahiUser;
    /** Active remote collaborators to render cursor selections and editing badges */
    collaborators?: CollaboratorPresence[];
    /** Callback fired whenever local user selection or editing cell presence changes */
    onPresenceChange?: (presence: CollaboratorPresence) => void;
    /** Callback fired whenever a local workbook operation is committed */
    onOperation?: (operation: WorkbookOperation) => void;
    /** Container style */
    style?: StyleProp<ViewStyle>;
    /** Optional extra bottom inset in pixels for edge-to-edge mobile navigation bars */
    bottomInset?: number;
    /** Disable user edits */
    readOnly?: boolean;
    /** Theme mode ('light' | 'dark') */
    theme?: ThemeMode;
    /** Convenience boolean for dark mode */
    isDark?: boolean;
}
export interface BahiSpreadsheetRef {
    /** Get raw value of a cell on the active sheet */
    getCellValue: (cellId: string) => string;
    /** Get evaluated/computed value of a cell on the active sheet */
    getComputedValue: (cellId: string) => string;
    /** Set value of a specific cell on the active sheet */
    setCellValue: (cellId: string, value: string) => void;
    /** Set value of a specific cell on any sheet by sheetId */
    setSheetCellValue: (sheetId: string, cellId: string, value: string) => void;
    /** Get formatting of a specific cell */
    getCellFormat: (cellId: string) => CellFormat;
    /** Apply formatting to a specific cell */
    setCellFormat: (cellId: string, format: Partial<CellFormat>) => void;
    /** Get entire grid dictionary of the active sheet */
    getData: () => CellGrid;
    /** Overwrite entire grid dictionary of the active sheet */
    setData: (data: CellGrid) => void;
    /** Imperatively select a cell */
    selectCell: (cellId: string) => void;
    /** Clear all cell data on the active sheet */
    clear: () => void;
    /** Undo last edit on the active sheet */
    undo: () => void;
    /** Redo last undone edit on the active sheet */
    redo: () => void;
    /** Add rows to active sheet */
    addRows: (count?: number) => void;
    /** Add columns to active sheet */
    addColumns: (count?: number) => void;
    /** Get all sheets in workbook */
    getSheets: () => SheetData[];
    /** Switch active sheet by id or name */
    setActiveSheet: (idOrName: string) => void;
    /** Add a new sheet tab */
    addSheet: (name?: string) => void;
    /** Apply one or more remote collaborative workbook operations */
    applyRemoteOperations: (operations: WorkbookOperation | WorkbookOperation[]) => void;
    /** Get workbook defined names (named ranges) used in formulas, e.g. =SUM(Sales) */
    getDefinedNames: () => Record<string, string>;
    /** Set a workbook defined name pointing at a cell/range reference (optionally sheet-qualified) */
    setDefinedName: (name: string, ref: string) => void;
    /** Remove a workbook defined name */
    removeDefinedName: (name: string) => void;
    /** Get current local user cursor/editing presence snapshot */
    getPresence: () => CollaboratorPresence | null;
    /** Export workbook as binary Excel file bytes (.xlsx/.xls/.ods via SheetJS) */
    exportXLSX: (options?: ExportXLSXOptions) => Uint8Array;
    /** Export workbook or active sheet as binary PDF 1.4 bytes (.pdf) */
    exportPDF: (options?: ExportPDFOptions) => Uint8Array;
    /** Export active sheet as RFC-4180 CSV string */
    exportCSV: (options?: ExportDelimitedOptions) => string;
    /** Export active sheet as TSV string */
    exportTSV: (options?: ExportDelimitedOptions) => string;
    /** Export entire multi-sheet workbook (with formats & tab colors) as JSON string */
    exportJSON: (pretty?: boolean) => string;
    /** Export entire multi-sheet workbook as Excel SpreadsheetML XML (.xls/.xml) */
    exportExcelXML: () => string;
    /** Export active sheet as a 2D Array of Arrays (compatible with SheetJS / xlsx) */
    exportAOA: (options?: ExportAOAOptions) => string[][];
    /** Export structured workbook snapshot object */
    exportWorkbook: () => WorkbookExportData;
    /** Import binary Excel/ODS workbook (.xlsx, .xls, .ods, ArrayBuffer, Uint8Array, or base64) */
    importXLSX: (binaryOrBase64: ArrayBuffer | Uint8Array | string, options?: ImportWorkbookOptions) => void;
    /** Import CSV text into the active sheet */
    importCSV: (csvText: string, options?: ImportSheetOptions) => void;
    /** Import TSV text into the active sheet */
    importTSV: (tsvText: string, options?: ImportSheetOptions) => void;
    /** Import a 2D Array of Arrays (e.g. from SheetJS XLSX.utils.sheet_to_json) into the active sheet */
    importAOA: (rows: (string | number | boolean | null | undefined)[][], options?: ImportSheetOptions) => void;
    /** Import JSON workbook/grid/array into the workbook */
    importJSON: (jsonTextOrWorkbook: string | unknown, options?: ImportWorkbookOptions) => void;
    /** Import a structured WorkbookExportData snapshot */
    importWorkbook: (workbook: WorkbookExportData, options?: ImportWorkbookOptions) => void;
    /** Import an Excel SpreadsheetML XML (.xls/.xml) string */
    importExcelXML: (xmlText: string, options?: ImportWorkbookOptions) => void;
}
