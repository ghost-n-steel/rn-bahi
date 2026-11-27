import type { StyleProp, ViewStyle } from 'react-native';

export type CellGrid = Record<string, string>;
export type ThemeMode = 'light' | 'dark';
export type TextAlign = 'left' | 'center' | 'right';
export type NumberFormatType = 'general' | 'currency' | 'percent' | 'number';
export type CellBorderType = 'none' | 'all' | 'bottom' | 'box';

export interface CellFormat {
  bold?: boolean;
  italic?: boolean;
  strikethrough?: boolean;
  textColor?: string;
  bgColor?: string;
  align?: TextAlign;
  fontSize?: number;
  numberFormat?: NumberFormatType;
  decimals?: number;
  border?: CellBorderType;
}

export type CellFormatMap = Record<string, CellFormat>;

export interface SheetData {
  id: string;
  name: string;
  data: CellGrid;
  formats: CellFormatMap;
  selectedCell?: string;
  selectionEnd?: string;
}

export interface BahiSpreadsheetProps {
  /** Number of rows in the spreadsheet (default: 50) */
  rows?: number;
  /** Number of columns or custom column letters (default: 26, i.e. A-Z) */
  columns?: number | string[];
  /** Initial grid state for Sheet1 (e.g. { A1: 'Item', B1: 'Cost' }) */
  initialData?: CellGrid;
  /** Initial multi-sheet workbook state */
  initialSheets?: SheetData[];
  /** Callback fired whenever any cell value changes on the active sheet */
  onChange?: (data: CellGrid, activeSheet?: SheetData) => void;
  /** Callback fired whenever any sheet in the workbook changes */
  onSheetsChange?: (sheets: SheetData[], activeSheetId: string) => void;
  /** Callback fired when a cell is selected */
  onSelectCell?: (cellId: string, rawValue: string, computedValue: string) => void;
  /** Enable formula evaluation (SUM, AVG, IF, etc.) (default: true) */
  enableFormulas?: boolean;
  /** Accent color for active cell selection border and highlights (default: '#1a73e8') */
  accentColor?: string;
  /** Width in pixels for individual data cells (default: 100) */
  cellWidth?: number;
  /** Height in pixels for individual rows (default: 28) */
  cellHeight?: number;
  /** Width in pixels for row numbers index column (default: 46) */
  headerWidth?: number;
  /** Show top formatting toolbar (default: true) */
  showToolbar?: boolean;
  /** Show top formula bar (default: true) */
  showFormulaBar?: boolean;
  /** Show bottom sheet tabs bar (default: true) */
  showSheetTabs?: boolean;
  /**
   * Storage key to persist workbook across tab switches / remounts.
   * Set to null to disable persistence. (default: 'rn-bahi-workbook-v1')
   */
  persistKey?: string | null;
  /** Container style */
  style?: StyleProp<ViewStyle>;
  /** Disable user edits */
  readOnly?: boolean;
  /** Theme mode ('light' | 'dark') (default: 'light') */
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
  /** Get all sheets in workbook */
  getSheets: () => SheetData[];
  /** Switch active sheet by id or name */
  setActiveSheet: (idOrName: string) => void;
  /** Add a new sheet tab */
  addSheet: (name?: string) => void;
  /** Export active sheet as CSV string */
  exportCSV: () => string;
}
