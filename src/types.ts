import type { StyleProp, ViewStyle } from 'react-native';

export type CellGrid = Record<string, string>;
export type ThemeMode = 'light' | 'dark';

export interface BahiSpreadsheetProps {
  /** Number of rows in the spreadsheet (default: 30) */
  rows?: number;
  /** Number of columns or custom column letters (default: 8) */
  columns?: number | string[];
  /** Initial grid state (e.g. { A1: 'Item', B1: 'Cost' }) */
  initialData?: CellGrid;
  /** Callback fired whenever any cell value changes */
  onChange?: (data: CellGrid) => void;
  /** Callback fired when a cell is selected */
  onSelectCell?: (cellId: string, rawValue: string, computedValue: string) => void;
  /** Enable formula evaluation (SUM, AVG, arithmetic) (default: true) */
  enableFormulas?: boolean;
  /** Accent color for cell selection border and badges (default: '#2563eb') */
  accentColor?: string;
  /** Width in pixels for individual data cells (default: 96) */
  cellWidth?: number;
  /** Height in pixels for individual rows (default: 38) */
  cellHeight?: number;
  /** Width in pixels for row numbers index column (default: 42) */
  headerWidth?: number;
  /** Show bottom formula bar (default: true) */
  showFormulaBar?: boolean;
  /** Show quick formula helper chips (default: true) */
  showQuickChips?: boolean;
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
  /** Get raw value of a cell */
  getCellValue: (cellId: string) => string;
  /** Get evaluated/computed value of a cell */
  getComputedValue: (cellId: string) => string;
  /** Set value of a specific cell */
  setCellValue: (cellId: string, value: string) => void;
  /** Get entire grid dictionary */
  getData: () => CellGrid;
  /** Overwrite entire grid dictionary */
  setData: (data: CellGrid) => void;
  /** Imperatively select a cell */
  selectCell: (cellId: string) => void;
  /** Clear all cell data */
  clear: () => void;
}
