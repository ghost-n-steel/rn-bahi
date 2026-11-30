# rn-bahi

A scalable, touch-first and web-ready spreadsheet engine for React Native (iOS, Android, and Web), with a Vicharhub-inspired formatting toolbar, formula bar, built-in Dark/Light theme toggle, 2D-virtualized A–Z × 1–50+ grid (scaling smoothly to 1,000+ rows & columns), multi-sheet tabs, and a full recursive-descent formula engine.

Part of the **Ghost & Steel** open-source suite.

---

## Features

- **Crisp Spreadsheet UI**:
  - Top formatting toolbar (`Undo`, `Redo`, `Bold`, `Italic`, `Strikethrough`, `Align Left/Center/Right`, `$`, `%`, `.0←`, `.00→`, `Font Size`, `Text Color`, `Fill Color`, `Borders`, `Tx Clear Formatting`, `Zoom`, `+ Row`, `+ Col`, `↓ CSV`, `∑ Formulas` quick-insert guide, and single-icon `☀`/`☾` Dark/Light theme toggle).
  - Top formula bar with editable Name Box (`A1`, `A1:C5`, jump-to-cell) and `fx` input with live evaluated result preview.
  - Bottom multi-sheet tabs bar (`+`, `≡`, `Sheet1`, `Sheet2`...) with Rename, Duplicate, Clear, Delete, live Range Aggregate stats (`Sum`, `Avg`), and a quick `[10] + Rows / + Col` dimension bar.
- **2D-Virtualized Grid (1,000 × 1,000 Ready)**:
  - Defaults to **A–Z (26 columns) × 1–50 (50 rows)** and scales smoothly to **1,000+ rows and 1,000+ columns (`A..ALL`)** via 2D viewport windowing (horizontal column windowing + `FlatList` vertical virtualization + sparse range formula scanning).
  - Pinned column headers and synchronized pinned row numbers.
- **Built-in Dark & Light Theme**:
  - Single-icon toolbar toggle (`☀` / `☾`) switches between crisp Zinc/Indigo light and dark modes and persists preference automatically.
- **Persistent State Across Tabs**:
  - Switching between sheet tabs, navigation tabs, or browser tabs preserves all cell values, formatting, dimensions, theme mode, and sheet structure (`persistKey` with `localStorage` on Web + session store on Native).
- **Full Formula Engine (Zero `eval`)**:
  - Aggregations: `SUM`, `AVG` / `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT`.
  - Conditionals & Logic: `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `AND`, `OR`, `NOT`, `XOR`.
  - Math & Text: `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEIL`, `ABS`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `UPPER`, `LOWER`, `PROPER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `TODAY`, `NOW`.
  - Cross-sheet references (`=Sheet2!A1`), absolute references (`$A$1`), nested expressions, and circular reference detection (`#CIRCULAR!`).
- **Keyboard & Touch Navigation**:
  - Tap to select, double-tap (or tap selected cell) to edit inline, `Shift + Click` for range selection, `Enter` to commit and advance to the next row, `Tab` to move across columns, and full Arrow/`F2`/`Escape`/`Ctrl+Z`/`Ctrl+B`/`Ctrl+I` keyboard navigation on Web.

---

## Installation

```bash
npm install rn-bahi
# or
yarn add rn-bahi
# or
npx expo install rn-bahi
```

---

## Quick Start

```tsx
import React, { useRef } from 'react';
import { SafeAreaView, StyleSheet } from 'react-native';
import { BahiSpreadsheet, BahiSpreadsheetRef } from 'rn-bahi';

export default function LedgerScreen() {
  const sheetRef = useRef<BahiSpreadsheetRef>(null);

  return (
    <SafeAreaView style={styles.container}>
      <BahiSpreadsheet
        ref={sheetRef}
        rows={50}
        columns={26}
        onChange={(updatedGrid) => {
          console.log('Grid updated:', updatedGrid);
        }}
        onSelectCell={(cellId, rawVal, compVal) => {
          console.log('Selected:', cellId, rawVal, compVal);
        }}
      />
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: { flex: 1, backgroundColor: '#ffffff' }
});
```

---

## Running the Example (Expo & Web)

An interactive example app is included in the `example/` folder.

```bash
# Test on Web in browser
npm run example:web

# Test on Mobile (iOS / Android) via Expo Go
npm run example:start
```

---

## API Reference

### `<BahiSpreadsheet />` Props

| Prop | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `rows` | `number` | `50` | Initial number of rows in the matrix. |
| `columns` | `number \| string[]` | `26` | Initial number of columns (`A..Z`, `AA..`, `ALL..`) or custom headers. |
| `initialData` | `Record<string, string>` | `{}` | Initial key-value cell matrix dictionary for `Sheet1`. |
| `initialSheets` | `SheetData[]` | `undefined` | Initial multi-sheet workbook state. |
| `onChange` | `(data: CellGrid, activeSheet?: SheetData) => void` | `undefined` | Callback fired whenever cell values or formatting change. |
| `onSheetsChange` | `(sheets: SheetData[], activeSheetId: string) => void` | `undefined` | Callback fired when workbook sheets change. |
| `onSelectCell` | `(cellId, raw, comp) => void` | `undefined` | Callback fired when the user selects a new cell. |
| `onThemeChange` | `(theme: 'light' \| 'dark') => void` | `undefined` | Callback fired when the user toggles the built-in theme button. |
| `enableFormulas` | `boolean` | `true` | Evaluates formulas (`=SUM(...)`, `=IF(...)`, etc.). |
| `accentColor` | `string` | `'#4f46e5'` | Selection border and active header highlight color. |
| `cellWidth` | `number` | `108` | Width of data cells in pixels. |
| `cellHeight` | `number` | `32` | Height of rows in pixels. |
| `headerWidth` | `number` | `52` | Width of the row numbers index column. |
| `showToolbar` | `boolean` | `true` | Toggles top formatting toolbar. |
| `showFormulaBar` | `boolean` | `true` | Toggles top formula bar. |
| `showSheetTabs` | `boolean` | `true` | Toggles bottom sheet tabs & row/col adder bar. |
| `showThemeToggle` | `boolean` | `true` | Toggles the single-icon Dark/Light button on the toolbar. |
| `persistKey` | `string \| null` | `'rn-bahi-workbook-v1'` | Persistence key across tab switches/reloads (`null` disables). |
| `readOnly` | `boolean` | `false` | Disables editing. |
| `theme` | `'light' \| 'dark'` | `'light'` | Initial theme mode for background, text, and grid colors. |
| `isDark` | `boolean` | `false` | Convenience flag for initial dark mode. |

### Imperative `BahiSpreadsheetRef` Methods

Access via `ref.current`:

```ts
// Get values
const raw = sheetRef.current?.getCellValue('C4');
const computed = sheetRef.current?.getComputedValue('C4');

// Update cell value & formatting
sheetRef.current?.setCellValue('C2', '2499');
sheetRef.current?.setCellFormat('C2', { bold: true, numberFormat: 'currency' });

// Expand dimensions, navigate, undo/redo, or manage sheets
sheetRef.current?.addRows(100);
sheetRef.current?.addColumns(10);
sheetRef.current?.selectCell('A1');
sheetRef.current?.undo();
sheetRef.current?.redo();
sheetRef.current?.addSheet('Expenses');
sheetRef.current?.setActiveSheet('Expenses');

// Dump, overwrite, export CSV, or clear
const allData = sheetRef.current?.getData();
sheetRef.current?.setData({ A1: 'New Start' });
const csv = sheetRef.current?.exportCSV();
sheetRef.current?.clear();
```

---

## Maintenance & Roadmap

`rn-bahi` is maintained by **Ghost & Steel** as part of its long-term open-source initiative.

- [x] **v1.0**: Vicharhub-inspired spreadsheet UI, 2D-virtualized 1000×1000-ready grid, multi-sheet tabs, Dark/Light toggle, CSV export, 30+ formulas, cross-tab persistence.
- [ ] **v2.0**: Column resize drag handles, XLSX import/export dialogs, frozen rows/columns.

---

## License

MIT © [Ghost & Steel](https://github.com/ghost-n-steel)
