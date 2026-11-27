# rn-bahi

A scalable, touch-first and web-ready spreadsheet engine for React Native (iOS, Android, and Web) styled after Google Sheets, with a top formatting toolbar, top formula bar, A–Z × 1–50+ virtualized grid, multi-sheet tabs, and a full recursive-descent formula engine.

Part of the **Ghost & Steel** open-source suite.

---

## Features

- **Google Sheets-Style UI**:
  - Top formatting toolbar pill (`Undo`, `Redo`, `Zoom`, `$`, `%`, `.0←`, `.00→`, `Font Size`, `Bold`, `Italic`, `Strikethrough`, `Text Color`, `Fill Color`, `Borders`, `Align`, `∑ Functions`, `Clear Formatting`).
  - Top formula bar with editable Name Box (`A1`, `A1:C5`, jump-to-cell) and `fx` input with live evaluated result preview.
  - Bottom multi-sheet tabs bar (`+`, `≡`, `Sheet1`, `Sheet2`...) with Rename, Duplicate, Clear, Delete, and live Range Aggregate stats (`Sum`, `Avg`).
- **Scalable Virtualized Grid**:
  - Defaults to **A–Z (26 columns) × 1–50 (50 rows)** and scales smoothly to hundreds/thousands of rows and multi-letter columns (`AA`, `AB`, ...) using `FlatList` row virtualization and memoized cell/row rendering.
  - Pinned column headers and synchronized pinned row numbers.
- **Persistent State Across Tabs**:
  - Switching between sheet tabs, navigation tabs, or browser tabs preserves all cell values, formatting, selection, and sheet structure (`persistKey` with `localStorage` on Web + session store on Native).
- **Full Formula Engine (Zero `eval`)**:
  - Aggregations: `SUM`, `AVG` / `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT`.
  - Conditionals & Logic: `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `AND`, `OR`, `NOT`, `XOR`.
  - Math & Text: `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEIL`, `ABS`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `UPPER`, `LOWER`, `PROPER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `TODAY`, `NOW`.
  - Cross-sheet references (`=Sheet2!A1`), absolute references (`$A$1`), nested expressions, and circular reference detection (`#CIRCULAR!`).
- **Keyboard & Touch Navigation**:
  - Tap to select, double-tap (or tap selected cell) to edit inline, `Shift + Click` for range selection, and full arrow/Tab/Enter/Ctrl+Z/Ctrl+B/Ctrl+I keyboard navigation on Web.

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
| `rows` | `number` | `50` | Total number of rows in the matrix. |
| `columns` | `number \| string[]` | `26` | Number of columns (generates `A..Z`, `AA..`) or custom headers. |
| `initialData` | `Record<string, string>` | `{}` | Initial key-value cell matrix dictionary for `Sheet1`. |
| `initialSheets` | `SheetData[]` | `undefined` | Initial multi-sheet workbook state. |
| `onChange` | `(data: CellGrid, activeSheet?: SheetData) => void` | `undefined` | Callback fired whenever cell values or formatting change. |
| `onSheetsChange` | `(sheets: SheetData[], activeSheetId: string) => void` | `undefined` | Callback fired when workbook sheets change. |
| `onSelectCell` | `(cellId, raw, comp) => void` | `undefined` | Callback fired when the user selects a new cell. |
| `enableFormulas` | `boolean` | `true` | Evaluates formulas (`=SUM(...)`, `=IF(...)`, etc.). |
| `accentColor` | `string` | `'#1a73e8'` | Selection border and active header highlight color. |
| `cellWidth` | `number` | `96` | Width of data cells in pixels. |
| `cellHeight` | `number` | `26` | Height of rows in pixels. |
| `headerWidth` | `number` | `46` | Width of the row numbers index column. |
| `showToolbar` | `boolean` | `true` | Toggles top formatting toolbar. |
| `showFormulaBar` | `boolean` | `true` | Toggles top formula bar. |
| `showSheetTabs` | `boolean` | `true` | Toggles bottom sheet tabs bar. |
| `persistKey` | `string \| null` | `'rn-bahi-workbook-v1'` | Persistence key across tab switches/reloads (`null` disables). |
| `readOnly` | `boolean` | `false` | Disables editing. |
| `theme` | `'light' \| 'dark'` | `'light'` | Theme mode for background, text, and grid colors. |
| `isDark` | `boolean` | `false` | Convenience flag for dark mode. |

### Imperative `BahiSpreadsheetRef` Methods

Access via `ref.current`:

```ts
// Get values
const raw = sheetRef.current?.getCellValue('C4');
const computed = sheetRef.current?.getComputedValue('C4');

// Update cell value & formatting
sheetRef.current?.setCellValue('C2', '2499');
sheetRef.current?.setCellFormat('C2', { bold: true, numberFormat: 'currency' });

// Select cell, undo/redo, or manage sheets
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

- [x] **v1.0**: Google Sheets UI, virtualized A–Z × 1–50+ grid, multi-sheet tabs, formatting toolbar, 30+ formulas, cross-tab persistence.
- [ ] **v2.0**: Column resize drag handles, CSV/XLSX import & export dialogs, frozen rows/columns.

---

## License

MIT © [Ghost & Steel](https://github.com/ghost-n-steel)
