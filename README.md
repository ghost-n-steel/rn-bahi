<p align="center">
  <img src="docs/hero-banner.svg" alt="rn-bahi animated hero banner" width="100%" />
</p>

<p align="center">
  <img src="docs/logo.svg" alt="rn-bahi logo" width="64" height="64" />
</p>

<p align="center">
  <strong>A Touch-First &amp; Web-Ready Spreadsheet Engine for React Native (iOS, Android &amp; Web)</strong><br />
  2D-Virtualized 1,000×1,000 Grid · Zero Runtime Dependencies · Recursive-Descent Formulas · Built by <strong>Ghost &amp; Steel</strong>
</p>

<p align="center">
  <a href="https://github.com/ghost-n-steel/rn-bahi/blob/dev/package.json">
    <img src="https://img.shields.io/badge/version-1.0.0-6366f1?style=flat-square&logo=semanticrelease&logoColor=white" alt="Version 1.0.0" />
  </a>
  <a href="https://www.typescriptlang.org/">
    <img src="https://img.shields.io/badge/TypeScript-Strict-3178C6?style=flat-square&logo=typescript&logoColor=white" alt="TypeScript Strict" />
  </a>
  <img src="https://img.shields.io/badge/Runtime%20Deps-Zero-10b981?style=flat-square" alt="Zero Runtime Dependencies" />
  <img src="https://img.shields.io/badge/Platforms-iOS%20%7C%20Android%20%7C%20Web-10b981?style=flat-square&logo=react&logoColor=white" alt="Platforms: iOS | Android | Web" />
  <img src="https://img.shields.io/badge/Expo-Compatible-1C1E24?style=flat-square&logo=expo&logoColor=white" alt="Expo Compatible" />
  <a href="https://opensource.org/licenses/MIT">
    <img src="https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square" alt="License: MIT" />
  </a>
</p>

<p align="center">
  <a href="#interactive-showcase">Interactive Showcase</a> •
  <a href="#features">Features</a> •
  <a href="#documentation--pdf">Architecture &amp; PDF Docs</a> •
  <a href="#installation">Installation</a> •
  <a href="#quick-start">Quick Start</a> •
  <a href="#api-reference">API Reference</a> •
  <a href="#running-the-example-expo--web">Example App</a>
</p>

---

## Interactive Showcase

> **Cross-platform ledger ergonomics out of the box:** drag or hold-and-slide to select cell ranges, grab selection edges to move cells/rows/columns cleanly, style with 10 visual Google Sheets–style border diagrams, and control every anchored dropdown via keyboard (`↑` `↓` `←` `→` `PgUp` `PgDn` `Home` `End` `Enter` `Esc`).

<p align="center">
  <img src="docs/spreadsheet-demo.svg" alt="Animated showcase of rn-bahi range selection, anchored keyboard dropdowns, and mobile touch controls" width="100%" />
</p>

---

## Features

- **2D-Virtualized Grid (1,000 × 1,000+ Ready)**
  - Defaults to **A–Z (26 cols) × 1–50 rows** and scales smoothly via `FlatList` vertical windowing + horizontal column windowing (`colWindow` + overscan) + zero-churn memoized rows & cells.
  - Synchronized pinned column headers (`A..ALL`), row numbers with `▾` action carets, and crisp `1px` mobile-visible gridlines.
- **Formatting Toolbar & Visual Borders**
  - Undo / Redo (`Ctrl+Z` / `Ctrl+Y`), Bold (`Ctrl+B`), Italic (`Ctrl+I`), Strikethrough (`Alt+Shift+5`), Align Left/Center/Right, Currency (`$`), Percent (`%`), Decimal Precision (`.0←` / `.00→`), Font Size, Text & Fill Color Palettes, `Tx` Clear Formatting, Zoom (`75%–150%`), CSV Export, `∑ Formulas` quick-insert guide, and Web shortcut tooltips.
  - **10 Visual Cell Border Presets** (`All`, `Inner`, `Horizontal`, `Vertical`, `Outer`, `Left`, `Top`, `Right`, `Bottom`, `Clear`) + border color swatches matching Google Sheets.
- **Excel-Style Move, Context Menus & Touch Hold-to-Select**
  - Drag to select multi-cell ranges (`Sum` & `Avg` calculated live in the dock), grab any selection edge on Web to move blocks cleanly, or drag row/column headers.
  - **Mobile Touch**: hold a cell (`300ms`) and slide across the grid to select multi-cell ranges seamlessly; tap-and-hold without sliding opens the cell action sheet.
  - Right-click context menus (`Cut`, `Copy`, `Paste`, `Paste values only`, `Insert/Delete/Move` rows & columns, `Sort A–Z / Z–A`, `Column stats`, `Clear`).
- **Anchored Keyboard-Controlled Dropdowns & Instant Web Navigation**
  - `≡` (**All Sheets**), `Sheet1 ▾` (**Sheet Menu** with tab colors, Rename, Duplicate, Clear, Delete, Move Left/Right), `⊞` Borders, Color Pickers, and Zoom anchor directly next to their trigger on Web and support full keyboard arrow navigation + auto-scroll.
  - Press `ArrowUp/Down/Left/Right`, `Shift+Arrow`, `Tab`, `Enter`, `PageUp/PageDown`, `Home/End`, or start typing on Web right away without clicking or focusing inputs first.
- **Zero-`eval` Recursive-Descent Formula Engine (30+ Functions)**
  - **Aggregations**: `SUM`, `AVG` / `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT`.
  - **Logic & Conditionals**: `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `AND`, `OR`, `NOT`, `XOR`.
  - **Math, Text & Date**: `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEIL`, `ABS`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `UPPER`, `LOWER`, `PROPER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `TODAY`, `NOW`.
  - Cross-sheet references (`=Sheet2!A1`), `$A$1` absolute anchors, automatic formula reference shifting when rows/columns move, and circular dependency guards (`#CIRCULAR!`).
- **Adaptive Dark/Light Theme & Persistence**
  - Single-icon `☀` / `☾` toggle switches Zinc/Indigo light & dark modes and persists workbooks automatically via `persistKey`.

---

## Documentation & PDF

Detailed technical documentation covering all dependencies, exact execution entry points (`src/` vs `lib/` vs `example/metro.config.js`), module architecture, formula engine internals, and API contracts is available inside [`docs/`](docs/):

| Document | Format | Description |
| :--- | :--- | :--- |
| [**Technical Architecture & Developer Guide**](docs/DOCUMENTATION.md) | Markdown | Complete architecture, dependency table, execution flow, core engines & API. |
| [**`rn-bahi-documentation.pdf`**](docs/rn-bahi-documentation.pdf) | PDF | Formatted offline printable architecture & developer manual. |
| [**Stress Test & v2 Roadmap**](docs/STRESS_TEST_AND_V2_ROADMAP.md) | Markdown | 1,000 × 1,000 benchmark metrics and architectural roadmap. |

---

## Installation

```bash
npm install rn-bahi
# or
yarn add rn-bahi
# or
npx expo install rn-bahi
```

> **Zero native linking required** — depends only on `react >= 18.0.0` and `react-native >= 0.70.0`.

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
        initialData={{
          A1: 'Item',
          B1: 'Amount',
          A2: 'Supplies',
          B2: '1250',
          A3: 'Total',
          B3: '=SUM(B2:B2)',
        }}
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
  container: { flex: 1, backgroundColor: '#ffffff' },
});
```

---

## Running the Example (Expo & Web)

An interactive demo app is included in [`example/`](example/):

```bash
# Run on Web in browser
npm run example:web

# Run on Mobile (iOS / Android) via Expo Go
npm run example:start
```

---

## API Reference

### `<BahiSpreadsheet />` Props

| Prop | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `rows` | `number` | `50` | Initial number of rows in the matrix. |
| `columns` | `number \| string[]` | `26` | Initial number of columns (`A..Z`, `AA..`) or custom headers. |
| `initialData` | `CellGrid` | `{}` | Initial key-value cell dictionary for `Sheet1`. |
| `initialSheets` | `SheetData[]` | `undefined` | Initial multi-sheet workbook state. |
| `onChange` | `(data: CellGrid, activeSheet?: SheetData) => void` | `undefined` | Fired whenever cell values or formatting change. |
| `onSheetsChange` | `(sheets: SheetData[], activeSheetId: string) => void` | `undefined` | Fired when workbook sheets change. |
| `onSelectCell` | `(cellId, raw, comp) => void` | `undefined` | Fired when the user selects a cell. |
| `onThemeChange` | `(theme: 'light' \| 'dark') => void` | `undefined` | Fired when toggling the Light/Dark theme button. |
| `enableFormulas` | `boolean` | `true` | Enables formula evaluation (`=SUM(...)`, `=IF(...)`, etc.). |
| `accentColor` | `string` | `'#4f46e5'` | Active cell selection border and header highlight color. |
| `cellWidth` | `number` | `108` | Base width of data cells in pixels. |
| `cellHeight` | `number` | `32` | Base height of rows in pixels. |
| `headerWidth` | `number` | `52` | Width of the pinned row numbers index column. |
| `showToolbar` | `boolean` | `true` | Toggles top formatting toolbar. |
| `showFormulaBar` | `boolean` | `true` | Toggles top formula bar & Name Box. |
| `showSheetTabs` | `boolean` | `true` | Toggles bottom sheet tabs & quick `+ Rows / + Col` dock. |
| `showThemeToggle` | `boolean` | `true` | Toggles single-icon Dark/Light button on toolbar. |
| `persistKey` | `string \| null` | `'rn-bahi-workbook-v1'` | Persistence key across reloads/tabs (`null` disables). |
| `readOnly` | `boolean` | `false` | Disables all cell & format edits. |
| `theme` | `'light' \| 'dark'` | `'light'` | Initial theme mode. |
| `isDark` | `boolean` | `false` | Convenience boolean for initial dark mode. |

### Imperative `BahiSpreadsheetRef` Methods

```ts
// Read raw or evaluated values
const raw = sheetRef.current?.getCellValue('C4');
const computed = sheetRef.current?.getComputedValue('C4');

// Write values & formatting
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

## Roadmap

- [x] **v1.0**: 2D-virtualized 1,000 × 1,000 grid, multi-sheet tabs with tab colors, visual border diagrams, Excel-style drag-to-move, mobile hold-and-slide selection, anchored keyboard-navigable dropdowns, Web global arrow navigation, Dark/Light theme, CSV export, and 30+ formulas.
- [ ] **v2.0**: Column resize drag handles, XLSX import/export dialogs, frozen rows/columns.

---

## License

MIT © [Ghost & Steel](https://github.com/ghost-n-steel)
