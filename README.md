# rn-bahi

A touch-first, lightweight mobile spreadsheet engine for React Native (iOS, Android, and Web) with dynamic formula evaluation, cell coordinate highlights, and quick formula entry chips.

Part of the **Ghost & Steel** open-source suite.

---

## Features

- **Pure Native Touch Grid**: Fast, zero-dependency 2D scrolling matrix supporting arbitrary rows and columns.
- **Active Coordinate Feedback**: Automatic column letter and row number highlighting (like Google Sheets/Excel).
- **Formula Engine Built-In**:
  - Range aggregations: `=SUM(C2:C10)`, `=AVG(C2:C10)`, `=COUNT(C2:C10)`, `=MIN(...)`, `=MAX(...)`.
  - Inline arithmetic formulas: `=C2 * 1.18 + 50`.
  - Circular reference protection.
- **Quick Formula Chips**: One-tap thumb chips (`∑ SUM`, `AVG`, `COUNT`, `MAX`, `MIN`) above the formula bar.
- **Full Imperative Control**: Access and mutate cells imperatively via `BahiSpreadsheetRef` (`getCellValue`, `setCellValue`, `getData`, `setData`, `clear`).
- **Dark Mode & Theming**: Built-in light/dark theme support with custom accent colors.
- **Cross-Platform**: First-class support for iOS, Android, and Web (Expo).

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
        columns={8}
        accentColor="#2563eb"
        initialData={{
          A1: 'Item',
          B1: 'Category',
          C1: 'Cost',
          A2: 'MacBook Pro',
          B2: 'Hardware',
          C2: '1999',
          A3: 'Coffee',
          B3: 'Supplies',
          C3: '25',
          A4: 'Total',
          B4: 'Expenses',
          C4: '=SUM(C2:C3)'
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
| `rows` | `number` | `30` | Total number of rows in the matrix. |
| `columns` | `number \| string[]` | `8` | Number of columns (generates A..H) or array of custom headers. |
| `initialData` | `Record<string, string>` | `{}` | Initial key-value cell matrix dictionary. |
| `onChange` | `(data: Record<string, string>) => void` | `undefined` | Callback fired whenever any cell value is modified. |
| `onSelectCell` | `(cellId, raw, comp) => void` | `undefined` | Callback fired when the user selects a new cell. |
| `enableFormulas` | `boolean` | `true` | Evaluates `=SUM(...)`, `=AVG(...)`, and math expressions. |
| `accentColor` | `string` | `'#2563eb'` | Color for selected cell borders, coordinate labels, and badges. |
| `cellWidth` | `number` | `96` | Width of data cells in pixels. |
| `cellHeight` | `number` | `38` | Height of rows in pixels. |
| `headerWidth` | `number` | `42` | Width of the row numbers index column. |
| `showFormulaBar` | `boolean` | `true` | Toggles visibility of the formula text input. |
| `showQuickChips` | `boolean` | `true` | Toggles formula helper chips (`∑ SUM`, `AVG`, etc.). |
| `readOnly` | `boolean` | `false` | Disables editing. |
| `theme` | `'light' \| 'dark'` | `'light'` | Theme mode for background, text, and grid colors. |
| `isDark` | `boolean` | `false` | Convenience flag for dark mode. |

### Imperative `BahiSpreadsheetRef` Methods

Access via `ref.current`:

```ts
// Get values
const raw = sheetRef.current?.getCellValue('C4');
const computed = sheetRef.current?.getComputedValue('C4');

// Update cell value
sheetRef.current?.setCellValue('C2', '2499');

// Select cell programmatically
sheetRef.current?.selectCell('A1');

// Dump or overwrite entire grid
const allData = sheetRef.current?.getData();
sheetRef.current?.setData({ A1: 'New Start' });
sheetRef.current?.clear();
```

---

## Maintenance & Roadmap

`rn-bahi` is maintained by **Ghost & Steel** as part of its long-term open-source initiative.

- [x] **v1.0**: Pure native touch matrix, dynamic coordinate highlighting, range formulas, quick chips.
- [ ] **v2.0**: Virtualized windowing for 1M+ cells, multi-cell drag selection, CSV import/export.

---

## License

MIT © [Ghost & Steel](https://github.com/ghost-n-steel)
