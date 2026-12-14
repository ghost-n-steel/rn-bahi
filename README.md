<p align="center">
  <img src="docs/hero-banner.svg" alt="rn-bahi animated hero banner" width="100%" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/version-1.0.0-6366f1?style=flat-square&logo=semanticrelease&logoColor=white" alt="Version 1.0.0" />
  <img src="https://img.shields.io/badge/TypeScript-Strict-3178C6?style=flat-square&logo=typescript&logoColor=white" alt="TypeScript" />
  <img src="https://img.shields.io/badge/iOS%20%7C%20Android%20%7C%20Web-10b981?style=flat-square&logo=react&logoColor=white" alt="Platforms" />
  <img src="https://img.shields.io/badge/Expo-Ready-1C1E24?style=flat-square&logo=expo&logoColor=white" alt="Expo Ready" />
  <img src="https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square" alt="License MIT" />
</p>

<p align="center">
  <a href="#features">Features</a> ·
  <a href="#installation">Installation</a> ·
  <a href="#quick-start">Quick Start</a> ·
  <a href="#import--export">Import &amp; Export</a> ·
  <a href="#controls">Controls</a> ·
  <a href="#api">API</a>
</p>

---

## Features

- **2D-Virtualized Grid** — `FlatList` row windowing + horizontal column windowing (`O(log N)` prefix-sum offsets), scaling smoothly past 1,000 × 1,000 cells.
- **Column & Row Resize / Move** — Drag header edges to resize with live `px` guide, double-click to auto-fit, grab headers or use `▾` menus to reorder blocks and rewrite dependent `=formulas` automatically.
- **Google Sheets–Style Import** — Click `↑ Import` to open your device file picker directly, then configure target placement (`Create new spreadsheet`, `Insert new sheet(s)`, `Replace`, `Append`, `At selection`), separator, and type detection.
- **Multi-Format Export** — Export binary Excel (`.xlsx` via SheetJS `@e965/xlsx`), multi-page printable `.pdf`, `.csv` (evaluated or formula mode), `.tsv`, Excel XML (`.xls`), HTML tables, and lossless multi-sheet `.json`.
- **Rich Formatting & 10 Visual Borders** — Undo/Redo, Bold, Italic, Strikethrough, Alignment, Currency/Percent/Decimal formatting, Font size, Color palettes, 5×2 border presets + border colors, Zoom (`75%–150%`), and Dark/Light theme.
- **Zero-`eval` Formula Engine (30+ Functions)** — `SUM`, `AVG`, `MIN`, `MAX`, `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `MEDIAN`, `ROUND`, `CONCAT`, `TODAY`, cross-sheet refs (`Sheet2!A1`), and circular dependency protection.
- **Mobile & Web Native** — Long-press & slide multi-cell range selection on touchscreens, header `▾` touch action sheets, full keyboard arrow/shortcut navigation on Web, and `persistKey` storage.

---

## Installation

```bash
npm install rn-bahi
# or
npx expo install rn-bahi
```

> Works out of the box with `react >= 18.0.0` and `react-native >= 0.70.0` (no native linking required).
>
> For native mobile **device file picking & export sharing**, wire `expo-document-picker`, `expo-file-system`, and `expo-sharing` via `onPickImportFile` and `onExportFile` (see [`example/App.tsx`](example/App.tsx)).

---

## Quick Start

```tsx
import React, { useRef } from 'react';
import { SafeAreaView } from 'react-native';
import { BahiSpreadsheet, BahiSpreadsheetRef } from 'rn-bahi';

export default function App() {
  const sheetRef = useRef<BahiSpreadsheetRef>(null);

  return (
    <SafeAreaView style={{ flex: 1 }}>
      <BahiSpreadsheet
        ref={sheetRef}
        rows={50}
        columns={26}
        initialData={{
          A1: 'Item',
          B1: 'Amount',
          A2: 'Paper',
          B2: '450',
          A3: 'Total',
          B3: '=SUM(B2:B2)',
        }}
        onChange={(grid) => console.log(grid)}
        onSelectCell={(cellId, raw, computed) => console.log(cellId, computed)}
      />
    </SafeAreaView>
  );
}
```

### Mobile File Picker & Export Sharing (Expo)

```tsx
import * as DocumentPicker from 'expo-document-picker';
import { File, Paths } from 'expo-file-system';
import * as Sharing from 'expo-sharing';
import { BahiSpreadsheet, ExportFilePayload, ImportFilePayload } from 'rn-bahi';

const onPickImportFile = async (): Promise<ImportFilePayload | null> => {
  const res = await DocumentPicker.getDocumentAsync({ copyToCacheDirectory: true });
  if (res.canceled || !res.assets?.[0]) return null;
  const asset = res.assets[0];
  return { name: asset.name, data: await new File(asset.uri).bytes(), mimeType: asset.mimeType };
};

const onExportFile = async (payload: ExportFilePayload): Promise<boolean> => {
  if (!(await Sharing.isAvailableAsync())) return false;
  const file = new File(Paths.cache, payload.filename);
  file.create({ overwrite: true, intermediates: true });
  await file.write(payload.content);
  await Sharing.shareAsync(file.uri, { mimeType: payload.mimeType });
  return true;
};

// <BahiSpreadsheet onPickImportFile={onPickImportFile} onExportFile={onExportFile} />
```

---

## Import & Export

Supports `.xlsx`, `.xls`, `.ods`, `.csv`, `.tsv`, `.txt`, `.html`, `.xml`, `.json`, `.pdf`, and 2D AOA via `ref` or pure utilities:

```tsx
// Imperative Ref
const xlsxBytes = sheetRef.current?.exportXLSX();
const pdfBytes = sheetRef.current?.exportPDF({ title: 'Ledger Report' });
const csv = sheetRef.current?.exportCSV({ includeFormulas: false });

sheetRef.current?.importXLSX(xlsxBytes!);
sheetRef.current?.importCSV('Item,Cost\nTea,20', { append: true });
```

<details>
<summary>All exported utilities &amp; parsers from <code>'rn-bahi'</code></summary>

- **Excel & Workbooks**: `serializeWorkbookXLSX`, `parseWorkbookXLSX`, `serializeWorkbookExcelXML`, `parseWorkbookExcelXML`
- **PDF & JSON**: `serializeWorkbookPDF`, `serializeWorkbookJSON`, `parseWorkbookJSON`
- **Delimited & Web Tables**: `exportDelimitedCSV`, `exportDelimitedTSV`, `parseDelimitedText`, `parseWorkbookHTML`, `parseSpreadsheetInput`, `detectAndParseSpreadsheet`
- **Data Transforms**: `sheetToAOA`, `aoaToCellGrid`, `cellGridToRecords`, `recordsToCellGrid`

</details>

---

## Controls

| Action | Mobile (iOS / Android) | Web / Desktop |
| :--- | :--- | :--- |
| **Edit cell** | Tap twice | Type directly, `F2`, or double-click |
| **Select range** | Hold (`300ms`) & slide | Drag or `Shift + Arrow` |
| **Cell / Header menu** | Tap header `▾` or long-press | Right-click or click header `▾` |
| **Resize col / row** | Header `▾` → `Resize...` / `Auto-fit` | Drag header edge (`↕` / `↔`), double-click to auto-fit |
| **Move col / row / cells** | Header/Cell `▾` → `Move ...` | Grab selected edge or header & drag |
| **Navigate sheets** | Tap bottom tabs or `≡` | Arrow keys, `PgUp/PgDn`, `Home/End`, `Ctrl+B/I/Z/Y/C/X/V` |

---

## Formulas

| Category | Supported Functions |
| :--- | :--- |
| **Aggregation** | `SUM`, `AVG` / `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT` |
| **Logic** | `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `AND`, `OR`, `NOT`, `XOR` |
| **Math, Text & Date** | `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEIL`, `ABS`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `UPPER`, `LOWER`, `PROPER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `TODAY`, `NOW` |

Supports cross-sheet formulas (`=Sheet2!B4`), `$A$1` anchors, and live formula previews.

---

## API

### `<BahiSpreadsheet />` Props

| Prop | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `rows` | `number` | `50` | Initial row count. |
| `columns` | `number \| string[]` | `26` | Column count or custom headers. |
| `initialData` | `CellGrid` | `{}` | Initial cell values (`{ A1: 'Item' }`). |
| `initialSheets` | `SheetData[]` | `undefined` | Multi-sheet initial workbook state. |
| `enableFormulas` | `boolean` | `true` | Enable recursive formula evaluation. |
| `readOnly` | `boolean` | `false` | Disable edits, resizing, and imports. |
| `theme` / `isDark` | `'light' \| 'dark'` / `boolean` | `undefined` | Two-way controlled theme props. |
| `accentColor` | `string` | `'#4f46e5'` | Selection & highlight color. |
| `cellWidth` / `cellHeight` | `number` | `108` / `32` | Base cell width and height in px. |
| `headerWidth` | `number` | `52` | Row numbers column width in px. |
| `showToolbar` | `boolean` | `true` | Show top formatting toolbar. |
| `showFormulaBar` | `boolean` | `true` | Show formula bar & Name Box. |
| `showSheetTabs` | `boolean` | `true` | Show bottom sheet bar & quick adders. |
| `showThemeToggle` | `boolean` | `true` | Show Dark/Light icon toggle. |
| `showToolbarToggle` | `boolean` | `true` | Show the Hide/Show toolbar toggle at the top-right of the toolbar. Hiding collapses the toolbar so the grid takes the full space; a floating **Toolbar** pill restores it. Shortcut: `Ctrl+Shift+H` (web). |
| `initialToolbarHidden` | `boolean` | `false` | Start with the toolbar hidden (grid fills the space). |
| `onToolbarHiddenChange` | `(hidden: boolean) => void` | `undefined` | Called when the toolbar is hidden or shown via the toggle. |
| `persistKey` | `string \| null` | `'rn-bahi-workbook-v1'` | Storage persistence key (`null` disables). |
| `onChange` | `(data, activeSheet?) => void` | `undefined` | Called on value, size, or format change. |
| `onSheetsChange` | `(sheets, activeId) => void` | `undefined` | Called when sheets update. |
| `onSelectCell` | `(cellId, raw, comp) => void` | `undefined` | Called on selection change. |
| `onThemeChange` | `(theme) => void` | `undefined` | Called on theme toggle. |
| `onPickImportFile` | `() => Promise<ImportFilePayload \| null>` | `undefined` | Native mobile file picker handler. |
| `onExportFile` | `(payload) => Promise<boolean \| void>` | `undefined` | Native mobile file share/save handler. |
| `onImport` / `onExport` | `callback` | `undefined` | Import/export lifecycle notifications. |

### `BahiSpreadsheetRef` Methods

- **Cells & History**: `getCellValue(id)`, `getComputedValue(id)`, `setCellValue(id, val)`, `getCellFormat(id)`, `setCellFormat(id, fmt)`, `getData()`, `setData(grid)`, `selectCell(id)`, `clear()`, `undo()`, `redo()`
- **Dimensions & Sheets**: `addRows(count)`, `addColumns(count)`, `getSheets()`, `setActiveSheet(idOrName)`, `addSheet(name?)`
- **Import / Export**: `exportXLSX()`, `exportPDF()`, `exportCSV()`, `exportTSV()`, `exportExcelXML()`, `exportJSON()`, `exportAOA()`, `exportWorkbook()`, `importXLSX()`, `importCSV()`, `importTSV()`, `importAOA()`, `importExcelXML()`, `importJSON()`, `importWorkbook()`

---

## Docs & Example App

- [Technical Architecture Guide](docs/DOCUMENTATION.md) · [Architecture PDF](docs/rn-bahi-documentation.pdf) · [Benchmarks & Roadmap](docs/STRESS_TEST_AND_V2_ROADMAP.md)

```bash
npm run example:web     # Launch Web demo
npm run example:start   # Launch Expo Mobile demo (iOS / Android)
```

---

## License

MIT © [Ghost & Steel](https://github.com/ghost-n-steel)
