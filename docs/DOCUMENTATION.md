# `rn-bahi` — Technical Architecture & Developer Documentation

**Organization:** Ghost & Steel  
**Package:** `rn-bahi` (`v1.0.0`)  
**Platforms:** iOS · Android · Web (React Native & Expo)  
**License:** MIT

---

## Table of Contents

1. [Overview & Design Philosophy](#1-overview--design-philosophy)
2. [Libraries, Dependencies & Tooling Stack](#2-libraries-dependencies--tooling-stack)
3. [Where the Code Starts & Runs (Execution Flow)](#3-where-the-code-starts--runs-execution-flow)
4. [Repository & Source File Breakdown](#4-repository--source-file-breakdown)
5. [Core Engine Architecture](#5-core-engine-architecture)
   - [5.1 2D Viewport Virtualization](#51-2d-viewport-virtualization)
   - [5.2 Recursive-Descent Formula Engine](#52-recursive-descent-formula-engine)
   - [5.3 Multi-Sheet Workbook, Undo/Redo & Persistence](#53-multi-sheet-workbook-undoredo--persistence)
   - [5.4 Visual Cell Borders, Formatting & Themes](#54-visual-cell-borders-formatting--themes)
   - [5.5 Selection, Drag-to-Move & Row/Column Operations](#55-selection-drag-to-move--rowcolumn-operations)
   - [5.6 Cross-Platform Input: Web Keyboard/Menus vs. Mobile Touch](#56-cross-platform-input-web-keyboardmenus-vs-mobile-touch)
   - [5.7 Multi-Format Import & Export Interop](#57-multi-format-import--export-interop)
6. [Public API Reference](#6-public-api-reference)
7. [Build, Typecheck & Run Commands](#7-build-typecheck--run-commands)

---

## 1. Overview & Design Philosophy

`rn-bahi` is a touch-first and desktop-web-ready spreadsheet component library for React Native. Its primary goal is delivering a full ledger and spreadsheet experience—2D-virtualized grid scaling to **1,000 × 1,000+ cells**, multi-sheet tabs, visual border diagrams, Excel-style range moving, full keyboard control, mobile touch hold-to-select, real binary Excel `.xlsx` / JSON / PDF / CSV / TSV / HTML / XML import & export powered by **SheetJS (`@e965/xlsx`)** plus built-in custom parsers and a pure-JS PDF 1.4 writer, and a 30+ function formula engine—with **zero native linking required** and **zero `eval()` usage**.

All grid rendering and gestures run purely on standard `react` and `react-native` primitives (`View`, `Text`, `TextInput`, `ScrollView`, `FlatList`, `Pressable`, `TouchableOpacity`, `Modal`, `KeyboardAvoidingView`, `useWindowDimensions`), compiled cleanly with strict TypeScript.

---

## 2. Libraries, Dependencies & Tooling Stack

### Core Library (`package.json`)

| Dependency Category | Package | Version / Constraint | Purpose |
| :--- | :--- | :--- | :--- |
| **Runtime Dependencies** | `@e965/xlsx` | `^0.20.3` | SheetJS pure-JS workbook engine for binary `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods` import/export. |
| **Built-in Interop** | `src/interop.ts` | Built-in | Pure-JS RFC 4180 delimited CSV/TSV/TXT parser, HTML `<table>` extractor, SpreadsheetML XML, JSON workbooks, and multi-page PDF 1.4 generator. |
| **Peer Dependencies** | `react` | `>=18.0.0` | Component hooks, memoization (`memo`, `useCallback`, `useMemo`), refs. |
| **Peer Dependencies** | `react-native` | `>=0.70.0` | Cross-platform UI primitives (`FlatList`, `ScrollView`, `Modal`, `Pressable`, `Platform`). |
| **Dev Dependencies** | `typescript` | `^5.9.3` | Strict TypeScript compilation (`tsc` -> `lib/`). |
| **Dev Dependencies** | `@types/react` | `~19.3.0` | React TypeScript definitions. |
| **Dev Dependencies** | `react` | `^19.3.0` | Local typechecking environment. |
| **Dev Dependencies** | `react-native` | `^0.88.1` | Local typechecking against RN core types. |

### Example & Test Runner App (`example/package.json`)

| Package | Version | Role |
| :--- | :--- | :--- |
| `expo` | `^58.0.25` | Expo SDK host runtime for Web, Android, and iOS. |
| `expo-document-picker` | `~58.0.5` | Native Android/iOS internal storage document picker wired to `onPickImportFile`. |
| `expo-file-system` | `~58.0.16` | Reads picked files (`new File(uri).bytes()`) and writes exported files to `Paths.cache`. |
| `expo-sharing` | `~58.0.24` | Opens the OS native share/save sheet (`Sharing.shareAsync`) for exported `.xlsx`/`.csv`/`.json` files on mobile via `onExportFile`. |
| `expo-status-bar` | `^2.1.0` | Status bar integration in the example container. |
| `@e965/xlsx` | `^0.20.3` | Runtime Excel binary spreadsheet interop dependency resolved from `example/node_modules`. |
| `react` / `react-dom` | `^19.3.0` / `^19.3.1` | React runtime & DOM renderer for Web. |
| `react-native` | `^0.88.1` | Native mobile engine (Android/iOS). |
| `react-native-web` | `^0.21.4` | Translates RN primitives (`View`, `FlatList`, `ScrollView`, `Modal`) to Web DOM nodes. |
| `rn-bahi` | `file:..` | Local workspace link to the parent library. |
| `@babel/core` | `^7.25.2` | JavaScript/JSX transpilation for Metro bundler. |
| `typescript` | `^5.3.3` | Strict typecheck (`npx tsc --noEmit`) inside `example/`. |

---

## 3. Where the Code Starts & Runs (Execution Flow)

### A. As a Published / Consumed Library

`package.json` defines two entry targets depending on the consumer's bundler:

```json
{
  "main": "lib/index.js",
  "react-native": "src/index.ts",
  "types": "lib/index.d.ts"
}
```

1. **Metro / React Native Bundlers** read `"react-native": "src/index.ts"` directly for live TypeScript compilation.
2. **Standard Node / TypeScript / GitHub Consumers** resolve `"main": "lib/index.js"` and `"types": "lib/index.d.ts"`, prebuilt from `src/` into `lib/` via `npm run build` (`tsc`) and tracked in git.
3. **`src/index.ts`** re-exports:
   - `BahiSpreadsheet` (from `src/BahiSpreadsheet.tsx`)
   - Coordinate & formula helpers (`colIndexToLetter`, `colLetterToIndex`, `computeSheetValues`, `evaluateFormula`, `formatDisplayValue`, `parseCellId`, `parseCellRange`, `resolveTokens` from `src/formulaEngine.ts`)
   - Import/export interop helpers (`serializeWorkbookXLSX`, `parseWorkbookXLSX`, `serializeWorkbookPDF`, `parseWorkbookHTML`, `parseSpreadsheetInput`, `sheetToAOA`, `aoaToCellGrid`, `cellGridToRecords`, `recordsToCellGrid`, `exportCSV`, `exportTSV`, `serializeWorkbookJSON`, `parseWorkbookJSON`, `serializeWorkbookExcelXML`, `parseWorkbookExcelXML`, `detectAndParseSpreadsheet`, etc. from `src/interop.ts`)
   - All public TypeScript interfaces (`src/types.ts`)

### B. Running the Included Example App (`example/`)

1. Commands run from `D:\rn-bahi`:
   - `npm run example:web` -> `npm --prefix example run web` -> `expo start --web`
   - `npm run example:start` -> `expo start` (scan QR in Expo Go for Android / iOS)
2. **Boot Sequence**:
   - Expo loads `node_modules/expo/AppEntry.js`, which mounts `example/App.tsx`.
   - `example/App.tsx` wraps `<BahiSpreadsheet rows={50} columns={26} />` inside a `<SafeAreaView>` with Android status bar & bottom navigation clearance (`paddingTop`, `paddingBottom: 24`), and wires `onPickImportFile` (`expo-document-picker` + `expo-file-system`) & `onExportFile` (`expo-file-system` + `expo-sharing`) for native mobile storage.
   - `example/metro.config.js` configures:
     - `watchFolders = [workspaceRoot]` so edits in `src/` hot-reload immediately.
     - `extraNodeModules['rn-bahi'] = '../src'` so Metro imports live TypeScript source directly.
     - `blockList` preventing duplicate `react` or `react-native` instances from root `node_modules/`.

```text
  example/App.tsx (expo-document-picker + expo-file-system + expo-sharing hooks on native)
        │
        ▼ (resolved via example/metro.config.js -> ../src)
  src/index.ts
        ├──► src/BahiSpreadsheet.tsx   (UI, Virtualized Grid, Gestures, Keyboard, Popovers, Web <input type="file">)
        │         ├──► src/formulaEngine.ts   (Parser, Evaluator, Dependency Cycle Guard)
        │         ├──► src/gridOperations.ts  (Insert/Delete/Move/Sort/Shift Formulas)
        │         ├──► src/interop.ts         (SheetJS @e965/xlsx, JSON, PDF 1.4, HTML tables, RFC 4180 CSV/TSV/TXT, Excel XML)
        │         ├──► src/storage.ts         (In-memory + Web localStorage Persistence)
        │         ├──► src/constants.ts       (Palette Colors, Zoom Levels, Formula Catalog)
        │         └──► src/types.ts           (Props, Ref, SheetData, CellFormat, Interop Types)
```

---

## 4. Repository & Source File Breakdown

| File Path | Approx. Size | Responsibility |
| :--- | :--- | :--- |
| `src/index.ts` | ~35 lines | Public package barrel exports (`BahiSpreadsheet`, formula helpers, interop helpers, types). |
| `src/BahiSpreadsheet.tsx` | ~8,420 lines | Main `forwardRef` component: toolbar (including Import/Export controls & Web dropzone), formula bar, virtualized 2D grid, cell/row/col headers, drag-and-drop move, hold-to-select touch handler, Web keyboard controller, anchored dropdowns, context menus, border diagram engine, mobile two-tier bottom bar, and `StyleSheet`. |
| `src/formulaEngine.ts` | ~1,425 lines | Lexer/tokenizer, recursive-descent formula evaluator (`evaluateFormula`, `computeSheetValues`), `A1` / `$A$1` / `Sheet2!A1` reference resolver, DFS cycle guard (`#CIRCULAR!`), and `formatDisplayValue` (currency, percent, decimals). |
| `src/gridOperations.ts` | ~639 lines | Pure state transforms for inserting/deleting rows and columns, moving cell ranges / row blocks / column blocks, sorting columns A–Z / Z–A, column statistics, and `shiftFormulaReferences` (keeps formulas consistent after structural moves). |
| `src/interop.ts` | ~930 lines | Import/export engine using `@e965/xlsx` (SheetJS `.xlsx`/`.xls`/`.ods`) and JSON alongside custom built-in RFC 4180 CSV/TSV/TXT parsers, HTML `<table>` extractor, pure-JS PDF 1.4 binary writer, Excel SpreadsheetML XML, 2D AOA (`sheetToAOA`/`aoaToCellGrid`), and `parseSpreadsheetInput`. |
| `src/storage.ts` | 87 lines | Workbook persistence layer using `memoryStore` (`Map`) for fast cross-tab mounts + debounced Web `localStorage` writes (`300ms`) + `flushWorkbook` on `beforeunload`/`visibilitychange`. |
| `src/constants.ts` | 31 lines | `PALETTE_COLORS` (40 swatches), `ZOOM_LEVELS` (`75, 90, 100, 125, 150`), and `FORMULA_CATALOG` for the collapsible quick-insert banner. |
| `src/types.ts` | ~245 lines | TypeScript types: `CellGrid`, `CellFormat`, `CellBorderType`, `SheetData`, `WorkbookExportData`, `ImportFilePayload`, `ExportFilePayload`, `ExportXLSXOptions`, `BahiSpreadsheetProps`, `BahiSpreadsheetRef`. |
| `example/App.tsx` | ~86 lines | Demo wrapper with theme sync, Android/iOS safe-area container padding, and native `expo-document-picker` / `expo-file-system` / `expo-sharing` integration. |
| `example/metro.config.js` | 33 lines | Monorepo-style Metro configuration binding `'rn-bahi'` -> `../src`. |

---

## 5. Core Engine Architecture

### 5.1 2D Viewport Virtualization

Rendering 1,000 × 1,000 (`1,000,000`) cells directly causes severe Yoga layout thrashing and OOM crashes. `rn-bahi` solves this with dual-axis windowing:

1. **Vertical Virtualization (`FlatList`)**:
   - Driven by `rowIndices` (`1..currentRows`) with deterministic `getItemLayout` (`length: scaledCellHeight`, `offset: scaledCellHeight * index`).
   - Synchronized scrolling copies `FlatList` `scrollY` directly to the pinned left `rowHeaderScrollRef` (`rowHeaderTopSpacer` / `rowHeaderBottomSpacer` mirror visible rows without mounting off-screen row headers).
2. **Horizontal Windowing (`colWindow` + Spacers)**:
   - On horizontal `ScrollView` `onScroll`, `colWindow` (`{ start, end }`) is computed from `scrollXRef`, `gridSize.width`, and `scaledCellWidth` with `OVERSCAN_COLS = 3`.
   - `GridRow` and column headers render only columns in `[colWindow.start, colWindow.end]`, padded left by a single fixed-width spacer `<View style={{ width: visibleColStart * cellWidth }} />`.
3. **Zero-Churn Memoization (`stateRef`)**:
   - `GridCell` and `GridRow` are wrapped in `React.memo`.
   - Callbacks (`handlePressCell`, `handleCellMouseDown`, `handleCellMouseEnter`, `handleCellTouchHoldStart`, etc.) remain referentially stable via `useCallback(..., [])` reading mutable `stateRef.current`, avoiding re-rendering all visible cells on selection or scroll changes.

---

### 5.2 Recursive-Descent Formula Engine

Implemented in `src/formulaEngine.ts` **without `eval()` or `new Function()`**:

1. **Parsing & Tokenization**:
   - Coordinates support base-26 multi-letter columns (`A`–`Z`, `AA`–`ALL`, etc.), optional `$` anchors (`$A$1`), ranges (`A1:D10`, capped safely at 50,000 cells per explicit expansion), and cross-sheet syntax (`Sheet2!B4` or `'Expenses Q4'!B4`).
2. **Evaluation Pipeline (`computeSheetValues`)**:
   - Recursively evaluates every formula cell using a `visited` set (`#CIRCULAR!` returned immediately if a cycle is detected) and caches resolved values across the active sheet pass.
   - Operator precedence: unary (`+`, `-`) -> power (`^`) -> multiplicative (`*`, `/`) -> additive (`+`, `-`) -> comparison (`=`, `<>`, `!=`, `<`, `<=`, `>`, `>=`).
3. **Supported Functions (30+)**:
   - **Aggregations**: `SUM`, `AVG` / `AVERAGE`, `COUNT`, `COUNTA`, `COUNTBLANK`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT`.
   - **Conditionals & Logic**: `IF`, `IFS`, `IFERROR`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `AND`, `OR`, `NOT`, `XOR`.
   - **Math & Rounding**: `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEIL`, `ABS`, `MOD`, `POWER`, `SQRT`.
   - **Text & Dates**: `CONCAT` / `CONCATENATE`, `UPPER`, `LOWER`, `PROPER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `TODAY`, `NOW`.
4. **Display Formatting (`formatDisplayValue`)**:
   - Formats numbers with configurable `numberFormat` (`general`, `currency`, `percent`, `number`) and `decimals` (`0..6`).

---

### 5.3 Multi-Sheet Workbook, Undo/Redo & Persistence

- **Workbook State**: `sheets: SheetData[]`, each holding independent `id`, `name`, sparse `data: CellGrid`, `formats: CellFormatMap`, `rowCount`, `colCount`, `tabColor`, `selectedCell`, and `selectionEnd`.
- **Per-Sheet History**: `undoMap` and `redoMap` store up to 50 immutable `{ data, formats }` snapshots per `sheetId`.
- **Persistence (`src/storage.ts`)**:
  - `loadWorkbook(persistKey)` hydrates from `memoryStore` or Web `localStorage` on mount.
  - `saveWorkbook` writes synchronously to `memoryStore` (preserving state immediately across native tab switches) and debounces Web `localStorage` serialization (`300ms`).
  - `flushWorkbook` runs on unmount, `beforeunload`, and `visibilitychange` so edits are never lost on page close.

---

### 5.4 Visual Cell Borders, Formatting & Themes

- **10 Visual Border Modes (`BorderDiagramIcon` + `BORDER_PRESETS`)**:
  - `all`, `inner`, `horizontal`, `vertical`, `box` (Outer), `left`, `top`, `right`, `bottom`, plus `none` (`Clear`).
  - `applyBorderToSelection` resolves multi-cell selection edge masks cleanly (only applying `borderTop` on `r === minRow`, `borderBottom` on `r === maxRow`, `borderLeft` on `c === minCol`, `borderRight` on `c === maxCol`, or shared interior dividers for `inner`/`horizontal`/`vertical`).
  - Default gridlines use crisp `1px` borders (`#d4d4d8` light / `#2e2e33` dark) so fractional DPI rounding never hides cell borders on mobile devices.
- **Themes**: Single-icon `☀` / `☾` toggle and two-way controlled `theme` / `isDark` props switch between Zinc/Indigo Light and Dark palettes and save theme preference automatically when uncontrolled.

---

### 5.5 Selection, Drag-to-Move & Row/Column Operations

- **Unified Range Selection**: Selection is stored as anchor `selectedCell` + optional `selectionEnd`; `getSelectionBounds` normalizes `{ minCol, maxCol, minRow, maxRow }`. Live `Sum` and `Avg` range stats compute automatically for multi-cell numeric selections.
- **Excel-Style Edge-Grab Move**:
  - Hovering any outer edge of a selected cell/range switches the Web cursor to `grab` (`isPointerOnSelectionEdge`).
  - Dragging moves the block (`commitCellRangeMove`, `commitRowBlockMove`, `commitColBlockMove`) and highlights the destination with a dashed emerald preview border.
- **Formula Shifting (`shiftFormulaReferences` in `src/gridOperations.ts`)**:
  - Inserting or deleting rows/columns automatically updates relative & mixed cell references across existing formulas (returning `#REF!` only when a referenced row/column is deleted), while preserving quoted string literals.

---

### 5.6 Cross-Platform Input: Web Keyboard/Menus vs. Mobile Touch

- **Web Keyboard Grid Controller (`useEffect` on `window` `keydown`)**:
  - Works immediately on load, after clicking any cell, and after toolbar actions without requiring prior text entry (automatically yields whenever an `<input>`, `<textarea>`, `<select>`, `contentEditable`, inline editor, or popover menu is active).
  - Supports `ArrowUp/Down/Left/Right`, `Shift+Arrow` (extend selection), `Tab` / `Shift+Tab`, `Enter` / `Shift+Enter`, `PageUp` / `PageDown`, `Home` / `End`, `Ctrl+Home` / `Ctrl+End`, `F2`, `Delete`/`Backspace`, and `Ctrl+Z/Y/B/I/C/X/V/\`, plus direct typing into cells.
- **Anchored Keyboard-Navigable Dropdowns & Context Menus**:
  - `≡` (**All Sheets**), `Sheet1 ▾` (**Sheet Menu** with color swatches & reorder), `↓ Export ▾`, `⊞` (**Borders**), `Text/Fill Color`, `Zoom`, and right-click cell/row/column **Context Menus** anchor cleanly to their trigger via `capturePopoverAnchor` on Web without dimming the entire viewport.
  - Capture-phase `window` `keydown` controls list menus (1-col) and swatch grids (5-col / 8-col) via `ArrowUp`/`ArrowDown`/`ArrowLeft`/`ArrowRight`, `PageUp`/`PageDown`/`Home`/`End`, `Enter`/`Space`, and `Escape`, with automatic `ScrollView` scroll-into-view (`scrollMenuHighlightIntoView`). It automatically yields when typing inside the `Import` modal `<TextInput>`.
- **Mobile Hold-and-Move Touch Selection & Responsive Two-Tier Dock**:
  - `isCompact = Platform.OS !== 'web' || windowWidth < 680` switches the bottom bar into a two-tier touch layout with elevated Android bottom safe-area clearance (`paddingBottom: 24` in both `sheetCompactTabRow` and `example/App.tsx`).
  - **Hold-and-Slide Selection**: Holding any cell (`onLongPress`, `300ms`) enters touch selection mode (`scrollEnabled={false}` locks `ScrollView`/`FlatList`), measures the grid origin (`measureInWindow`), converts finger movement (`onTouchMove`) to `(colIdx, rowNum)` across cells, and displays a live `Selecting A1:B5` indicator pill. Lifting without moving opens the cell context menu on mobile.

---

### 5.7 Multi-Format Import & Export Interop

Implemented in `src/interop.ts` using **`@e965/xlsx` (SheetJS)** & JSON alongside custom built-in CSV/TSV/TXT, HTML, XML, and PDF 1.4 engines:

- **Export Menu (`↓ Export ▾`)**: Exports binary Excel Workbook (`.xlsx` via SheetJS with formulas & number formats), multi-page **PDF Document (`.pdf`)**, evaluated CSV, CSV with raw formulas (`=SUM(...)`), TSV, multi-sheet Excel SpreadsheetML `.xls` XML, and lossless multi-sheet JSON (`WorkbookExportData`).
- **Direct Import Picker + Google Sheets–Style Dialog (`↑ Import`)**:
  - **Direct File Picker**: Clicking `↑ Import` opens the computer/device file browser immediately (mounted `<input type="file">` on Web; `onPickImportFile` -> `expo-document-picker` on native mobile).
  - **Format-Adaptive Import Dialog**: Upon selecting a file, opens a centered **Import file** dialog with concise descriptions: **Import location** dropdown (`Create new spreadsheet`, `Insert new sheet(s)`, `Replace spreadsheet`, `Replace current sheet`, `Append to current sheet`, `Replace data at selected cell`), plus **Separator type** (`Detect automatically`, `Tab`, `Comma`, `Semicolon`, `Custom`) and **Convert text to numbers, dates, and formulas** for `.csv`/`.tsv`/`.txt` files.
  - **Auto-Detection (`parseSpreadsheetInput`)**: Inspects ZIP (`PK\x03\x04`) and OLE2 (`D0CF11E0`) magic bytes or filename hints to route binary workbooks to `@e965/xlsx`, JSON/NDJSON to `parseWorkbookJSON`, HTML tables to `parseWorkbookHTML`, XML to `parseWorkbookExcelXML`, and delimited text to our built-in RFC 4180 parser `parseDelimitedText`.
- **Standard Library Interop (SheetJS / ExcelJS / Google Sheets)**: `exportXLSX` / `importXLSX`, `exportAOA` / `importAOA`, `sheetToAOA`, `aoaToCellGrid`, `cellGridToRecords`, and `recordsToCellGrid` map directly to 2D arrays, keyed records, and binary Excel buffers.

---

## 6. Public API Reference

### `<BahiSpreadsheet />` Props

| Prop | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `rows` | `number` | `50` | Initial row count per sheet. |
| `columns` | `number \| string[]` | `26` | Initial column count (`A..Z`, `AA..`) or custom headers. |
| `initialData` | `CellGrid` | `{}` | Initial key-value map (`{ A1: '100', B1: '=A1*2' }`) for `Sheet1`. |
| `initialSheets` | `SheetData[]` | `undefined` | Initial multi-sheet workbook state. |
| `onChange` | `(data: CellGrid, sheet?: SheetData) => void` | `undefined` | Fired on active sheet data or format changes. |
| `onSheetsChange` | `(sheets: SheetData[], activeId: string) => void` | `undefined` | Fired when sheets are added, renamed, reordered, or edited. |
| `onSelectCell` | `(cellId, raw, computed) => void` | `undefined` | Fired when the primary selected cell changes. |
| `onThemeChange` | `(theme: 'light' \| 'dark') => void` | `undefined` | Fired when user toggles Light/Dark mode. |
| `onExport` | `(payload: ExportFilePayload) => void` | `undefined` | Fired when user triggers an export from the UI. |
| `onExportFile` | `(payload: ExportFilePayload) => Promise<boolean \| void> \| boolean \| void` | `undefined` | Optional native mobile file save/share handler (`expo-file-system` + `expo-sharing`). |
| `onPickImportFile` | `() => Promise<ImportFilePayload \| null>` | `undefined` | Optional native mobile file picker handler (`expo-document-picker` + `expo-file-system`). |
| `onImport` | `(result: { format, sheetCount, rowCount, colCount }) => void` | `undefined` | Fired whenever data or sheets are imported. |
| `enableFormulas` | `boolean` | `true` | Enables recursive formula evaluation. |
| `accentColor` | `string` | `'#4f46e5'` | Active selection border and header highlight color. |
| `cellWidth` / `cellHeight` | `number` | `108` / `32` | Base unscaled cell width and row height in pixels. |
| `headerWidth` | `number` | `52` | Width of the pinned row-index header column. |
| `showToolbar` / `showFormulaBar` / `showSheetTabs` / `showThemeToggle` | `boolean` | `true` | Visibility toggles for UI chrome sections. |
| `persistKey` | `string \| null` | `'rn-bahi-workbook-v1'` | Storage persistence key (`null` disables persistence). |
| `readOnly` | `boolean` | `false` | Locks the spreadsheet against user edits. |
| `theme` / `isDark` | `'light' \| 'dark'` / `boolean` | `undefined` | Controlled color theme props (supports two-way updates). |

### Imperative `BahiSpreadsheetRef` Methods

`getCellValue(id)`, `getComputedValue(id)`, `setCellValue(id, val)`, `getCellFormat(id)`, `setCellFormat(id, fmt)`, `getData()`, `setData(grid)`, `selectCell(id)`, `clear()`, `undo()`, `redo()`, `addRows(n)`, `addColumns(n)`, `getSheets()`, `setActiveSheet(idOrName)`, `addSheet(name?)`, `exportXLSX(opts?)`, `exportPDF(opts?)`, `exportCSV(opts?)`, `exportTSV(opts?)`, `exportJSON(pretty?)`, `exportExcelXML()`, `exportAOA(opts?)`, `exportWorkbook()`, `importXLSX(binOrB64, opts?)`, `importCSV(csv, opts?)`, `importTSV(tsv, opts?)`, `importAOA(rows, opts?)`, `importJSON(jsonOrWb, opts?)`, `importWorkbook(wb, opts?)`, `importExcelXML(xml, opts?)`.

---

## 7. Build, Typecheck & Run Commands

| Task | Command (from repo root) | Output / Purpose |
| :--- | :--- | :--- |
| Build library JS + `.d.ts` | `npm run build` | Compiles `src/` into `lib/` via `tsc`. |
| Typecheck example app | `npx --prefix example tsc --noEmit` | Validates strict types against Expo/RN Web/Native. |
| Run Web dev server | `npm run example:web` | Starts Expo Metro Web preview. |
| Run Mobile dev server | `npm run example:start` | Starts Expo Go bundler for iOS / Android. |
| Export production Web bundle | `npx expo export -p web` *(in `example/`)* | Bundles full Web JS/HTML into `example/dist/`. |
