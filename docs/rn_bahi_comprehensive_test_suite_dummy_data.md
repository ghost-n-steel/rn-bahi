# `rn-bahi` Comprehensive Test Datasets & Agent Seed Suite

Use this document as a seed context for your **Antigravity** agent to test rendering, formula evaluation, CSV/JSON serialization, edge-case resilience, collaborative state mutations, and high-density virtualization in `rn-bahi`.

---

## 1. Expanded Multi-Sheet Workbook (`BahiKhata_FY26_27.json`)

Tests cross-sheet references (`=Ledger!F14`), Indian Rupee (`₹`) formatting, tax calculations (GST), dates, and conditional statuses.

```json
{
  "workbookId": "wb_assam_enterprises_2026",
  "activeSheet": "Ledger",
  "sheets": [
    {
      "id": "sheet_ledger",
      "name": "Ledger",
      "frozenRows": 1,
      "frozenCols": 2,
      "columns": [
        { "key": "A", "title": "Date", "width": 110, "type": "date" },
        { "key": "B", "title": "Voucher No", "width": 100, "type": "string" },
        { "key": "C", "title": "Party Name", "width": 180, "type": "string" },
        { "key": "D", "title": "Category", "width": 120, "type": "enum" },
        { "key": "E", "title": "Debit (₹)", "width": 130, "type": "currency" },
        { "key": "F", "title": "Credit (₹)", "width": 130, "type": "currency" },
        { "key": "G", "title": "GST (18%)", "width": 120, "type": "currency" },
        { "key": "H", "title": "Running Balance (₹)", "width": 160, "type": "currency" },
        { "key": "I", "title": "Status", "width": 110, "type": "badge" }
      ],
      "rows": [
        ["2026-10-01", "OP-001", "Opening Capital", "EQUITY", 0, 500000, 0, "=F2-E2", "VERIFIED"],
        ["2026-10-02", "VCH-101", "Brahmaputra Tea Estates", "PURCHASE", 85000, 0, "=E3*0.18", "=H2+F3-E3-G3", "PAID"],
        ["2026-10-04", "INV-201", "Kamakhya Retail Mart", "SALES", 0, 142000, "=F4*0.18", "=H3+F4-E4+G4", "PAID"],
        ["2026-10-06", "VCH-102", "Guwahati Logistics Hub", "FREIGHT", 14500, 0, "=E5*0.18", "=H4+F5-E5-G5", "PAID"],
        ["2026-10-09", "VCH-103", "NorthEast Packaging Co.", "SUPPLIES", 22400.50, 0, "=E6*0.18", "=H5+F6-E6-G6", "PENDING"],
        ["2026-10-12", "INV-202", "Silchar Wholesale Distributors", "SALES", 0, 198500.75, "=F7*0.18", "=H6+F7-E7+G7", "PAID"],
        ["2026-10-15", "VCH-104", "Jorhat Organic Growers", "PURCHASE", 64000, 0, "=E8*0.18", "=H7+F8-E8-G8", "OVERDUE"],
        ["2026-10-18", "EXP-011", "APDCL Commercial Power", "UTILITY", 8750, 0, 0, "=H8+F9-E9-G9", "PAID"],
        ["2026-10-21", "INV-203", "Dibrugarh Superstore", "SALES", 0, 112300, "=F10*0.18", "=H9+F10-E10+G10", "PENDING"],
        ["2026-10-24", "VCH-105", "Tezpur Cold Storage", "STORAGE", 19200, 0, "=E11*0.18", "=H10+F11-E11-G11", "PAID"],
        ["2026-10-27", "EXP-012", "Staff Payroll - October", "PAYROLL", 125000, 0, 0, "=H11+F12-E12-G12", "VERIFIED"],
        ["2026-10-30", "INV-204", "Shillong Highland Foods", "SALES", 0, 89450.25, "=F13*0.18", "=H12+F13-E13+G13", "PAID"],
        ["TOTAL", "", "", "", "=SUM(E2:E13)", "=SUM(F2:F13)", "=SUM(G2:G13)", "=H13", "=IF(H13>0,\"SURPLUS\",\"DEFICIT\")"]
      ]
    },
    {
      "id": "sheet_summary",
      "name": "Executive_Summary",
      "rows": [
        ["Metric", "Formula", "Notes"],
        ["Total Revenue (Excl. GST)", "=Ledger!F14", "Pulled from Ledger Credit Total"],
        ["Total Expenses (Excl. GST)", "=Ledger!E14", "Pulled from Ledger Debit Total"],
        ["Net Closing Cash", "=Ledger!H14", "Final liquidity position"],
        ["Sales Count", "=COUNTIF(Ledger!D2:D13, \"SALES\")", "Number of sales invoices"],
        ["Average Sale Value", "=AVERAGEIF(Ledger!D2:D13, \"SALES\", Ledger!F2:F13)", "Mean invoice size"],
        ["Pending Receivables", "=SUMIF(Ledger!I2:I13, \"PENDING\", Ledger!F2:F13)", "Uncollected credit"]
      ]
    }
  ]
}
```

---

## 2. Large Inventory & Warehouse CSV Payload (25 Rows)

Tests CSV parser resilience: embedded commas inside quotes, escaped double quotes (`""`), multiline strings, Unicode characters, leading zeros in SKUs, negative adjustments, and blank cells.

```csv
SKU,Item_Name,Category,Supplier,Unit_Cost_INR,Selling_Price_INR,Stock_On_Hand,Reorder_Level,Valuation_Formula,Warehouse_Notes
"00101","Assam Orthodox Loose Leaf Tea (1kg)","Beverages","Brahmaputra Tea Estates",420.00,650.00,340,100,"=E2*G2","Store in cool, dry aisle B2"
"00102","Premium CTC Tea Dust, ""Gold Blend""","Beverages","Jorhat Organic Growers",280.50,440.00,520,150,"=E3*G3","High turnover item"
"00103","Bamboo Woven Storage Basket (Large)","Handicrafts","Nalbari Artisans Co-op",190.00,350.00,45,50,"=E4*G4","Low stock - trigger PO"
"00104","Muga Silk Stole - Handloom","Textiles","Sualkuchi Weavers Guild",2450.00,4200.00,18,20,"=E5*G5","Fragile: keep in moisture-free vault"
"00105","Bhoot Jolokia (Ghost Pepper) Pickle 250g","Condiments","Tezpur Spice Works",110.00,195.00,210,60,"=E6*G6","Batch #BJ-2026-09"
"00106","Joha Aromatic Rice (5kg Bag)","Grains","Barpeta Agro Farms",380.00,540.00,0,40,"=E7*G7","OUT OF STOCK\nExpected delivery: Monday"
"00107","Brass Bell Metal Bowl (Kanh)","Utensils","Sarthebari Metal Craft",680.00,1150.00,64,25,"=E8*G8","Includes authenticity certificate"
"00108","Organic Wildflower Honey (500g)","Condiments","Kaziranga Apiaries",230.00,390.00,135,40,"=E9*G9",""
"00109","Black Pepper Whole (1kg)","Spices","Karbi Anglong Organics",510.00,780.00,92,30,"=E10*G10",""
"00110","Turmeric Powder - Lakadong (500g)","Spices","Shillong Highland Foods",175.00,295.00,260,80,"=E11*G11","Curcumin > 7.5%"
"00111","Gamosa - Traditional Cotton (Red/White)","Textiles","Sualkuchi Weavers Guild",95.00,180.00,600,200,"=E12*G12","Festival season stock"
"00112","Terracotta Water Filter Pot (15L)","Homeware","Goalpara Pottery",450.00,799.00,22,15,"=E13*G13","Handle with care - fragile"
"00113","Cane Lounge Chair ""Brahmaputra""","Furniture","Guwahati Cane Works",1850.00,3100.00,8,10,"=E14*G14","Oversized item - Bay 4"
"00114","Mustard Oil - Cold Pressed (1L)","Oils","Nagaon Oil Mills",145.00,210.00,410,120,"=E15*G15",""
"00115","Bamboo Shoot Fermented Jar (300g)","Condiments","Dimapur Foods",85.00,150.00,75,30,"=E16*G16","Refrigerate after opening"
"00116","Eri Silk Shawl - Natural Ivory","Textiles","Kokrajhar Handlooms",1900.00,3400.00,14,15,"=E17*G17","Reorder pending approval"
"00117","Ginger Powder Dried (250g)","Spices","Karbi Anglong Organics",90.00,160.00,180,50,"=E18*G18",""
"00118","Japi - Decorative Wall Hat (18 inch)","Handicrafts","Nalbari Artisans Co-op",320.00,599.00,31,20,"=E19*G19",""
"00119","Green Tea Tulsi Infusion (100 Bags)","Beverages","Brahmaputra Tea Estates",160.00,275.00,290,75,"=E20*G20",""
"00120","Damaged/Written-Off Stock Adjustment","Adjustments","Internal",-1250.00,0.00,1,0,"=E21*G21","Audit write-off Q4"
```

---

## 3. Formula Engine Compatibility Matrix

Feed this into your formula parser test suite to verify operator precedence, nested functions, range expansions, and spreadsheet error codes.

| Cell Ref | Formula Input | Expected Output | Category Tested |
| :--- | :--- | :--- | :--- |
| `A1` | `=10 + 20 * 3` | `70` | Operator precedence (PEMDAS) |
| `A2` | `=(10 + 20) * 3` | `90` | Parentheses grouping |
| `A3` | `=2 ^ 3 + 4 * 2` | `16` | Exponentiation |
| `A4` | `=SUM(10, 20, 30, 40)` | `100` | Variadic arguments |
| `A5` | `=AVERAGE(10, 20, 30, 40)` | `25` | Statistical mean |
| `A6` | `=MIN(45, -12, 0, 99)` | `-12` | Negative bounds |
| `A7` | `=MAX(45, -12, 0, 99)` | `99` | Upper bounds |
| `A8` | `=ROUND(3.14159265, 3)` | `3.142` | Floating-point precision |
| `A9` | `=IF(A1>50, IF(A2=90, "PASS", "FAIL"), "LOW")` | `"PASS"` | Nested conditional logic |
| `A10` | `=AND(A1=70, OR(A2=10, A2=90))` | `TRUE` | Boolean combinators |
| `A11` | `=CONCAT("Bahi-", "Khata-", 2026)` | `"Bahi-Khata-2026"` | String concatenation |
| `A12` | `=LEN("बही-खाता")` | `8` | Multibyte Unicode length |
| `A13` | `=100 / 0` | `#DIV/0!` | Zero division error |
| `A14` | `=SQRT(-16)` | `#NUM!` | Invalid numeric domain |
| `A15` | `=NON_EXISTENT_FN(A1)` | `#NAME?` | Unknown identifier |
| `A16` | `=A17` | `#REF!` / `#CYCLE!` | Circular dependency detection |
| `A17` | `=A16` | `#REF!` / `#CYCLE!` | Circular dependency detection |
| `A18` | `="Text" + 5` | `#VALUE!` | Type coercion mismatch |

---

## 4. Edge Cases, Malformed Inputs & Boundary Stressors

Tests UI layout stability, text truncation/wrapping, RTL/Indic script rendering, and memory safety when fed unexpected cell values.

```json
{
  "boundaryTests": [
    { "id": "empty_null", "row": 0, "col": 0, "raw": null, "formatted": "" },
    { "id": "undefined_val", "row": 0, "col": 1, "raw": undefined, "formatted": "" },
    { "id": "whitespace_only", "row": 0, "col": 2, "raw": "     ", "formatted": "     " },
    { "id": "numeric_string", "row": 0, "col": 3, "raw": "'00012345", "formatted": "00012345" },
    { "id": "scientific_large", "row": 1, "col": 0, "raw": 9007199254740991, "formatted": "9,007,199,254,740,991" },
    { "id": "scientific_tiny", "row": 1, "col": 1, "raw": 0.0000000042, "formatted": "4.20E-09" },
    { "id": "indic_assamese", "row": 1, "col": 2, "raw": "অসমীয়া হিচাপ বহী ₹১,২৫,০০০", "formatted": "অসমীয়া হিচাপ বহী ₹১,২৫,০০০" },
    { "id": "indic_hindi", "row": 1, "col": 3, "raw": "दैनिक रोकड़ बही 📒", "formatted": "दैनिक रोकड़ बही 📒" },
    { "id": "rtl_arabic", "row": 2, "col": 0, "raw": "دفتر الأستاذ العام ١٢٣٤", "formatted": "دفتر الأستاذ العام ١٢٣٤" },
    { "id": "xss_injection", "row": 2, "col": 1, "raw": "<script>alert('xss')</script>", "formatted": "<script>alert('xss')</script>" },
    { "id": "formula_injection", "row": 2, "col": 2, "raw": "=cmd|' /C calc'!A0", "formatted": "#ERROR!" },
    { "id": "ultra_long_word", "row": 2, "col": 3, "raw": "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_OVERFLOW_TEST_STRING_WITHOUT_SPACES_END", "formatted": "..." }
  ]
}
```

---

## 5. Cell Styling & Conditional Formatting Payload

Tests background fills, borders, font weights, text alignment, number formatting masks, and merged cell spans.

```json
{
  "mergedRanges": [
    { "startRow": 0, "startCol": 0, "endRow": 0, "endCol": 5, "value": "QUARTERLY CONSOLIDATED BALANCE SHEET (FY 2026-27)" }
  ],
  "styledCells": {
    "A1": {
      "style": {
        "backgroundColor": "#1E293B",
        "color": "#F8FAFC",
        "fontWeight": "bold",
        "fontSize": 16,
        "textAlign": "center",
        "verticalAlign": "middle"
      }
    },
    "E14": {
      "value": 338850.5,
      "numberFormat": "₹#,##,##0.00",
      "style": {
        "backgroundColor": "#FEF2F2",
        "color": "#DC2626",
        "fontWeight": "bold",
        "borderTop": "1px solid #94A3B8",
        "borderBottom": "3px double #0F172A"
      }
    },
    "F14": {
      "value": 1042251.0,
      "numberFormat": "₹#,##,##0.00",
      "style": {
        "backgroundColor": "#F0FDF4",
        "color": "#16A34A",
        "fontWeight": "bold",
        "borderTop": "1px solid #94A3B8",
        "borderBottom": "3px double #0F172A"
      }
    }
  }
}
```

---

## 6. Multiplayer / Collaborative Event Stream (CRDT / OT Simulation)

Tests concurrent edits, remote cursor selections, row/column structural shifts (updating dependent formulas), and undo/redo history stacks.

```json
{
  "sessionId": "collab_room_9912",
  "initialState": {
    "A1": "100",
    "A2": "200",
    "A3": "=SUM(A1:A2)"
  },
  "events": [
    { "seq": 1, "ts": 173424100100, "userId": "u_anuj", "type": "CURSOR_MOVE", "cell": "A1", "color": "#2563EB" },
    { "seq": 2, "ts": 173424100250, "userId": "u_priya", "type": "RANGE_SELECT", "range": "A1:B3", "color": "#D97706" },
    { "seq": 3, "ts": 173424100400, "userId": "u_anuj", "type": "CELL_UPDATE", "cell": "A1", "oldVal": "100", "newVal": "500" },
    { "seq": 4, "ts": 173424100550, "userId": "u_priya", "type": "INSERT_ROW", "atIndex": 1, "expectedFormulaShift": { "A4": "=SUM(A1:A3)" } },
    { "seq": 5, "ts": 173424100700, "userId": "u_priya", "type": "CELL_UPDATE", "cell": "A2", "oldVal": "", "newVal": "300" },
    { "seq": 6, "ts": 173424100900, "userId": "u_anuj", "type": "UNDO", "targetSeq": 3 },
    { "seq": 7, "ts": 173424101100, "userId": "u_anuj", "type": "REDO", "targetSeq": 3 }
  ]
}
```

---

## 7. High-Density Performance Benchmark Script (10,000 × 100 = 1,000,000 Cells)

Give this generator to Antigravity to create synthetic datasets for profiling FlashList/RecyclerListView virtualization, 60fps scrolling, and dependency graph recalculation speed.

```typescript
export interface BenchmarkCell {
  row: number;
  col: number;
  ref: string;
  raw: string | number;
  type: 'number' | 'string' | 'formula';
}

export function generateMillionCellBenchmark(
  totalRows = 10000,
  totalCols = 100
): Map<string, BenchmarkCell> {
  const colToName = (index: number): string => {
    let name = '';
    let n = index;
    while (n >= 0) {
      name = String.fromCharCode((n % 26) + 65) + name;
      n = Math.floor(n / 26) - 1;
    }
    return name;
  };

  const sheet = new Map<string, BenchmarkCell>();

  for (let r = 0; r < totalRows; r++) {
    for (let c = 0; c < totalCols; c++) {
      const colLetter = colToName(c);
      const ref = `${colLetter}${r + 1}`;

      if (r === 0) {
        sheet.set(ref, {
          row: r,
          col: c,
          ref,
          raw: `Header_${colLetter}`,
          type: 'string',
        });
      } else if (c === totalCols - 1) {
        // Every row's last column computes a dynamic SUM across the row
        const prevCol = colToName(totalCols - 2);
        sheet.set(ref, {
          row: r,
          col: c,
          ref,
          raw: `=SUM(A${r + 1}:${prevCol}${r + 1})`,
          type: 'formula',
        });
      } else {
        const deterministicValue = Number((((r + 1) * 17 + (c + 1) * 31) % 5000 + 0.75).toFixed(2));
        sheet.set(ref, {
          row: r,
          col: c,
          ref,
          raw: deterministicValue,
          type: 'number',
        });
      }
    }
  }

  return sheet;
}
```