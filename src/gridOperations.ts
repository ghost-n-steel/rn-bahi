import { colIndexToLetter, colLetterToIndex, parseCellId } from './formulaEngine';
import { CellFormatMap, CellGrid } from './types';

export interface RangeBounds {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

export interface ClipboardPayload {
  rows: number;
  cols: number;
  rawValues: string[][];
  computedValues: string[][];
  formats: (CellFormatMap[string] | undefined)[][];
  isCut?: boolean;
  sourceBounds?: RangeBounds;
}

export interface ColumnStats {
  colLabel: string;
  totalRows: number;
  nonEmptyCount: number;
  numericCount: number;
  sum: number;
  average: number | null;
  min: number | null;
  max: number | null;
}

/**
 * Shifts cell references inside a formula when rows or columns are inserted/deleted.
 */
export function shiftFormulaReferences(
  formula: string,
  axis: 'row' | 'col',
  atIndex: number, // 1-based for row, 0-based for col
  delta: number
): string {
  if (!formula.startsWith('=')) return formula;

  // Split by string literals "..." so we never corrupt quoted text
  const segments = formula.split(/("(?:[^"]|"")*")/g);
  for (let sIdx = 0; sIdx < segments.length; sIdx++) {
    if (sIdx % 2 === 1) continue; // inside string literal
    segments[sIdx] = segments[sIdx].replace(
      /(?:('[^']+'!|[A-Za-z0-9_]+!))?(\$?)([A-Z]{1,4})(\$?)([1-9][0-9]*)/g,
      (full, sheetPrefix, colDollar, colLetters, rowDollar, rowStr) => {
        if (sheetPrefix) return full;

        const colIdx = colLetterToIndex(colLetters);
        const rowNum = parseInt(rowStr, 10);

        if (axis === 'row') {
          if (delta < 0) {
            const delStart = atIndex;
            const delEnd = atIndex + Math.abs(delta) - 1;
            if (rowNum >= delStart && rowNum <= delEnd) return '#REF!';
            if (rowNum > delEnd) {
              return `${colDollar}${colLetters}${rowDollar}${rowNum + delta}`;
            }
          } else if (rowNum >= atIndex) {
            return `${colDollar}${colLetters}${rowDollar}${rowNum + delta}`;
          }
          return full;
        } else {
          if (delta < 0) {
            const delStart = atIndex;
            const delEnd = atIndex + Math.abs(delta) - 1;
            if (colIdx >= delStart && colIdx <= delEnd) return '#REF!';
            if (colIdx > delEnd) {
              return `${colDollar}${colIndexToLetter(colIdx + delta)}${rowDollar}${rowNum}`;
            }
          } else if (colIdx >= atIndex) {
            return `${colDollar}${colIndexToLetter(colIdx + delta)}${rowDollar}${rowNum}`;
          }
          return full;
        }
      }
    );
  }
  return segments.join('');
}

export function insertRowsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalRows: number,
  atRow1Based: number,
  count: number,
  rowHeights?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; rowCount: number; rowHeights?: Record<number, number> } {
  const n = Math.max(1, Math.floor(count));
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newRow = p.row >= atRow1Based ? p.row + n : p.row;
    const nextKey = `${p.col}${newRow}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(raw, 'row', atRow1Based, n)
        : raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newRow = p.row >= atRow1Based ? p.row + n : p.row;
    nextFormats[`${p.col}${newRow}`] = fmt;
  }

  let nextRowHeights: Record<number, number> | undefined = undefined;
  if (rowHeights) {
    nextRowHeights = {};
    for (const [k, h] of Object.entries(rowHeights)) {
      const r = Number(k);
      if (isNaN(r) || typeof h !== 'number') continue;
      nextRowHeights[r >= atRow1Based ? r + n : r] = h;
    }
  }

  return { data: nextData, formats: nextFormats, rowCount: totalRows + n, rowHeights: nextRowHeights };
}

export function deleteRowsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalRows: number,
  startRow1Based: number,
  count: number,
  rowHeights?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; rowCount: number; rowHeights?: Record<number, number> } {
  const safeCount = Math.max(1, Math.min(totalRows - 1, Math.floor(count)));
  const endRow = startRow1Based + safeCount - 1;
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (p.row >= startRow1Based && p.row <= endRow) continue;
    const newRow = p.row > endRow ? p.row - safeCount : p.row;
    const nextKey = `${p.col}${newRow}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(raw, 'row', startRow1Based, -safeCount)
        : raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (p.row >= startRow1Based && p.row <= endRow) continue;
    const newRow = p.row > endRow ? p.row - safeCount : p.row;
    nextFormats[`${p.col}${newRow}`] = fmt;
  }

  let nextRowHeights: Record<number, number> | undefined = undefined;
  if (rowHeights) {
    nextRowHeights = {};
    for (const [k, h] of Object.entries(rowHeights)) {
      const r = Number(k);
      if (isNaN(r) || typeof h !== 'number') continue;
      if (r >= startRow1Based && r <= endRow) continue;
      nextRowHeights[r > endRow ? r - safeCount : r] = h;
    }
  }

  return {
    data: nextData,
    formats: nextFormats,
    rowCount: Math.max(1, totalRows - safeCount),
    rowHeights: nextRowHeights,
  };
}

export function insertColsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalCols: number,
  atCol0Based: number,
  count: number,
  colWidths?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; colCount: number; colWidths?: Record<number, number> } {
  const n = Math.max(1, Math.floor(count));
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newColIdx = p.colIndex >= atCol0Based ? p.colIndex + n : p.colIndex;
    const nextKey = `${colIndexToLetter(newColIdx)}${p.row}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(raw, 'col', atCol0Based, n)
        : raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newColIdx = p.colIndex >= atCol0Based ? p.colIndex + n : p.colIndex;
    nextFormats[`${colIndexToLetter(newColIdx)}${p.row}`] = fmt;
  }

  let nextColWidths: Record<number, number> | undefined = undefined;
  if (colWidths) {
    nextColWidths = {};
    for (const [k, w] of Object.entries(colWidths)) {
      const c = Number(k);
      if (isNaN(c) || typeof w !== 'number') continue;
      nextColWidths[c >= atCol0Based ? c + n : c] = w;
    }
  }

  return { data: nextData, formats: nextFormats, colCount: totalCols + n, colWidths: nextColWidths };
}

export function deleteColsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalCols: number,
  startCol0Based: number,
  count: number,
  colWidths?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; colCount: number; colWidths?: Record<number, number> } {
  const safeCount = Math.max(1, Math.min(totalCols - 1, Math.floor(count)));
  const endCol = startCol0Based + safeCount - 1;
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (p.colIndex >= startCol0Based && p.colIndex <= endCol) continue;
    const newColIdx = p.colIndex > endCol ? p.colIndex - safeCount : p.colIndex;
    const nextKey = `${colIndexToLetter(newColIdx)}${p.row}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(raw, 'col', startCol0Based, -safeCount)
        : raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (p.colIndex >= startCol0Based && p.colIndex <= endCol) continue;
    const newColIdx = p.colIndex > endCol ? p.colIndex - safeCount : p.colIndex;
    nextFormats[`${colIndexToLetter(newColIdx)}${p.row}`] = fmt;
  }

  let nextColWidths: Record<number, number> | undefined = undefined;
  if (colWidths) {
    nextColWidths = {};
    for (const [k, w] of Object.entries(colWidths)) {
      const c = Number(k);
      if (isNaN(c) || typeof w !== 'number') continue;
      if (c >= startCol0Based && c <= endCol) continue;
      nextColWidths[c > endCol ? c - safeCount : c] = w;
    }
  }

  return {
    data: nextData,
    formats: nextFormats,
    colCount: Math.max(1, totalCols - safeCount),
    colWidths: nextColWidths,
  };
}

/**
 * Excel-style Move Cell / Range: moves values and formatting from `sourceBounds`
 * to `(destCol0Based, destRow1Based)` cleanly, expanding grid bounds if needed.
 */
export function moveRangeInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  sourceBounds: RangeBounds,
  destCol0Based: number,
  destRow1Based: number,
  totalRows: number,
  totalCols: number
): {
  data: CellGrid;
  formats: CellFormatMap;
  rowCount: number;
  colCount: number;
  newSelectedCell: string;
  newSelectionEnd?: string;
} {
  const height = sourceBounds.maxRow - sourceBounds.minRow + 1;
  const width = sourceBounds.maxCol - sourceBounds.minCol + 1;
  const clampedDestCol = Math.max(0, destCol0Based);
  const clampedDestRow = Math.max(1, destRow1Based);

  const dCol = clampedDestCol - sourceBounds.minCol;
  const dRow = clampedDestRow - sourceBounds.minRow;

  const newMinCol = clampedDestCol;
  const newMaxCol = clampedDestCol + width - 1;
  const newMinRow = clampedDestRow;
  const newMaxRow = clampedDestRow + height - 1;

  const newSelectedCell = `${colIndexToLetter(newMinCol)}${newMinRow}`;
  const newSelectionEnd =
    width === 1 && height === 1 ? undefined : `${colIndexToLetter(newMaxCol)}${newMaxRow}`;

  if (dCol === 0 && dRow === 0) {
    return {
      data,
      formats,
      rowCount: totalRows,
      colCount: totalCols,
      newSelectedCell,
      newSelectionEnd,
    };
  }

  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  const inRect = (c: number, r: number, b: RangeBounds) =>
    c >= b.minCol && c <= b.maxCol && r >= b.minRow && r <= b.maxRow;

  const destBounds: RangeBounds = {
    minCol: newMinCol,
    maxCol: newMaxCol,
    minRow: newMinRow,
    maxRow: newMaxRow,
  };

  // Copy untouched cells (outside both source and destination) first
  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (!inRect(p.colIndex, p.row, sourceBounds) && !inRect(p.colIndex, p.row, destBounds)) {
      nextData[key] = raw;
    }
  }
  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (!inRect(p.colIndex, p.row, sourceBounds) && !inRect(p.colIndex, p.row, destBounds)) {
      nextFormats[key] = fmt;
    }
  }

  // Move source cells & formats to destination
  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (inRect(p.colIndex, p.row, sourceBounds)) {
      const targetKey = `${colIndexToLetter(p.colIndex + dCol)}${p.row + dRow}`;
      nextData[targetKey] = raw;
    }
  }
  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (inRect(p.colIndex, p.row, sourceBounds)) {
      const targetKey = `${colIndexToLetter(p.colIndex + dCol)}${p.row + dRow}`;
      nextFormats[targetKey] = fmt;
    }
  }

  return {
    data: nextData,
    formats: nextFormats,
    rowCount: Math.max(totalRows, newMaxRow),
    colCount: Math.max(totalCols, newMaxCol + 1),
    newSelectedCell,
    newSelectionEnd,
  };
}

/**
 * Excel-style Move Row(s): moves contiguous block `[startRow .. startRow+count-1]`
 * so that its new starting row becomes `destStartRow` (1-based).
 */
export function moveRowsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalRows: number,
  startRow1Based: number,
  count: number,
  destStartRow1Based: number,
  rowHeights?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; newStartRow: number; rowHeights?: Record<number, number> } {
  const safeCount = Math.max(1, Math.min(totalRows, count));
  const maxStart = Math.max(1, totalRows - safeCount + 1);
  const clampedDest = Math.max(1, Math.min(maxStart, destStartRow1Based));
  const endRow = startRow1Based + safeCount - 1;

  if (clampedDest === startRow1Based) {
    return { data, formats, newStartRow: startRow1Based, rowHeights };
  }

  const mapRow = (r: number): number => {
    if (r >= startRow1Based && r <= endRow) {
      return clampedDest + (r - startRow1Based);
    }
    if (clampedDest < startRow1Based) {
      if (r >= clampedDest && r < startRow1Based) {
        return r + safeCount;
      }
    } else {
      const shiftEnd = clampedDest + safeCount - 1;
      if (r > endRow && r <= shiftEnd) {
        return r - safeCount;
      }
    }
    return r;
  };

  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedRow = mapRow(p.row);
    nextData[`${p.col}${mappedRow}`] = raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedRow = mapRow(p.row);
    nextFormats[`${p.col}${mappedRow}`] = fmt;
  }

  let nextRowHeights: Record<number, number> | undefined = undefined;
  if (rowHeights) {
    nextRowHeights = {};
    for (const [k, h] of Object.entries(rowHeights)) {
      const r = Number(k);
      if (isNaN(r) || typeof h !== 'number') continue;
      nextRowHeights[mapRow(r)] = h;
    }
  }

  return { data: nextData, formats: nextFormats, newStartRow: clampedDest, rowHeights: nextRowHeights };
}

/**
 * Excel-style Move Column(s): moves contiguous block `[startCol .. startCol+count-1]`
 * so that its new starting column becomes `destStartCol` (0-based).
 */
export function moveColsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalCols: number,
  startCol0Based: number,
  count: number,
  destStartCol0Based: number,
  colWidths?: Record<number, number>
): { data: CellGrid; formats: CellFormatMap; newStartCol: number; colWidths?: Record<number, number> } {
  const safeCount = Math.max(1, Math.min(totalCols, count));
  const maxStart = Math.max(0, totalCols - safeCount);
  const clampedDest = Math.max(0, Math.min(maxStart, destStartCol0Based));
  const endCol = startCol0Based + safeCount - 1;

  if (clampedDest === startCol0Based) {
    return { data, formats, newStartCol: startCol0Based, colWidths };
  }

  const mapCol = (c: number): number => {
    if (c >= startCol0Based && c <= endCol) {
      return clampedDest + (c - startCol0Based);
    }
    if (clampedDest < startCol0Based) {
      if (c >= clampedDest && c < startCol0Based) {
        return c + safeCount;
      }
    } else {
      const shiftEnd = clampedDest + safeCount - 1;
      if (c > endCol && c <= shiftEnd) {
        return c - safeCount;
      }
    }
    return c;
  };

  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedCol = mapCol(p.colIndex);
    nextData[`${colIndexToLetter(mappedCol)}${p.row}`] = raw;
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedCol = mapCol(p.colIndex);
    nextFormats[`${colIndexToLetter(mappedCol)}${p.row}`] = fmt;
  }

  let nextColWidths: Record<number, number> | undefined = undefined;
  if (colWidths) {
    nextColWidths = {};
    for (const [k, w] of Object.entries(colWidths)) {
      const c = Number(k);
      if (isNaN(c) || typeof w !== 'number') continue;
      nextColWidths[mapCol(c)] = w;
    }
  }

  return { data: nextData, formats: nextFormats, newStartCol: clampedDest, colWidths: nextColWidths };
}

/**
 * Sorts populated rows of the sheet by a target column (A->Z or Z->A), keeping empty rows at bottom.
 * Uses sparse indexing so sorting even a 1,000x1,000 sheet stays instant.
 */
export function sortSheetByColumn(
  data: CellGrid,
  formats: CellFormatMap,
  sortCol0Based: number,
  direction: 'asc' | 'desc',
  computedValues: Record<string, string>
): { data: CellGrid; formats: CellFormatMap } {
  const rowEntries = new Map<
    number,
    { cells: Array<{ col: string; raw: string }>; fmts: Array<{ col: string; fmt: CellFormatMap[string] }> }
  >();

  for (const [key, raw] of Object.entries(data)) {
    if (raw === '') continue;
    const p = parseCellId(key);
    if (!p) continue;
    let bucket = rowEntries.get(p.row);
    if (!bucket) {
      bucket = { cells: [], fmts: [] };
      rowEntries.set(p.row, bucket);
    }
    bucket.cells.push({ col: p.col, raw });
  }

  for (const [key, fmt] of Object.entries(formats)) {
    const p = parseCellId(key);
    if (!p) continue;
    let bucket = rowEntries.get(p.row);
    if (!bucket) {
      bucket = { cells: [], fmts: [] };
      rowEntries.set(p.row, bucket);
    }
    bucket.fmts.push({ col: p.col, fmt });
  }

  const sortColLetter = colIndexToLetter(sortCol0Based);
  const rowsList = Array.from(rowEntries.entries()).map(([origRow, bucket]) => {
    const sortKeyId = `${sortColLetter}${origRow}`;
    const comp = computedValues[sortKeyId] ?? data[sortKeyId] ?? '';
    return { origRow, sortText: comp.trim(), bucket };
  });

  rowsList.sort((a, b) => {
    const aEmpty = a.sortText === '';
    const bEmpty = b.sortText === '';
    if (aEmpty && bEmpty) return a.origRow - b.origRow;
    if (aEmpty) return 1;
    if (bEmpty) return -1;

    const aNum = Number(a.sortText.replace(/[$,%\s]/g, ''));
    const bNum = Number(b.sortText.replace(/[$,%\s]/g, ''));
    const aIsNum = !isNaN(aNum) && isFinite(aNum);
    const bIsNum = !isNaN(bNum) && isFinite(bNum);

    let cmp = 0;
    if (aIsNum && bIsNum) {
      cmp = aNum - bNum;
    } else if (aIsNum !== bIsNum) {
      cmp = aIsNum ? -1 : 1;
    } else {
      cmp = a.sortText.localeCompare(b.sortText, undefined, {
        numeric: true,
        sensitivity: 'base',
      });
    }
    return direction === 'asc' ? cmp : -cmp;
  });

  const targetRowSlots = rowsList.map((r) => r.origRow).sort((a, b) => a - b);
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  rowsList.forEach((item, idx) => {
    const targetRow = targetRowSlots[idx];
    for (const c of item.bucket.cells) {
      nextData[`${c.col}${targetRow}`] = c.raw;
    }
    for (const f of item.bucket.fmts) {
      nextFormats[`${f.col}${targetRow}`] = f.fmt;
    }
  });

  return { data: nextData, formats: nextFormats };
}

export function buildClipboardPayload(
  bounds: RangeBounds,
  data: CellGrid,
  computedValues: Record<string, string>,
  formats: CellFormatMap,
  isCut = false
): ClipboardPayload | null {
  const rowCount = bounds.maxRow - bounds.minRow + 1;
  const colCount = bounds.maxCol - bounds.minCol + 1;
  if (rowCount * colCount > 25000) return null;

  const rawValues: string[][] = [];
  const compValues: string[][] = [];
  const fmtValues: (CellFormatMap[string] | undefined)[][] = [];

  for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
    const rawRow: string[] = [];
    const compRow: string[] = [];
    const fmtRow: (CellFormatMap[string] | undefined)[] = [];
    for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
      const id = `${colIndexToLetter(c)}${r}`;
      const raw = data[id] || '';
      rawRow.push(raw);
      compRow.push(computedValues[id] ?? raw);
      fmtRow.push(formats[id] ? { ...formats[id] } : undefined);
    }
    rawValues.push(rawRow);
    compValues.push(compRow);
    fmtValues.push(fmtRow);
  }

  return {
    rows: rowCount,
    cols: colCount,
    rawValues,
    computedValues: compValues,
    formats: fmtValues,
    isCut,
    sourceBounds: bounds,
  };
}

export function payloadToTSV(payload: ClipboardPayload): string {
  return payload.computedValues
    .map((row) =>
      row
        .map((cell) =>
          cell.includes('\t') || cell.includes('\n') || cell.includes('"')
            ? `"${cell.replace(/"/g, '""')}"`
            : cell
        )
        .join('\t')
    )
    .join('\n');
}

export function parseTSVToGrid(text: string): string[][] {
  const normalized = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = normalized.endsWith('\n') ? normalized.slice(0, -1).split('\n') : normalized.split('\n');
  return lines.map((line) => line.split('\t'));
}

export function computeColumnStats(
  data: CellGrid,
  computedValues: Record<string, string>,
  col0Based: number,
  totalRows: number
): ColumnStats {
  const colLabel = colIndexToLetter(col0Based);
  let nonEmptyCount = 0;
  let numericCount = 0;
  let sum = 0;
  let min: number | null = null;
  let max: number | null = null;

  for (const [key, raw] of Object.entries(data)) {
    if (!raw) continue;
    const p = parseCellId(key);
    if (!p || p.colIndex !== col0Based || p.row > totalRows) continue;
    const val = computedValues[key] ?? raw;
    if (val === '') continue;
    nonEmptyCount++;
    const num = Number(val.replace(/[$,%\s]/g, ''));
    if (!isNaN(num) && isFinite(num)) {
      numericCount++;
      sum += num;
      if (min === null || num < min) min = num;
      if (max === null || num > max) max = num;
    }
  }

  return {
    colLabel,
    totalRows,
    nonEmptyCount,
    numericCount,
    sum: parseFloat(sum.toPrecision(10)),
    average: numericCount > 0 ? parseFloat((sum / numericCount).toPrecision(8)) : null,
    min,
    max,
  };
}
