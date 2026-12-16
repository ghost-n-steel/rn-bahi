import {
  MAX_EXCEL_COLS,
  MAX_EXCEL_ROWS,
  colIndexToLetter,
  colLetterToIndex,
  formatSheetPrefix,
  parseCellId,
  parseSpreadsheetNumber,
} from './formulaEngine';
import { CellFormat, CellFormatMap, CellGrid, MergedRange, SheetData } from './types';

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
  formats: (CellFormat | undefined)[][];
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

export interface ShiftFormulaOptions {
  targetSheetName?: string;
  currentSheetName?: string;
}

interface ScannedRef {
  startIndex: number;
  endIndex: number;
  raw: string;
  rawSheetPrefix: string;
  sheetName?: string;
  isRange: boolean;
  leftAbsCol: boolean;
  leftColIndex: number;
  leftAbsRow: boolean;
  leftRow: number;
  rightPrefixAfterColon: string;
  rightAbsCol?: boolean;
  rightColIndex?: number;
  rightAbsRow?: boolean;
  rightRow?: number;
}

function unquoteSheet(token: string): string | null {
  if (!token) return null;
  if (token.startsWith("'")) {
    if (!token.endsWith("'") || token.length < 2) return null;
    const inner = token.slice(1, -1);
    for (let i = 0; i < inner.length; i++) {
      if (inner[i] === "'") {
        if (inner[i + 1] === "'") {
          i++;
        } else {
          return null;
        }
      }
    }
    return inner.replace(/''/g, "'");
  }
  return token;
}

function parseSingleCellToken(
  token: string
): { absCol: boolean; colIndex: number; absRow: boolean; row: number } | null {
  const m = token.match(/^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$/);
  if (!m) return null;
  const colIndex = colLetterToIndex(m[2].toUpperCase());
  const row = parseInt(m[4], 10);
  if (colIndex < 0 || colIndex >= MAX_EXCEL_COLS) return null;
  if (!Number.isFinite(row) || row < 1 || row > MAX_EXCEL_ROWS) return null;
  return {
    absCol: m[1] === '$',
    colIndex,
    absRow: m[3] === '$',
    row,
  };
}

function scanFormulaReferences(formula: string): ScannedRef[] {
  if (typeof formula !== 'string' || !formula.startsWith('=')) return [];
  const refs: ScannedRef[] = [];
  const len = formula.length;
  let i = 1;

  while (i < len) {
    const ch = formula[i];

    // Skip string literals "..."
    if (ch === '"') {
      i++;
      while (i < len) {
        if (formula[i] === '"' && formula[i + 1] === '"') {
          i += 2;
        } else if (formula[i] === '"') {
          i++;
          break;
        } else {
          i++;
        }
      }
      continue;
    }

    // Quoted sheet prefix 'Sheet''s Name'!CellOrRange
    if (ch === "'") {
      const startIndex = i;
      i++;
      while (i < len) {
        if (formula[i] === "'" && formula[i + 1] === "'") {
          i += 2;
        } else if (formula[i] === "'") {
          i++;
          break;
        } else {
          i++;
        }
      }
      const quotedEnd = i;
      if (formula[i] === '!') {
        const rawSheetPrefix = formula.slice(startIndex, i + 1);
        const sheetName = unquoteSheet(formula.slice(startIndex, quotedEnd));
        i++; // past '!'
        const cellStart = i;
        while (i < len && /[A-Za-z0-9_$:]/.test(formula[i])) {
          i++;
        }
        if (formula[i] === '(') continue;
        const body = formula.slice(cellStart, i);
        const raw = formula.slice(startIndex, i);
        const colonIdx = body.indexOf(':');
        if (sheetName !== null && colonIdx !== -1) {
          const left = parseSingleCellToken(body.slice(0, colonIdx));
          const right = parseSingleCellToken(body.slice(colonIdx + 1));
          if (left && right) {
            refs.push({
              startIndex,
              endIndex: i,
              raw,
              rawSheetPrefix,
              sheetName,
              isRange: true,
              leftAbsCol: left.absCol,
              leftColIndex: left.colIndex,
              leftAbsRow: left.absRow,
              leftRow: left.row,
              rightPrefixAfterColon: '',
              rightAbsCol: right.absCol,
              rightColIndex: right.colIndex,
              rightAbsRow: right.absRow,
              rightRow: right.row,
            });
          }
        } else if (sheetName !== null) {
          const left = parseSingleCellToken(body);
          if (left) {
            refs.push({
              startIndex,
              endIndex: i,
              raw,
              rawSheetPrefix,
              sheetName,
              isRange: false,
              leftAbsCol: left.absCol,
              leftColIndex: left.colIndex,
              leftAbsRow: left.absRow,
              leftRow: left.row,
              rightPrefixAfterColon: '',
            });
          }
        }
      }
      continue;
    }

    // Unquoted Sheet!Ref, Cell:Cell, or single Cell ($A$1)
    if (/[A-Za-z_$]/.test(ch)) {
      const prev = formula[i - 1];
      if (prev && /[A-Za-z0-9_.]/.test(prev)) {
        i++;
        continue;
      }
      const startIndex = i;
      while (i < len && /[A-Za-z0-9_$!:]/.test(formula[i])) {
        i++;
      }
      // If followed by '(' it's a function name like LOG10( or ATAN2(
      if (formula[i] === '(') {
        continue;
      }
      const raw = formula.slice(startIndex, i);
      const bangIdx = raw.indexOf('!');
      let rawSheetPrefix = '';
      let sheetName: string | undefined = undefined;
      let body = raw;
      if (bangIdx !== -1) {
        const prefixCandidate = raw.slice(0, bangIdx);
        // Skip 3D sheet ranges like Sheet1:Sheet3!A1 for axis row/col shifting handled separately
        if (prefixCandidate.includes(':')) {
          const colonIdx = raw.indexOf(':', bangIdx + 1);
          const refBody = raw.slice(bangIdx + 1);
          const prefixFull = raw.slice(0, bangIdx + 1);
          if (colonIdx === -1) {
            const left = parseSingleCellToken(refBody);
            if (left) {
              refs.push({
                startIndex,
                endIndex: i,
                raw,
                rawSheetPrefix: prefixFull,
                sheetName: undefined,
                isRange: false,
                leftAbsCol: left.absCol,
                leftColIndex: left.colIndex,
                leftAbsRow: left.absRow,
                leftRow: left.row,
                rightPrefixAfterColon: '',
              });
            }
          } else {
            const cRel = refBody.indexOf(':');
            const left = parseSingleCellToken(refBody.slice(0, cRel));
            const right = parseSingleCellToken(refBody.slice(cRel + 1));
            if (left && right) {
              refs.push({
                startIndex,
                endIndex: i,
                raw,
                rawSheetPrefix: prefixFull,
                sheetName: undefined,
                isRange: true,
                leftAbsCol: left.absCol,
                leftColIndex: left.colIndex,
                leftAbsRow: left.absRow,
                leftRow: left.row,
                rightPrefixAfterColon: '',
                rightAbsCol: right.absCol,
                rightColIndex: right.colIndex,
                rightAbsRow: right.absRow,
                rightRow: right.row,
              });
            }
          }
          continue;
        }
        rawSheetPrefix = raw.slice(0, bangIdx + 1);
        sheetName = prefixCandidate;
        body = raw.slice(bangIdx + 1);
      }

      const colonIdx = body.indexOf(':');
      if (colonIdx !== -1) {
        const leftPart = body.slice(0, colonIdx);
        const rightPart = body.slice(colonIdx + 1);
        const left = parseSingleCellToken(leftPart);
        let rightPrefix = '';
        let rightCellPart = rightPart;
        const rightBang = rightPart.indexOf('!');
        if (rightBang !== -1) {
          rightPrefix = rightPart.slice(0, rightBang + 1);
          rightCellPart = rightPart.slice(rightBang + 1);
        }
        const right = parseSingleCellToken(rightCellPart);
        if (left && right) {
          refs.push({
            startIndex,
            endIndex: i,
            raw,
            rawSheetPrefix,
            sheetName,
            isRange: true,
            leftAbsCol: left.absCol,
            leftColIndex: left.colIndex,
            leftAbsRow: left.absRow,
            leftRow: left.row,
            rightPrefixAfterColon: rightPrefix,
            rightAbsCol: right.absCol,
            rightColIndex: right.colIndex,
            rightAbsRow: right.absRow,
            rightRow: right.row,
          });
        }
      } else {
        const left = parseSingleCellToken(body);
        if (left) {
          refs.push({
            startIndex,
            endIndex: i,
            raw,
            rawSheetPrefix,
            sheetName,
            isRange: false,
            leftAbsCol: left.absCol,
            leftColIndex: left.colIndex,
            leftAbsRow: left.absRow,
            leftRow: left.row,
            rightPrefixAfterColon: '',
          });
        }
      }
      continue;
    }

    i++;
  }

  return refs;
}

function formatRefCell(
  absCol: boolean,
  colIndex: number,
  absRow: boolean,
  row: number
): string {
  return `${absCol ? '$' : ''}${colIndexToLetter(colIndex)}${absRow ? '$' : ''}${row}`;
}

function shouldRewriteRef(
  refSheetName: string | undefined,
  hasRawPrefix: boolean,
  options?: ShiftFormulaOptions
): boolean {
  const target = options?.targetSheetName;
  const current = options?.currentSheetName;
  if (!target) {
    // Legacy single-sheet mode: only rewrite unqualified references
    return !hasRawPrefix;
  }
  if (refSheetName !== undefined) {
    return refSheetName.toLowerCase() === target.toLowerCase();
  }
  if (hasRawPrefix) {
    return false;
  }
  // Unqualified reference belongs to currentSheetName
  return !current || current.toLowerCase() === target.toLowerCase();
}

function computeDeletedInterval(
  lo: number,
  hi: number,
  delStart: number,
  delEnd: number,
  delta: number
): { removed: boolean; nextLo: number; nextHi: number } {
  if (hi < delStart) {
    return { removed: false, nextLo: lo, nextHi: hi };
  }
  if (lo > delEnd) {
    return { removed: false, nextLo: lo + delta, nextHi: hi + delta };
  }
  if (lo >= delStart && hi <= delEnd) {
    return { removed: true, nextLo: lo, nextHi: hi };
  }
  const nextLo = lo < delStart ? lo : delStart;
  const nextHi = hi > delEnd ? hi + delta : delStart - 1;
  if (nextHi < nextLo) {
    return { removed: true, nextLo: lo, nextHi: hi };
  }
  return { removed: false, nextLo, nextHi };
}

/**
 * Shifts cell references inside a formula when rows or columns are inserted/deleted.
 */
export function shiftFormulaReferences(
  formula: string,
  axis: 'row' | 'col',
  atIndex: number, // 1-based for row, 0-based for col
  delta: number,
  options?: ShiftFormulaOptions
): string {
  if (!formula.startsWith('=') || delta === 0) return formula;
  const refs = scanFormulaReferences(formula);
  if (refs.length === 0) return formula;

  let out = '';
  let cursor = 0;

  for (const r of refs) {
    out += formula.slice(cursor, r.startIndex);
    cursor = r.endIndex;

    if (!shouldRewriteRef(r.sheetName, Boolean(r.rawSheetPrefix), options)) {
      out += r.raw;
      continue;
    }

    if (r.isRange && r.rightColIndex !== undefined && r.rightRow !== undefined) {
      let c1 = r.leftColIndex;
      let r1 = r.leftRow;
      let c2 = r.rightColIndex;
      let r2 = r.rightRow;

      if (axis === 'row') {
        if (delta < 0) {
          const delStart = atIndex;
          const delEnd = atIndex + Math.abs(delta) - 1;
          const lo = Math.min(r1, r2);
          const hi = Math.max(r1, r2);
          const res = computeDeletedInterval(lo, hi, delStart, delEnd, delta);
          if (res.removed) {
            out += `${r.rawSheetPrefix}#REF!`;
            continue;
          }
          if (r1 <= r2) {
            r1 = res.nextLo;
            r2 = res.nextHi;
          } else {
            r2 = res.nextLo;
            r1 = res.nextHi;
          }
        } else {
          if (r1 >= atIndex) r1 += delta;
          if (r2 >= atIndex) r2 += delta;
        }
      } else {
        if (delta < 0) {
          const delStart = atIndex;
          const delEnd = atIndex + Math.abs(delta) - 1;
          const lo = Math.min(c1, c2);
          const hi = Math.max(c1, c2);
          const res = computeDeletedInterval(lo, hi, delStart, delEnd, delta);
          if (res.removed) {
            out += `${r.rawSheetPrefix}#REF!`;
            continue;
          }
          if (c1 <= c2) {
            c1 = res.nextLo;
            c2 = res.nextHi;
          } else {
            c2 = res.nextLo;
            c1 = res.nextHi;
          }
        } else {
          if (c1 >= atIndex) c1 += delta;
          if (c2 >= atIndex) c2 += delta;
        }
      }

      const leftFmt = formatRefCell(r.leftAbsCol, c1, r.leftAbsRow, r1);
      const rightFmt = formatRefCell(Boolean(r.rightAbsCol), c2, Boolean(r.rightAbsRow), r2);
      out += `${r.rawSheetPrefix}${leftFmt}:${r.rightPrefixAfterColon}${rightFmt}`;
      continue;
    }

    // Single cell reference
    let nextCol = r.leftColIndex;
    let nextRow = r.leftRow;
    let deleted = false;

    if (axis === 'row') {
      if (delta < 0) {
        const delStart = atIndex;
        const delEnd = atIndex + Math.abs(delta) - 1;
        if (nextRow >= delStart && nextRow <= delEnd) {
          deleted = true;
        } else if (nextRow > delEnd) {
          nextRow += delta;
        }
      } else if (nextRow >= atIndex) {
        nextRow += delta;
      }
    } else {
      if (delta < 0) {
        const delStart = atIndex;
        const delEnd = atIndex + Math.abs(delta) - 1;
        if (nextCol >= delStart && nextCol <= delEnd) {
          deleted = true;
        } else if (nextCol > delEnd) {
          nextCol += delta;
        }
      } else if (nextCol >= atIndex) {
        nextCol += delta;
      }
    }

    if (deleted) {
      out += `${r.rawSheetPrefix}#REF!`;
    } else {
      out += `${r.rawSheetPrefix}${formatRefCell(r.leftAbsCol, nextCol, r.leftAbsRow, nextRow)}`;
    }
  }

  out += formula.slice(cursor);
  return out;
}

export function remapFormulaCoordinates(
  formula: string,
  mapCol: (colIdx: number) => number,
  mapRow: (rowNum: number) => number,
  options?: ShiftFormulaOptions & { skipAbsolute?: boolean }
): string {
  if (!formula.startsWith('=')) return formula;
  const refs = scanFormulaReferences(formula);
  if (refs.length === 0) return formula;

  let out = '';
  let cursor = 0;

  for (const r of refs) {
    out += formula.slice(cursor, r.startIndex);
    cursor = r.endIndex;

    if (!shouldRewriteRef(r.sheetName, Boolean(r.rawSheetPrefix), options)) {
      out += r.raw;
      continue;
    }

    const c1 = options?.skipAbsolute && r.leftAbsCol ? r.leftColIndex : mapCol(r.leftColIndex);
    const row1 = options?.skipAbsolute && r.leftAbsRow ? r.leftRow : mapRow(r.leftRow);

    if (c1 < 0 || row1 < 1) {
      out += `${r.rawSheetPrefix}#REF!`;
      continue;
    }

    if (r.isRange && r.rightColIndex !== undefined && r.rightRow !== undefined) {
      const c2 =
        options?.skipAbsolute && r.rightAbsCol ? r.rightColIndex : mapCol(r.rightColIndex);
      const row2 = options?.skipAbsolute && r.rightAbsRow ? r.rightRow : mapRow(r.rightRow);
      if (c2 < 0 || row2 < 1) {
        out += `${r.rawSheetPrefix}#REF!`;
        continue;
      }
      const leftFmt = formatRefCell(r.leftAbsCol, c1, r.leftAbsRow, row1);
      const rightFmt = formatRefCell(Boolean(r.rightAbsCol), c2, Boolean(r.rightAbsRow), row2);
      out += `${r.rawSheetPrefix}${leftFmt}:${r.rightPrefixAfterColon}${rightFmt}`;
      continue;
    }

    out += `${r.rawSheetPrefix}${formatRefCell(r.leftAbsCol, c1, r.leftAbsRow, row1)}`;
  }

  out += formula.slice(cursor);
  return out;
}

export function shiftFormulaByOffset(
  formula: string,
  dCol: number,
  dRow: number,
  respectAbsolute = true
): string {
  if (!formula.startsWith('=') || (dCol === 0 && dRow === 0)) return formula;
  return remapFormulaCoordinates(
    formula,
    (c) => (c + dCol >= 0 && c + dCol < MAX_EXCEL_COLS ? c + dCol : -1),
    (r) => (r + dRow >= 1 && r + dRow <= MAX_EXCEL_ROWS ? r + dRow : -1),
    { skipAbsolute: respectAbsolute }
  );
}

export function renameSheetInFormula(
  formula: string,
  oldSheetName: string,
  newSheetName: string
): string {
  if (!formula.startsWith('=') || !oldSheetName || !newSheetName) return formula;
  if (oldSheetName === newSheetName) return formula;
  const refs = scanFormulaReferences(formula);
  if (refs.length === 0) return formula;

  const formattedNewPrefix = formatSheetPrefix(newSheetName);
  let out = '';
  let cursor = 0;

  for (const r of refs) {
    out += formula.slice(cursor, r.startIndex);
    cursor = r.endIndex;

    if (r.sheetName && r.sheetName.toLowerCase() === oldSheetName.toLowerCase()) {
      const restOfRef = r.raw.slice(r.rawSheetPrefix.length);
      out += `${formattedNewPrefix}${restOfRef}`;
    } else {
      out += r.raw;
    }
  }

  out += formula.slice(cursor);
  return out;
}

export function shiftFormulaReferencesInWorkbook(
  sheets: SheetData[],
  mutatedSheetId: string,
  axis: 'row' | 'col',
  atIndex: number,
  delta: number
): SheetData[] {
  if (delta === 0) return sheets;
  const mutated = sheets.find((s) => s.id === mutatedSheetId);
  if (!mutated) return sheets;

  return sheets.map((sheet) => {
    const nextData: CellGrid = {};
    let changed = false;
    for (const [key, raw] of Object.entries(sheet.data)) {
      if (typeof raw === 'string' && raw.startsWith('=')) {
        const updated = shiftFormulaReferences(raw, axis, atIndex, delta, {
          targetSheetName: mutated.name,
          currentSheetName: sheet.name,
        });
        if (updated !== raw) changed = true;
        nextData[key] = updated;
      } else {
        nextData[key] = raw;
      }
    }
    return changed ? { ...sheet, data: nextData } : sheet;
  });
}

export function insertRowsInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  totalRows: number,
  atRow1Based: number,
  count: number,
  rowHeights?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; rowCount: number; rowHeights?: Record<number, number> } {
  if (!Number.isFinite(count) || count <= 0) {
    return { data, formats, rowCount: totalRows, rowHeights };
  }
  const n = Math.floor(count);
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newRow = p.row >= atRow1Based ? p.row + n : p.row;
    const nextKey = `${p.col}${newRow}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(
            raw,
            'row',
            atRow1Based,
            n,
            sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined
          )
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
  rowHeights?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; rowCount: number; rowHeights?: Record<number, number> } {
  if (!Number.isFinite(count) || count <= 0 || totalRows <= 1 || startRow1Based > totalRows) {
    return { data, formats, rowCount: totalRows, rowHeights };
  }
  const maxFromStart = Math.max(0, totalRows - startRow1Based + 1);
  const safeCount = Math.min(totalRows - 1, Math.floor(count), maxFromStart);
  if (safeCount <= 0) {
    return { data, formats, rowCount: totalRows, rowHeights };
  }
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
        ? shiftFormulaReferences(
            raw,
            'row',
            startRow1Based,
            -safeCount,
            sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined
          )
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
  colWidths?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; colCount: number; colWidths?: Record<number, number> } {
  if (!Number.isFinite(count) || count <= 0) {
    return { data, formats, colCount: totalCols, colWidths };
  }
  const n = Math.floor(count);
  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const newColIdx = p.colIndex >= atCol0Based ? p.colIndex + n : p.colIndex;
    const nextKey = `${colIndexToLetter(newColIdx)}${p.row}`;
    nextData[nextKey] =
      typeof raw === 'string' && raw.startsWith('=')
        ? shiftFormulaReferences(
            raw,
            'col',
            atCol0Based,
            n,
            sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined
          )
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
  colWidths?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; colCount: number; colWidths?: Record<number, number> } {
  if (!Number.isFinite(count) || count <= 0 || totalCols <= 1 || startCol0Based >= totalCols) {
    return { data, formats, colCount: totalCols, colWidths };
  }
  const maxFromStart = Math.max(0, totalCols - startCol0Based);
  const safeCount = Math.min(totalCols - 1, Math.floor(count), maxFromStart);
  if (safeCount <= 0) {
    return { data, formats, colCount: totalCols, colWidths };
  }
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
        ? shiftFormulaReferences(
            raw,
            'col',
            startCol0Based,
            -safeCount,
            sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined
          )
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
 * to `(destCol0Based, destRow1Based)` cleanly, updating formulas and expanding grid bounds if needed.
 */
export function moveRangeInGrid(
  data: CellGrid,
  formats: CellFormatMap,
  sourceBounds: RangeBounds,
  destCol0Based: number,
  destRow1Based: number,
  totalRows: number,
  totalCols: number,
  sheetName?: string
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

  const rewriteFormulaAfterMove = (formula: string): string => {
    if (!formula.startsWith('=')) return formula;
    const refs = scanFormulaReferences(formula);
    if (refs.length === 0) return formula;
    const opts = sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined;
    let out = '';
    let cursor = 0;

    for (const r of refs) {
      out += formula.slice(cursor, r.startIndex);
      cursor = r.endIndex;
      if (!shouldRewriteRef(r.sheetName, Boolean(r.rawSheetPrefix), opts)) {
        out += r.raw;
        continue;
      }

      if (r.isRange && r.rightColIndex !== undefined && r.rightRow !== undefined) {
        const leftInSrc = inRect(r.leftColIndex, r.leftRow, sourceBounds);
        const rightInSrc = inRect(r.rightColIndex, r.rightRow, sourceBounds);
        if (leftInSrc && rightInSrc) {
          out += `${r.rawSheetPrefix}${formatRefCell(r.leftAbsCol, r.leftColIndex + dCol, r.leftAbsRow, r.leftRow + dRow)}:${r.rightPrefixAfterColon}${formatRefCell(Boolean(r.rightAbsCol), r.rightColIndex + dCol, Boolean(r.rightAbsRow), r.rightRow + dRow)}`;
        } else {
          out += r.raw;
        }
        continue;
      }

      if (inRect(r.leftColIndex, r.leftRow, sourceBounds)) {
        out += `${r.rawSheetPrefix}${formatRefCell(r.leftAbsCol, r.leftColIndex + dCol, r.leftAbsRow, r.leftRow + dRow)}`;
      } else if (inRect(r.leftColIndex, r.leftRow, destBounds)) {
        out += `${r.rawSheetPrefix}#REF!`;
      } else {
        out += r.raw;
      }
    }
    out += formula.slice(cursor);
    return out;
  };

  // Copy untouched cells (outside both source and destination) first
  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    if (!inRect(p.colIndex, p.row, sourceBounds) && !inRect(p.colIndex, p.row, destBounds)) {
      nextData[key] = typeof raw === 'string' && raw.startsWith('=') ? rewriteFormulaAfterMove(raw) : raw;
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
      nextData[targetKey] =
        typeof raw === 'string' && raw.startsWith('=') ? rewriteFormulaAfterMove(raw) : raw;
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
  rowHeights?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; newStartRow: number; rowHeights?: Record<number, number> } {
  const maxAvail = Math.max(1, totalRows - startRow1Based + 1);
  const safeCount = Math.max(1, Math.min(maxAvail, totalRows, Math.floor(count)));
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
  const opts = sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined;

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedRow = mapRow(p.row);
    nextData[`${p.col}${mappedRow}`] =
      typeof raw === 'string' && raw.startsWith('=')
        ? remapFormulaCoordinates(raw, (c) => c, mapRow, opts)
        : raw;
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
  colWidths?: Record<number, number>,
  sheetName?: string
): { data: CellGrid; formats: CellFormatMap; newStartCol: number; colWidths?: Record<number, number> } {
  const maxAvail = Math.max(1, totalCols - startCol0Based);
  const safeCount = Math.max(1, Math.min(maxAvail, totalCols, Math.floor(count)));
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
  const opts = sheetName ? { targetSheetName: sheetName, currentSheetName: sheetName } : undefined;

  for (const [key, raw] of Object.entries(data)) {
    const p = parseCellId(key);
    if (!p) continue;
    const mappedCol = mapCol(p.colIndex);
    nextData[`${colIndexToLetter(mappedCol)}${p.row}`] =
      typeof raw === 'string' && raw.startsWith('=')
        ? remapFormulaCoordinates(raw, mapCol, (r) => r, opts)
        : raw;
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
 */
export function sortSheetByColumn(
  data: CellGrid,
  formats: CellFormatMap,
  sortCol0Based: number,
  direction: 'asc' | 'desc',
  computedValues: Record<string, string>,
  options: { hasHeader?: boolean; rowHeights?: Record<number, number>; sheetName?: string } = {}
): { data: CellGrid; formats: CellFormatMap; rowHeights?: Record<number, number> } {
  const rowEntries = new Map<
    number,
    { cells: Array<{ col: string; raw: string }>; fmts: Array<{ col: string; fmt: CellFormat }> }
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

  if (rowEntries.size === 0) {
    return { data: {}, formats: {}, rowHeights: options.rowHeights ? {} : undefined };
  }

  const sortColLetter = colIndexToLetter(sortCol0Based);
  const allRowsSortedByIndex = Array.from(rowEntries.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([origRow, bucket]) => {
      const sortKeyId = `${sortColLetter}${origRow}`;
      const comp = computedValues[sortKeyId] ?? data[sortKeyId] ?? '';
      return { origRow, sortText: comp.trim(), bucket };
    });

  // Auto-detect header row on row 1 when not explicitly specified:
  // Row 1 must have >= 2 populated cells, zero numeric cells, zero formulas,
  // and later rows must contain at least one numeric value or formula.
  let freezeHeader = false;
  if (typeof options.hasHeader === 'boolean') {
    freezeHeader = options.hasHeader && allRowsSortedByIndex.length >= 2;
  } else if (allRowsSortedByIndex.length >= 2 && allRowsSortedByIndex[0].origRow === 1) {
    const firstCells = allRowsSortedByIndex[0].bucket.cells;
    const firstAllText =
      firstCells.length >= 2 &&
      firstCells.every((c) => {
        const compVal = computedValues[`${c.col}1`] ?? c.raw;
        return !c.raw.startsWith('=') && parseSpreadsheetNumber(compVal) === null;
      });
    const bodyHasNumOrFormula = allRowsSortedByIndex.slice(1).some((r) =>
      r.bucket.cells.some((c) => {
        const compVal = computedValues[`${c.col}${r.origRow}`] ?? c.raw;
        return c.raw.startsWith('=') || parseSpreadsheetNumber(compVal) !== null;
      })
    );
    if (firstAllText && bodyHasNumOrFormula) {
      freezeHeader = true;
    }
  }

  const headerRow = freezeHeader ? allRowsSortedByIndex[0] : null;
  const rowsToSort = freezeHeader ? allRowsSortedByIndex.slice(1) : allRowsSortedByIndex;

  rowsToSort.sort((a, b) => {
    const aEmpty = a.sortText === '';
    const bEmpty = b.sortText === '';
    if (aEmpty && bEmpty) return a.origRow - b.origRow;
    if (aEmpty) return 1;
    if (bEmpty) return -1;

    const aNum = parseSpreadsheetNumber(a.sortText);
    const bNum = parseSpreadsheetNumber(b.sortText);
    const aIsNum = aNum !== null;
    const bIsNum = bNum !== null;

    let cmp = 0;
    if (aIsNum && bIsNum) {
      cmp = aNum - bNum;
    } else if (aIsNum !== bIsNum) {
      return aIsNum ? -1 : 1;
    } else {
      cmp = a.sortText.localeCompare(b.sortText, undefined, {
        numeric: true,
        sensitivity: 'base',
      });
    }
    return direction === 'asc' ? cmp : -cmp;
  });

  const nextData: CellGrid = {};
  const nextFormats: CellFormatMap = {};
  let nextRowHeights: Record<number, number> | undefined = options.rowHeights ? {} : undefined;
  const rowMap = new Map<number, number>();

  if (headerRow) {
    rowMap.set(headerRow.origRow, headerRow.origRow);
    for (const c of headerRow.bucket.cells) {
      nextData[`${c.col}${headerRow.origRow}`] = c.raw;
    }
    for (const f of headerRow.bucket.fmts) {
      nextFormats[`${f.col}${headerRow.origRow}`] = f.fmt;
    }
    if (nextRowHeights && options.rowHeights && options.rowHeights[headerRow.origRow] !== undefined) {
      nextRowHeights[headerRow.origRow] = options.rowHeights[headerRow.origRow];
    }
  }

  // Compact interior blank gap rows consecutively from the first sortable row slot
  const firstSortableSlot =
    rowsToSort.length > 0
      ? headerRow
        ? headerRow.origRow + 1
        : Math.min(...rowsToSort.map((r) => r.origRow))
      : 1;

  rowsToSort.forEach((item, idx) => {
    rowMap.set(item.origRow, firstSortableSlot + idx);
  });

  const opts = options.sheetName
    ? { targetSheetName: options.sheetName, currentSheetName: options.sheetName }
    : undefined;

  rowsToSort.forEach((item, idx) => {
    const targetRow = firstSortableSlot + idx;
    const origRow = item.origRow;
    for (const c of item.bucket.cells) {
      let val = c.raw;
      if (val.startsWith('=') && targetRow !== origRow) {
        // Update same-row formula references cleanly so row formulas stay bound to their moved row
        val = remapFormulaCoordinates(
          val,
          (colIdx) => colIdx,
          (rNum) => (rNum === origRow ? targetRow : rNum),
          opts
        );
      }
      nextData[`${c.col}${targetRow}`] = val;
    }
    for (const f of item.bucket.fmts) {
      nextFormats[`${f.col}${targetRow}`] = f.fmt;
    }
    if (nextRowHeights && options.rowHeights && options.rowHeights[origRow] !== undefined) {
      nextRowHeights[targetRow] = options.rowHeights[origRow];
    }
  });

  return { data: nextData, formats: nextFormats, rowHeights: nextRowHeights };
}

// --- Merged-range adjustment for structural edits ---
// Insert/delete/move operations must keep merges glued to their content:
// ranges below the edit shift, ranges spanning the edit expand/shrink, and
// ranges fully deleted are dropped.

function mergedBounds(m: MergedRange): RangeBounds | null {
  const s = parseCellId(m.start);
  const e = parseCellId(m.end);
  if (!s || !e) return null;
  return {
    minCol: Math.min(s.colIndex, e.colIndex),
    maxCol: Math.max(s.colIndex, e.colIndex),
    minRow: Math.min(s.row, e.row),
    maxRow: Math.max(s.row, e.row),
  };
}

function boundsToMerged(b: RangeBounds): MergedRange {
  return {
    start: `${colIndexToLetter(b.minCol)}${b.minRow}`,
    end: `${colIndexToLetter(b.maxCol)}${b.maxRow}`,
  };
}

export function adjustMergedCellsForInsertRows(
  merged: MergedRange[] | undefined,
  atRow1Based: number,
  count: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const n = Math.max(1, Math.floor(count));
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    if (b.maxRow < atRow1Based) out.push(m);
    else if (b.minRow >= atRow1Based) out.push(boundsToMerged({ ...b, minRow: b.minRow + n, maxRow: b.maxRow + n }));
    else out.push(boundsToMerged({ ...b, maxRow: b.maxRow + n }));
  }
  return out;
}

export function adjustMergedCellsForDeleteRows(
  merged: MergedRange[] | undefined,
  startRow1Based: number,
  count: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const n = Math.max(1, Math.floor(count));
  const delEnd = startRow1Based + n - 1;
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    if (b.maxRow < startRow1Based) { out.push(m); continue; }
    if (b.minRow > delEnd) { out.push(boundsToMerged({ ...b, minRow: b.minRow - n, maxRow: b.maxRow - n })); continue; }
    const newMin = b.minRow < startRow1Based ? b.minRow : startRow1Based;
    const newMax = b.maxRow > delEnd ? b.maxRow - n : startRow1Based - 1;
    if (newMax >= newMin) out.push(boundsToMerged({ ...b, minRow: newMin, maxRow: newMax }));
  }
  return out.length > 0 ? out : undefined;
}

export function adjustMergedCellsForInsertCols(
  merged: MergedRange[] | undefined,
  atCol0Based: number,
  count: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const n = Math.max(1, Math.floor(count));
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    if (b.maxCol < atCol0Based) out.push(m);
    else if (b.minCol >= atCol0Based) out.push(boundsToMerged({ ...b, minCol: b.minCol + n, maxCol: b.maxCol + n }));
    else out.push(boundsToMerged({ ...b, maxCol: b.maxCol + n }));
  }
  return out;
}

export function adjustMergedCellsForDeleteCols(
  merged: MergedRange[] | undefined,
  startCol0Based: number,
  count: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const n = Math.max(1, Math.floor(count));
  const delEnd = startCol0Based + n - 1;
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    if (b.maxCol < startCol0Based) { out.push(m); continue; }
    if (b.minCol > delEnd) { out.push(boundsToMerged({ ...b, minCol: b.minCol - n, maxCol: b.maxCol - n })); continue; }
    const newMin = b.minCol < startCol0Based ? b.minCol : startCol0Based;
    const newMax = b.maxCol > delEnd ? b.maxCol - n : startCol0Based - 1;
    if (newMax >= newMin) out.push(boundsToMerged({ ...b, minCol: newMin, maxCol: newMax }));
  }
  return out.length > 0 ? out : undefined;
}

export function adjustMergedCellsForMoveRows(
  merged: MergedRange[] | undefined,
  startRow1Based: number,
  count: number,
  destRow1Based: number,
  totalRows: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const safeCount = Math.max(1, Math.min(Math.max(1, totalRows - startRow1Based + 1), Math.floor(count)));
  const maxStart = Math.max(1, totalRows - safeCount + 1);
  const clampedDest = Math.max(1, Math.min(maxStart, destRow1Based));
  if (clampedDest === startRow1Based) return merged;
  const endRow = startRow1Based + safeCount - 1;
  const mapRow = (r: number): number => {
    if (r >= startRow1Based && r <= endRow) return clampedDest + (r - startRow1Based);
    if (clampedDest < startRow1Based) {
      if (r >= clampedDest && r < startRow1Based) return r + safeCount;
    } else {
      const shiftEnd = clampedDest + safeCount - 1;
      if (r > endRow && r <= shiftEnd) return r - safeCount;
    }
    return r;
  };
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    const r1 = mapRow(b.minRow);
    const r2 = mapRow(b.maxRow);
    out.push(boundsToMerged({ ...b, minRow: Math.min(r1, r2), maxRow: Math.max(r1, r2) }));
  }
  return out;
}

export function adjustMergedCellsForMoveCols(
  merged: MergedRange[] | undefined,
  startCol0Based: number,
  count: number,
  destCol0Based: number,
  totalCols: number
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const safeCount = Math.max(1, Math.min(Math.max(1, totalCols - startCol0Based), Math.floor(count)));
  const maxStart = Math.max(0, totalCols - safeCount);
  const clampedDest = Math.max(0, Math.min(maxStart, destCol0Based));
  if (clampedDest === startCol0Based) return merged;
  const endCol = startCol0Based + safeCount - 1;
  const mapCol = (c: number): number => {
    if (c >= startCol0Based && c <= endCol) return clampedDest + (c - startCol0Based);
    if (clampedDest < startCol0Based) {
      if (c >= clampedDest && c < startCol0Based) return c + safeCount;
    } else {
      const shiftEnd = clampedDest + safeCount - 1;
      if (c > endCol && c <= shiftEnd) return c - safeCount;
    }
    return c;
  };
  const out: MergedRange[] = [];
  for (const m of merged) {
    const b = mergedBounds(m);
    if (!b) { out.push(m); continue; }
    const c1 = mapCol(b.minCol);
    const c2 = mapCol(b.maxCol);
    out.push(boundsToMerged({ ...b, minCol: Math.min(c1, c2), maxCol: Math.max(c1, c2) }));
  }
  return out;
}

/** Drop merges intersecting any of the given bounds (used by cell-range moves). */
export function dropMergedCellsIntersecting(
  merged: MergedRange[] | undefined,
  boundsList: RangeBounds[]
): MergedRange[] | undefined {
  if (!merged || merged.length === 0) return merged;
  const out = merged.filter((m) => {
    const b = mergedBounds(m);
    if (!b) return true;
    return !boundsList.some(
      (x) => !(b.maxCol < x.minCol || b.minCol > x.maxCol || b.maxRow < x.minRow || b.minRow > x.maxRow)
    );
  });
  return out.length > 0 ? out : undefined;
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
  const fmtValues: (CellFormat | undefined)[][] = [];

  for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
    const rawRow: string[] = [];
    const compRow: string[] = [];
    const fmtRow: (CellFormat | undefined)[] = [];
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
          cell.includes('\t') || cell.includes('\n') || cell.includes('\r') || cell.includes('"')
            ? `"${cell.replace(/"/g, '""')}"`
            : cell
        )
        .join('\t')
    )
    .join('\n');
}

export function parseTSVToGrid(text: string): string[][] {
  if (!text) return [['']];
  const rows: string[][] = [];
  let row: string[] = [];
  let fieldBuf = '';
  let fieldStart = 0;
  let inQuote = false;
  let atFieldStart = true;

  // Strip trailing single line ending if present so trailing empty line isn't appended
  const clean = text.endsWith('\r\n')
    ? text.slice(0, -2)
    : text.endsWith('\n') || text.endsWith('\r')
      ? text.slice(0, -1)
      : text;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQuote) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          fieldBuf += clean.slice(fieldStart, i) + '"';
          i++;
          fieldStart = i + 1;
        } else {
          fieldBuf += clean.slice(fieldStart, i);
          fieldStart = i + 1;
          inQuote = false;
        }
      }
      continue;
    }

    if (atFieldStart && ch === '"') {
      inQuote = true;
      atFieldStart = false;
      fieldStart = i + 1;
      fieldBuf = '';
      continue;
    }

    if (ch === '\t') {
      row.push(fieldBuf + clean.slice(fieldStart, i));
      fieldBuf = '';
      atFieldStart = true;
      fieldStart = i + 1;
      continue;
    }

    if (ch === '\r' || ch === '\n') {
      row.push(fieldBuf + clean.slice(fieldStart, i));
      fieldBuf = '';
      atFieldStart = true;
      rows.push(row);
      row = [];
      if (ch === '\r' && clean[i + 1] === '\n') i++;
      fieldStart = i + 1;
      continue;
    }

    atFieldStart = false;
  }

  row.push(fieldBuf + clean.slice(fieldStart));
  rows.push(row);
  return rows;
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
    const num = parseSpreadsheetNumber(val);
    if (num !== null && Number.isFinite(num)) {
      numericCount++;
      sum += num;
      if (min === null || num < min) min = num;
      if (max === null || num > max) max = num;
    }
  }

  const cleanStat = (n: number) => {
    if (!Number.isFinite(n) || Object.is(n, -0)) return 0;
    return Math.abs(n) < 1e15 ? parseFloat(n.toPrecision(14)) : n;
  };

  return {
    colLabel,
    totalRows,
    nonEmptyCount,
    numericCount,
    sum: cleanStat(sum),
    average: numericCount > 0 ? cleanStat(sum / numericCount) : null,
    min,
    max,
  };
}

const WEEKDAYS_SHORT = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
const WEEKDAYS_LONG = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
const MONTHS_SHORT = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTHS_LONG = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

function matchCaseTemplate(template: string, word: string): string {
  if (template === template.toUpperCase()) return word.toUpperCase();
  if (template === template.toLowerCase()) return word.toLowerCase();
  return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
}

function generateSeriesValues(sourceVals: string[], targetCount: number, isReverse: boolean): string[] {
  const n = sourceVals.length;
  if (n === 0 || targetCount <= 0) return [];

  // Check pure numbers
  const nums = sourceVals.map((s) => (s.trim() && /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(s.trim()) ? Number(s.trim()) : NaN));
  if (nums.every((v) => !isNaN(v))) {
    const step = n >= 2 ? (nums[n - 1] - nums[0]) / (n - 1) : 0;
    const out: string[] = [];
    for (let k = 1; k <= targetCount; k++) {
      const val = isReverse ? nums[0] - step * k : nums[n - 1] + step * k;
      const clean = Math.abs(val) < 1e12 ? parseFloat(val.toPrecision(12)) : val;
      out.push(String(clean));
    }
    return out;
  }

  // Check ISO dates YYYY-MM-DD
  const dates = sourceVals.map((s) => (/^\d{4}-\d{2}-\d{2}$/.test(s.trim()) ? Date.parse(`${s.trim()}T00:00:00Z`) : NaN));
  if (dates.every((d) => !isNaN(d))) {
    const dayMs = 86400000;
    const stepDays = n >= 2 ? Math.round((dates[n - 1] - dates[0]) / ((n - 1) * dayMs)) : 1;
    const out: string[] = [];
    for (let k = 1; k <= targetCount; k++) {
      const ms = isReverse ? dates[0] - k * stepDays * dayMs : dates[n - 1] + k * stepDays * dayMs;
      out.push(new Date(ms).toISOString().slice(0, 10));
    }
    return out;
  }

  // Check weekday / month sequence on single or multi source
  const lastLower = sourceVals[n - 1].trim().toLowerCase();
  for (const list of [WEEKDAYS_SHORT, WEEKDAYS_LONG, MONTHS_SHORT, MONTHS_LONG]) {
    const idx = list.indexOf(isReverse ? sourceVals[0].trim().toLowerCase() : lastLower);
    if (idx !== -1) {
      const template = isReverse ? sourceVals[0].trim() : sourceVals[n - 1].trim();
      const out: string[] = [];
      for (let k = 1; k <= targetCount; k++) {
        const nextIdx = (((isReverse ? idx - k : idx + k) % list.length) + list.length) % list.length;
        out.push(matchCaseTemplate(template, list[nextIdx]));
      }
      return out;
    }
  }

  // Check trailing number suffix ("Item 1", "Q1", "Row-01")
  const parsedSuffix = sourceVals.map((s) => s.match(/^(.*?)(\d+)$/));
  if (parsedSuffix.every((m) => m !== null && (m[1] || '').trim() === (parsedSuffix[0]![1] || '').trim())) {
    const prefix = parsedSuffix[0]![1];
    const width = parsedSuffix[0]![2].length;
    const digits = parsedSuffix.map((m) => parseInt(m![2], 10));
    const step = n >= 2 ? Math.round((digits[n - 1] - digits[0]) / (n - 1)) : 1;
    const out: string[] = [];
    for (let k = 1; k <= targetCount; k++) {
      const val = Math.max(0, isReverse ? digits[0] - step * k : digits[n - 1] + step * k);
      const numStr = String(val).padStart(width, '0');
      out.push(`${prefix}${numStr}`);
    }
    return out;
  }

  // Default: repeat pattern cyclically
  const out: string[] = [];
  for (let k = 0; k < targetCount; k++) {
    const srcIdx = isReverse ? (((-1 - k) % n) + n) % n : k % n;
    out.push(sourceVals[srcIdx]);
  }
  return out;
}

/**
 * Excel-style Fill-Handle Autofill: extrapolates numeric series, text+number prefixes,
 * weekdays/months, ISO dates, and relative-shifted formulas from `sourceBounds` into `targetBounds`.
 */
export function computeAutofillGrid(
  data: CellGrid,
  formats: CellFormatMap,
  sourceBounds: RangeBounds,
  targetBounds: RangeBounds
): { data: CellGrid; formats: CellFormatMap; updatedCells: string[] } {
  const nextData: CellGrid = { ...data };
  const nextFormats: CellFormatMap = { ...formats };
  const updatedCells: string[] = [];

  const extendVertical = targetBounds.maxRow > sourceBounds.maxRow || targetBounds.minRow < sourceBounds.minRow;
  if (extendVertical) {
    const downCount = Math.max(0, targetBounds.maxRow - sourceBounds.maxRow);
    const upCount = Math.max(0, sourceBounds.minRow - targetBounds.minRow);
    const srcHeight = sourceBounds.maxRow - sourceBounds.minRow + 1;

    for (let c = sourceBounds.minCol; c <= sourceBounds.maxCol; c++) {
      const colL = colIndexToLetter(c);
      const srcVals: string[] = [];
      const srcFmts: (CellFormat | undefined)[] = [];
      for (let r = sourceBounds.minRow; r <= sourceBounds.maxRow; r++) {
        const id = `${colL}${r}`;
        srcVals.push(data[id] ?? '');
        srcFmts.push(formats[id]);
      }

      const hasFormulas = srcVals.some((v) => v.startsWith('='));
      const downVals = hasFormulas ? [] : generateSeriesValues(srcVals, downCount, false);
      const upVals = hasFormulas ? [] : generateSeriesValues(srcVals, upCount, true);

      for (let k = 0; k < downCount; k++) {
        const targetRow = sourceBounds.maxRow + 1 + k;
        const srcIdx = k % srcHeight;
        const srcRow = sourceBounds.minRow + srcIdx;
        const raw = srcVals[srcIdx];
        const targetId = `${colL}${targetRow}`;
        if (raw.startsWith('=')) {
          nextData[targetId] = shiftFormulaByOffset(raw, 0, targetRow - srcRow, true);
        } else {
          const fillVal = hasFormulas ? raw : (downVals[k] ?? raw);
          if (fillVal !== '') nextData[targetId] = fillVal;
          else delete nextData[targetId];
        }
        if (srcFmts[srcIdx]) nextFormats[targetId] = { ...srcFmts[srcIdx] };
        updatedCells.push(targetId);
      }

      for (let k = 0; k < upCount; k++) {
        const targetRow = sourceBounds.minRow - 1 - k;
        if (targetRow < 1) continue;
        const srcIdx = (((srcHeight - 1 - (k % srcHeight)) % srcHeight) + srcHeight) % srcHeight;
        const srcRow = sourceBounds.minRow + srcIdx;
        const raw = srcVals[srcIdx];
        const targetId = `${colL}${targetRow}`;
        if (raw.startsWith('=')) {
          nextData[targetId] = shiftFormulaByOffset(raw, 0, targetRow - srcRow, true);
        } else {
          const fillVal = hasFormulas ? raw : (upVals[k] ?? raw);
          if (fillVal !== '') nextData[targetId] = fillVal;
          else delete nextData[targetId];
        }
        if (srcFmts[srcIdx]) nextFormats[targetId] = { ...srcFmts[srcIdx] };
        updatedCells.push(targetId);
      }
    }
  }

  const extendHorizontal = targetBounds.maxCol > sourceBounds.maxCol || targetBounds.minCol < sourceBounds.minCol;
  if (extendHorizontal) {
    const rightCount = Math.max(0, targetBounds.maxCol - sourceBounds.maxCol);
    const leftCount = Math.max(0, sourceBounds.minCol - targetBounds.minCol);
    const srcWidth = sourceBounds.maxCol - sourceBounds.minCol + 1;

    for (let r = sourceBounds.minRow; r <= sourceBounds.maxRow; r++) {
      const srcVals: string[] = [];
      const srcFmts: (CellFormat | undefined)[] = [];
      for (let c = sourceBounds.minCol; c <= sourceBounds.maxCol; c++) {
        const id = `${colIndexToLetter(c)}${r}`;
        srcVals.push(data[id] ?? '');
        srcFmts.push(formats[id]);
      }

      const hasFormulas = srcVals.some((v) => v.startsWith('='));
      const rightVals = hasFormulas ? [] : generateSeriesValues(srcVals, rightCount, false);
      const leftVals = hasFormulas ? [] : generateSeriesValues(srcVals, leftCount, true);

      for (let k = 0; k < rightCount; k++) {
        const targetCol = sourceBounds.maxCol + 1 + k;
        const srcIdx = k % srcWidth;
        const srcCol = sourceBounds.minCol + srcIdx;
        const raw = srcVals[srcIdx];
        const targetId = `${colIndexToLetter(targetCol)}${r}`;
        if (raw.startsWith('=')) {
          nextData[targetId] = shiftFormulaByOffset(raw, targetCol - srcCol, 0, true);
        } else {
          const fillVal = hasFormulas ? raw : (rightVals[k] ?? raw);
          if (fillVal !== '') nextData[targetId] = fillVal;
          else delete nextData[targetId];
        }
        if (srcFmts[srcIdx]) nextFormats[targetId] = { ...srcFmts[srcIdx] };
        updatedCells.push(targetId);
      }

      for (let k = 0; k < leftCount; k++) {
        const targetCol = sourceBounds.minCol - 1 - k;
        if (targetCol < 0) continue;
        const srcIdx = (((srcWidth - 1 - (k % srcWidth)) % srcWidth) + srcWidth) % srcWidth;
        const srcCol = sourceBounds.minCol + srcIdx;
        const raw = srcVals[srcIdx];
        const targetId = `${colIndexToLetter(targetCol)}${r}`;
        if (raw.startsWith('=')) {
          nextData[targetId] = shiftFormulaByOffset(raw, targetCol - srcCol, 0, true);
        } else {
          const fillVal = hasFormulas ? raw : (leftVals[k] ?? raw);
          if (fillVal !== '') nextData[targetId] = fillVal;
          else delete nextData[targetId];
        }
        if (srcFmts[srcIdx]) nextFormats[targetId] = { ...srcFmts[srcIdx] };
        updatedCells.push(targetId);
      }
    }
  }

  return { data: nextData, formats: nextFormats, updatedCells };
}
