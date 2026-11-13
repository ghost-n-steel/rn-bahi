import { CellGrid } from './types';

export function parseCellRange(rangeStr: string): string[] {
  const parts = rangeStr.split(':');
  if (parts.length !== 2) return [rangeStr.trim()];
  const start = parts[0].trim().toUpperCase();
  const end = parts[1].trim().toUpperCase();

  const colStart = start.charAt(0);
  const rowStart = parseInt(start.slice(1), 10);
  const colEnd = end.charAt(0);
  const rowEnd = parseInt(end.slice(1), 10);

  if (isNaN(rowStart) || isNaN(rowEnd)) return [];

  const startColCode = Math.min(colStart.charCodeAt(0), colEnd.charCodeAt(0));
  const endColCode = Math.max(colStart.charCodeAt(0), colEnd.charCodeAt(0));
  const minRow = Math.min(rowStart, rowEnd);
  const maxRow = Math.max(rowStart, rowEnd);

  const cells: string[] = [];
  for (let c = startColCode; c <= endColCode; c++) {
    for (let r = minRow; r <= maxRow; r++) {
      cells.push(`${String.fromCharCode(c)}${r}`);
    }
  }
  return cells;
}

export function resolveTokens(tokenStr: string, grid: CellGrid): number[] {
  const tokens = tokenStr.split(/[,+]/);
  const numbers: number[] = [];

  tokens.forEach((t) => {
    const trimmed = t.trim();
    if (trimmed.includes(':')) {
      const rangeCells = parseCellRange(trimmed);
      rangeCells.forEach((cellKey) => {
        const val = evaluateFormula(grid[cellKey] || '', grid);
        const num = parseFloat(val);
        if (!isNaN(num)) numbers.push(num);
      });
    } else {
      const cellVal = grid[trimmed] !== undefined ? evaluateFormula(grid[trimmed], grid) : trimmed;
      const num = parseFloat(cellVal);
      if (!isNaN(num)) numbers.push(num);
    }
  });

  return numbers;
}

export function evaluateFormula(val: string, grid: CellGrid, depth: number = 0): string {
  if (!val || typeof val !== 'string' || !val.startsWith('=')) return val;
  if (depth > 6) return '#CIRCULAR';

  try {
    const expr = val.slice(1).trim().toUpperCase();

    // SUM(range)
    if (expr.startsWith('SUM(') && expr.endsWith(')')) {
      const inside = expr.slice(4, -1);
      const nums = resolveTokens(inside, grid);
      const total = nums.reduce((acc, curr) => acc + curr, 0);
      return String(Math.round(total * 100) / 100);
    }

    // AVG(range) or AVERAGE(range)
    if ((expr.startsWith('AVG(') || expr.startsWith('AVERAGE(')) && expr.endsWith(')')) {
      const inside = expr.slice(expr.indexOf('(') + 1, -1);
      const nums = resolveTokens(inside, grid);
      if (nums.length === 0) return '0';
      const avg = nums.reduce((acc, curr) => acc + curr, 0) / nums.length;
      return String(Math.round(avg * 100) / 100);
    }

    // COUNT(range)
    if (expr.startsWith('COUNT(') && expr.endsWith(')')) {
      const inside = expr.slice(6, -1);
      const nums = resolveTokens(inside, grid);
      return String(nums.length);
    }

    // MIN(range)
    if (expr.startsWith('MIN(') && expr.endsWith(')')) {
      const inside = expr.slice(4, -1);
      const nums = resolveTokens(inside, grid);
      if (nums.length === 0) return '0';
      return String(Math.min(...nums));
    }

    // MAX(range)
    if (expr.startsWith('MAX(') && expr.endsWith(')')) {
      const inside = expr.slice(4, -1);
      const nums = resolveTokens(inside, grid);
      if (nums.length === 0) return '0';
      return String(Math.max(...nums));
    }

    // Direct Arithmetic (e.g. =A1 * 1.5 + C2)
    const sanitized = expr.replace(/[A-Z][0-9]+/g, (ref) => {
      const cellVal = grid[ref] ? evaluateFormula(grid[ref], grid, depth + 1) : '0';
      const v = parseFloat(cellVal);
      return isNaN(v) ? '0' : String(v);
    });

    if (/^[\d+\-*/().\s]+$/.test(sanitized)) {
      const res = Function(`"use strict"; return (${sanitized})`)();
      if (typeof res === 'number' && !isNaN(res)) {
        return String(Math.round(res * 100) / 100);
      }
      return String(res);
    }
  } catch (e) {
    return '#ERROR';
  }

  return val;
}
