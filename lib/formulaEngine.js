"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.MAX_EXCEL_ROWS = exports.MAX_EXCEL_COLS = void 0;
exports.normalizeErrorCode = normalizeErrorCode;
exports.colIndexToLetter = colIndexToLetter;
exports.colLetterToIndex = colLetterToIndex;
exports.formatSheetPrefix = formatSheetPrefix;
exports.parseCellId = parseCellId;
exports.parseCellRange = parseCellRange;
exports.extractFormulaReferences = extractFormulaReferences;
exports.parseSpreadsheetNumber = parseSpreadsheetNumber;
exports.resolveTokens = resolveTokens;
exports.evaluateFormula = evaluateFormula;
exports.computeSheetValues = computeSheetValues;
exports.formatDisplayValue = formatDisplayValue;
// --- Constants & Excel Bounds ---
exports.MAX_EXCEL_COLS = 16384; // XFD
exports.MAX_EXCEL_ROWS = 1048576;
const ERROR_CODES = new Set([
    '#REF!',
    '#N/A',
    '#DIV/0!',
    '#VALUE!',
    '#NAME?',
    '#NUM!',
    '#ERROR!',
    '#NULL!',
    '#CIRCULAR!',
]);
const ERROR_CODE_UPPER_LIST = Array.from(ERROR_CODES);
function normalizeErrorCode(val) {
    if (typeof val !== 'string')
        return null;
    const upper = val.trim().toUpperCase();
    return ERROR_CODES.has(upper) ? upper : null;
}
// --- Column & Coordinate Helpers ---
function colIndexToLetter(index) {
    if (!Number.isInteger(index) || index < 0)
        return '';
    let result = '';
    let n = index;
    while (n >= 0) {
        result = String.fromCharCode((n % 26) + 65) + result;
        n = Math.floor(n / 26) - 1;
    }
    return result;
}
function colLetterToIndex(col) {
    const upper = col.toUpperCase();
    let index = 0;
    for (let i = 0; i < upper.length; i++) {
        const code = upper.charCodeAt(i);
        if (code < 65 || code > 90)
            return -1;
        index = index * 26 + (code - 64);
    }
    return index - 1;
}
function formatSheetPrefix(sheetName) {
    const name = sheetName.trim();
    const needsQuotes = !name ||
        !/^[A-Za-z_\p{L}][A-Za-z0-9_.\p{L}\p{N}]*$/u.test(name) ||
        /^[A-Za-z]{1,3}\d+$/.test(name);
    if (needsQuotes) {
        return `'${name.replace(/'/g, "''")}'!`;
    }
    return `${name}!`;
}
function unquoteSheetToken(rawSheet) {
    const s = rawSheet.trim();
    if (!s)
        return null;
    if (s.startsWith("'")) {
        if (!s.endsWith("'") || s.length < 2)
            return null;
        const inner = s.slice(1, -1);
        // Validate that single quotes inside are properly doubled
        for (let i = 0; i < inner.length; i++) {
            if (inner[i] === "'") {
                if (inner[i + 1] === "'") {
                    i++;
                }
                else {
                    return null;
                }
            }
        }
        return inner.replace(/''/g, "'");
    }
    // Unquoted sheet name cannot contain spaces, hyphens, quotes, bangs, or start with a digit
    if (!/^[A-Za-z_\p{L}][A-Za-z0-9_.\p{L}\p{N}]*$/u.test(s)) {
        return null;
    }
    return s;
}
function splitSheetBangOutsideQuotes(raw) {
    const s = raw.trim();
    if (s.startsWith("'")) {
        let i = 1;
        while (i < s.length) {
            if (s[i] === "'") {
                if (s[i + 1] === "'") {
                    i += 2;
                    continue;
                }
                i++;
                break;
            }
            i++;
        }
        while (i < s.length && /\s/.test(s[i]))
            i++;
        if (s[i] === '!') {
            return { sheetPart: s.slice(0, i), rest: s.slice(i + 1).trim() };
        }
        if (s.includes('!'))
            return null;
        return { rest: s };
    }
    const bangIdx = s.indexOf('!');
    if (bangIdx !== -1) {
        return { sheetPart: s.slice(0, bangIdx), rest: s.slice(bangIdx + 1).trim() };
    }
    return { rest: s };
}
function parseCellId(raw) {
    if (typeof raw !== 'string')
        return null;
    const split = splitSheetBangOutsideQuotes(raw);
    if (!split)
        return null;
    let sheetName;
    if (split.sheetPart !== undefined) {
        const unquoted = unquoteSheetToken(split.sheetPart);
        if (!unquoted)
            return null;
        sheetName = unquoted;
    }
    const target = split.rest.trim();
    const match = target.match(/^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$/);
    if (!match)
        return null;
    const absCol = match[1] === '$';
    const col = match[2].toUpperCase();
    const absRow = match[3] === '$';
    const row = parseInt(match[4], 10);
    if (!Number.isFinite(row) || row < 1 || row > exports.MAX_EXCEL_ROWS)
        return null;
    const colIndex = colLetterToIndex(col);
    if (colIndex < 0 || colIndex >= exports.MAX_EXCEL_COLS)
        return null;
    return {
        sheetName,
        col,
        colIndex,
        row,
        cellId: `${col}${row}`,
        absCol,
        absRow,
    };
}
function parseCellRange(rangeStr) {
    if (typeof rangeStr !== 'string')
        return [];
    const targetTrimmed = rangeStr.trim();
    const split = splitSheetBangOutsideQuotes(targetTrimmed);
    if (!split)
        return [];
    let sheetPrefix = '';
    if (split.sheetPart !== undefined) {
        const unquoted = unquoteSheetToken(split.sheetPart);
        if (!unquoted)
            return [];
        sheetPrefix = formatSheetPrefix(unquoted);
    }
    const parts = split.rest.split(':');
    if (parts.length !== 2) {
        const parsed = parseCellId(split.rest);
        return parsed ? [`${sheetPrefix}${parsed.cellId}`] : [];
    }
    const start = parseCellId(parts[0]);
    const end = parseCellId(parts[1]);
    if (!start || !end)
        return [];
    const minCol = Math.min(start.colIndex, end.colIndex);
    const maxCol = Math.max(start.colIndex, end.colIndex);
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    const totalCells = (maxCol - minCol + 1) * (maxRow - minRow + 1);
    // Keep expansion bounded to prevent memory exhaustion; return valid bounded slice or empty safely?
    // Note: for helper callers, cap expansion safely at 100000 cells while evaluator handles unlimited sparse ranges!
    if (totalCells > 200000)
        return [];
    const cells = [];
    // Row-major order matching Excel/CONCAT(A1:B2)
    for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
            cells.push(`${sheetPrefix}${colIndexToLetter(c)}${r}`);
        }
    }
    return cells;
}
function extractFormulaReferences(formula) {
    if (typeof formula !== 'string' || !formula.startsWith('='))
        return [];
    const refs = [];
    const expr = formula;
    let i = 1;
    const len = expr.length;
    while (i < len) {
        const ch = expr[i];
        if (ch === '"') {
            i++;
            while (i < len) {
                if (expr[i] === '"' && expr[i + 1] === '"') {
                    i += 2;
                }
                else if (expr[i] === '"') {
                    i++;
                    break;
                }
                else {
                    i++;
                }
            }
            continue;
        }
        if (ch === "'") {
            const startIndex = i;
            i++;
            while (i < len) {
                if (expr[i] === "'" && expr[i + 1] === "'") {
                    i += 2;
                }
                else if (expr[i] === "'") {
                    i++;
                    break;
                }
                else {
                    i++;
                }
            }
            while (i < len && /[A-Za-z0-9_$!:']/.test(expr[i])) {
                if (expr[i] === "'") {
                    i++;
                    while (i < len) {
                        if (expr[i] === "'" && expr[i + 1] === "'")
                            i += 2;
                        else if (expr[i] === "'") {
                            i++;
                            break;
                        }
                        else
                            i++;
                    }
                    continue;
                }
                i++;
            }
            const raw = expr.slice(startIndex, i);
            const colonIdx = findRangeColonOutsideQuotes(raw);
            if (colonIdx !== -1) {
                const left = parseCellId(raw.slice(0, colonIdx));
                const right = parseCellId(raw.slice(colonIdx + 1));
                if (left && right) {
                    refs.push({
                        raw,
                        sheetName: left.sheetName || right.sheetName,
                        startCell: left.cellId,
                        endCell: right.cellId,
                        startIndex,
                        endIndex: i,
                    });
                }
            }
            else {
                const parsed = parseCellId(raw);
                if (parsed) {
                    refs.push({
                        raw,
                        sheetName: parsed.sheetName,
                        startCell: parsed.cellId,
                        startIndex,
                        endIndex: i,
                    });
                }
            }
            continue;
        }
        if (/[A-Za-z_$]/.test(ch)) {
            const prev = expr[i - 1];
            if (prev && /[A-Za-z0-9_]/.test(prev)) {
                i++;
                continue;
            }
            const startIndex = i;
            while (i < len && /[A-Za-z0-9_.$!:]/.test(expr[i]))
                i++;
            if (expr[i] === '(')
                continue; // function call
            const raw = expr.slice(startIndex, i);
            const colonIdx = raw.indexOf(':');
            if (colonIdx !== -1) {
                const left = parseCellId(raw.slice(0, colonIdx));
                const rightPart = raw.slice(colonIdx + 1);
                const right = parseCellId(left?.sheetName && !rightPart.includes('!') ? `${formatSheetPrefix(left.sheetName)}${rightPart}` : rightPart);
                if (left && right) {
                    refs.push({
                        raw,
                        sheetName: left.sheetName || right.sheetName,
                        startCell: left.cellId,
                        endCell: right.cellId,
                        startIndex,
                        endIndex: i,
                    });
                }
            }
            else {
                const parsed = parseCellId(raw);
                if (parsed) {
                    refs.push({
                        raw,
                        sheetName: parsed.sheetName,
                        startCell: parsed.cellId,
                        startIndex,
                        endIndex: i,
                    });
                }
            }
            continue;
        }
        i++;
    }
    return refs;
}
function findRangeColonOutsideQuotes(s) {
    let inQ = false;
    for (let i = 0; i < s.length; i++) {
        if (s[i] === "'") {
            if (inQ && s[i + 1] === "'") {
                i++;
                continue;
            }
            inQ = !inQ;
        }
        else if (!inQ && s[i] === ':') {
            return i;
        }
    }
    return -1;
}
// --- Number Parsing & Clean Formatting ---
function parseSpreadsheetNumber(raw) {
    if (typeof raw === 'number') {
        return Number.isFinite(raw) ? raw : null;
    }
    if (typeof raw !== 'string')
        return null;
    let s = raw.trim();
    if (!s)
        return null;
    let isNegative = false;
    if (s.startsWith('(') && s.endsWith(')') && s.length > 2) {
        isNegative = true;
        s = s.slice(1, -1).trim();
    }
    let hasPercent = false;
    if (s.endsWith('%')) {
        hasPercent = true;
        s = s.slice(0, -1).trim();
    }
    // Handle leading + or - before or after currency symbol
    if (s.startsWith('-')) {
        isNegative = !isNegative;
        s = s.slice(1).trim();
    }
    else if (s.startsWith('+')) {
        s = s.slice(1).trim();
    }
    // Strip supported currency symbols once
    s = s.replace(/^[$₹€£¥]\s*/, '');
    if (s.startsWith('-')) {
        isNegative = !isNegative;
        s = s.slice(1).trim();
    }
    else if (s.startsWith('+')) {
        s = s.slice(1).trim();
    }
    if (!s)
        return null;
    // Accept standard decimal or thousands-comma number (reject dates, hex 0x10, 1.2.3, bare commas)
    if (!/^(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(s)) {
        return null;
    }
    const normalized = s.replace(/,/g, '');
    let num = Number(normalized);
    if (!Number.isFinite(num))
        return null;
    if (hasPercent)
        num = cleanFloatNoise(num / 100);
    if (isNegative)
        num = -num;
    if (Object.is(num, -0))
        num = 0;
    return num;
}
function cleanFloatNoise(num) {
    if (!Number.isFinite(num))
        return num;
    if (Object.is(num, -0))
        return 0;
    if (Number.isInteger(num) || Math.abs(num) >= 1e12) {
        return num;
    }
    // Eliminate binary float dust like 0.1 + 0.2 = 0.30000000000000004 or 1.1 / 100
    return parseFloat(num.toPrecision(14));
}
function formatCleanNumber(num) {
    if (!Number.isFinite(num))
        return '#NUM!';
    if (Object.is(num, -0))
        return '0';
    const cleaned = cleanFloatNoise(num);
    if (Object.is(cleaned, -0))
        return '0';
    return String(cleaned);
}
// --- Internal Types & Error Representation ---
class FormulaError {
    code;
    constructor(code) {
        this.code = code;
    }
    toString() {
        return this.code;
    }
}
function isError(v) {
    return v instanceof FormulaError;
}
function isCircularError(v) {
    return isError(v) && v.code === '#CIRCULAR!';
}
function isRange(v) {
    return typeof v === 'object' && v !== null && '__isRange' in v;
}
function getRangeCellsRowMajor(r) {
    if (r._cellsCache)
        return r._cellsCache;
    if (r.totalCount > 50000) {
        // Only materialize sparse populated values if explicitly flattened, keeping memory bounded
        const out = [];
        if (r.multiSheetNames && r.sheetsMap) {
            for (const sName of r.multiSheetNames) {
                const g = r.sheetsMap[sName];
                for (const k of Object.keys(g)) {
                    const p = parseCellId(k);
                    if (p && p.colIndex >= r.minCol && p.colIndex <= r.maxCol && p.row >= r.minRow && p.row <= r.maxRow) {
                        out.push(r.resolver(g, p.cellId, sName));
                    }
                }
            }
            return out;
        }
        for (const k of Object.keys(r.grid)) {
            const p = parseCellId(k);
            if (p && p.colIndex >= r.minCol && p.colIndex <= r.maxCol && p.row >= r.minRow && p.row <= r.maxRow) {
                out.push(r.resolver(r.grid, p.cellId, r.sheetName));
            }
        }
        return out;
    }
    const out = [];
    if (r.multiSheetNames && r.sheetsMap) {
        for (const sName of r.multiSheetNames) {
            const g = r.sheetsMap[sName];
            for (let row = r.minRow; row <= r.maxRow; row++) {
                for (let col = r.minCol; col <= r.maxCol; col++) {
                    out.push(r.resolver(g, `${colIndexToLetter(col)}${row}`, sName));
                }
            }
        }
    }
    else {
        for (let row = r.minRow; row <= r.maxRow; row++) {
            for (let col = r.minCol; col <= r.maxCol; col++) {
                out.push(r.resolver(r.grid, `${colIndexToLetter(col)}${row}`, r.sheetName));
            }
        }
    }
    r._cellsCache = out;
    return out;
}
function getRangeCellAt(r, rowOffset, colOffset) {
    const row = r.minRow + rowOffset;
    const col = r.minCol + colOffset;
    if (row < 1 || row > exports.MAX_EXCEL_ROWS || col < 0 || col >= exports.MAX_EXCEL_COLS) {
        return { val: '', raw: '' };
    }
    const cellId = `${colIndexToLetter(col)}${row}`;
    const raw = r.grid[cellId] ?? '';
    const val = r.resolver(r.grid, cellId, r.sheetName);
    return { val, raw };
}
function iterateRangePositions(r, callback) {
    if (r.totalCount <= 5000) {
        for (let ro = 0; ro < r.rowCount; ro++) {
            const row = r.minRow + ro;
            for (let co = 0; co < r.colCount; co++) {
                const col = r.minCol + co;
                const cellId = `${colIndexToLetter(col)}${row}`;
                const raw = r.grid[cellId] ?? '';
                const val = r.resolver(r.grid, cellId, r.sheetName);
                if (callback(ro, co, val, raw) === false)
                    return;
            }
        }
        return;
    }
    // Sparse iteration preserves EXACT rowOffset and colOffset!
    const keys = Object.keys(r.grid);
    for (let i = 0; i < keys.length; i++) {
        const raw = r.grid[keys[i]];
        if (raw === undefined || raw === '')
            continue;
        const p = parseCellId(keys[i]);
        if (!p)
            continue;
        if (p.colIndex >= r.minCol && p.colIndex <= r.maxCol && p.row >= r.minRow && p.row <= r.maxRow) {
            const ro = p.row - r.minRow;
            const co = p.colIndex - r.minCol;
            const val = r.resolver(r.grid, p.cellId, r.sheetName);
            if (callback(ro, co, val, raw) === false)
                return;
        }
    }
}
function unwrapScalar(v) {
    if (isRange(v)) {
        const first = getRangeCellAt(v, 0, 0);
        return first.val;
    }
    return v;
}
function toNumber(v, strictLiteral = true) {
    const s = unwrapScalar(v);
    if (isError(s))
        return s;
    if (typeof s === 'number') {
        return Number.isFinite(s) ? s : new FormulaError('#NUM!');
    }
    if (typeof s === 'boolean')
        return s ? 1 : 0;
    const trimmed = String(s).trim();
    if (trimmed === '')
        return 0;
    const parsed = parseSpreadsheetNumber(trimmed);
    if (parsed !== null)
        return parsed;
    if (!strictLiteral)
        return NaN;
    return new FormulaError('#VALUE!');
}
function toStringVal(v) {
    const s = unwrapScalar(v);
    if (isError(s))
        return s;
    if (typeof s === 'boolean')
        return s ? 'TRUE' : 'FALSE';
    if (typeof s === 'number')
        return formatCleanNumber(s);
    return String(s);
}
function toBoolean(v) {
    const s = unwrapScalar(v);
    if (isError(s))
        return s;
    if (typeof s === 'boolean')
        return s;
    if (typeof s === 'number')
        return s !== 0;
    const upper = String(s).trim().toUpperCase();
    if (upper === 'TRUE')
        return true;
    if (upper === 'FALSE' || upper === '')
        return false;
    const n = parseSpreadsheetNumber(s);
    if (n !== null)
        return n !== 0;
    return new FormulaError('#VALUE!');
}
function readSingleQuotedSegment(expr, start) {
    if (expr[start] !== "'")
        return null;
    let out = "'";
    let i = start + 1;
    while (i < expr.length) {
        if (expr[i] === "'") {
            if (expr[i + 1] === "'") {
                out += "''";
                i += 2;
                continue;
            }
            out += "'";
            i++;
            return { text: out, nextIdx: i };
        }
        out += expr[i];
        i++;
    }
    return null; // unterminated quote
}
function tokenize(expr) {
    const tokens = [];
    let i = 0;
    const len = expr.length;
    while (i < len) {
        const ch = expr[i];
        if (/\s/.test(ch)) {
            i++;
            continue;
        }
        // String literal "..."
        if (ch === '"') {
            let str = '';
            let closed = false;
            i++;
            while (i < len) {
                if (expr[i] === '"' && expr[i + 1] === '"') {
                    str += '"';
                    i += 2;
                }
                else if (expr[i] === '"') {
                    i++;
                    closed = true;
                    break;
                }
                else {
                    str += expr[i];
                    i++;
                }
            }
            if (!closed) {
                throw new FormulaError('#ERROR!');
            }
            tokens.push({ type: 'STRING', value: str });
            continue;
        }
        // Error literal e.g. #REF!, #DIV/0!, #N/A
        if (ch === '#') {
            const restUpper = expr.slice(i).toUpperCase();
            let matchedErr = null;
            for (const code of ERROR_CODE_UPPER_LIST) {
                if (restUpper.startsWith(code)) {
                    matchedErr = code;
                    break;
                }
            }
            if (!matchedErr) {
                throw new FormulaError('#ERROR!');
            }
            i += matchedErr.length;
            tokens.push({ type: 'ERROR', value: matchedErr });
            continue;
        }
        // Number literal
        if (/\d/.test(ch) || (ch === '.' && i + 1 < len && /\d/.test(expr[i + 1]))) {
            let numStr = '';
            let dotCount = 0;
            while (i < len && /[\d.]/.test(expr[i])) {
                if (expr[i] === '.')
                    dotCount++;
                numStr += expr[i];
                i++;
            }
            if (dotCount > 1) {
                throw new FormulaError('#ERROR!');
            }
            // Scientific notation e.g. 1e5, 1.2E-3 (NEVER consume cell ref like E1 as exponent without operator if needed — digits only right here)
            if (i < len && (expr[i] === 'e' || expr[i] === 'E')) {
                const next = expr[i + 1];
                if (/\d/.test(next) || ((next === '+' || next === '-') && /\d/.test(expr[i + 2]))) {
                    numStr += expr[i];
                    i++;
                    if (expr[i] === '+' || expr[i] === '-') {
                        numStr += expr[i];
                        i++;
                    }
                    while (i < len && /\d/.test(expr[i])) {
                        numStr += expr[i];
                        i++;
                    }
                }
            }
            // Reject malformed tokens immediately adjacent like 2A1 or 1.2.3
            if (i < len && /[A-Za-z_.$']/.test(expr[i])) {
                throw new FormulaError('#ERROR!');
            }
            tokens.push({ type: 'NUMBER', value: numStr });
            continue;
        }
        // Two-character operators
        const two = expr.slice(i, i + 2);
        if (two === '<=' || two === '>=' || two === '<>' || two === '!=' || two === '==') {
            tokens.push({ type: 'OP', value: two });
            i += 2;
            continue;
        }
        // Single-character punctuation / operators
        if (ch === '(') {
            tokens.push({ type: 'LPAREN', value: ch });
            i++;
            continue;
        }
        if (ch === ')') {
            tokens.push({ type: 'RPAREN', value: ch });
            i++;
            continue;
        }
        if (ch === ',' || ch === ';') {
            tokens.push({ type: 'COMMA', value: ',' });
            i++;
            continue;
        }
        if ('+-*/^%&=<>'.includes(ch)) {
            tokens.push({ type: 'OP', value: ch });
            i++;
            continue;
        }
        // Quoted sheet ref e.g. 'My Sheet'!A1, 'O''Brien''s Tab'!A1:A2, 'Sheet 2'!A1:'Sheet 2'!B5
        if (ch === "'") {
            const seg = readSingleQuotedSegment(expr, i);
            if (!seg)
                throw new FormulaError('#ERROR!');
            let combined = seg.text;
            i = seg.nextIdx;
            while (i < len && /[A-Za-z0-9_$!:']/.test(expr[i])) {
                if (expr[i] === "'") {
                    const seg2 = readSingleQuotedSegment(expr, i);
                    if (!seg2)
                        throw new FormulaError('#ERROR!');
                    combined += seg2.text;
                    i = seg2.nextIdx;
                    continue;
                }
                combined += expr[i];
                i++;
            }
            tokens.push({
                type: findRangeColonOutsideQuotes(combined) !== -1 ? 'RANGE' : 'IDENT',
                value: combined,
            });
            continue;
        }
        // Identifier, Function, Cell Ref, or Range
        if (/[A-Za-z_$\p{L}]/u.test(ch)) {
            let ident = '';
            while (i < len && /[A-Za-z0-9_.$!:\p{L}\p{N}]/u.test(expr[i])) {
                ident += expr[i];
                i++;
            }
            // If a hyphen immediately follows and next is `!` (e.g. unquoted Q1-2026!A1), let '-' be minus so invalid sheet! triggers #ERROR!
            tokens.push({
                type: ident.includes(':') ? 'RANGE' : 'IDENT',
                value: ident,
            });
            continue;
        }
        throw new FormulaError('#ERROR!');
    }
    tokens.push({ type: 'EOF', value: '' });
    return tokens;
}
// --- Criteria, Wildcards & Excel Scalar Comparison ---
function wildcardToRegex(pattern) {
    let regexStr = '^';
    for (let i = 0; i < pattern.length; i++) {
        const ch = pattern[i];
        if (ch === '~' && i + 1 < pattern.length) {
            const next = pattern[i + 1];
            if (next === '*' || next === '?' || next === '~') {
                regexStr += next.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                i++;
                continue;
            }
        }
        if (ch === '*') {
            regexStr += '.*';
        }
        else if (ch === '?') {
            regexStr += '.';
        }
        else {
            regexStr += ch.replace(/[.+^${}()|[\]\\]/g, '\\$&');
        }
    }
    regexStr += '$';
    return new RegExp(regexStr, 'is');
}
function hasUnescapedWildcard(s) {
    for (let i = 0; i < s.length; i++) {
        if (s[i] === '~' && (s[i + 1] === '*' || s[i + 1] === '?' || s[i + 1] === '~')) {
            i++;
            continue;
        }
        if (s[i] === '*' || s[i] === '?')
            return true;
    }
    return false;
}
function unescapeTilde(s) {
    return s.replace(/~([*?~])/g, '$1');
}
function matchesCriteria(cellVal, criteria) {
    if (isError(criteria)) {
        return isError(cellVal) && cellVal.code === criteria.code;
    }
    if (isError(cellVal))
        return false;
    const critStr = typeof criteria === 'number'
        ? formatCleanNumber(criteria)
        : typeof criteria === 'boolean'
            ? criteria
                ? 'TRUE'
                : 'FALSE'
            : String(criteria).trim();
    const opMatch = critStr.match(/^(>=|<=|<>|!=|=|>|<)(.*)$/);
    if (opMatch) {
        const op = opMatch[1];
        const targetRaw = opMatch[2].trim();
        if (targetRaw === '') {
            const isCellBlank = cellVal === '';
            if (op === '=')
                return isCellBlank;
            if (op === '<>' || op === '!=')
                return !isCellBlank;
        }
        const targetNum = parseSpreadsheetNumber(targetRaw);
        const cellNum = typeof cellVal === 'number'
            ? cellVal
            : typeof cellVal === 'string' && cellVal.trim() !== ''
                ? parseSpreadsheetNumber(cellVal)
                : null;
        if (targetNum !== null && cellNum !== null) {
            const diff = cellNum - targetNum;
            const eq = Math.abs(diff) <= 1e-12 * Math.max(1, Math.abs(cellNum), Math.abs(targetNum));
            switch (op) {
                case '>':
                    return !eq && diff > 0;
                case '<':
                    return !eq && diff < 0;
                case '>=':
                    return eq || diff > 0;
                case '<=':
                    return eq || diff < 0;
                case '=':
                    return eq;
                case '<>':
                case '!=':
                    return !eq;
            }
        }
        if ((op === '=' || op === '<>' || op === '!=') && hasUnescapedWildcard(targetRaw)) {
            const re = wildcardToRegex(targetRaw);
            const matched = typeof cellVal === 'string' && re.test(cellVal);
            return op === '=' ? matched : !matched;
        }
        const cellLower = String(cellVal).toLowerCase();
        const targetLower = unescapeTilde(targetRaw).toLowerCase();
        if (op === '=' || op === '')
            return cellLower === targetLower;
        if (op === '<>' || op === '!=')
            return cellLower !== targetLower;
        // Different types don't match < or > against numeric/string cross
        if (typeof cellVal === 'number' && targetNum === null) {
            return op === '<' || op === '<=';
        }
        if (op === '>')
            return cellLower > targetLower;
        if (op === '<')
            return cellLower < targetLower;
        if (op === '>=')
            return cellLower >= targetLower;
        if (op === '<=')
            return cellLower <= targetLower;
    }
    if (typeof criteria === 'string' && hasUnescapedWildcard(critStr)) {
        if (typeof cellVal === 'number' || typeof cellVal === 'boolean')
            return false;
        return wildcardToRegex(critStr).test(String(cellVal));
    }
    const critNum = typeof criteria === 'number' ? criteria : parseSpreadsheetNumber(critStr);
    const cellNum = typeof cellVal === 'number'
        ? cellVal
        : typeof cellVal === 'string' && cellVal.trim() !== ''
            ? parseSpreadsheetNumber(cellVal)
            : null;
    if (critNum !== null && cellNum !== null) {
        return (Math.abs(cellNum - critNum) <=
            1e-12 * Math.max(1, Math.abs(cellNum), Math.abs(critNum)));
    }
    return String(cellVal).trim().toLowerCase() === unescapeTilde(critStr).toLowerCase();
}
function approxFloatEqual(a, b) {
    if (a === b)
        return true;
    return Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(a), Math.abs(b));
}
function excelTypeRank(v) {
    if (typeof v === 'number')
        return 1;
    if (typeof v === 'string')
        return 2;
    if (typeof v === 'boolean')
        return 3;
    return 4;
}
function compareScalars(a, b, aBlank = false, bBlank = false) {
    if (isError(a))
        return a;
    if (isError(b))
        return b;
    // Empty cell coerces to match target type in comparisons (0 vs number, "" vs string, FALSE vs boolean)
    let va = a;
    let vb = b;
    if (aBlank && !bBlank) {
        if (typeof vb === 'number')
            va = 0;
        else if (typeof vb === 'boolean')
            va = false;
        else
            va = '';
    }
    else if (bBlank && !aBlank) {
        if (typeof va === 'number')
            vb = 0;
        else if (typeof va === 'boolean')
            vb = false;
        else
            vb = '';
    }
    else if (aBlank && bBlank) {
        return 0;
    }
    if (typeof va === 'number' && typeof vb === 'number') {
        if (approxFloatEqual(va, vb))
            return 0;
        return va < vb ? -1 : 1;
    }
    if (typeof va === 'boolean' && typeof vb === 'boolean') {
        return va === vb ? 0 : va ? 1 : -1;
    }
    if (typeof va === 'string' && typeof vb === 'string') {
        // Explicit string-vs-string compares case-insensitively lexicographically ("10" < "2" is TRUE)
        const sa = va.toLowerCase();
        const sb = vb.toLowerCase();
        return sa < sb ? -1 : sa > sb ? 1 : 0;
    }
    // Distinct types: Excel ordering is number < string < boolean
    const ra = excelTypeRank(va);
    const rb = excelTypeRank(vb);
    return ra < rb ? -1 : 1;
}
function makeRangeNumsAndScalars(args, options = {}) {
    const { ignoreTextInRange = true, includeBooleansInDirect = true } = options;
    const nums = [];
    for (const arg of args) {
        if (isRange(arg)) {
            const cells = getRangeCellsRowMajor(arg);
            for (let i = 0; i < cells.length; i++) {
                const val = cells[i];
                if (isError(val)) {
                    if (ignoreTextInRange)
                        continue; // Wait: SUM propagates errors inside range; COUNT ignores them! Caller picks!
                    return { nums, error: val };
                }
                if (val === '' || typeof val === 'boolean')
                    continue;
                if (typeof val === 'number') {
                    if (Number.isFinite(val))
                        nums.push(val);
                }
                else if (typeof val === 'string') {
                    const parsed = parseSpreadsheetNumber(val);
                    if (parsed !== null)
                        nums.push(parsed);
                }
            }
        }
        else {
            if (isError(arg))
                return { nums, error: arg };
            if (arg === '')
                continue;
            if (typeof arg === 'number') {
                if (Number.isFinite(arg))
                    nums.push(arg);
            }
            else if (typeof arg === 'boolean') {
                if (includeBooleansInDirect)
                    nums.push(arg ? 1 : 0);
            }
            else {
                const parsed = parseSpreadsheetNumber(arg);
                if (parsed !== null) {
                    nums.push(parsed);
                }
                else {
                    return { nums, error: new FormulaError('#VALUE!') };
                }
            }
        }
    }
    return { nums };
}
function flattenArgsToNumbers(args, ignoreEmpty = true) {
    const nums = [];
    for (const arg of args) {
        if (isRange(arg)) {
            const cells = getRangeCellsRowMajor(arg);
            for (let i = 0; i < cells.length; i++) {
                const val = cells[i];
                if (isError(val))
                    return val;
                if (val === '') {
                    if (!ignoreEmpty)
                        nums.push(0);
                    continue;
                }
                if (typeof val === 'boolean')
                    continue; // Excel SUM/AVERAGE/MIN/MAX ignore booleans inside ranges
                if (typeof val === 'number') {
                    if (Number.isFinite(val))
                        nums.push(val);
                }
                else {
                    const parsed = parseSpreadsheetNumber(val);
                    if (parsed !== null)
                        nums.push(parsed);
                }
            }
        }
        else {
            if (isError(arg))
                return arg;
            if (arg === '') {
                if (!ignoreEmpty)
                    nums.push(0);
                continue;
            }
            if (typeof arg === 'number') {
                if (Number.isFinite(arg))
                    nums.push(arg);
            }
            else if (typeof arg === 'boolean') {
                nums.push(arg ? 1 : 0);
            }
            else {
                const parsed = parseSpreadsheetNumber(arg);
                if (parsed !== null) {
                    nums.push(parsed);
                }
                else {
                    return new FormulaError('#VALUE!');
                }
            }
        }
    }
    return nums;
}
function flattenArgsToScalars(args) {
    const out = [];
    for (const arg of args) {
        if (isRange(arg)) {
            out.push(...getRangeCellsRowMajor(arg));
        }
        else {
            out.push(arg);
        }
    }
    return out;
}
function roundHalfAwayFromZero(n, digits) {
    const d = Math.trunc(digits);
    if (!Number.isFinite(n))
        return n;
    if (d > 15 || d < -300) {
        return d > 15 ? n : 0;
    }
    const factor = Math.pow(10, d);
    if (!Number.isFinite(factor) || factor === 0) {
        // Handle very negative digits or safe fallback
        const inv = Math.pow(10, -d);
        if (!Number.isFinite(inv) || inv === 0)
            return n;
        const absScaled = Math.abs(n) / inv;
        const roundedAbs = Math.floor(cleanFloatNoise(absScaled) + 0.5);
        const signed = n < 0 ? -roundedAbs : roundedAbs;
        return cleanFloatNoise(signed * inv);
    }
    const absScaled = cleanFloatNoise(Math.abs(n) * factor);
    const roundedAbs = Math.floor(absScaled + 0.5);
    const signed = n < 0 ? -roundedAbs : roundedAbs;
    const res = signed / factor;
    return cleanFloatNoise(res);
}
function roundUpAwayFromZero(n, digits) {
    const d = Math.trunc(digits);
    if (!Number.isFinite(n) || n === 0)
        return 0;
    if (d > 15)
        return n;
    const cleanedN = cleanFloatNoise(n);
    const factor = Math.pow(10, d);
    if (!Number.isFinite(factor) || factor === 0)
        return cleanedN;
    const scaled = cleanFloatNoise(Math.abs(cleanedN) * factor);
    const up = Math.ceil(scaled);
    return cleanFloatNoise((cleanedN < 0 ? -up : up) / factor);
}
function roundDownTowardZero(n, digits) {
    const d = Math.trunc(digits);
    if (!Number.isFinite(n) || n === 0)
        return 0;
    if (d > 15)
        return n;
    const cleanedN = cleanFloatNoise(n);
    const factor = Math.pow(10, d);
    if (!Number.isFinite(factor) || factor === 0)
        return 0;
    const scaled = cleanFloatNoise(Math.abs(cleanedN) * factor);
    const down = Math.trunc(scaled);
    return cleanFloatNoise((cleanedN < 0 ? -down : down) / factor);
}
function parseExcelDateInput(v) {
    if (typeof v === 'number' && Number.isFinite(v)) {
        // Excel 1900 serial date (adjusted for Excel's 1900 leap-year bug)
        const whole = Math.trunc(v);
        if (whole < 0 || whole > 2958465)
            return null;
        const epochMs = Date.UTC(1899, 11, 30) + whole * 86400000;
        const d = new Date(epochMs);
        return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }
    if (typeof v !== 'string')
        return null;
    const s = v.trim();
    const isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
    if (isoMatch) {
        const y = Number(isoMatch[1]);
        const m = Number(isoMatch[2]) - 1;
        const d = Number(isoMatch[3]);
        const dt = new Date(y, m, d);
        if (dt.getFullYear() === y && dt.getMonth() === m && dt.getDate() === d) {
            return dt;
        }
        return null;
    }
    const slashMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (slashMatch) {
        const dt = new Date(Number(slashMatch[3]), Number(slashMatch[1]) - 1, Number(slashMatch[2]));
        return isNaN(dt.getTime()) ? null : dt;
    }
    const serial = Number(s);
    if (!Number.isNaN(serial) && s !== '') {
        return parseExcelDateInput(serial);
    }
    return null;
}
function formatLocalIsoDate(d) {
    const y = String(d.getFullYear()).padStart(4, '0');
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
}
// --- Parser & AST-Free Token-Slice Evaluator ---
class Parser {
    tokens;
    grid;
    options;
    pos = 0;
    constructor(tokens, grid, options) {
        this.tokens = tokens;
        this.grid = grid;
        this.options = options;
    }
    peek() {
        return this.tokens[this.pos] || { type: 'EOF', value: '' };
    }
    consume() {
        const t = this.peek();
        this.pos++;
        return t;
    }
    isTokenEmptyCellRef(tok) {
        if (tok.type !== 'IDENT')
            return false;
        const upper = tok.value.toUpperCase();
        if (upper === 'TRUE' || upper === 'FALSE')
            return false;
        const parsed = parseCellId(tok.value);
        if (!parsed)
            return false;
        let targetGrid = this.grid;
        if (parsed.sheetName) {
            const sheetsMap = this.options.sheetsByName;
            if (!sheetsMap)
                return false;
            const matched = Object.keys(sheetsMap).find((k) => k.toLowerCase() === parsed.sheetName.toLowerCase());
            if (!matched)
                return false;
            targetGrid = sheetsMap[matched];
        }
        const raw = targetGrid[parsed.cellId];
        return raw === undefined || raw === '';
    }
    isExprSimplyBlankCellRef(startPos, endPos) {
        if (endPos - startPos !== 1)
            return false;
        return this.isTokenEmptyCellRef(this.tokens[startPos]);
    }
    resolveCellScalar(refStr) {
        const parsed = parseCellId(refStr);
        if (!parsed)
            return new FormulaError('#REF!');
        let targetGrid = this.grid;
        let sheetKey = this.options.currentSheetName || '__DEFAULT__';
        if (parsed.sheetName) {
            sheetKey = parsed.sheetName;
            const sheetsMap = this.options.sheetsByName;
            if (!sheetsMap)
                return new FormulaError('#REF!');
            const matchedName = Object.keys(sheetsMap).find((k) => k.toLowerCase() === parsed.sheetName.toLowerCase());
            if (!matchedName)
                return new FormulaError('#REF!');
            targetGrid = sheetsMap[matchedName];
            sheetKey = matchedName;
        }
        const cacheKey = `${sheetKey}!${parsed.cellId}`;
        const cache = this.options.cache;
        if (cache && cache.has(cacheKey)) {
            return cache.get(cacheKey);
        }
        const visited = this.options.visited || new Set();
        if (visited.has(cacheKey)) {
            return new FormulaError('#CIRCULAR!');
        }
        const raw = targetGrid[parsed.cellId];
        if (raw === undefined || raw === '')
            return '';
        if (typeof raw === 'string' && raw.startsWith('=')) {
            const nextVisited = new Set(visited);
            nextVisited.add(cacheKey);
            const result = evaluateScalarInternal(raw, targetGrid, {
                ...this.options,
                visited: nextVisited,
                currentSheetName: sheetKey,
                currentCellId: parsed.cellId,
            });
            if (cache)
                cache.set(cacheKey, result);
            return result;
        }
        const errCode = normalizeErrorCode(raw);
        if (errCode) {
            return new FormulaError(errCode);
        }
        const trimmed = String(raw).trim();
        if (trimmed.toUpperCase() === 'TRUE')
            return true;
        if (trimmed.toUpperCase() === 'FALSE')
            return false;
        const numParsed = parseSpreadsheetNumber(trimmed);
        if (numParsed !== null) {
            return numParsed;
        }
        return raw;
    }
    resolveRange(rangeStr) {
        const colonIdx = findRangeColonOutsideQuotes(rangeStr.trim());
        if (colonIdx === -1) {
            const parsed = parseCellId(rangeStr);
            if (!parsed)
                return new FormulaError('#REF!');
            let targetGrid = this.grid;
            let targetSheetName = this.options.currentSheetName;
            if (parsed.sheetName) {
                const sheetsMap = this.options.sheetsByName;
                if (!sheetsMap)
                    return new FormulaError('#REF!');
                const matchedName = Object.keys(sheetsMap).find((k) => k.toLowerCase() === parsed.sheetName.toLowerCase());
                if (!matchedName)
                    return new FormulaError('#REF!');
                targetGrid = sheetsMap[matchedName];
                targetSheetName = matchedName;
            }
            return {
                __isRange: true,
                grid: targetGrid,
                minCol: parsed.colIndex,
                maxCol: parsed.colIndex,
                minRow: parsed.row,
                maxRow: parsed.row,
                rowCount: 1,
                colCount: 1,
                totalCount: 1,
                sheetName: targetSheetName,
                resolver: (_g, cellId, sName) => this.resolveCellScalar(sName && sName !== '__DEFAULT__' ? `${formatSheetPrefix(sName)}${cellId}` : cellId),
            };
        }
        const leftRaw = rangeStr.trim().slice(0, colonIdx).trim();
        const rightRaw = rangeStr.trim().slice(colonIdx + 1).trim();
        // Check for 3D sheet range syntax e.g. Sheet1:Sheet3!A1 or Sheet1:Sheet3!A1:B2
        const leftSplit = splitSheetBangOutsideQuotes(leftRaw);
        const rightSplit = splitSheetBangOutsideQuotes(rightRaw);
        if (leftSplit &&
            leftSplit.sheetPart === undefined &&
            rightSplit &&
            rightSplit.sheetPart !== undefined &&
            !parseCellId(leftRaw)) {
            // 3D sheet range: Sheet1:Sheet3!A1
            const startSheet = unquoteSheetToken(leftRaw);
            const endSheet = unquoteSheetToken(rightSplit.sheetPart);
            const sheetsMap = this.options.sheetsByName;
            if (!startSheet || !endSheet || !sheetsMap)
                return new FormulaError('#REF!');
            const keys = Object.keys(sheetsMap);
            const idxA = keys.findIndex((k) => k.toLowerCase() === startSheet.toLowerCase());
            const idxB = keys.findIndex((k) => k.toLowerCase() === endSheet.toLowerCase());
            if (idxA === -1 || idxB === -1)
                return new FormulaError('#REF!');
            const loIdx = Math.min(idxA, idxB);
            const hiIdx = Math.max(idxA, idxB);
            const multiSheetNames = keys.slice(loIdx, hiIdx + 1);
            const cellParsed = parseCellId(rightSplit.rest);
            if (!cellParsed)
                return new FormulaError('#REF!');
            return {
                __isRange: true,
                grid: sheetsMap[multiSheetNames[0]],
                minCol: cellParsed.colIndex,
                maxCol: cellParsed.colIndex,
                minRow: cellParsed.row,
                maxRow: cellParsed.row,
                rowCount: 1,
                colCount: 1,
                totalCount: multiSheetNames.length,
                sheetsMap,
                multiSheetNames,
                resolver: (_g, cellId, sName) => this.resolveCellScalar(sName ? `${formatSheetPrefix(sName)}${cellId}` : cellId),
            };
        }
        const start = parseCellId(leftRaw);
        let end = null;
        if (start) {
            const rightHasBang = splitSheetBangOutsideQuotes(rightRaw)?.sheetPart !== undefined;
            if (rightHasBang) {
                end = parseCellId(rightRaw);
                if (start.sheetName &&
                    end?.sheetName &&
                    start.sheetName.toLowerCase() !== end.sheetName.toLowerCase()) {
                    return new FormulaError('#REF!');
                }
            }
            else {
                end = parseCellId(rightRaw);
            }
        }
        if (!start || !end)
            return new FormulaError('#REF!');
        const sheetNameRef = start.sheetName || end.sheetName;
        let targetGrid = this.grid;
        let resolvedSheetName = this.options.currentSheetName;
        if (sheetNameRef) {
            const sheetsMap = this.options.sheetsByName;
            if (!sheetsMap)
                return new FormulaError('#REF!');
            const matchedName = Object.keys(sheetsMap).find((k) => k.toLowerCase() === sheetNameRef.toLowerCase());
            if (!matchedName)
                return new FormulaError('#REF!');
            targetGrid = sheetsMap[matchedName];
            resolvedSheetName = matchedName;
        }
        const minCol = Math.min(start.colIndex, end.colIndex);
        const maxCol = Math.max(start.colIndex, end.colIndex);
        const minRow = Math.min(start.row, end.row);
        const maxRow = Math.max(start.row, end.row);
        const rowCount = maxRow - minRow + 1;
        const colCount = maxCol - minCol + 1;
        return {
            __isRange: true,
            grid: targetGrid,
            minCol,
            maxCol,
            minRow,
            maxRow,
            rowCount,
            colCount,
            totalCount: rowCount * colCount,
            sheetName: resolvedSheetName,
            resolver: (_g, cellId, sName) => this.resolveCellScalar(sName && sName !== '__DEFAULT__' ? `${formatSheetPrefix(sName)}${cellId}` : cellId),
        };
    }
    parse() {
        const val = this.parseComparison();
        if (this.peek().type !== 'EOF') {
            return new FormulaError('#ERROR!');
        }
        return this.sanitizeNumericResult(val);
    }
    sanitizeNumericResult(val) {
        if (typeof val === 'number' && (!Number.isFinite(val) || Number.isNaN(val))) {
            return new FormulaError('#NUM!');
        }
        return val;
    }
    parseComparison() {
        const leftStart = this.pos;
        let left = this.parseConcat();
        const leftEnd = this.pos;
        let leftBlank = this.isExprSimplyBlankCellRef(leftStart, leftEnd) && unwrapScalar(left) === '';
        while (this.peek().type === 'OP' &&
            ['=', '==', '<>', '!=', '<', '>', '<=', '>='].includes(this.peek().value)) {
            const op = this.consume().value;
            const rightStart = this.pos;
            const right = this.parseConcat();
            const rightEnd = this.pos;
            const rightBlank = this.isExprSimplyBlankCellRef(rightStart, rightEnd) && unwrapScalar(right) === '';
            const l = unwrapScalar(left);
            const r = unwrapScalar(right);
            const cmp = compareScalars(l, r, leftBlank, rightBlank);
            leftBlank = false;
            if (isError(cmp)) {
                left = cmp;
                continue;
            }
            switch (op) {
                case '=':
                case '==':
                    left = cmp === 0;
                    break;
                case '<>':
                case '!=':
                    left = cmp !== 0;
                    break;
                case '<':
                    left = cmp < 0;
                    break;
                case '>':
                    left = cmp > 0;
                    break;
                case '<=':
                    left = cmp <= 0;
                    break;
                case '>=':
                    left = cmp >= 0;
                    break;
            }
        }
        return left;
    }
    parseConcat() {
        let left = this.parseAddSub();
        while (this.peek().type === 'OP' && this.peek().value === '&') {
            this.consume();
            const right = this.parseAddSub();
            const ls = toStringVal(left);
            if (isError(ls)) {
                left = ls;
                continue;
            }
            const rs = toStringVal(right);
            if (isError(rs)) {
                left = rs;
                continue;
            }
            left = ls + rs;
        }
        return left;
    }
    parseAddSub() {
        let left = this.parseMulDiv();
        while (this.peek().type === 'OP' && (this.peek().value === '+' || this.peek().value === '-')) {
            const op = this.consume().value;
            const right = this.parseMulDiv();
            const ln = toNumber(left);
            if (isError(ln)) {
                left = ln;
                continue;
            }
            const rn = toNumber(right);
            if (isError(rn)) {
                left = rn;
                continue;
            }
            const res = op === '+' ? ln + rn : ln - rn;
            left = Number.isFinite(res) ? res : new FormulaError('#NUM!');
        }
        return left;
    }
    parseMulDiv() {
        let left = this.parsePower();
        while (this.peek().type === 'OP' && (this.peek().value === '*' || this.peek().value === '/')) {
            const op = this.consume().value;
            const right = this.parsePower();
            const ln = toNumber(left);
            if (isError(ln)) {
                left = ln;
                continue;
            }
            const rn = toNumber(right);
            if (isError(rn)) {
                left = rn;
                continue;
            }
            if (op === '/') {
                if (rn === 0) {
                    left = new FormulaError('#DIV/0!');
                    continue;
                }
                const res = ln / rn;
                left = Number.isFinite(res) ? res : new FormulaError('#NUM!');
            }
            else {
                const res = ln * rn;
                left = Number.isFinite(res) ? res : new FormulaError('#NUM!');
            }
        }
        return left;
    }
    // Left-associative ^ (2^3^2 = 64) with unary tighter than ^ (-2^2 = 4) per Excel
    parsePower() {
        let left = this.parseUnary();
        while (this.peek().type === 'OP' && this.peek().value === '^') {
            this.consume();
            const right = this.parseUnary();
            const ln = toNumber(left);
            if (isError(ln)) {
                left = ln;
                continue;
            }
            const rn = toNumber(right);
            if (isError(rn)) {
                left = rn;
                continue;
            }
            const res = Math.pow(ln, rn);
            left = Number.isFinite(res) ? res : new FormulaError('#NUM!');
        }
        return left;
    }
    parseUnary() {
        if (this.peek().type === 'OP' && (this.peek().value === '+' || this.peek().value === '-')) {
            const op = this.consume().value;
            const val = this.parseUnary();
            const n = toNumber(val);
            if (isError(n))
                return n;
            return op === '-' ? (n === 0 ? 0 : -n) : n;
        }
        return this.parsePostfix();
    }
    parsePostfix() {
        let val = this.parsePrimary();
        while (this.peek().type === 'OP' && this.peek().value === '%') {
            this.consume();
            const n = toNumber(val);
            if (isError(n))
                return n;
            val = n / 100;
        }
        return val;
    }
    scanArgSlices() {
        const slices = [];
        if (this.peek().type === 'RPAREN') {
            this.consume();
            return { slices, closed: true };
        }
        let depth = 0;
        let argStart = this.pos;
        while (this.pos < this.tokens.length) {
            const t = this.peek();
            if (t.type === 'EOF') {
                return { slices, closed: false };
            }
            if (t.type === 'LPAREN') {
                depth++;
                this.pos++;
            }
            else if (t.type === 'RPAREN') {
                if (depth === 0) {
                    const argEnd = this.pos;
                    slices.push({ start: argStart, end: argEnd, isOmitted: argEnd === argStart });
                    this.pos++;
                    return { slices, closed: true };
                }
                depth--;
                this.pos++;
            }
            else if (t.type === 'COMMA' && depth === 0) {
                const argEnd = this.pos;
                slices.push({ start: argStart, end: argEnd, isOmitted: argEnd === argStart });
                this.pos++;
                argStart = this.pos;
            }
            else {
                this.pos++;
            }
        }
        return { slices, closed: false };
    }
    makeArgEvaluators(slices) {
        return slices.map((slice) => ({
            isOmitted: slice.isOmitted,
            isBlankCellRef: () => !slice.isOmitted && this.isExprSimplyBlankCellRef(slice.start, slice.end),
            eval: () => {
                if (slice.isOmitted)
                    return 0; // Omitted Excel argument coerces to 0
                const subTokens = this.tokens.slice(slice.start, slice.end);
                subTokens.push({ type: 'EOF', value: '' });
                const subParser = new Parser(subTokens, this.grid, this.options);
                return subParser.parse();
            },
        }));
    }
    parsePrimary() {
        const tok = this.peek();
        if (tok.type === 'NUMBER') {
            this.consume();
            const num = Number(tok.value);
            return Number.isFinite(num) ? num : new FormulaError('#NUM!');
        }
        if (tok.type === 'STRING') {
            this.consume();
            return tok.value;
        }
        if (tok.type === 'ERROR') {
            this.consume();
            return new FormulaError(tok.value);
        }
        if (tok.type === 'RANGE') {
            this.consume();
            return this.resolveRange(tok.value);
        }
        if (tok.type === 'LPAREN') {
            this.consume();
            const inner = this.parseComparison();
            if (this.peek().type === 'RPAREN') {
                this.consume();
            }
            else {
                return new FormulaError('#ERROR!');
            }
            return inner;
        }
        if (tok.type === 'IDENT') {
            this.consume();
            if (this.peek().type === 'LPAREN') {
                this.consume();
                const { slices, closed } = this.scanArgSlices();
                if (!closed)
                    return new FormulaError('#ERROR!');
                const fnName = tok.value.toUpperCase();
                const lazyArgs = this.makeArgEvaluators(slices);
                return this.callFunctionLazy(fnName, lazyArgs);
            }
            const upper = tok.value.toUpperCase();
            if (upper === 'TRUE')
                return true;
            if (upper === 'FALSE')
                return false;
            if (parseCellId(tok.value)) {
                return this.resolveCellScalar(tok.value);
            }
            // Defined name (named range), e.g. =SUM(Sales)
            const namedRef = this.options.namedRanges?.[upper] ?? this.options.namedRanges?.[tok.value];
            if (namedRef !== undefined && namedRef !== null && String(namedRef).trim() !== '') {
                const ref = String(namedRef).trim();
                if (ref.includes(':')) {
                    return this.resolveRange(ref);
                }
                if (parseCellId(ref)) {
                    return this.resolveCellScalar(ref);
                }
                if (ref.startsWith('=')) {
                    return evaluateScalarInternal(ref, this.grid, this.options);
                }
                const namedNum = parseSpreadsheetNumber(ref);
                if (namedNum !== null)
                    return namedNum;
                const unquoted = ref.length >= 2 && ref.startsWith('"') && ref.endsWith('"') ? ref.slice(1, -1) : ref;
                return unquoted;
            }
            // Sheet ref containing a colon or non-existent sheet
            if (tok.value.includes('!')) {
                return new FormulaError('#REF!');
            }
            return new FormulaError('#NAME?');
        }
        return new FormulaError('#ERROR!');
    }
    callFunctionLazy(name, lazyArgs) {
        // Lazy / reference-aware functions evaluated FIRST (no eager branch evaluation!)
        switch (name) {
            case 'IF': {
                if (lazyArgs.length < 2)
                    return new FormulaError('#VALUE!');
                const cond = toBoolean(lazyArgs[0].eval());
                if (isError(cond))
                    return cond;
                if (cond) {
                    return lazyArgs[1].isOmitted ? 0 : unwrapScalar(lazyArgs[1].eval());
                }
                if (lazyArgs.length < 3)
                    return false;
                return lazyArgs[2].isOmitted ? 0 : unwrapScalar(lazyArgs[2].eval());
            }
            case 'IFS': {
                if (lazyArgs.length < 2)
                    return new FormulaError('#VALUE!');
                for (let i = 0; i + 1 < lazyArgs.length; i += 2) {
                    const cond = toBoolean(lazyArgs[i].eval());
                    if (isError(cond))
                        return cond;
                    if (cond) {
                        return lazyArgs[i + 1].isOmitted ? 0 : unwrapScalar(lazyArgs[i + 1].eval());
                    }
                }
                return new FormulaError('#N/A');
            }
            case 'IFERROR': {
                if (lazyArgs.length < 2)
                    return new FormulaError('#VALUE!');
                const primary = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(primary))
                    return primary; // NEVER swallow real circular dependency!
                return isError(primary)
                    ? lazyArgs[1].isOmitted
                        ? 0
                        : unwrapScalar(lazyArgs[1].eval())
                    : primary;
            }
            case 'IFNA': {
                if (lazyArgs.length < 2)
                    return new FormulaError('#VALUE!');
                const primary = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(primary))
                    return primary;
                return isError(primary) && primary.code === '#N/A'
                    ? lazyArgs[1].isOmitted
                        ? 0
                        : unwrapScalar(lazyArgs[1].eval())
                    : primary;
            }
            case 'CHOOSE': {
                if (lazyArgs.length < 2)
                    return new FormulaError('#VALUE!');
                const idxNum = toNumber(lazyArgs[0].eval());
                if (isError(idxNum))
                    return idxNum;
                const idx = Math.trunc(idxNum);
                if (idx < 1 || idx >= lazyArgs.length)
                    return new FormulaError('#VALUE!');
                return lazyArgs[idx].isOmitted ? 0 : unwrapScalar(lazyArgs[idx].eval());
            }
            case 'SWITCH': {
                if (lazyArgs.length < 3)
                    return new FormulaError('#VALUE!');
                const target = unwrapScalar(lazyArgs[0].eval());
                if (isError(target))
                    return target;
                let i = 1;
                while (i + 1 < lazyArgs.length) {
                    const cand = unwrapScalar(lazyArgs[i].eval());
                    if (!isError(cand) && compareScalars(target, cand) === 0) {
                        return unwrapScalar(lazyArgs[i + 1].eval());
                    }
                    i += 2;
                }
                if (i < lazyArgs.length) {
                    return unwrapScalar(lazyArgs[i].eval());
                }
                return new FormulaError('#N/A');
            }
            case 'ISBLANK': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                if (lazyArgs[0].isBlankCellRef())
                    return true;
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                // Literal "" is NOT blank in Excel; empty cell ref IS blank!
                return false;
            }
            case 'ISTEXT': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                if (lazyArgs[0].isBlankCellRef())
                    return false;
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                if (isError(v))
                    return false;
                return typeof v === 'string';
            }
            case 'ISERROR': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                return isError(v);
            }
            case 'ISERR': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                return isError(v) && v.code !== '#N/A';
            }
            case 'ISNA': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                return isError(v) && v.code === '#N/A';
            }
            case 'ISNUMBER': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                return typeof v === 'number' && Number.isFinite(v);
            }
            case 'ISLOGICAL': {
                if (lazyArgs.length < 1 || lazyArgs[0].isOmitted)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(lazyArgs[0].eval());
                if (isCircularError(v))
                    return v;
                return typeof v === 'boolean';
            }
        }
        // Eager functions: check omitted args cleanly and evaluate
        const args = lazyArgs.map((a) => (a.isOmitted ? '' : a.eval()));
        const result = this.callEagerFunction(name, args);
        return this.sanitizeNumericResult(result);
    }
    callEagerFunction(name, args) {
        switch (name) {
            case 'SUM': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                return nums.reduce((acc, v) => acc + v, 0);
            }
            case 'AVG':
            case 'AVERAGE': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return new FormulaError('#DIV/0!');
                return nums.reduce((acc, v) => acc + v, 0) / nums.length;
            }
            case 'COUNT': {
                let count = 0;
                for (const arg of args) {
                    if (isRange(arg)) {
                        iterateRangePositions(arg, (_r, _c, val) => {
                            if (typeof val === 'number' && Number.isFinite(val)) {
                                count++;
                            }
                        });
                    }
                    else {
                        if (isError(arg) || arg === '' || typeof arg === 'boolean')
                            continue;
                        if (typeof arg === 'number' && Number.isFinite(arg)) {
                            count++;
                        }
                        else if (typeof arg === 'string' && parseSpreadsheetNumber(arg) !== null) {
                            count++;
                        }
                    }
                }
                return count;
            }
            case 'COUNTA': {
                let count = 0;
                for (const arg of args) {
                    if (isRange(arg)) {
                        if (arg.totalCount > 5000) {
                            for (const k of Object.keys(arg.grid)) {
                                const raw = arg.grid[k];
                                if (raw === undefined || raw === '')
                                    continue;
                                const p = parseCellId(k);
                                if (p && p.colIndex >= arg.minCol && p.colIndex <= arg.maxCol && p.row >= arg.minRow && p.row <= arg.maxRow) {
                                    count++;
                                }
                            }
                        }
                        else {
                            for (let ro = 0; ro < arg.rowCount; ro++) {
                                for (let co = 0; co < arg.colCount; co++) {
                                    const cellId = `${colIndexToLetter(arg.minCol + co)}${arg.minRow + ro}`;
                                    const raw = arg.grid[cellId];
                                    if (raw !== undefined && raw !== '')
                                        count++;
                                }
                            }
                        }
                    }
                    else if (arg !== '') {
                        count++;
                    }
                }
                return count;
            }
            case 'COUNTBLANK': {
                let blanks = 0;
                for (const arg of args) {
                    if (isRange(arg)) {
                        let nonEmpty = 0;
                        iterateRangePositions(arg, (_r, _c, val, raw) => {
                            if (raw !== '' && val !== '')
                                nonEmpty++;
                        });
                        blanks += Math.max(0, arg.totalCount - nonEmpty);
                    }
                    else if (arg === '') {
                        blanks++;
                    }
                }
                return blanks;
            }
            case 'MIN': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return 0;
                let min = nums[0];
                for (let i = 1; i < nums.length; i++)
                    if (nums[i] < min)
                        min = nums[i];
                return min;
            }
            case 'MAX': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return 0;
                let max = nums[0];
                for (let i = 1; i < nums.length; i++)
                    if (nums[i] > max)
                        max = nums[i];
                return max;
            }
            case 'MEDIAN': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return new FormulaError('#NUM!');
                const sorted = [...nums].sort((a, b) => a - b);
                const mid = Math.floor(sorted.length / 2);
                return sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
            }
            case 'STDEV':
            case 'STDEV.S':
            case 'STDEVP':
            case 'STDEV.P': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                const isPop = name.endsWith('P');
                if (nums.length < (isPop ? 1 : 2))
                    return new FormulaError('#DIV/0!');
                const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
                const sqDiff = nums.reduce((a, b) => a + (b - mean) * (b - mean), 0);
                return Math.sqrt(sqDiff / (isPop ? nums.length : nums.length - 1));
            }
            case 'VAR':
            case 'VAR.S':
            case 'VARP':
            case 'VAR.P': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                const isPop = name.endsWith('P');
                if (nums.length < (isPop ? 1 : 2))
                    return new FormulaError('#DIV/0!');
                const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
                const sqDiff = nums.reduce((a, b) => a + (b - mean) * (b - mean), 0);
                return sqDiff / (isPop ? nums.length : nums.length - 1);
            }
            case 'PRODUCT': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return 0;
                return nums.reduce((acc, v) => acc * v, 1);
            }
            case 'SUMPRODUCT': {
                if (args.length === 0)
                    return new FormulaError('#VALUE!');
                const rangeArgs = args.map((a) => (isRange(a) ? a : null));
                let rows = 1;
                let cols = 1;
                const firstRange = rangeArgs.find((r) => r !== null);
                if (firstRange) {
                    rows = firstRange.rowCount;
                    cols = firstRange.colCount;
                    for (const r of rangeArgs) {
                        if (r && (r.rowCount !== rows || r.colCount !== cols)) {
                            return new FormulaError('#VALUE!');
                        }
                    }
                }
                const total = rows * cols;
                if (total > 5000 && firstRange) {
                    let sum = 0;
                    let err = null;
                    iterateRangePositions(firstRange, (ro, co) => {
                        let prod = 1;
                        for (let ai = 0; ai < args.length; ai++) {
                            const v = rangeArgs[ai] ? getRangeCellAt(rangeArgs[ai], ro, co).val : unwrapScalar(args[ai]);
                            if (isError(v)) {
                                err = v;
                                return false;
                            }
                            const n = typeof v === 'number' ? v : parseSpreadsheetNumber(v);
                            prod *= n === null ? 0 : n;
                        }
                        sum += prod;
                    });
                    return err || sum;
                }
                let sum = 0;
                for (let ro = 0; ro < rows; ro++) {
                    for (let co = 0; co < cols; co++) {
                        let prod = 1;
                        for (let ai = 0; ai < args.length; ai++) {
                            const v = rangeArgs[ai] ? getRangeCellAt(rangeArgs[ai], ro, co).val : unwrapScalar(args[ai]);
                            if (isError(v))
                                return v;
                            const n = typeof v === 'number' ? v : parseSpreadsheetNumber(v);
                            prod *= n === null ? 0 : n;
                        }
                        sum += prod;
                    }
                }
                return sum;
            }
            case 'SUMIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const criteria = unwrapScalar(args[1]);
                if (!isRange(args[0])) {
                    const val = unwrapScalar(args[0]);
                    if (isError(val))
                        return val;
                    if (!matchesCriteria(val, criteria))
                        return 0;
                    const t = args.length >= 3 ? unwrapScalar(args[2]) : val;
                    if (isError(t))
                        return t;
                    const n = typeof t === 'number' ? t : parseSpreadsheetNumber(t);
                    return n ?? 0;
                }
                const critRange = args[0];
                const sumRange = args.length >= 3 && isRange(args[2]) ? args[2] : critRange;
                let total = 0;
                let err = null;
                iterateRangePositions(critRange, (ro, co, cellVal) => {
                    if (matchesCriteria(cellVal, criteria)) {
                        const targetVal = getRangeCellAt(sumRange, ro, co).val;
                        if (isError(targetVal)) {
                            err = targetVal;
                            return false;
                        }
                        const n = typeof targetVal === 'number' ? targetVal : parseSpreadsheetNumber(targetVal);
                        if (n !== null)
                            total += n;
                    }
                });
                return err || total;
            }
            case 'COUNTIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const criteria = unwrapScalar(args[1]);
                if (!isRange(args[0])) {
                    return matchesCriteria(unwrapScalar(args[0]), criteria) ? 1 : 0;
                }
                const critRange = args[0];
                let count = 0;
                if (critRange.totalCount > 5000 && matchesCriteria('', criteria)) {
                    let populatedMatch = 0;
                    let populatedCount = 0;
                    for (const k of Object.keys(critRange.grid)) {
                        if (!critRange.grid[k])
                            continue;
                        const p = parseCellId(k);
                        if (p && p.colIndex >= critRange.minCol && p.colIndex <= critRange.maxCol && p.row >= critRange.minRow && p.row <= critRange.maxRow) {
                            populatedCount++;
                            const v = critRange.resolver(critRange.grid, p.cellId, critRange.sheetName);
                            if (matchesCriteria(v, criteria))
                                populatedMatch++;
                        }
                    }
                    return (critRange.totalCount - populatedCount) + populatedMatch;
                }
                iterateRangePositions(critRange, (_ro, _co, val) => {
                    if (matchesCriteria(val, criteria))
                        count++;
                });
                return count;
            }
            case 'AVERAGEIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const criteria = unwrapScalar(args[1]);
                if (!isRange(args[0])) {
                    const val = unwrapScalar(args[0]);
                    if (!matchesCriteria(val, criteria))
                        return new FormulaError('#DIV/0!');
                    const t = args.length >= 3 ? unwrapScalar(args[2]) : val;
                    if (isError(t))
                        return t;
                    const n = typeof t === 'number' ? t : parseSpreadsheetNumber(t);
                    return n !== null ? n : new FormulaError('#DIV/0!');
                }
                const critRange = args[0];
                const avgRange = args.length >= 3 && isRange(args[2]) ? args[2] : critRange;
                let total = 0;
                let count = 0;
                let err = null;
                iterateRangePositions(critRange, (ro, co, cellVal) => {
                    if (matchesCriteria(cellVal, criteria)) {
                        const targetVal = getRangeCellAt(avgRange, ro, co).val;
                        if (isError(targetVal)) {
                            err = targetVal;
                            return false;
                        }
                        const n = typeof targetVal === 'number' ? targetVal : parseSpreadsheetNumber(targetVal);
                        if (n !== null) {
                            total += n;
                            count++;
                        }
                    }
                });
                if (err)
                    return err;
                return count === 0 ? new FormulaError('#DIV/0!') : total / count;
            }
            case 'SUMIFS':
            case 'AVERAGEIFS':
            case 'MINIFS':
            case 'MAXIFS': {
                if (args.length < 3 || (args.length - 1) % 2 !== 0)
                    return new FormulaError('#VALUE!');
                if (!isRange(args[0]))
                    return new FormulaError('#VALUE!');
                const targetRange = args[0];
                const pairs = [];
                for (let i = 1; i + 1 < args.length; i += 2) {
                    if (!isRange(args[i]))
                        return new FormulaError('#VALUE!');
                    const r = args[i];
                    if (r.rowCount !== targetRange.rowCount || r.colCount !== targetRange.colCount) {
                        return new FormulaError('#VALUE!');
                    }
                    pairs.push({ range: r, criteria: unwrapScalar(args[i + 1]) });
                }
                let total = 0;
                let count = 0;
                let best = name === 'MINIFS' ? Infinity : -Infinity;
                let err = null;
                iterateRangePositions(targetRange, (ro, co, targetVal) => {
                    for (const p of pairs) {
                        if (!matchesCriteria(getRangeCellAt(p.range, ro, co).val, p.criteria))
                            return;
                    }
                    if (isError(targetVal)) {
                        err = targetVal;
                        return false;
                    }
                    const n = typeof targetVal === 'number' ? targetVal : parseSpreadsheetNumber(targetVal);
                    if (n !== null) {
                        total += n;
                        count++;
                        if (name === 'MINIFS' && n < best)
                            best = n;
                        if (name === 'MAXIFS' && n > best)
                            best = n;
                    }
                });
                if (err)
                    return err;
                if (name === 'SUMIFS')
                    return total;
                if (name === 'AVERAGEIFS')
                    return count === 0 ? new FormulaError('#DIV/0!') : total / count;
                return count === 0 ? 0 : best;
            }
            case 'COUNTIFS': {
                if (args.length < 2 || args.length % 2 !== 0)
                    return new FormulaError('#VALUE!');
                if (!isRange(args[0]))
                    return new FormulaError('#VALUE!');
                const firstRange = args[0];
                const pairs = [];
                for (let i = 0; i + 1 < args.length; i += 2) {
                    if (!isRange(args[i]))
                        return new FormulaError('#VALUE!');
                    const r = args[i];
                    if (r.rowCount !== firstRange.rowCount || r.colCount !== firstRange.colCount) {
                        return new FormulaError('#VALUE!');
                    }
                    pairs.push({ range: r, criteria: unwrapScalar(args[i + 1]) });
                }
                let count = 0;
                iterateRangePositions(firstRange, (ro, co) => {
                    for (const p of pairs) {
                        if (!matchesCriteria(getRangeCellAt(p.range, ro, co).val, p.criteria))
                            return;
                    }
                    count++;
                });
                return count;
            }
            case 'VLOOKUP': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const lookupVal = unwrapScalar(args[0]);
                if (isError(lookupVal))
                    return lookupVal;
                if (!isRange(args[1]))
                    return new FormulaError('#VALUE!');
                const table = args[1];
                const colIdxNum = toNumber(args[2]);
                if (isError(colIdxNum))
                    return colIdxNum;
                const colIdx = Math.trunc(colIdxNum);
                if (colIdx < 1)
                    return new FormulaError('#VALUE!');
                if (colIdx > table.colCount)
                    return new FormulaError('#REF!');
                const approx = args.length >= 4 ? toBoolean(args[3]) : true;
                if (isError(approx))
                    return approx;
                if (!approx) {
                    for (let ro = 0; ro < table.rowCount; ro++) {
                        const keyVal = getRangeCellAt(table, ro, 0).val;
                        if (compareScalars(keyVal, lookupVal) === 0)
                            return getRangeCellAt(table, ro, colIdx - 1).val;
                    }
                    return new FormulaError('#N/A');
                }
                let bestRow = -1;
                for (let ro = 0; ro < table.rowCount; ro++) {
                    const keyVal = getRangeCellAt(table, ro, 0).val;
                    if (keyVal === '' || isError(keyVal))
                        continue;
                    const cmp = compareScalars(keyVal, lookupVal);
                    if (!isError(cmp) && typeof keyVal === typeof lookupVal && cmp <= 0)
                        bestRow = ro;
                }
                return bestRow === -1 ? new FormulaError('#N/A') : getRangeCellAt(table, bestRow, colIdx - 1).val;
            }
            case 'HLOOKUP': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const lookupVal = unwrapScalar(args[0]);
                if (isError(lookupVal))
                    return lookupVal;
                if (!isRange(args[1]))
                    return new FormulaError('#VALUE!');
                const table = args[1];
                const rowIdxNum = toNumber(args[2]);
                if (isError(rowIdxNum))
                    return rowIdxNum;
                const rowIdx = Math.trunc(rowIdxNum);
                if (rowIdx < 1)
                    return new FormulaError('#VALUE!');
                if (rowIdx > table.rowCount)
                    return new FormulaError('#REF!');
                const approx = args.length >= 4 ? toBoolean(args[3]) : true;
                if (isError(approx))
                    return approx;
                if (!approx) {
                    for (let co = 0; co < table.colCount; co++) {
                        const keyVal = getRangeCellAt(table, 0, co).val;
                        if (compareScalars(keyVal, lookupVal) === 0)
                            return getRangeCellAt(table, rowIdx - 1, co).val;
                    }
                    return new FormulaError('#N/A');
                }
                let bestCol = -1;
                for (let co = 0; co < table.colCount; co++) {
                    const keyVal = getRangeCellAt(table, 0, co).val;
                    if (keyVal === '' || isError(keyVal))
                        continue;
                    const cmp = compareScalars(keyVal, lookupVal);
                    if (!isError(cmp) && typeof keyVal === typeof lookupVal && cmp <= 0)
                        bestCol = co;
                }
                return bestCol === -1 ? new FormulaError('#N/A') : getRangeCellAt(table, rowIdx - 1, bestCol).val;
            }
            case 'XLOOKUP': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const lookupVal = unwrapScalar(args[0]);
                if (isError(lookupVal))
                    return lookupVal;
                if (!isRange(args[1]) || !isRange(args[2]))
                    return new FormulaError('#VALUE!');
                const lookupArr = args[1];
                const returnArr = args[2];
                const notFoundVal = args.length >= 4 && args[3] !== '' ? unwrapScalar(args[3]) : new FormulaError('#N/A');
                const matchMode = args.length >= 5 && args[4] !== '' ? toNumber(args[4]) : 0;
                if (isError(matchMode))
                    return matchMode;
                const isVertical = lookupArr.rowCount >= lookupArr.colCount;
                const len = isVertical ? lookupArr.rowCount : lookupArr.colCount;
                const getL = (idx) => isVertical ? getRangeCellAt(lookupArr, idx, 0).val : getRangeCellAt(lookupArr, 0, idx).val;
                const getR = (idx) => returnArr.rowCount >= returnArr.colCount
                    ? getRangeCellAt(returnArr, idx, 0).val
                    : getRangeCellAt(returnArr, 0, idx).val;
                if (Math.trunc(matchMode) === 2 && typeof lookupVal === 'string') {
                    const re = wildcardToRegex(lookupVal);
                    for (let i = 0; i < len; i++) {
                        const v = getL(i);
                        if (typeof v === 'string' && re.test(v))
                            return getR(i);
                    }
                    return notFoundVal;
                }
                for (let i = 0; i < len; i++) {
                    if (compareScalars(getL(i), lookupVal) === 0)
                        return getR(i);
                }
                return notFoundVal;
            }
            case 'INDEX': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                if (!isRange(args[0]))
                    return unwrapScalar(args[0]);
                const range = args[0];
                const rNum = toNumber(args[1] ?? 1);
                if (isError(rNum))
                    return rNum;
                let rowOff = Math.trunc(rNum);
                let colOff = 1;
                if (args.length >= 3 && args[2] !== '') {
                    const cNum = toNumber(args[2]);
                    if (isError(cNum))
                        return cNum;
                    colOff = Math.trunc(cNum);
                }
                else if (range.rowCount === 1 && range.colCount > 1) {
                    colOff = rowOff;
                    rowOff = 1;
                }
                if (rowOff < 1 || colOff < 1 || rowOff > range.rowCount || colOff > range.colCount) {
                    return new FormulaError('#REF!');
                }
                return getRangeCellAt(range, rowOff - 1, colOff - 1).val;
            }
            case 'MATCH': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const lookupVal = unwrapScalar(args[0]);
                if (isError(lookupVal))
                    return lookupVal;
                if (!isRange(args[1]))
                    return new FormulaError('#VALUE!');
                const range = args[1];
                const matchType = args.length >= 3 && args[2] !== '' ? toNumber(args[2]) : 1;
                if (isError(matchType))
                    return matchType;
                const mode = Math.trunc(matchType);
                const isVert = range.rowCount >= range.colCount;
                const len = isVert ? range.rowCount : range.colCount;
                const getAt = (idx) => isVert ? getRangeCellAt(range, idx, 0).val : getRangeCellAt(range, 0, idx).val;
                if (mode === 0) {
                    if (typeof lookupVal === 'string' && hasUnescapedWildcard(lookupVal)) {
                        const re = wildcardToRegex(lookupVal);
                        for (let i = 0; i < len; i++) {
                            const v = getAt(i);
                            if (typeof v === 'string' && re.test(v))
                                return i + 1;
                        }
                        return new FormulaError('#N/A');
                    }
                    for (let i = 0; i < len; i++) {
                        if (compareScalars(getAt(i), lookupVal) === 0)
                            return i + 1;
                    }
                    return new FormulaError('#N/A');
                }
                let best = -1;
                for (let i = 0; i < len; i++) {
                    const v = getAt(i);
                    if (v === '' || isError(v))
                        continue;
                    const cmp = compareScalars(v, lookupVal);
                    if (isError(cmp))
                        continue;
                    if (mode > 0 && cmp <= 0)
                        best = i;
                    else if (mode < 0 && cmp >= 0)
                        best = i;
                }
                return best === -1 ? new FormulaError('#N/A') : best + 1;
            }
            case 'AND': {
                let count = 0;
                const scalars = flattenArgsToScalars(args);
                for (const s of scalars) {
                    if (isError(s))
                        return s;
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    count++;
                    if (!b)
                        return false;
                }
                return count === 0 ? new FormulaError('#VALUE!') : true;
            }
            case 'OR': {
                let count = 0;
                const scalars = flattenArgsToScalars(args);
                for (const s of scalars) {
                    if (isError(s))
                        return s;
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    count++;
                    if (b)
                        return true;
                }
                return count === 0 ? new FormulaError('#VALUE!') : false;
            }
            case 'NOT': {
                if (args.length < 1 || args[0] === '')
                    return new FormulaError('#VALUE!');
                const b = toBoolean(args[0]);
                return isError(b) ? b : !b;
            }
            case 'XOR': {
                let trues = 0;
                let count = 0;
                const scalars = flattenArgsToScalars(args);
                for (const s of scalars) {
                    if (isError(s))
                        return s;
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    count++;
                    if (b)
                        trues++;
                }
                return count === 0 ? new FormulaError('#VALUE!') : trues % 2 === 1;
            }
            case 'ABS': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                return isError(n) ? n : Math.abs(n);
            }
            case 'ROUND': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                return roundHalfAwayFromZero(n, digits);
            }
            case 'ROUNDUP': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                return roundUpAwayFromZero(n, digits);
            }
            case 'ROUNDDOWN':
            case 'TRUNC': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                return roundDownTowardZero(n, digits);
            }
            case 'INT': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                return Math.floor(cleanFloatNoise(n));
            }
            case 'FLOOR': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const sig = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(sig))
                    return sig;
                if (n === 0 && sig === 0)
                    return 0;
                if (sig === 0)
                    return new FormulaError('#DIV/0!');
                if (n > 0 && sig < 0)
                    return new FormulaError('#NUM!');
                const q = cleanFloatNoise(n / sig);
                return cleanFloatNoise(Math.floor(q) * sig);
            }
            case 'CEIL':
            case 'CEILING': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const sig = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(sig))
                    return sig;
                if (n === 0 && sig === 0)
                    return 0;
                if (sig === 0)
                    return new FormulaError('#DIV/0!');
                if (n > 0 && sig < 0)
                    return new FormulaError('#NUM!');
                const q = cleanFloatNoise(n / sig);
                return cleanFloatNoise(Math.ceil(q) * sig);
            }
            case 'MOD': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const a = toNumber(args[0]);
                if (isError(a))
                    return a;
                const b = toNumber(args[1]);
                if (isError(b))
                    return b;
                if (b === 0)
                    return new FormulaError('#DIV/0!');
                const res = cleanFloatNoise(a - b * Math.floor(a / b));
                return Object.is(res, -0) ? 0 : res;
            }
            case 'POWER': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const a = toNumber(args[0]);
                if (isError(a))
                    return a;
                const b = toNumber(args[1]);
                if (isError(b))
                    return b;
                const res = Math.pow(a, b);
                return Number.isFinite(res) ? res : new FormulaError('#NUM!');
            }
            case 'SQRT': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                if (n < 0)
                    return new FormulaError('#NUM!');
                return Math.sqrt(n);
            }
            case 'EXP': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                const res = Math.exp(n);
                return Number.isFinite(res) ? res : new FormulaError('#NUM!');
            }
            case 'LN': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                if (n <= 0)
                    return new FormulaError('#NUM!');
                return Math.log(n);
            }
            case 'LOG10': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                if (n <= 0)
                    return new FormulaError('#NUM!');
                return Math.log10(n);
            }
            case 'LOG': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                if (isError(n))
                    return n;
                if (n <= 0)
                    return new FormulaError('#NUM!');
                const base = args.length >= 2 ? toNumber(args[1]) : 10;
                if (isError(base))
                    return base;
                if (base <= 0 || base === 1)
                    return new FormulaError('#NUM!');
                return Math.log(n) / Math.log(base);
            }
            case 'SIGN': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const n = toNumber(args[0]);
                return isError(n) ? n : Math.sign(n);
            }
            case 'PI':
                return Math.PI;
            case 'RAND':
                return Math.random();
            case 'RANDBETWEEN': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const min = toNumber(args[0]);
                if (isError(min))
                    return min;
                const max = toNumber(args[1]);
                if (isError(max))
                    return max;
                const lo = Math.ceil(min);
                const hi = Math.floor(max);
                if (lo > hi)
                    return new FormulaError('#NUM!');
                return Math.floor(Math.random() * (hi - lo + 1)) + lo;
            }
            case 'PMT': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const rate = toNumber(args[0]);
                if (isError(rate))
                    return rate;
                const nper = toNumber(args[1]);
                if (isError(nper))
                    return nper;
                const pv = toNumber(args[2]);
                if (isError(pv))
                    return pv;
                const fv = args.length >= 4 && args[3] !== '' ? toNumber(args[3]) : 0;
                if (isError(fv))
                    return fv;
                const type = args.length >= 5 && args[4] !== '' ? toNumber(args[4]) : 0;
                if (isError(type))
                    return type;
                if (nper === 0)
                    return new FormulaError('#NUM!');
                if (rate === 0)
                    return -(pv + fv) / nper;
                const pvif = Math.pow(1 + rate, nper);
                let pmt = (rate / (pvif - 1)) * -(pv * pvif + fv);
                if (type !== 0)
                    pmt /= 1 + rate;
                return Number.isFinite(pmt) ? pmt : new FormulaError('#NUM!');
            }
            case 'NPV': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const rate = toNumber(args[0]);
                if (isError(rate))
                    return rate;
                if (rate <= -1)
                    return new FormulaError('#DIV/0!');
                const values = flattenArgsToNumbers(args.slice(1));
                if (isError(values))
                    return values;
                let npv = 0;
                for (let i = 0; i < values.length; i++) {
                    npv += values[i] / Math.pow(1 + rate, i + 1);
                }
                return Number.isFinite(npv) ? npv : new FormulaError('#NUM!');
            }
            case 'CONCAT':
            case 'CONCATENATE': {
                const scalars = flattenArgsToScalars(args);
                let out = '';
                for (const s of scalars) {
                    if (isError(s))
                        return s;
                    out += s === '' ? '' : formatScalarToText(s);
                }
                return out;
            }
            case 'TEXTJOIN': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const delim = toStringVal(args[0]);
                if (isError(delim))
                    return delim;
                const ignoreEmpty = toBoolean(args[1]);
                if (isError(ignoreEmpty))
                    return ignoreEmpty;
                const scalars = flattenArgsToScalars(args.slice(2));
                const parts = [];
                for (const s of scalars) {
                    if (isError(s))
                        return s;
                    const str = s === '' ? '' : formatScalarToText(s);
                    if (ignoreEmpty && str === '')
                        continue;
                    parts.push(str);
                }
                return parts.join(delim);
            }
            case 'TEXT': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const val = unwrapScalar(args[0]);
                if (isError(val))
                    return val;
                const fmt = toStringVal(args[1]);
                if (isError(fmt))
                    return fmt;
                const n = typeof val === 'number' ? val : parseSpreadsheetNumber(val);
                if (n !== null) {
                    if (fmt.includes('%')) {
                        const decMatch = fmt.match(/\.([0#]+)/);
                        const dec = decMatch ? decMatch[1].length : 0;
                        return `${cleanFloatNoise(n * 100).toFixed(dec)}%`;
                    }
                    const decMatch = fmt.match(/\.([0#]+)/);
                    const dec = decMatch ? decMatch[1].length : 0;
                    const hasCommas = fmt.includes(',');
                    const currencyMatch = fmt.match(/^([$₹€£¥])/);
                    const fixed = Math.abs(n).toFixed(dec);
                    const [ip, dp] = fixed.split('.');
                    const intFormatted = hasCommas ? ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : ip;
                    const body = dp !== undefined ? `${intFormatted}.${dp}` : intFormatted;
                    const prefix = currencyMatch ? currencyMatch[1] : '';
                    return n < 0 ? `-${prefix}${body}` : `${prefix}${body}`;
                }
                return formatScalarToText(val);
            }
            case 'VALUE': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const s = unwrapScalar(args[0]);
                if (isError(s))
                    return s;
                if (typeof s === 'number')
                    return s;
                const parsed = parseSpreadsheetNumber(s);
                return parsed === null ? new FormulaError('#VALUE!') : parsed;
            }
            case 'UPPER': {
                const s = toStringVal(args[0] ?? '');
                return isError(s) ? s : s.toUpperCase();
            }
            case 'LOWER': {
                const s = toStringVal(args[0] ?? '');
                return isError(s) ? s : s.toLowerCase();
            }
            case 'PROPER': {
                const s = toStringVal(args[0] ?? '');
                if (isError(s))
                    return s;
                return s.replace(/\p{L}+/gu, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
            }
            case 'LEN': {
                const s = toStringVal(args[0] ?? '');
                return isError(s) ? s : s.length;
            }
            case 'TRIM': {
                const s = toStringVal(args[0] ?? '');
                return isError(s) ? s : s.trim().replace(/\s+/g, ' ');
            }
            case 'LEFT': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const s = toStringVal(args[0]);
                if (isError(s))
                    return s;
                const n = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(n))
                    return n;
                const count = Math.trunc(n);
                if (count < 0)
                    return new FormulaError('#VALUE!');
                return s.slice(0, count);
            }
            case 'RIGHT': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const s = toStringVal(args[0]);
                if (isError(s))
                    return s;
                const n = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(n))
                    return n;
                const count = Math.trunc(n);
                if (count < 0)
                    return new FormulaError('#VALUE!');
                return count === 0 ? '' : s.slice(-count);
            }
            case 'MID': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const s = toStringVal(args[0]);
                if (isError(s))
                    return s;
                const start = toNumber(args[1]);
                if (isError(start))
                    return start;
                const length = toNumber(args[2]);
                if (isError(length))
                    return length;
                const st = Math.trunc(start);
                const len = Math.trunc(length);
                if (st < 1 || len < 0)
                    return new FormulaError('#VALUE!');
                return s.slice(st - 1, st - 1 + len);
            }
            case 'FIND':
            case 'SEARCH': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const needle = toStringVal(args[0]);
                if (isError(needle))
                    return needle;
                const haystack = toStringVal(args[1]);
                if (isError(haystack))
                    return haystack;
                const startNum = args.length >= 3 && args[2] !== '' ? toNumber(args[2]) : 1;
                if (isError(startNum))
                    return startNum;
                const startIdx = Math.trunc(startNum) - 1;
                if (startIdx < 0 || startIdx > haystack.length)
                    return new FormulaError('#VALUE!');
                if (name === 'FIND') {
                    const found = haystack.indexOf(needle, startIdx);
                    return found === -1 ? new FormulaError('#VALUE!') : found + 1;
                }
                const slice = haystack.slice(startIdx);
                if (hasUnescapedWildcard(needle)) {
                    let reStr = '';
                    for (let i = 0; i < needle.length; i++) {
                        const c = needle[i];
                        if (c === '~' && (needle[i + 1] === '*' || needle[i + 1] === '?' || needle[i + 1] === '~')) {
                            reStr += needle[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                            i++;
                        }
                        else if (c === '*') {
                            reStr += '.*?';
                        }
                        else if (c === '?') {
                            reStr += '.';
                        }
                        else {
                            reStr += c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                        }
                    }
                    const m = slice.match(new RegExp(reStr, 'is'));
                    return m && typeof m.index === 'number' ? startIdx + m.index + 1 : new FormulaError('#VALUE!');
                }
                const found = slice.toLowerCase().indexOf(unescapeTilde(needle).toLowerCase());
                return found === -1 ? new FormulaError('#VALUE!') : startIdx + found + 1;
            }
            case 'REPLACE': {
                if (args.length < 4)
                    return new FormulaError('#VALUE!');
                const oldText = toStringVal(args[0]);
                if (isError(oldText))
                    return oldText;
                const startNum = toNumber(args[1]);
                if (isError(startNum))
                    return startNum;
                const numChars = toNumber(args[2]);
                if (isError(numChars))
                    return numChars;
                const newText = toStringVal(args[3]);
                if (isError(newText))
                    return newText;
                const st = Math.trunc(startNum);
                const cnt = Math.trunc(numChars);
                if (st < 1 || cnt < 0)
                    return new FormulaError('#VALUE!');
                return oldText.slice(0, st - 1) + newText + oldText.slice(st - 1 + cnt);
            }
            case 'EXACT': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const a = toStringVal(args[0]);
                if (isError(a))
                    return a;
                const b = toStringVal(args[1]);
                if (isError(b))
                    return b;
                return a === b;
            }
            case 'REPT': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const text = toStringVal(args[0]);
                if (isError(text))
                    return text;
                const n = toNumber(args[1]);
                if (isError(n))
                    return n;
                const count = Math.trunc(n);
                if (count < 0 || count * text.length > 32767)
                    return new FormulaError('#VALUE!');
                return text.repeat(count);
            }
            case 'SUBSTITUTE': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const s = toStringVal(args[0]);
                if (isError(s))
                    return s;
                const oldText = toStringVal(args[1]);
                if (isError(oldText))
                    return oldText;
                const newText = toStringVal(args[2]);
                if (isError(newText))
                    return newText;
                if (args.length >= 4 && args[3] !== '') {
                    const instNum = toNumber(args[3]);
                    if (isError(instNum))
                        return instNum;
                    const inst = Math.trunc(instNum);
                    if (inst < 1)
                        return new FormulaError('#VALUE!');
                    if (oldText === '')
                        return s;
                    let count = 0;
                    let idx = 0;
                    while (true) {
                        const pos = s.indexOf(oldText, idx);
                        if (pos === -1)
                            break;
                        count++;
                        if (count === inst) {
                            return s.slice(0, pos) + newText + s.slice(pos + oldText.length);
                        }
                        idx = pos + oldText.length;
                    }
                    return s;
                }
                if (oldText === '')
                    return s;
                return s.split(oldText).join(newText);
            }
            case 'TODAY': {
                return formatLocalIsoDate(new Date());
            }
            case 'NOW': {
                const d = new Date();
                const hh = String(d.getHours()).padStart(2, '0');
                const mm = String(d.getMinutes()).padStart(2, '0');
                return `${formatLocalIsoDate(d)} ${hh}:${mm}`;
            }
            case 'DATE': {
                if (args.length < 3)
                    return new FormulaError('#VALUE!');
                const yNum = toNumber(args[0]);
                if (isError(yNum))
                    return yNum;
                const mNum = toNumber(args[1]);
                if (isError(mNum))
                    return mNum;
                const dNum = toNumber(args[2]);
                if (isError(dNum))
                    return dNum;
                let y = Math.trunc(yNum);
                if (y >= 0 && y < 1900)
                    y += 1900;
                const dt = new Date(y, Math.trunc(mNum) - 1, Math.trunc(dNum));
                if (isNaN(dt.getTime()))
                    return new FormulaError('#NUM!');
                return formatLocalIsoDate(dt);
            }
            case 'YEAR': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(args[0]);
                if (isError(v))
                    return v;
                const dt = parseExcelDateInput(v);
                return dt ? dt.getFullYear() : new FormulaError('#VALUE!');
            }
            case 'MONTH': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(args[0]);
                if (isError(v))
                    return v;
                const dt = parseExcelDateInput(v);
                return dt ? dt.getMonth() + 1 : new FormulaError('#VALUE!');
            }
            case 'DAY': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const v = unwrapScalar(args[0]);
                if (isError(v))
                    return v;
                const dt = parseExcelDateInput(v);
                return dt ? dt.getDate() : new FormulaError('#VALUE!');
            }
            default:
                return new FormulaError('#NAME?');
        }
    }
}
function formatScalarToText(val) {
    if (isError(val))
        return val.code;
    if (typeof val === 'boolean')
        return val ? 'TRUE' : 'FALSE';
    if (typeof val === 'number')
        return formatCleanNumber(val);
    return val;
}
function evaluateScalarInternal(val, grid, options) {
    if (!val || typeof val !== 'string')
        return '';
    if (!val.startsWith('=')) {
        const errCode = normalizeErrorCode(val);
        return errCode ? new FormulaError(errCode) : val;
    }
    const expr = val.slice(1).trim();
    if (!expr)
        return '=';
    try {
        const tokens = tokenize(expr);
        const parser = new Parser(tokens, grid, options);
        const result = parser.parse();
        return unwrapScalar(result);
    }
    catch (e) {
        if (e instanceof FormulaError)
            return e;
        return new FormulaError('#ERROR!');
    }
}
// --- Public API ---
function resolveTokens(tokenStr, grid) {
    const tokens = tokenStr.split(/[,]/);
    const numbers = [];
    for (const t of tokens) {
        const trimmed = t.trim();
        if (!trimmed)
            continue;
        if (trimmed.includes(':')) {
            const rangeCells = parseCellRange(trimmed);
            for (const cellKey of rangeCells) {
                const raw = grid[cellKey] || '';
                const val = raw.startsWith('=') ? evaluateFormula(raw, grid) : raw;
                const num = parseSpreadsheetNumber(val);
                if (num !== null)
                    numbers.push(num);
            }
        }
        else {
            const parsedRef = parseCellId(trimmed);
            const cellKey = parsedRef ? parsedRef.cellId : trimmed;
            const raw = grid[cellKey] !== undefined ? grid[cellKey] : trimmed;
            const val = typeof raw === 'string' && raw.startsWith('=') ? evaluateFormula(raw, grid) : raw;
            const num = parseSpreadsheetNumber(val);
            if (num !== null)
                numbers.push(num);
        }
    }
    return numbers;
}
function evaluateFormula(val, grid, depthOrOptions = {}) {
    if (!val || typeof val !== 'string' || !val.startsWith('='))
        return val;
    const opts = typeof depthOrOptions === 'number'
        ? { visited: new Set(), cache: new Map() }
        : {
            ...depthOrOptions,
            visited: depthOrOptions.visited ?? new Set(),
            cache: depthOrOptions.cache ?? new Map(),
        };
    if (opts.currentCellId) {
        const sheetKey = opts.currentSheetName || '__DEFAULT__';
        opts.visited.add(`${sheetKey}!${opts.currentCellId}`);
    }
    const res = evaluateScalarInternal(val, grid, opts);
    return formatScalarToText(res);
}
function computeSheetValues(grid, sheetsByName, currentSheetName, namedRanges) {
    const cache = new Map();
    const result = {};
    const sheetKey = currentSheetName || '__DEFAULT__';
    // Same-sheet refs resolve through the sheets map; if the caller named the current
    // sheet but omitted it from the map, fall back to `grid` instead of failing with #REF!.
    const effectiveSheetsByName = { ...(sheetsByName || {}) };
    if (currentSheetName && !effectiveSheetsByName[currentSheetName]) {
        effectiveSheetsByName[currentSheetName] = grid;
    }
    for (const cellId of Object.keys(grid)) {
        const rawValue = grid[cellId];
        const raw = typeof rawValue === 'string' ? rawValue : rawValue == null ? '' : String(rawValue);
        if (!raw)
            continue;
        if (raw.startsWith('=')) {
            const cacheKey = `${sheetKey}!${cellId}`;
            if (cache.has(cacheKey)) {
                result[cellId] = formatScalarToText(cache.get(cacheKey));
            }
            else {
                const visited = new Set([cacheKey]);
                const evaluated = evaluateScalarInternal(raw, grid, {
                    sheetsByName: effectiveSheetsByName,
                    visited,
                    cache,
                    currentSheetName: sheetKey,
                    currentCellId: cellId,
                    namedRanges,
                });
                cache.set(cacheKey, evaluated);
                result[cellId] = formatScalarToText(evaluated);
            }
        }
        else {
            result[cellId] = raw;
        }
    }
    return result;
}
const DISPLAY_MONTHS = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
];
function parseDisplayDate(trimmed) {
    const iso = trimmed.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    if (iso) {
        const year = Number(iso[1]);
        const month = Number(iso[2]);
        const day = Number(iso[3]);
        if (month < 1 || month > 12 || day < 1 || day > 31)
            return null;
        return {
            year,
            month,
            day,
            hours: iso[4] ? Number(iso[4]) : 0,
            minutes: iso[5] ? Number(iso[5]) : 0,
            seconds: iso[6] ? Number(iso[6]) : 0,
        };
    }
    const slash = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ ](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    if (slash) {
        const month = Number(slash[1]);
        const day = Number(slash[2]);
        const year = Number(slash[3]);
        if (month < 1 || month > 12 || day < 1 || day > 31)
            return null;
        return {
            year,
            month,
            day,
            hours: slash[4] ? Number(slash[4]) : 0,
            minutes: slash[5] ? Number(slash[5]) : 0,
            seconds: slash[6] ? Number(slash[6]) : 0,
        };
    }
    const serial = parseSpreadsheetNumber(trimmed);
    if (serial !== null && Number.isFinite(serial) && serial > 0 && serial < 2958466) {
        const whole = Math.trunc(serial);
        const frac = serial - whole;
        const d = new Date(Date.UTC(1899, 11, 30) + whole * 86400000);
        const totalSeconds = Math.round(frac * 86400);
        return {
            year: d.getUTCFullYear(),
            month: d.getUTCMonth() + 1,
            day: d.getUTCDate(),
            hours: Math.floor(totalSeconds / 3600) % 24,
            minutes: Math.floor((totalSeconds % 3600) / 60),
            seconds: totalSeconds % 60,
        };
    }
    return null;
}
function pad2(n) {
    return String(n).padStart(2, '0');
}
function formatDisplayValue(value, format) {
    if (!value || !format)
        return value;
    if (normalizeErrorCode(value) || value.startsWith('#'))
        return value;
    const hasNumFormat = format.numberFormat && format.numberFormat !== 'general';
    const hasDecimals = typeof format.decimals === 'number';
    if (!hasNumFormat && !hasDecimals)
        return value;
    const trimmed = value.trim();
    if (!trimmed)
        return value;
    // Date / time formats accept ISO text, M/D/YYYY text, or Excel serial numbers.
    if (format.numberFormat === 'date' ||
        format.numberFormat === 'datetime' ||
        format.numberFormat === 'time') {
        const parsed = parseDisplayDate(trimmed);
        if (!parsed)
            return value;
        const datePart = `${pad2(parsed.day)} ${DISPLAY_MONTHS[parsed.month - 1]} ${parsed.year}`;
        const timePart = `${pad2(parsed.hours)}:${pad2(parsed.minutes)}`;
        if (format.numberFormat === 'date')
            return datePart;
        if (format.numberFormat === 'time')
            return timePart;
        return `${datePart} ${timePart}`;
    }
    const num = parseSpreadsheetNumber(trimmed);
    if (num === null || !Number.isFinite(num))
        return value;
    const currencySymbol = format.currencySymbol || '$';
    if (format.numberFormat === 'scientific') {
        const expDecimals = hasDecimals ? Math.max(0, Math.min(10, format.decimals)) : 2;
        return num.toExponential(expDecimals);
    }
    if (format.numberFormat === 'accounting') {
        const accDecimals = typeof format.decimals === 'number' ? Math.max(0, Math.min(10, format.decimals)) : 2;
        const accFixed = Math.abs(num).toFixed(accDecimals);
        const [accInt, accDec] = accFixed.split('.');
        const accCommas = accInt.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        const accBody = accDec !== undefined ? `${accCommas}.${accDec}` : accCommas;
        if (num === 0)
            return `${currencySymbol}${accBody}`;
        return num < 0 ? `(${currencySymbol}${accBody})` : `${currencySymbol}${accBody}`;
    }
    const decimals = typeof format.decimals === 'number'
        ? Math.max(0, Math.min(10, format.decimals))
        : format.numberFormat === 'currency'
            ? 2
            : format.numberFormat === 'percent'
                ? 1
                : 2;
    const roundingThreshold = 0.5 * Math.pow(10, -decimals);
    if (format.numberFormat === 'currency') {
        const displayNum = Math.abs(num) < roundingThreshold ? 0 : num;
        const fixed = Math.abs(displayNum).toFixed(decimals);
        const [intPart, decPart] = fixed.split('.');
        const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        const formatted = decPart !== undefined ? `${withCommas}.${decPart}` : withCommas;
        return displayNum < 0 ? `-${currencySymbol}${formatted}` : `${currencySymbol}${formatted}`;
    }
    if (format.numberFormat === 'percent') {
        const pct = num * 100;
        const displayPct = Math.abs(pct) < roundingThreshold ? 0 : pct;
        return `${displayPct.toFixed(decimals)}%`;
    }
    if (format.numberFormat === 'number' || hasDecimals) {
        const displayNum = Math.abs(num) < roundingThreshold ? 0 : num;
        const fixed = displayNum.toFixed(decimals);
        const [intPart, decPart] = fixed.split('.');
        const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        return decPart !== undefined ? `${withCommas}.${decPart}` : withCommas;
    }
    return value;
}
