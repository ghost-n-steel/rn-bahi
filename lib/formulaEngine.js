// --- Column & Coordinate Helpers ---
export function colIndexToLetter(index) {
    let result = '';
    let n = index;
    while (n >= 0) {
        result = String.fromCharCode((n % 26) + 65) + result;
        n = Math.floor(n / 26) - 1;
    }
    return result;
}
export function colLetterToIndex(col) {
    const upper = col.toUpperCase();
    let index = 0;
    for (let i = 0; i < upper.length; i++) {
        index = index * 26 + (upper.charCodeAt(i) - 64);
    }
    return index - 1;
}
export function parseCellId(raw) {
    let target = raw.trim();
    let sheetName;
    const bangIdx = target.lastIndexOf('!');
    if (bangIdx !== -1) {
        sheetName = target.slice(0, bangIdx).trim().replace(/^'(.*)'$/, '$1');
        target = target.slice(bangIdx + 1).trim();
    }
    const cleaned = target.replace(/\$/g, '').toUpperCase();
    const match = cleaned.match(/^([A-Z]+)([1-9][0-9]*)$/);
    if (!match)
        return null;
    const col = match[1];
    const row = parseInt(match[2], 10);
    if (isNaN(row) || row < 1)
        return null;
    return {
        sheetName,
        col,
        colIndex: colLetterToIndex(col),
        row,
        cellId: `${col}${row}`,
    };
}
export function parseCellRange(rangeStr) {
    let target = rangeStr.trim();
    let sheetPrefix = '';
    const bangIdx = target.lastIndexOf('!');
    if (bangIdx !== -1) {
        sheetPrefix = target.slice(0, bangIdx + 1);
        target = target.slice(bangIdx + 1).trim();
    }
    const parts = target.split(':');
    if (parts.length !== 2) {
        const parsed = parseCellId(target);
        return parsed ? [`${sheetPrefix}${parsed.cellId}`] : [rangeStr.trim()];
    }
    const start = parseCellId(parts[0]);
    const end = parseCellId(parts[1]);
    if (!start || !end)
        return [];
    const minCol = Math.min(start.colIndex, end.colIndex);
    const maxCol = Math.max(start.colIndex, end.colIndex);
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    // Guard against accidental giant ranges (e.g. 1M+ cells) freezing UI
    const totalCells = (maxCol - minCol + 1) * (maxRow - minRow + 1);
    if (totalCells > 50000)
        return [];
    const cells = [];
    for (let c = minCol; c <= maxCol; c++) {
        const colStr = colIndexToLetter(c);
        for (let r = minRow; r <= maxRow; r++) {
            cells.push(`${sheetPrefix}${colStr}${r}`);
        }
    }
    return cells;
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
function isRange(v) {
    return typeof v === 'object' && v !== null && '__isRange' in v;
}
function isError(v) {
    return v instanceof FormulaError;
}
function unwrapScalar(v) {
    if (isRange(v)) {
        return v.cells.length > 0 ? v.cells[0] : '';
    }
    return v;
}
function toNumber(v) {
    const s = unwrapScalar(v);
    if (isError(s))
        return s;
    if (typeof s === 'number')
        return s;
    if (typeof s === 'boolean')
        return s ? 1 : 0;
    const trimmed = s.trim();
    if (trimmed === '')
        return 0;
    // Support percentage string like "25%"
    if (trimmed.endsWith('%')) {
        const n = Number(trimmed.slice(0, -1));
        if (!isNaN(n) && isFinite(n))
            return n / 100;
    }
    // Support currency string like "$1,234.50"
    const normalized = trimmed.replace(/[$,\s]/g, '');
    const num = Number(normalized);
    if (isNaN(num) || !isFinite(num))
        return new FormulaError('#VALUE!');
    return num;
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
    const upper = s.trim().toUpperCase();
    if (upper === 'TRUE')
        return true;
    if (upper === 'FALSE' || upper === '')
        return false;
    const n = Number(upper);
    if (!isNaN(n))
        return n !== 0;
    return new FormulaError('#VALUE!');
}
function formatCleanNumber(num) {
    if (!isFinite(num))
        return '#NUM!';
    if (Object.is(num, -0))
        return '0';
    // Clean floating point artifacts like 0.1 + 0.2 = 0.30000000000000004
    const rounded = parseFloat(num.toPrecision(12));
    return String(rounded);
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
            i++;
            while (i < len) {
                if (expr[i] === '"' && expr[i + 1] === '"') {
                    str += '"';
                    i += 2;
                }
                else if (expr[i] === '"') {
                    i++;
                    break;
                }
                else {
                    str += expr[i];
                    i++;
                }
            }
            tokens.push({ type: 'STRING', value: str });
            continue;
        }
        // Number literal
        if (/\d/.test(ch) || (ch === '.' && i + 1 < len && /\d/.test(expr[i + 1]))) {
            let numStr = '';
            while (i < len && /[\d.]/.test(expr[i])) {
                numStr += expr[i];
                i++;
            }
            // Scientific notation e.g. 1e5, 1.2E-3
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
        // Quoted sheet name e.g. 'My Sheet'!A1 or 'My Sheet'!A1:B5
        if (ch === "'") {
            let quoted = "'";
            i++;
            while (i < len && expr[i] !== "'") {
                quoted += expr[i];
                i++;
            }
            if (i < len && expr[i] === "'") {
                quoted += "'";
                i++;
            }
            while (i < len && /[A-Za-z0-9_!$:]/.test(expr[i])) {
                quoted += expr[i];
                i++;
            }
            tokens.push({
                type: quoted.includes(':') ? 'RANGE' : 'IDENT',
                value: quoted,
            });
            continue;
        }
        // Identifier, Cell Ref, or Range (e.g. SUM, A1, $A$1, A1:B10, Sheet2!A1:C5)
        if (/[A-Za-z_$]/.test(ch)) {
            let ident = '';
            while (i < len && /[A-Za-z0-9_.$!:]/.test(expr[i])) {
                ident += expr[i];
                i++;
            }
            tokens.push({
                type: ident.includes(':') ? 'RANGE' : 'IDENT',
                value: ident,
            });
            continue;
        }
        // Unknown character
        throw new FormulaError('#ERROR!');
    }
    tokens.push({ type: 'EOF', value: '' });
    return tokens;
}
function flattenArgsToNumbers(args, ignoreEmpty = true) {
    const nums = [];
    for (const arg of args) {
        if (isRange(arg)) {
            for (let i = 0; i < arg.cells.length; i++) {
                const val = arg.cells[i];
                const raw = arg.rawTexts[i];
                if (isError(val))
                    return val;
                if (raw === '' || val === '') {
                    if (!ignoreEmpty)
                        nums.push(0);
                    continue;
                }
                if (typeof val === 'number') {
                    nums.push(val);
                }
                else if (typeof val === 'string') {
                    const trimmed = val.trim();
                    if (trimmed === '')
                        continue;
                    const cleaned = trimmed.replace(/[$,\s]/g, '');
                    const n = cleaned.endsWith('%') ? Number(cleaned.slice(0, -1)) / 100 : Number(cleaned);
                    if (!isNaN(n) && isFinite(n))
                        nums.push(n);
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
                nums.push(arg);
            }
            else if (typeof arg === 'boolean') {
                nums.push(arg ? 1 : 0);
            }
            else {
                const trimmed = String(arg).trim();
                if (trimmed === '')
                    continue;
                const cleaned = trimmed.replace(/[$,\s]/g, '');
                const n = cleaned.endsWith('%') ? Number(cleaned.slice(0, -1)) / 100 : Number(cleaned);
                if (!isNaN(n) && isFinite(n)) {
                    nums.push(n);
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
            out.push(...arg.cells);
        }
        else {
            out.push(arg);
        }
    }
    return out;
}
function matchesCriteria(cellVal, criteria) {
    if (isError(cellVal) || isError(criteria))
        return false;
    const critStr = typeof criteria === 'number' ? String(criteria) : String(criteria).trim();
    // Check operator prefixes like ">10", "<=50", "<>0", "=Apple"
    const opMatch = critStr.match(/^(>=|<=|<>|!=|=|>|<)(.*)$/);
    if (opMatch) {
        const op = opMatch[1];
        const targetRaw = opMatch[2].trim();
        const targetNum = Number(targetRaw);
        const cellNum = typeof cellVal === 'number'
            ? cellVal
            : cellVal !== '' && !isNaN(Number(cellVal))
                ? Number(cellVal)
                : NaN;
        if (!isNaN(targetNum) && !isNaN(cellNum)) {
            switch (op) {
                case '>':
                    return cellNum > targetNum;
                case '<':
                    return cellNum < targetNum;
                case '>=':
                    return cellNum >= targetNum;
                case '<=':
                    return cellNum <= targetNum;
                case '=':
                    return cellNum === targetNum;
                case '<>':
                case '!=':
                    return cellNum !== targetNum;
            }
        }
        const cellLower = String(cellVal).toLowerCase();
        const targetLower = targetRaw.toLowerCase();
        if (op === '=' || op === '')
            return cellLower === targetLower;
        if (op === '<>' || op === '!=')
            return cellLower !== targetLower;
        if (op === '>')
            return cellLower > targetLower;
        if (op === '<')
            return cellLower < targetLower;
        if (op === '>=')
            return cellLower >= targetLower;
        if (op === '<=')
            return cellLower <= targetLower;
    }
    // Exact match or wildcard (*, ?)
    if (critStr.includes('*') || critStr.includes('?')) {
        const escaped = critStr
            .replace(/[.+^${}()|[\]\\]/g, '\\$&')
            .replace(/\*/g, '.*')
            .replace(/\?/g, '.');
        return new RegExp(`^${escaped}$`, 'i').test(String(cellVal));
    }
    if (typeof cellVal === 'number' && typeof criteria === 'number') {
        return cellVal === criteria;
    }
    return String(cellVal).trim().toLowerCase() === critStr.toLowerCase();
}
function compareScalars(a, b) {
    if (isError(a))
        return a;
    if (isError(b))
        return b;
    if (typeof a === 'number' && typeof b === 'number') {
        return a < b ? -1 : a > b ? 1 : 0;
    }
    if (typeof a === 'boolean' && typeof b === 'boolean') {
        return a === b ? 0 : a ? 1 : -1;
    }
    const na = typeof a === 'number' ? a : a === '' ? 0 : Number(a);
    const nb = typeof b === 'number' ? b : b === '' ? 0 : Number(b);
    if (!isNaN(na) && !isNaN(nb) && typeof a === typeof b) {
        return na < nb ? -1 : na > nb ? 1 : 0;
    }
    const sa = String(a).toLowerCase();
    const sb = String(b).toLowerCase();
    return sa < sb ? -1 : sa > sb ? 1 : 0;
}
// --- Parser & Evaluator ---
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
            // Case-insensitive sheet name lookup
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
        // Check if cell holds a pure number (or clean numeric string)
        const trimmed = raw.trim();
        if (trimmed !== '' && !isNaN(Number(trimmed))) {
            return Number(trimmed);
        }
        if (trimmed.toUpperCase() === 'TRUE')
            return true;
        if (trimmed.toUpperCase() === 'FALSE')
            return false;
        return raw;
    }
    resolveRange(rangeStr) {
        let target = rangeStr.trim();
        let sheetPrefix = '';
        let targetGrid = this.grid;
        const bangIdx = target.lastIndexOf('!');
        if (bangIdx !== -1) {
            sheetPrefix = target.slice(0, bangIdx + 1);
            const sheetName = target.slice(0, bangIdx).trim().replace(/^'(.*)'$/, '$1');
            const sheetsMap = this.options.sheetsByName;
            if (!sheetsMap)
                return new FormulaError('#REF!');
            const matchedName = Object.keys(sheetsMap).find((k) => k.toLowerCase() === sheetName.toLowerCase());
            if (!matchedName)
                return new FormulaError('#REF!');
            targetGrid = sheetsMap[matchedName];
            target = target.slice(bangIdx + 1).trim();
        }
        const parts = target.split(':');
        if (parts.length !== 2) {
            const parsed = parseCellId(target);
            if (!parsed)
                return new FormulaError('#REF!');
            const fullRef = sheetPrefix + parsed.cellId;
            return {
                __isRange: true,
                cells: [this.resolveCellScalar(fullRef)],
                rawTexts: [targetGrid[parsed.cellId] ?? ''],
                totalCount: 1,
            };
        }
        const start = parseCellId(parts[0]);
        const end = parseCellId(parts[1]);
        if (!start || !end)
            return new FormulaError('#REF!');
        const minCol = Math.min(start.colIndex, end.colIndex);
        const maxCol = Math.max(start.colIndex, end.colIndex);
        const minRow = Math.min(start.row, end.row);
        const maxRow = Math.max(start.row, end.row);
        const totalCells = (maxCol - minCol + 1) * (maxRow - minRow + 1);
        const cells = [];
        const rawTexts = [];
        // Sparse scan for large ranges (e.g. 1000x1000 = 1M cells evaluates in <1ms)
        if (totalCells > 5000) {
            for (const cellKey of Object.keys(targetGrid)) {
                const raw = targetGrid[cellKey];
                if (raw === undefined || raw === '')
                    continue;
                const p = parseCellId(cellKey);
                if (!p)
                    continue;
                if (p.colIndex >= minCol &&
                    p.colIndex <= maxCol &&
                    p.row >= minRow &&
                    p.row <= maxRow) {
                    rawTexts.push(raw);
                    cells.push(this.resolveCellScalar(sheetPrefix + p.cellId));
                }
            }
            return { __isRange: true, cells, rawTexts, totalCount: totalCells };
        }
        for (let c = minCol; c <= maxCol; c++) {
            const colStr = colIndexToLetter(c);
            for (let r = minRow; r <= maxRow; r++) {
                const cellKey = colStr + r;
                rawTexts.push(targetGrid[cellKey] ?? '');
                cells.push(this.resolveCellScalar(sheetPrefix + cellKey));
            }
        }
        return { __isRange: true, cells, rawTexts, totalCount: totalCells };
    }
    parse() {
        const val = this.parseComparison();
        if (this.peek().type !== 'EOF') {
            return new FormulaError('#ERROR!');
        }
        return val;
    }
    parseComparison() {
        let left = this.parseConcat();
        while (this.peek().type === 'OP' &&
            ['=', '==', '<>', '!=', '<', '>', '<=', '>='].includes(this.peek().value)) {
            const op = this.consume().value;
            const right = this.parseConcat();
            const l = unwrapScalar(left);
            const r = unwrapScalar(right);
            const cmp = compareScalars(l, r);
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
            left = op === '+' ? ln + rn : ln - rn;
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
                left = ln / rn;
            }
            else {
                left = ln * rn;
            }
        }
        return left;
    }
    parsePower() {
        const left = this.parseUnary();
        if (this.peek().type === 'OP' && this.peek().value === '^') {
            this.consume();
            const right = this.parsePower(); // right-associative
            const ln = toNumber(left);
            if (isError(ln))
                return ln;
            const rn = toNumber(right);
            if (isError(rn))
                return rn;
            return Math.pow(ln, rn);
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
            return op === '-' ? -n : n;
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
    parsePrimary() {
        const tok = this.peek();
        if (tok.type === 'NUMBER') {
            this.consume();
            return Number(tok.value);
        }
        if (tok.type === 'STRING') {
            this.consume();
            return tok.value;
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
            // Function call: IDENT(...)
            if (this.peek().type === 'LPAREN') {
                this.consume();
                const args = [];
                if (this.peek().type !== 'RPAREN') {
                    args.push(this.parseComparison());
                    while (this.peek().type === 'COMMA') {
                        this.consume();
                        args.push(this.parseComparison());
                    }
                }
                if (this.peek().type === 'RPAREN') {
                    this.consume();
                }
                else {
                    return new FormulaError('#ERROR!');
                }
                return this.callFunction(tok.value.toUpperCase(), args);
            }
            // Boolean constants
            const upper = tok.value.toUpperCase();
            if (upper === 'TRUE')
                return true;
            if (upper === 'FALSE')
                return false;
            // Cell reference (e.g. A1, $B$2, Sheet2!C4)
            if (parseCellId(tok.value)) {
                return this.resolveCellScalar(tok.value);
            }
            return new FormulaError('#NAME?');
        }
        return new FormulaError('#ERROR!');
    }
    callFunction(name, args) {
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
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                return nums.length;
            }
            case 'COUNTA': {
                const scalars = flattenArgsToScalars(args);
                return scalars.filter((v) => v !== '' && !isError(v)).length;
            }
            case 'COUNTBLANK': {
                let blanks = 0;
                for (const arg of args) {
                    if (isRange(arg)) {
                        const nonEmpty = arg.cells.filter((v) => v !== '').length;
                        const total = arg.totalCount ?? arg.cells.length;
                        blanks += Math.max(0, total - nonEmpty);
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
                return Math.min(...nums);
            }
            case 'MAX': {
                const nums = flattenArgsToNumbers(args);
                if (isError(nums))
                    return nums;
                if (nums.length === 0)
                    return 0;
                return Math.max(...nums);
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
                const arrays = args.map((a) => (isRange(a) ? a.cells : [a]));
                const len = arrays[0].length;
                if (arrays.some((arr) => arr.length !== len))
                    return new FormulaError('#VALUE!');
                let sum = 0;
                for (let i = 0; i < len; i++) {
                    let prod = 1;
                    for (const arr of arrays) {
                        const v = arr[i];
                        if (isError(v))
                            return v;
                        const n = typeof v === 'number' ? v : Number(v);
                        prod *= isNaN(n) ? 0 : n;
                    }
                    sum += prod;
                }
                return sum;
            }
            case 'IF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const cond = toBoolean(args[0]);
                if (isError(cond))
                    return cond;
                if (cond)
                    return unwrapScalar(args[1]);
                return args.length >= 3 ? unwrapScalar(args[2]) : false;
            }
            case 'IFS': {
                for (let i = 0; i + 1 < args.length; i += 2) {
                    const cond = toBoolean(args[i]);
                    if (isError(cond))
                        return cond;
                    if (cond)
                        return unwrapScalar(args[i + 1]);
                }
                return new FormulaError('#N/A');
            }
            case 'IFERROR': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const primary = unwrapScalar(args[0]);
                return isError(primary) ? unwrapScalar(args[1]) : primary;
            }
            case 'SUMIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const range = isRange(args[0]) ? args[0].cells : [unwrapScalar(args[0])];
                const criteria = unwrapScalar(args[1]);
                const sumRange = args.length >= 3 ? (isRange(args[2]) ? args[2].cells : [unwrapScalar(args[2])]) : range;
                let total = 0;
                for (let i = 0; i < range.length; i++) {
                    if (matchesCriteria(range[i], criteria)) {
                        const target = sumRange[i] ?? 0;
                        if (isError(target))
                            return target;
                        const n = typeof target === 'number' ? target : Number(target);
                        if (!isNaN(n))
                            total += n;
                    }
                }
                return total;
            }
            case 'COUNTIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const range = isRange(args[0]) ? args[0].cells : [unwrapScalar(args[0])];
                const criteria = unwrapScalar(args[1]);
                let count = 0;
                for (const cell of range) {
                    if (matchesCriteria(cell, criteria))
                        count++;
                }
                return count;
            }
            case 'AVERAGEIF': {
                if (args.length < 2)
                    return new FormulaError('#VALUE!');
                const range = isRange(args[0]) ? args[0].cells : [unwrapScalar(args[0])];
                const criteria = unwrapScalar(args[1]);
                const avgRange = args.length >= 3 ? (isRange(args[2]) ? args[2].cells : [unwrapScalar(args[2])]) : range;
                let total = 0;
                let count = 0;
                for (let i = 0; i < range.length; i++) {
                    if (matchesCriteria(range[i], criteria)) {
                        const target = avgRange[i];
                        if (isError(target))
                            return target;
                        const n = typeof target === 'number' ? target : Number(target);
                        if (target !== '' && !isNaN(n)) {
                            total += n;
                            count++;
                        }
                    }
                }
                return count === 0 ? new FormulaError('#DIV/0!') : total / count;
            }
            case 'AND': {
                const scalars = flattenArgsToScalars(args);
                if (scalars.length === 0)
                    return new FormulaError('#VALUE!');
                for (const s of scalars) {
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    if (!b)
                        return false;
                }
                return true;
            }
            case 'OR': {
                const scalars = flattenArgsToScalars(args);
                if (scalars.length === 0)
                    return new FormulaError('#VALUE!');
                for (const s of scalars) {
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    if (b)
                        return true;
                }
                return false;
            }
            case 'NOT': {
                if (args.length < 1)
                    return new FormulaError('#VALUE!');
                const b = toBoolean(args[0]);
                if (isError(b))
                    return b;
                return !b;
            }
            case 'XOR': {
                const scalars = flattenArgsToScalars(args);
                let trues = 0;
                for (const s of scalars) {
                    if (s === '')
                        continue;
                    const b = toBoolean(s);
                    if (isError(b))
                        return b;
                    if (b)
                        trues++;
                }
                return trues % 2 === 1;
            }
            case 'ABS': {
                const n = toNumber(args[0] ?? 0);
                return isError(n) ? n : Math.abs(n);
            }
            case 'ROUND': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                const factor = Math.pow(10, Math.trunc(digits));
                return Math.round(n * factor) / factor;
            }
            case 'ROUNDUP': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                const factor = Math.pow(10, Math.trunc(digits));
                return (n >= 0 ? Math.ceil(n * factor) : Math.floor(n * factor)) / factor;
            }
            case 'ROUNDDOWN':
            case 'INT': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                if (name === 'INT')
                    return Math.floor(n);
                const digits = args.length >= 2 ? toNumber(args[1]) : 0;
                if (isError(digits))
                    return digits;
                const factor = Math.pow(10, Math.trunc(digits));
                return Math.trunc(n * factor) / factor;
            }
            case 'FLOOR': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                const sig = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(sig))
                    return sig;
                if (sig === 0)
                    return new FormulaError('#DIV/0!');
                return Math.floor(n / sig) * sig;
            }
            case 'CEIL':
            case 'CEILING': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                const sig = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(sig))
                    return sig;
                if (sig === 0)
                    return new FormulaError('#DIV/0!');
                return Math.ceil(n / sig) * sig;
            }
            case 'MOD': {
                const a = toNumber(args[0] ?? 0);
                if (isError(a))
                    return a;
                const b = toNumber(args[1] ?? 1);
                if (isError(b))
                    return b;
                if (b === 0)
                    return new FormulaError('#DIV/0!');
                return ((a % b) + b) % b;
            }
            case 'POWER': {
                const a = toNumber(args[0] ?? 0);
                if (isError(a))
                    return a;
                const b = toNumber(args[1] ?? 1);
                if (isError(b))
                    return b;
                return Math.pow(a, b);
            }
            case 'SQRT': {
                const n = toNumber(args[0] ?? 0);
                if (isError(n))
                    return n;
                if (n < 0)
                    return new FormulaError('#NUM!');
                return Math.sqrt(n);
            }
            case 'SIGN': {
                const n = toNumber(args[0] ?? 0);
                return isError(n) ? n : Math.sign(n);
            }
            case 'PI':
                return Math.PI;
            case 'RAND':
                return Math.random();
            case 'RANDBETWEEN': {
                const min = toNumber(args[0] ?? 0);
                if (isError(min))
                    return min;
                const max = toNumber(args[1] ?? 100);
                if (isError(max))
                    return max;
                const lo = Math.ceil(min);
                const hi = Math.floor(max);
                return Math.floor(Math.random() * (hi - lo + 1)) + lo;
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
                return s.replace(/\w\S*/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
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
                const s = toStringVal(args[0] ?? '');
                if (isError(s))
                    return s;
                const n = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(n))
                    return n;
                return s.slice(0, Math.max(0, Math.trunc(n)));
            }
            case 'RIGHT': {
                const s = toStringVal(args[0] ?? '');
                if (isError(s))
                    return s;
                const n = args.length >= 2 ? toNumber(args[1]) : 1;
                if (isError(n))
                    return n;
                const count = Math.max(0, Math.trunc(n));
                return count === 0 ? '' : s.slice(-count);
            }
            case 'MID': {
                const s = toStringVal(args[0] ?? '');
                if (isError(s))
                    return s;
                const start = toNumber(args[1] ?? 1);
                if (isError(start))
                    return start;
                const length = toNumber(args[2] ?? 0);
                if (isError(length))
                    return length;
                if (start < 1 || length < 0)
                    return new FormulaError('#VALUE!');
                return s.substr(Math.trunc(start) - 1, Math.trunc(length));
            }
            case 'SUBSTITUTE': {
                const s = toStringVal(args[0] ?? '');
                if (isError(s))
                    return s;
                const oldText = toStringVal(args[1] ?? '');
                if (isError(oldText))
                    return oldText;
                const newText = toStringVal(args[2] ?? '');
                if (isError(newText))
                    return newText;
                if (oldText === '')
                    return s;
                return s.split(oldText).join(newText);
            }
            case 'TODAY': {
                const d = new Date();
                return d.toISOString().slice(0, 10);
            }
            case 'NOW': {
                const d = new Date();
                return `${d.toISOString().slice(0, 10)} ${d.toTimeString().slice(0, 5)}`;
            }
            case 'ISNUMBER': {
                const v = unwrapScalar(args[0] ?? '');
                return typeof v === 'number';
            }
            case 'ISTEXT': {
                const v = unwrapScalar(args[0] ?? '');
                return typeof v === 'string' && v !== '';
            }
            case 'ISBLANK': {
                const v = unwrapScalar(args[0] ?? '');
                return v === '';
            }
            case 'ISERROR': {
                const v = unwrapScalar(args[0] ?? '');
                return isError(v);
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
    if (!val || typeof val !== 'string' || !val.startsWith('=')) {
        return val || '';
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
export function resolveTokens(tokenStr, grid) {
    const tokens = tokenStr.split(/[,]/);
    const numbers = [];
    tokens.forEach((t) => {
        const trimmed = t.trim();
        if (!trimmed)
            return;
        if (trimmed.includes(':')) {
            const rangeCells = parseCellRange(trimmed);
            rangeCells.forEach((cellKey) => {
                const val = evaluateFormula(grid[cellKey] || '', grid);
                const num = parseFloat(val);
                if (!isNaN(num))
                    numbers.push(num);
            });
        }
        else {
            const cellVal = grid[trimmed] !== undefined ? evaluateFormula(grid[trimmed], grid) : trimmed;
            const num = parseFloat(cellVal);
            if (!isNaN(num))
                numbers.push(num);
        }
    });
    return numbers;
}
export function evaluateFormula(val, grid, depthOrOptions = {}) {
    if (!val || typeof val !== 'string' || !val.startsWith('='))
        return val;
    const opts = typeof depthOrOptions === 'number'
        ? { visited: new Set() }
        : { ...depthOrOptions };
    const res = evaluateScalarInternal(val, grid, opts);
    return formatScalarToText(res);
}
/**
 * Evaluates all formula cells in a sheet with memoization so every cell is computed once.
 * Returns a map of cellId -> computed string.
 */
export function computeSheetValues(grid, sheetsByName, currentSheetName) {
    const cache = new Map();
    const result = {};
    const sheetKey = currentSheetName || '__DEFAULT__';
    for (const cellId of Object.keys(grid)) {
        const raw = grid[cellId];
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
                    sheetsByName,
                    visited,
                    cache,
                    currentSheetName: sheetKey,
                    currentCellId: cellId,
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
/**
 * Applies display formatting (currency, percent, decimal precision) to a computed cell value.
 */
export function formatDisplayValue(value, format) {
    if (!value || !format)
        return value;
    if (value.startsWith('#'))
        return value; // Don't format error codes
    const hasNumFormat = format.numberFormat && format.numberFormat !== 'general';
    const hasDecimals = typeof format.decimals === 'number';
    if (!hasNumFormat && !hasDecimals)
        return value;
    const cleaned = value.trim().replace(/[$,%\s]/g, '');
    const num = Number(cleaned);
    if (isNaN(num) || !isFinite(num) || value.trim() === '')
        return value;
    const decimals = typeof format.decimals === 'number'
        ? Math.max(0, Math.min(10, format.decimals))
        : format.numberFormat === 'currency'
            ? 2
            : format.numberFormat === 'percent'
                ? 1
                : 2;
    if (format.numberFormat === 'currency') {
        const fixed = Math.abs(num).toFixed(decimals);
        const [intPart, decPart] = fixed.split('.');
        const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        const formatted = decPart !== undefined ? `${withCommas}.${decPart}` : withCommas;
        return num < 0 ? `-$${formatted}` : `$${formatted}`;
    }
    if (format.numberFormat === 'percent') {
        return `${(num * 100).toFixed(decimals)}%`;
    }
    if (format.numberFormat === 'number' || hasDecimals) {
        const fixed = num.toFixed(decimals);
        const [intPart, decPart] = fixed.split('.');
        const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        return decPart !== undefined ? `${withCommas}.${decPart}` : withCommas;
    }
    return value;
}
