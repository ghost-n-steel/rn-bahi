"use strict";
var __createBinding = (this && this.__createBinding) || (Object.create ? (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    var desc = Object.getOwnPropertyDescriptor(m, k);
    if (!desc || ("get" in desc ? !m.__esModule : desc.writable || desc.configurable)) {
      desc = { enumerable: true, get: function() { return m[k]; } };
    }
    Object.defineProperty(o, k2, desc);
}) : (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    o[k2] = m[k];
}));
var __setModuleDefault = (this && this.__setModuleDefault) || (Object.create ? (function(o, v) {
    Object.defineProperty(o, "default", { enumerable: true, value: v });
}) : function(o, v) {
    o["default"] = v;
});
var __importStar = (this && this.__importStar) || (function () {
    var ownKeys = function(o) {
        ownKeys = Object.getOwnPropertyNames || function (o) {
            var ar = [];
            for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) ar[ar.length] = k;
            return ar;
        };
        return ownKeys(o);
    };
    return function (mod) {
        if (mod && mod.__esModule) return mod;
        var result = {};
        if (mod != null) for (var k = ownKeys(mod), i = 0; i < k.length; i++) if (k[i] !== "default") __createBinding(result, mod, k[i]);
        __setModuleDefault(result, mod);
        return result;
    };
})();
Object.defineProperty(exports, "__esModule", { value: true });
exports.getPopulatedBounds = getPopulatedBounds;
exports.sheetToAOA = sheetToAOA;
exports.normalizeCellFormat = normalizeCellFormat;
exports.expandRangeFormats = expandRangeFormats;
exports.normalizeConditionalFormats = normalizeConditionalFormats;
exports.normalizeDataValidations = normalizeDataValidations;
exports.normalizeMergedRanges = normalizeMergedRanges;
exports.aoaToCellGrid = aoaToCellGrid;
exports.cellGridToRecords = cellGridToRecords;
exports.recordsToCellGrid = recordsToCellGrid;
exports.serializeDelimited = serializeDelimited;
exports.exportCSV = exportCSV;
exports.exportTSV = exportTSV;
exports.detectDelimiter = detectDelimiter;
exports.parseDelimitedText = parseDelimitedText;
exports.csvToCellGrid = csvToCellGrid;
exports.tsvToCellGrid = tsvToCellGrid;
exports.parseWorkbookHTML = parseWorkbookHTML;
exports.serializeWorkbookXLSX = serializeWorkbookXLSX;
exports.parseWorkbookXLSX = parseWorkbookXLSX;
exports.serializeWorkbookJSON = serializeWorkbookJSON;
exports.parseWorkbookJSON = parseWorkbookJSON;
exports.serializeWorkbookExcelXML = serializeWorkbookExcelXML;
exports.parseWorkbookExcelXML = parseWorkbookExcelXML;
exports.serializeWorkbookPDF = serializeWorkbookPDF;
exports.detectAndParseSpreadsheet = detectAndParseSpreadsheet;
exports.isDelimitedImportFormat = isDelimitedImportFormat;
exports.parseSpreadsheetInput = parseSpreadsheetInput;
const XLSX = __importStar(require("@e965/xlsx"));
const formulaEngine_1 = require("./formulaEngine");
// --- 1. Extent Measurement & UTF-8 / Conversion Helpers ---
function getPopulatedBounds(data, formats) {
    let maxRow = 1;
    let maxCol = 1;
    for (const [key, val] of Object.entries(data)) {
        if (val === undefined || val === null || val === '')
            continue;
        const parsed = (0, formulaEngine_1.parseCellId)(key);
        if (!parsed)
            continue;
        if (parsed.row > maxRow)
            maxRow = parsed.row;
        if (parsed.colIndex + 1 > maxCol)
            maxCol = parsed.colIndex + 1;
    }
    if (formats) {
        for (const [key, fmt] of Object.entries(formats)) {
            if (!fmt || Object.keys(fmt).length === 0)
                continue;
            const parsed = (0, formulaEngine_1.parseCellId)(key);
            if (!parsed)
                continue;
            if (parsed.row > maxRow)
                maxRow = parsed.row;
            if (parsed.colIndex + 1 > maxCol)
                maxCol = parsed.colIndex + 1;
        }
    }
    return { maxRow, maxCol };
}
function bytesToUtf8(bytes) {
    const TD = globalThis.TextDecoder;
    if (typeof TD === 'function') {
        return new TD('utf-8').decode(bytes);
    }
    let out = '';
    for (let i = 0; i < bytes.length; i++) {
        const b1 = bytes[i];
        if (b1 < 0x80) {
            out += String.fromCharCode(b1);
        }
        else if (b1 >= 0xc0 && b1 < 0xe0 && i + 1 < bytes.length) {
            out += String.fromCharCode(((b1 & 0x1f) << 6) | (bytes[++i] & 0x3f));
        }
        else if (b1 >= 0xe0 && b1 < 0xf0 && i + 2 < bytes.length) {
            out += String.fromCharCode(((b1 & 0x0f) << 12) | ((bytes[++i] & 0x3f) << 6) | (bytes[++i] & 0x3f));
        }
        else if (i + 3 < bytes.length) {
            const cp = (((b1 & 0x07) << 18) |
                ((bytes[++i] & 0x3f) << 12) |
                ((bytes[++i] & 0x3f) << 6) |
                (bytes[++i] & 0x3f)) -
                0x10000;
            out += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
        }
    }
    return out;
}
function toUint8Array(input) {
    return input instanceof Uint8Array ? input : new Uint8Array(input);
}
function isBinarySpreadsheetBytes(bytes) {
    if (bytes.length < 4)
        return false;
    if (bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
        return true;
    }
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
        return true;
    }
    return false;
}
function shiftDecimalLeftBy2(rawNum) {
    const s = rawNum.replace(/,/g, '').trim();
    const sign = s.startsWith('-') ? '-' : '';
    const unsigned = s.replace(/^[+-]/, '');
    if (!/^(?:\d+(?:\.\d*)?|\.\d+)$/.test(unsigned)) {
        const n = Number(s);
        if (!Number.isFinite(n))
            return '0';
        return String(parseFloat((n / 100).toPrecision(12)));
    }
    const parts = unsigned.split('.');
    const intPart = parts[0] || '0';
    const fracPart = parts[1] || '';
    const combined = intPart.padStart(3, '0') + fracPart;
    const pointPos = Math.max(intPart.length, 3) - 2;
    let newInt = combined.slice(0, pointPos).replace(/^0+/, '') || '0';
    let newFrac = combined.slice(pointPos).replace(/0+$/, '');
    const res = newFrac ? `${newInt}.${newFrac}` : newInt;
    return res === '0' ? '0' : `${sign}${res}`;
}
function isStrictFiniteNumberLiteral(raw) {
    const s = raw.trim();
    if (!s)
        return null;
    // Reject leading-zero integer codes ('00123'), hex literals ('0x10'), or >15 sig digits
    if (!/^(?:[+-]?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?|[+-]?\.\d+(?:[eE][+-]?\d+)?)$/.test(s)) {
        return null;
    }
    const mantissaDigits = s.split(/[eE]/)[0].replace(/[^0-9]/g, '').replace(/^0+/, '');
    if (mantissaDigits.length > 15)
        return null;
    const num = Number(s);
    return Number.isFinite(num) ? num : null;
}
/**
 * Normalizes a text cell when "Convert text to numbers, dates, and formulas" is enabled.
 */
function convertTextCell(raw, convertText) {
    if (!convertText || !raw) {
        return { value: raw };
    }
    const trimmed = raw.trim();
    if (!trimmed)
        return { value: '' };
    if (trimmed.startsWith('=')) {
        return { value: trimmed };
    }
    // Percent like "42.5%" or "-10%" (exact decimal shift avoids 1.1/100 float noise)
    if (/^[+-]?\d[\d,]*(\.\d+)?%$/.test(trimmed)) {
        const cleaned = trimmed.slice(0, -1).replace(/,/g, '');
        const num = Number(cleaned);
        if (!isNaN(num) && isFinite(num)) {
            return {
                value: shiftDecimalLeftBy2(cleaned),
                format: { numberFormat: 'percent' },
            };
        }
    }
    // Currency like "$1,250.00", "-$45", "₹1,200"
    const curMatch = trimmed.match(/^([+-]?)([$£€₹¥])\s*([+-]?\d[\d,]*(?:\.\d+)?)$/);
    if (curMatch) {
        const sign = curMatch[1] || (curMatch[3].startsWith('-') ? '-' : '');
        const digits = curMatch[3].replace(/^[+-]/, '').replace(/,/g, '');
        const num = Number(sign + digits);
        if (!isNaN(num) && isFinite(num)) {
            return {
                value: String(num),
                format: { numberFormat: 'currency', currencySymbol: curMatch[2] },
            };
        }
    }
    // Thousand-separated numbers like "1,234.56"
    if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(trimmed)) {
        const cleaned = trimmed.replace(/,/g, '');
        const num = Number(cleaned);
        if (!isNaN(num) && isFinite(num)) {
            return {
                value: cleaned,
                format: { numberFormat: 'number' },
            };
        }
    }
    // Plain numbers (preserve leading zeros on IDs like "00123" and >15-digit IDs)
    if (isStrictFiniteNumberLiteral(trimmed) !== null) {
        return { value: trimmed };
    }
    return { value: raw };
}
// --- 2. Array-of-Arrays (AOA) & Record[] Interop (SheetJS / Standard Sheets Compatible) ---
function sheetToAOA(data, computedValues = {}, options = {}) {
    const bounds = getPopulatedBounds(data);
    const maxRow = options.preserveFullGrid && options.rowCount
        ? Math.max(bounds.maxRow, options.rowCount)
        : bounds.maxRow;
    const maxCol = options.preserveFullGrid && options.colCount
        ? Math.max(bounds.maxCol, options.colCount)
        : bounds.maxCol;
    const matrix = [];
    for (let r = 1; r <= maxRow; r++) {
        const rowArr = [];
        for (let c = 0; c < maxCol; c++) {
            const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
            const raw = data[id] ?? '';
            const val = options.includeFormulas ? raw : (computedValues[id] ?? raw);
            rowArr.push(val);
        }
        matrix.push(rowArr);
    }
    return matrix;
}
const APP_NUMBER_FORMATS = [
    'general', 'currency', 'percent', 'number', 'date', 'datetime', 'time', 'accounting', 'scientific',
];
/**
 * Convert a foreign cell-format object into rn-bahi's `CellFormat` (idempotent).
 *
 * Accepts spreadsheet/JSON payloads that use web/Excel-style keys, e.g.
 * `{ backgroundColor, color, fontWeight, fontStyle, textDecoration, textAlign,
 *    borderTop: '1px solid #94A3B8', numberFormat: '₹#,##,##0.00' }`,
 * or a wrapped cell `{ value, style: { ... } }`, and maps them cleanly:
 * `backgroundColor→bgColor`, `color→textColor`, `fontWeight:'bold'→bold`,
 * `textAlign→align`, border css strings → border flags + `borderColor`, and
 * number-format masks → `numberFormat` (+ `currencySymbol`/`decimals`).
 * App-native keys pass through unchanged. `verticalAlign` and border styles
 * (solid/double/…) have no app equivalent and are dropped (edges still apply).
 */
function normalizeCellFormat(input) {
    if (!input || typeof input !== 'object')
        return {};
    const src = input;
    const styleObj = src.style && typeof src.style === 'object' ? src.style : {};
    const m = { ...styleObj, ...src };
    const out = { ...src };
    if (out.bgColor == null && typeof m.backgroundColor === 'string')
        out.bgColor = m.backgroundColor;
    if (out.textColor == null && typeof m.color === 'string')
        out.textColor = m.color;
    const weight = m.fontWeight;
    if (weight === 'bold' || weight === 'bolder' || Number(weight) >= 600)
        out.bold = true;
    if (m.fontStyle === 'italic' || m.fontStyle === 'oblique')
        out.italic = true;
    if (typeof m.textDecoration === 'string') {
        if (m.textDecoration.includes('underline'))
            out.underline = true;
        if (m.textDecoration.includes('line-through'))
            out.strikethrough = true;
    }
    const alignRaw = m.align ?? m.textAlign ?? m.horizontalAlign;
    const align = alignRaw === 'centre' ? 'center' : alignRaw;
    if (align === 'left' || align === 'center' || align === 'right')
        out.align = align;
    if (typeof m.fontSize === 'number' && Number.isFinite(m.fontSize))
        out.fontSize = m.fontSize;
    const hexOf = (v) => {
        if (typeof v !== 'string')
            return undefined;
        const hit = v.match(/#[0-9a-fA-F]{3,8}\b/);
        return hit ? hit[0] : undefined;
    };
    let borderColor;
    // Accept CSS-string borders ("1px solid #999"), booleans, and object-form
    // borders ({ style: 'thin', color: '#999' } / { top: {...}, bottom: {...} }).
    const applyBorderValue = (edgeKey, v) => {
        if (typeof v === 'string') {
            if (v.trim().toLowerCase() !== 'none' && v.trim() !== '') {
                out[edgeKey] = true;
                borderColor = hexOf(v) || borderColor;
            }
        }
        else if (v === true) {
            out[edgeKey] = true;
        }
        else if (v && typeof v === 'object') {
            const vo = v;
            if (typeof vo.style === 'string' && vo.style.toLowerCase() === 'none')
                return;
            out[edgeKey] = true;
            if (typeof vo.color === 'string')
                borderColor = vo.color;
        }
    };
    const edges = ['Top', 'Bottom', 'Left', 'Right'];
    for (const edge of edges) {
        applyBorderValue(`border${edge}`, m[`border${edge}`]);
    }
    if (typeof m.border === 'string' && m.border.trim().toLowerCase() !== 'none' && m.border.trim() !== '') {
        out.border = 'all';
        out.borderTop = true;
        out.borderBottom = true;
        out.borderLeft = true;
        out.borderRight = true;
        borderColor = hexOf(m.border) || borderColor;
    }
    else if (m.border && typeof m.border === 'object') {
        const bo = m.border;
        const edgeKeys = ['top', 'bottom', 'left', 'right'];
        if (edgeKeys.some((e) => bo[e] !== undefined)) {
            for (const e of edgeKeys) {
                applyBorderValue(`border${e[0].toUpperCase()}${e.slice(1)}`, bo[e]);
            }
        }
        else {
            // Uniform object: { style, color } applies to every edge.
            applyBorderValue('borderTop', bo);
            applyBorderValue('borderBottom', bo);
            applyBorderValue('borderLeft', bo);
            applyBorderValue('borderRight', bo);
        }
    }
    if (borderColor && out.borderColor == null)
        out.borderColor = borderColor;
    const nf = m.numberFormat;
    if (typeof nf === 'string' && nf.trim() !== '') {
        if (!APP_NUMBER_FORMATS.includes(nf)) {
            // Excel-style mask, e.g. ₹#,##,##0.00 / #,##0.00 / 0.00% / dd-mm-yyyy
            const decimalsMatch = nf.match(/\.([0#]+)/);
            const maskDecimals = decimalsMatch ? decimalsMatch[1].length : undefined;
            const symbol = nf.match(/[$€£₹¥]/)?.[0];
            if (symbol) {
                out.numberFormat = 'currency';
                if (out.currencySymbol == null)
                    out.currencySymbol = symbol;
            }
            else if (nf.includes('%')) {
                out.numberFormat = 'percent';
            }
            else if (/yyyy|yy|dd|mm/i.test(nf) && !/[#0]/.test(nf.replace(/yyyy|yy|dd|mm/gi, ''))) {
                out.numberFormat = 'date';
            }
            else if (/[#0]/.test(nf)) {
                out.numberFormat = 'number';
            }
            if (maskDecimals != null && out.decimals == null)
                out.decimals = Math.min(6, maskDecimals);
        }
        else if (out.numberFormat == null) {
            out.numberFormat = nf;
        }
    }
    delete out.backgroundColor;
    delete out.color;
    delete out.fontWeight;
    delete out.fontStyle;
    delete out.textDecoration;
    delete out.textAlign;
    delete out.horizontalAlign;
    if (out.border && typeof out.border === 'object')
        delete out.border;
    delete out.verticalAlign;
    delete out.style;
    delete out.value;
    delete out.v;
    return out;
}
/**
 * Expand range-keyed formats (e.g. `{ 'B2:C7': {...} }`) into per-cell formats.
 * Single-cell entries win over range entries for the same cell.
 */
function expandRangeFormats(input) {
    const out = {};
    const entries = Object.entries(input || {});
    const apply = (cellId, fmt) => {
        out[cellId] = { ...(out[cellId] || {}), ...fmt };
    };
    for (const [key, fmt] of entries) {
        if (!key.includes(':') || !fmt || typeof fmt !== 'object')
            continue;
        const normalized = normalizeCellFormat(fmt);
        for (const rawCell of (0, formulaEngine_1.parseCellRange)(key)) {
            const parsed = (0, formulaEngine_1.parseCellId)(rawCell.split('!').pop() || rawCell);
            if (parsed)
                apply(parsed.cellId, normalized);
        }
    }
    for (const [key, fmt] of entries) {
        if (key.includes(':') || !fmt || typeof fmt !== 'object')
            continue;
        const parsed = (0, formulaEngine_1.parseCellId)(key);
        apply(parsed ? parsed.cellId : key.toUpperCase(), normalizeCellFormat(fmt));
    }
    return out;
}
const CONDITIONAL_OPERATORS = {
    gt: 'gt', greater_than: 'gt', '>': 'gt',
    gte: 'gte', greater_than_or_equal: 'gte', '>=': 'gte',
    lt: 'lt', less_than: 'lt', '<': 'lt',
    lte: 'lte', less_than_or_equal: 'lte', '<=': 'lte',
    eq: 'eq', equal: 'eq', '=': 'eq',
    between: 'between',
    contains: 'contains',
    duplicate: 'duplicate',
};
/**
 * Convert foreign conditional-formatting rules to app `ConditionalFormatRule[]`.
 * Handles doc-style `{ ruleType:'CELL_VALUE', operator:'LESS_THAN', values:[0],
 * style:{ color, backgroundColor, bold } }` and app-shaped rules.
 * `COLOR_SCALE` rules have no app equivalent and are skipped.
 */
function normalizeConditionalFormats(raw) {
    if (!Array.isArray(raw))
        return [];
    const out = [];
    for (const item of raw) {
        if (!item || typeof item !== 'object')
            continue;
        const it = item;
        if (typeof it.ruleType === 'string' && it.ruleType.toUpperCase() === 'COLOR_SCALE')
            continue;
        if (typeof it.range !== 'string' || !it.range.trim())
            continue;
        const opKey = String(it.operator ?? '').toLowerCase();
        const operator = CONDITIONAL_OPERATORS[opKey] || CONDITIONAL_OPERATORS[String(it.operator ?? '')];
        if (!operator)
            continue;
        const styleObj = it.style && typeof it.style === 'object' ? it.style : {};
        const value = it.value ?? (Array.isArray(it.values) ? it.values[0] : undefined);
        const value2 = it.value2 ?? (Array.isArray(it.values) ? it.values[1] : undefined);
        const range = it.range.split('!').pop().toUpperCase();
        const rule = {
            id: typeof it.id === 'string' && it.id ? it.id : `cf-${out.length + 1}`,
            range,
            operator,
        };
        if (value !== undefined)
            rule.value = value;
        if (value2 !== undefined)
            rule.value2 = value2;
        const bgColor = it.bgColor ?? styleObj.backgroundColor;
        const textColor = it.textColor ?? styleObj.color;
        if (typeof bgColor === 'string')
            rule.bgColor = bgColor;
        if (typeof textColor === 'string')
            rule.textColor = textColor;
        if (it.bold === true || styleObj.bold === true || styleObj.fontWeight === 'bold')
            rule.bold = true;
        out.push(rule);
    }
    return out;
}
const VALIDATION_TYPES = {
    list: 'list',
    number: 'number',
    date: 'date',
    checkbox: 'checkbox',
    textlength: 'textLength',
    text_length: 'textLength',
    text: 'textLength',
};
/** Convert foreign per-cell validations to app `Record<cellId, CellValidation>` (chip colors etc. dropped). */
function normalizeDataValidations(raw) {
    const out = {};
    if (!raw || typeof raw !== 'object' || Array.isArray(raw))
        return out;
    for (const [key, value] of Object.entries(raw)) {
        if (!value || typeof value !== 'object')
            continue;
        const parsed = (0, formulaEngine_1.parseCellId)(key);
        if (!parsed)
            continue;
        const it = value;
        const type = VALIDATION_TYPES[String(it.type ?? '').toLowerCase()];
        if (!type)
            continue;
        const validation = { type };
        if (Array.isArray(it.options)) {
            validation.options = it.options.map((o) => String(o));
        }
        if (typeof it.min === 'number')
            validation.min = it.min;
        if (typeof it.max === 'number')
            validation.max = it.max;
        out[parsed.cellId] = validation;
    }
    return out;
}
function normalizeFilterState(raw) {
    if (!raw || typeof raw !== 'object')
        return undefined;
    const it = raw;
    if (typeof it.colIndex !== 'number' || it.colIndex < 0)
        return undefined;
    return { colIndex: it.colIndex, text: typeof it.text === 'string' ? it.text : '' };
}
function normalizeSheetProtection(raw) {
    if (!raw || typeof raw !== 'object')
        return undefined;
    const it = raw;
    if (typeof it.locked !== 'boolean')
        return undefined;
    const protection = { locked: it.locked };
    if (Array.isArray(it.allowedRanges)) {
        protection.allowedRanges = it.allowedRanges
            .filter((r) => typeof r === 'string')
            .map((r) => r.split('!').pop().toUpperCase());
    }
    return protection;
}
/** Convert foreign merged-range payloads to app `MergedRange[]` (`{start, end}` cell ids). */
function normalizeMergedRanges(raw) {
    if (!Array.isArray(raw))
        return [];
    const out = [];
    for (const item of raw) {
        if (!item || typeof item !== 'object')
            continue;
        const it = item;
        if (typeof it.start === 'string' && typeof it.end === 'string') {
            const s = (0, formulaEngine_1.parseCellId)(it.start);
            const e = (0, formulaEngine_1.parseCellId)(it.end);
            if (s && e)
                out.push({ start: s.cellId, end: e.cellId });
        }
        else if (typeof it.range === 'string') {
            const cells = (0, formulaEngine_1.parseCellRange)(it.range);
            if (cells.length >= 2) {
                const s = (0, formulaEngine_1.parseCellId)(cells[0].split('!').pop() || cells[0]);
                const e = (0, formulaEngine_1.parseCellId)(cells[cells.length - 1].split('!').pop() || cells[cells.length - 1]);
                if (s && e)
                    out.push({ start: s.cellId, end: e.cellId });
            }
        }
        else if (typeof it.startRow === 'number' &&
            typeof it.startCol === 'number' &&
            typeof it.endRow === 'number' &&
            typeof it.endCol === 'number') {
            out.push({
                start: `${(0, formulaEngine_1.colIndexToLetter)(it.startCol)}${it.startRow + 1}`,
                end: `${(0, formulaEngine_1.colIndexToLetter)(it.endCol)}${it.endRow + 1}`,
            });
        }
    }
    return out;
}
function aoaToCellGrid(rows, options = {}) {
    const startRow = Math.max(1, options.startRow ?? 1);
    const startCol = Math.max(0, options.startCol ?? 0);
    const convert = options.convertText ?? true;
    const nextData = {};
    const nextFormats = {};
    let maxRow = startRow;
    let maxCol = startCol + 1;
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
        const row = rows[rIdx];
        if (!Array.isArray(row))
            continue;
        const targetRow = startRow + rIdx;
        if (targetRow > maxRow)
            maxRow = targetRow;
        if (startCol + row.length > maxCol)
            maxCol = startCol + row.length;
        for (let cIdx = 0; cIdx < row.length; cIdx++) {
            const raw = row[cIdx];
            if (raw === null || raw === undefined)
                continue;
            const cellIdEarly = `${(0, formulaEngine_1.colIndexToLetter)(startCol + cIdx)}${targetRow}`;
            if (typeof raw === 'object') {
                // Wrapped cell payload: { value, style?, numberFormat? } (Excel/JSON style dumps)
                const cellObj = raw;
                const cellValue = cellObj.value ?? cellObj.v;
                if (cellValue !== null && cellValue !== undefined && String(cellValue) !== '') {
                    nextData[cellIdEarly] = String(cellValue);
                }
                const cellFormat = normalizeCellFormat(cellObj);
                if (Object.keys(cellFormat).length > 0)
                    nextFormats[cellIdEarly] = cellFormat;
                continue;
            }
            const str = String(raw);
            if (str === '')
                continue;
            const cellId = `${(0, formulaEngine_1.colIndexToLetter)(startCol + cIdx)}${targetRow}`;
            if (typeof raw === 'number' || typeof raw === 'boolean') {
                nextData[cellId] = str;
            }
            else {
                const converted = convertTextCell(str, convert);
                if (converted.value !== '') {
                    nextData[cellId] = converted.value;
                    if (converted.format) {
                        nextFormats[cellId] = converted.format;
                    }
                }
            }
        }
    }
    return {
        data: nextData,
        formats: nextFormats,
        rowCount: maxRow,
        colCount: maxCol,
    };
}
function cellGridToRecords(data, computedValues = {}, options = {}) {
    const aoa = sheetToAOA(data, computedValues, options);
    if (aoa.length <= 1)
        return [];
    const headers = aoa[0].map((h, idx) => (h && h.trim() ? h.trim() : (0, formulaEngine_1.colIndexToLetter)(idx)));
    const out = [];
    for (let r = 1; r < aoa.length; r++) {
        const row = aoa[r];
        const hasAny = row.some((v) => v !== '');
        if (!hasAny)
            continue;
        const rec = {};
        for (let c = 0; c < headers.length; c++) {
            rec[headers[c]] = row[c] ?? '';
        }
        out.push(rec);
    }
    return out;
}
function recordsToCellGrid(records, headers) {
    if (!Array.isArray(records) || records.length === 0) {
        return { data: {}, formats: {}, rowCount: 1, colCount: 1 };
    }
    const keySet = new Set(headers || []);
    if (!headers) {
        for (const rec of records) {
            if (rec && typeof rec === 'object') {
                for (const k of Object.keys(rec))
                    keySet.add(k);
            }
        }
    }
    const cols = Array.from(keySet);
    const aoa = [cols];
    for (const rec of records) {
        aoa.push(cols.map((k) => {
            const val = rec && typeof rec === 'object' ? rec[k] : '';
            return val === null || val === undefined ? '' : String(val);
        }));
    }
    return aoaToCellGrid(aoa);
}
// --- 3. Custom Built-In RFC 4180 CSV / TSV / TXT Engine ---
function escapeDelimitedField(field, delimiter) {
    if (field.includes(delimiter) ||
        field.includes('"') ||
        field.includes('\n') ||
        field.includes('\r')) {
        return `"${field.replace(/"/g, '""')}"`;
    }
    return field;
}
function serializeDelimited(data, computedValues = {}, options = {}) {
    const delimiter = options.delimiter ?? ',';
    const aoa = sheetToAOA(data, computedValues, {
        includeFormulas: options.includeFormulas,
    });
    const targetRows = Math.max(aoa.length, options.minRows ?? 0);
    const currentCols = aoa[0]?.length ?? 1;
    const targetCols = Math.max(currentCols, options.minCols ?? 0);
    const lines = [];
    for (let r = 0; r < targetRows; r++) {
        const srcRow = aoa[r] || [];
        const fields = [];
        for (let c = 0; c < targetCols; c++) {
            fields.push(escapeDelimitedField(srcRow[c] ?? '', delimiter));
        }
        lines.push(fields.join(delimiter));
    }
    return lines.join('\n');
}
function exportCSV(data, computedValues = {}, options = {}) {
    return serializeDelimited(data, computedValues, {
        ...options,
        delimiter: options.delimiter ?? ',',
    });
}
function exportTSV(data, computedValues = {}, options = {}) {
    return serializeDelimited(data, computedValues, {
        ...options,
        delimiter: '\t',
    });
}
function detectDelimiter(text) {
    const stripped = text.replace(/^\uFEFF/, '');
    if (!stripped.trim())
        return ',';
    const candidates = [',', '\t', ';', '|'];
    const sampleLines = [];
    let inQuote = false;
    let lineStart = 0;
    for (let i = 0; i < stripped.length && sampleLines.length < 15; i++) {
        const ch = stripped[i];
        if (ch === '"') {
            if (inQuote && stripped[i + 1] === '"') {
                i++;
            }
            else {
                inQuote = !inQuote;
            }
        }
        else if (!inQuote && (ch === '\n' || ch === '\r')) {
            const line = stripped.slice(lineStart, i);
            if (line.trim())
                sampleLines.push(line);
            if (ch === '\r' && stripped[i + 1] === '\n')
                i++;
            lineStart = i + 1;
        }
    }
    if (sampleLines.length < 15 && lineStart < stripped.length) {
        const tail = stripped.slice(lineStart);
        if (tail.trim())
            sampleLines.push(tail);
    }
    if (sampleLines.length === 0)
        return ',';
    let bestDelim = ',';
    let bestScore = -1;
    for (const delim of candidates) {
        const counts = [];
        let totalHits = 0;
        for (const line of sampleLines) {
            let q = false;
            let c = 0;
            for (let i = 0; i < line.length; i++) {
                const ch = line[i];
                if (ch === '"') {
                    if (q && line[i + 1] === '"') {
                        i++;
                    }
                    else {
                        q = !q;
                    }
                }
                else if (!q && ch === delim) {
                    c++;
                }
            }
            counts.push(c);
            totalHits += c;
        }
        if (totalHits === 0)
            continue;
        const nonZero = counts.filter((n) => n > 0).length;
        const firstCount = counts[0];
        const matching = counts.filter((n) => n === firstCount).length;
        const consistency = nonZero / sampleLines.length;
        const exactMatchRatio = matching / sampleLines.length;
        const score = exactMatchRatio * 100 +
            consistency * 50 +
            Math.min(20, totalHits / sampleLines.length) +
            (delim === '\t' ? 2 : delim === ',' ? 1 : 0);
        if (score > bestScore) {
            bestScore = score;
            bestDelim = delim;
        }
    }
    return bestDelim;
}
function parseDelimitedText(text, delimiter) {
    const clean = text.replace(/^\uFEFF/, '');
    if (!clean.trim())
        return [];
    const delim = delimiter && delimiter.length > 0 ? delimiter : detectDelimiter(clean);
    const dLen = delim.length;
    const rows = [];
    let row = [];
    let fieldStart = 0;
    let fieldBuf = '';
    let inQuote = false;
    let atFieldStart = true;
    for (let i = 0; i < clean.length; i++) {
        const ch = clean[i];
        if (inQuote) {
            if (ch === '"') {
                if (clean[i + 1] === '"') {
                    fieldBuf += clean.slice(fieldStart, i) + '"';
                    i++;
                    fieldStart = i + 1;
                }
                else {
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
        if ((dLen === 1 && ch === delim) ||
            (dLen > 1 && clean.startsWith(delim, i))) {
            row.push(fieldBuf + clean.slice(fieldStart, i));
            fieldBuf = '';
            atFieldStart = true;
            if (dLen > 1)
                i += dLen - 1;
            fieldStart = i + 1;
            continue;
        }
        if (ch === '\r' || ch === '\n') {
            row.push(fieldBuf + clean.slice(fieldStart, i));
            fieldBuf = '';
            atFieldStart = true;
            rows.push(row);
            row = [];
            if (ch === '\r' && clean[i + 1] === '\n') {
                i++;
            }
            fieldStart = i + 1;
            continue;
        }
        atFieldStart = false;
    }
    const lastVal = fieldBuf + clean.slice(fieldStart);
    if (lastVal !== '' || row.length > 0) {
        row.push(lastVal);
        rows.push(row);
    }
    while (rows.length > 0 && rows[rows.length - 1].every((v) => v === '')) {
        rows.pop();
    }
    return rows;
}
function csvToCellGrid(csvText, options = {}) {
    const parsedRows = parseDelimitedText(csvText, options.delimiter);
    return aoaToCellGrid(parsedRows, {
        startRow: options.startRow,
        startCol: options.startCol,
        convertText: options.convertText,
    });
}
function tsvToCellGrid(tsvText, options = {}) {
    const parsedRows = parseDelimitedText(tsvText, '\t');
    return aoaToCellGrid(parsedRows, {
        startRow: options.startRow,
        startCol: options.startCol,
        convertText: options.convertText,
    });
}
// --- 4. Self-Written HTML <table> Parser (.html / .htm) ---
const HTML_ENTITY_MAP = {
    nbsp: ' ',
    amp: '&',
    lt: '<',
    gt: '>',
    quot: '"',
    apos: "'",
};
function decodeHtmlEntities(str) {
    return str.replace(/&(nbsp|amp|lt|gt|quot|apos|#39|#\d+|#x[0-9a-f]+);/gi, (_full, ent) => {
        const lower = ent.toLowerCase();
        if (lower === '#39')
            return "'";
        if (HTML_ENTITY_MAP[lower] !== undefined)
            return HTML_ENTITY_MAP[lower];
        if (lower.startsWith('#x')) {
            const cp = parseInt(lower.slice(2), 16);
            if (Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff && !(cp >= 0xd800 && cp <= 0xdfff)) {
                try {
                    return String.fromCodePoint(cp);
                }
                catch (_) {
                    return '';
                }
            }
            return '';
        }
        if (lower.startsWith('#')) {
            const cp = parseInt(lower.slice(1), 10);
            if (Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff && !(cp >= 0xd800 && cp <= 0xdfff)) {
                try {
                    return String.fromCodePoint(cp);
                }
                catch (_) {
                    return '';
                }
            }
            return '';
        }
        return _full;
    });
}
function stripHtmlTags(raw) {
    const withBreaks = raw.replace(/<br\s*\/?>/gi, '\n');
    const noTags = withBreaks.replace(/<[^>]+>/g, '');
    return decodeHtmlEntities(noTags)
        .replace(/[ \t\r\n]+/g, ' ')
        .trim();
}
function parseWorkbookHTML(htmlText) {
    const cleanHtml = htmlText
        .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
        .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '')
        .replace(/<!--[\s\S]*?-->/g, '');
    const docTitleMatch = cleanHtml.match(/<title\b[^>]*>([\s\S]*?)<\/title>/i);
    const docTitle = docTitleMatch ? stripHtmlTags(docTitleMatch[1]) : '';
    const tables = [];
    const tableRegex = /<table\b[^>]*>([\s\S]*?)<\/table>/gi;
    let tm;
    while ((tm = tableRegex.exec(cleanHtml)) !== null) {
        const tableBody = tm[1];
        const captionMatch = tableBody.match(/<caption\b[^>]*>([\s\S]*?)<\/caption>/i);
        const caption = captionMatch ? stripHtmlTags(captionMatch[1]) : '';
        const sheetName = (caption || (tables.length === 0 && docTitle ? docTitle : `Table ${tables.length + 1}`))
            .slice(0, 31)
            .trim() || `Table ${tables.length + 1}`;
        const data = {};
        const formats = {};
        const occupied = {};
        let rowIndex = 0;
        let maxRow = 1;
        let maxCol = 1;
        const rowRegex = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
        let rm;
        while ((rm = rowRegex.exec(tableBody)) !== null) {
            rowIndex++;
            if (rowIndex > maxRow)
                maxRow = rowIndex;
            let colIndex = 0;
            const cellRegex = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
            let cm;
            while ((cm = cellRegex.exec(rm[1])) !== null) {
                const tag = cm[1].toLowerCase();
                const attrs = cm[2] || '';
                const text = stripHtmlTags(cm[3] || '');
                while (occupied[`${rowIndex}:${colIndex}`]) {
                    colIndex++;
                }
                const colspanMatch = attrs.match(/colspan\s*=\s*["']?(\d+)/i);
                const rowspanMatch = attrs.match(/rowspan\s*=\s*["']?(\d+)/i);
                const colspan = colspanMatch ? Math.max(1, parseInt(colspanMatch[1], 10) || 1) : 1;
                const rowspan = rowspanMatch ? Math.max(1, parseInt(rowspanMatch[1], 10) || 1) : 1;
                for (let rr = 0; rr < rowspan; rr++) {
                    for (let cc = 0; cc < colspan; cc++) {
                        occupied[`${rowIndex + rr}:${colIndex + cc}`] = true;
                    }
                }
                const cellId = `${(0, formulaEngine_1.colIndexToLetter)(colIndex)}${rowIndex}`;
                if (text !== '') {
                    const converted = convertTextCell(text, true);
                    data[cellId] = converted.value;
                    if (tag === 'th') {
                        formats[cellId] = { ...(converted.format || {}), bold: true };
                    }
                    else if (converted.format) {
                        formats[cellId] = converted.format;
                    }
                }
                else if (tag === 'th') {
                    formats[cellId] = { bold: true };
                }
                if (colIndex + colspan > maxCol)
                    maxCol = colIndex + colspan;
                colIndex += colspan;
            }
        }
        if (rowIndex > 0) {
            tables.push({
                name: sheetName,
                data,
                formats,
                rowCount: maxRow,
                colCount: maxCol,
            });
        }
    }
    if (tables.length > 0) {
        return {
            format: 'html',
            sheets: tables,
        };
    }
    const fallbackText = stripHtmlTags(cleanHtml.replace(/<\/(p|div|li|h[1-6])>/gi, '\n'));
    const lines = cleanHtml
        .replace(/<\/(p|div|li|tr|h[1-6]|pre)>/gi, '\n')
        .split(/\r?\n/)
        .map((l) => stripHtmlTags(l))
        .filter((l) => l !== '');
    if (lines.length === 0 && !fallbackText) {
        throw new Error('No table or readable content found in HTML file.');
    }
    const grid = aoaToCellGrid((lines.length > 0 ? lines : [fallbackText]).map((l) => [l]));
    return {
        format: 'html',
        sheets: [
            {
                name: (docTitle || 'HTML Import').slice(0, 31),
                data: grid.data,
                formats: grid.formats,
                rowCount: grid.rowCount,
                colCount: grid.colCount,
            },
        ],
    };
}
// --- 5. Real Excel Binary (.xlsx / .xls / .ods) via SheetJS (@e965/xlsx) ---
function sanitizeExcelSheetName(name, used, fallbackIndex) {
    // Excel forbids \ / ? * [ ] :, leading/trailing ', length > 31, and reserved name 'History'
    let cleaned = (name || '')
        .replace(/[\\/?*[\]:]/g, '_')
        .trim()
        .replace(/^'+|'+$/g, '')
        .trim();
    if (!cleaned)
        cleaned = `Sheet${fallbackIndex}`;
    if (cleaned.toLowerCase() === 'history')
        cleaned = 'History_';
    const base = cleaned.slice(0, 31).replace(/^'+|'+$/g, '').trim() || `Sheet${fallbackIndex}`;
    let candidate = base;
    let n = 2;
    while (used.has(candidate.toLowerCase()) || candidate.toLowerCase() === 'history') {
        const suffix = ` (${n++})`;
        candidate = `${base.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`.replace(/^'+|'+$/g, '');
    }
    used.add(candidate.toLowerCase());
    return candidate;
}
const EXCEL_BIFF_ERRORS = {
    0x00: '#NULL!',
    0x07: '#DIV/0!',
    0x0f: '#VALUE!',
    0x17: '#REF!',
    0x1d: '#NAME?',
    0x24: '#NUM!',
    0x2a: '#N/A',
    0x2b: '#GETTING_DATA',
};
function serializeWorkbookXLSX(sheets, computedBySheetId = {}, options = {}) {
    const wb = XLSX.utils.book_new();
    const usedNames = new Set();
    const sourceList = sheets && sheets.length > 0
        ? sheets
        : [{ id: 'sheet-1', name: 'Sheet1', data: {}, formats: {} }];
    const targetSheets = options.activeSheetOnly && sourceList.length > 0
        ? [
            (options.activeSheetId
                ? sourceList.find((s) => s.id === options.activeSheetId)
                : undefined) || sourceList[0],
        ]
        : sourceList;
    const metaBySheetName = {};
    targetSheets.forEach((sheet, idx) => {
        const bounds = getPopulatedBounds(sheet.data || {}, sheet.formats);
        const compMap = computedBySheetId[sheet.id] || {};
        const ws = {};
        let hasCell = false;
        for (let r = 1; r <= bounds.maxRow; r++) {
            for (let c = 0; c < bounds.maxCol; c++) {
                const cellId = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                const raw = sheet.data?.[cellId] ?? '';
                const fmt = sheet.formats?.[cellId];
                if (!raw)
                    continue;
                hasCell = true;
                const addr = XLSX.utils.encode_cell({ r: r - 1, c });
                const decimals = typeof fmt?.decimals === 'number' ? Math.max(0, Math.min(10, fmt.decimals)) : 2;
                const decZeros = decimals > 0 ? `.${'0'.repeat(decimals)}` : '';
                const numFmtZ = fmt?.numberFormat === 'currency'
                    ? `$#,##0${decZeros}`
                    : fmt?.numberFormat === 'percent'
                        ? `0${decZeros}%`
                        : fmt?.numberFormat === 'number'
                            ? `#,##0${decZeros}`
                            : undefined;
                if (raw.startsWith('=')) {
                    const comp = compMap[cellId] ?? '';
                    const numVal = isStrictFiniteNumberLiteral(comp);
                    const cellObj = {
                        f: raw.slice(1),
                        t: numVal !== null ? 'n' : 's',
                        v: numVal !== null ? numVal : comp,
                    };
                    if (numFmtZ)
                        cellObj.z = numFmtZ;
                    ws[addr] = cellObj;
                }
                else {
                    const numVal = isStrictFiniteNumberLiteral(raw);
                    const cellObj = numVal !== null ? { t: 'n', v: numVal } : { t: 's', v: raw };
                    if (numFmtZ && numVal !== null)
                        cellObj.z = numFmtZ;
                    ws[addr] = cellObj;
                }
            }
        }
        if (hasCell) {
            ws['!ref'] = XLSX.utils.encode_range({
                s: { r: 0, c: 0 },
                e: { r: Math.max(0, bounds.maxRow - 1), c: Math.max(0, bounds.maxCol - 1) },
            });
        }
        else {
            ws['!ref'] = 'A1:A1';
        }
        if (sheet.colWidths && Object.keys(sheet.colWidths).length > 0) {
            const colsArr = [];
            for (const [k, w] of Object.entries(sheet.colWidths)) {
                const colIdx = parseInt(k, 10);
                if (!isNaN(colIdx) && colIdx >= 0 && typeof w === 'number' && w > 0) {
                    colsArr[colIdx] = { wpx: w };
                }
            }
            if (colsArr.length > 0)
                ws['!cols'] = colsArr;
        }
        if (sheet.rowHeights && Object.keys(sheet.rowHeights).length > 0) {
            const rowsArr = [];
            for (const [k, h] of Object.entries(sheet.rowHeights)) {
                const row1 = parseInt(k, 10);
                if (!isNaN(row1) && row1 >= 1 && typeof h === 'number' && h > 0) {
                    rowsArr[row1 - 1] = { hpx: h };
                }
            }
            if (rowsArr.length > 0)
                ws['!rows'] = rowsArr;
        }
        if (sheet.mergedCells && sheet.mergedCells.length > 0) {
            const merges = [];
            for (const m of sheet.mergedCells) {
                const s = (0, formulaEngine_1.parseCellId)(m.start);
                const e = (0, formulaEngine_1.parseCellId)(m.end);
                if (!s || !e)
                    continue;
                merges.push({
                    s: { r: Math.min(s.row, e.row) - 1, c: Math.min(s.colIndex, e.colIndex) },
                    e: { r: Math.max(s.row, e.row) - 1, c: Math.max(s.colIndex, e.colIndex) },
                });
            }
            if (merges.length > 0)
                ws['!merges'] = merges;
        }
        const safeName = sanitizeExcelSheetName(sheet.name, usedNames, idx + 1);
        metaBySheetName[safeName] = {
            formats: sheet.formats && Object.keys(sheet.formats).length > 0 ? sheet.formats : undefined,
            colWidths: sheet.colWidths,
            rowHeights: sheet.rowHeights,
            tabColor: sheet.tabColor,
            mergedCells: sheet.mergedCells && sheet.mergedCells.length > 0 ? sheet.mergedCells : undefined,
            freezeRows: sheet.freezeRows,
            filterState: sheet.filterState ?? undefined,
            conditionalFormats: sheet.conditionalFormats && sheet.conditionalFormats.length > 0
                ? sheet.conditionalFormats
                : undefined,
            dataValidations: sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0
                ? sheet.dataValidations
                : undefined,
            sheetProtection: sheet.sheetProtection,
        };
        XLSX.utils.book_append_sheet(wb, ws, safeName);
    });
    try {
        // Percent-encode so multibyte symbols (₹ etc.) survive SheetJS custom-property encoding.
        const serializedMeta = encodeURIComponent(JSON.stringify(metaBySheetName));
        if (serializedMeta.length <= 250000) {
            wb.Custprops = { ...(wb.Custprops || {}), __bahi_meta__: serializedMeta };
        }
    }
    catch (_) { }
    const written = XLSX.write(wb, {
        type: 'array',
        bookType: options.bookType ?? 'xlsx',
    });
    return written instanceof Uint8Array ? written : new Uint8Array(written);
}
function parseWorkbookXLSX(input, formatHint = 'xlsx') {
    const wb = typeof input === 'string'
        ? XLSX.read(input, {
            type: input.trim().startsWith('<') ? 'string' : 'base64',
            cellFormula: true,
            cellNF: true,
            cellDates: true,
        })
        : XLSX.read(toUint8Array(input), {
            type: 'array',
            cellFormula: true,
            cellNF: true,
            cellDates: true,
        });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
        throw new Error('No worksheets found in workbook file.');
    }
    let customMeta = {};
    try {
        const rawMeta = wb.Custprops?.__bahi_meta__;
        if (typeof rawMeta === 'string' && (rawMeta.startsWith('{') || rawMeta.startsWith('%7B'))) {
            try {
                customMeta = JSON.parse(decodeURIComponent(rawMeta));
            }
            catch (_) {
                customMeta = JSON.parse(rawMeta);
            }
        }
    }
    catch (_) { }
    const parsedSheets = wb.SheetNames.map((sheetName) => {
        const ws = wb.Sheets[sheetName];
        const meta = customMeta[sheetName];
        const data = {};
        const formats = meta?.formats ? { ...meta.formats } : {};
        let maxRow = 1;
        let maxCol = 1;
        if (ws && ws['!ref']) {
            const range = XLSX.utils.decode_range(ws['!ref']);
            maxRow = Math.max(1, range.e.r + 1);
            maxCol = Math.max(1, range.e.c + 1);
            for (let r = range.s.r; r <= range.e.r; r++) {
                for (let c = range.s.c; c <= range.e.c; c++) {
                    const addr = XLSX.utils.encode_cell({ r, c });
                    const cell = ws[addr];
                    if (!cell)
                        continue;
                    const bahiId = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r + 1}`;
                    if (cell.f) {
                        data[bahiId] = cell.f.startsWith('=') ? cell.f : `=${cell.f}`;
                    }
                    else if (cell.t === 'e') {
                        const errCode = typeof cell.v === 'number' ? EXCEL_BIFF_ERRORS[cell.v] : undefined;
                        data[bahiId] =
                            (typeof cell.w === 'string' && cell.w.startsWith('#') ? cell.w : undefined) ||
                                errCode ||
                                '#ERROR!';
                    }
                    else if (cell.t === 'd' || cell.v instanceof Date) {
                        if (cell.v instanceof Date && !isNaN(cell.v.getTime())) {
                            data[bahiId] = cell.v.toISOString().slice(0, 10);
                        }
                        else if (typeof cell.w === 'string' && cell.w) {
                            data[bahiId] = cell.w;
                        }
                        else if (cell.v !== undefined) {
                            data[bahiId] = String(cell.v);
                        }
                    }
                    else if (cell.t === 'n' &&
                        typeof cell.v === 'number' &&
                        typeof cell.z === 'string' &&
                        XLSX.SSF?.is_date?.(cell.z)) {
                        try {
                            const dc = XLSX.SSF.parse_date_code(cell.v);
                            if (dc && dc.y) {
                                const yyyy = String(dc.y).padStart(4, '0');
                                const mm = String(dc.m).padStart(2, '0');
                                const dd = String(dc.d).padStart(2, '0');
                                data[bahiId] = `${yyyy}-${mm}-${dd}`;
                            }
                            else {
                                data[bahiId] = cell.w || String(cell.v);
                            }
                        }
                        catch (_) {
                            data[bahiId] = cell.w || String(cell.v);
                        }
                    }
                    else if (cell.t === 'b') {
                        data[bahiId] = cell.v ? 'TRUE' : 'FALSE';
                    }
                    else if (cell.v !== undefined && cell.v !== null && String(cell.v) !== '') {
                        data[bahiId] = String(cell.v);
                    }
                    else if (cell.w !== undefined && cell.w !== '') {
                        data[bahiId] = cell.w;
                    }
                    if (!formats[bahiId]) {
                        const nf = typeof cell.z === 'string' ? cell.z : '';
                        if (nf) {
                            if (nf.includes('%')) {
                                formats[bahiId] = { numberFormat: 'percent' };
                            }
                            else if (nf.includes('$') || /[£€₹¥]/.test(nf)) {
                                formats[bahiId] = {
                                    numberFormat: 'currency',
                                    currencySymbol: nf.match(/[$€£₹¥]/)?.[0] || '$',
                                };
                            }
                            else if (nf.includes('0.0') || nf.includes('#,##0')) {
                                formats[bahiId] = { numberFormat: 'number' };
                            }
                        }
                    }
                }
            }
        }
        let colWidths = meta?.colWidths ? { ...meta.colWidths } : undefined;
        if (!colWidths && Array.isArray(ws?.['!cols'])) {
            const cwMap = {};
            ws['!cols'].forEach((colInfo, cIdx) => {
                if (colInfo && typeof colInfo.wpx === 'number' && colInfo.wpx > 0) {
                    cwMap[cIdx] = Math.round(colInfo.wpx);
                }
                else if (colInfo && typeof colInfo.wch === 'number' && colInfo.wch > 0) {
                    cwMap[cIdx] = Math.round(colInfo.wch * 7);
                }
            });
            if (Object.keys(cwMap).length > 0)
                colWidths = cwMap;
        }
        let rowHeights = meta?.rowHeights ? { ...meta.rowHeights } : undefined;
        if (!rowHeights && Array.isArray(ws?.['!rows'])) {
            const rhMap = {};
            ws['!rows'].forEach((rowInfo, rIdx) => {
                if (rowInfo && typeof rowInfo.hpx === 'number' && rowInfo.hpx > 0) {
                    rhMap[rIdx + 1] = Math.round(rowInfo.hpx);
                }
                else if (rowInfo && typeof rowInfo.hpt === 'number' && rowInfo.hpt > 0) {
                    rhMap[rIdx + 1] = Math.round(rowInfo.hpt);
                }
            });
            if (Object.keys(rhMap).length > 0)
                rowHeights = rhMap;
        }
        let mergedCells;
        if (Array.isArray(ws?.['!merges']) && ws['!merges'].length > 0) {
            mergedCells = [];
            for (const mg of ws['!merges']) {
                if (!mg || !mg.s || !mg.e)
                    continue;
                mergedCells.push({
                    start: XLSX.utils.encode_cell({ r: mg.s.r, c: mg.s.c }),
                    end: XLSX.utils.encode_cell({ r: mg.e.r, c: mg.e.c }),
                });
            }
            if (mergedCells.length === 0)
                mergedCells = undefined;
        }
        if (!mergedCells && meta?.mergedCells) {
            mergedCells = normalizeMergedRanges(meta.mergedCells);
        }
        return {
            name: sheetName,
            data,
            formats,
            rowCount: maxRow,
            colCount: maxCol,
            colWidths,
            rowHeights,
            tabColor: meta?.tabColor,
            mergedCells,
            freezeRows: meta?.freezeRows,
            filterState: meta?.filterState ?? undefined,
            conditionalFormats: meta?.conditionalFormats,
            dataValidations: meta?.dataValidations,
            sheetProtection: meta?.sheetProtection,
        };
    });
    return {
        format: formatHint,
        sheets: parsedSheets,
    };
}
// --- 6. Lossless Multi-Sheet JSON Workbook Serialization & Parsing ---
function serializeWorkbookJSON(sheets, activeSheetId, pretty = true) {
    const payload = {
        version: 1,
        app: 'rn-bahi',
        exportedAt: new Date().toISOString(),
        activeSheetId,
        sheets: sheets.map((s) => ({
            id: s.id,
            name: s.name,
            data: { ...s.data },
            formats: { ...s.formats },
            rowCount: s.rowCount,
            colCount: s.colCount,
            ...(s.colWidths ? { colWidths: { ...s.colWidths } } : {}),
            ...(s.rowHeights ? { rowHeights: { ...s.rowHeights } } : {}),
            ...(s.mergedCells && s.mergedCells.length > 0
                ? { mergedCells: s.mergedCells.map((m) => ({ ...m })) }
                : {}),
            ...(s.freezeRows ? { freezeRows: s.freezeRows } : {}),
            ...(s.filterState ? { filterState: { ...s.filterState } } : {}),
            ...(s.conditionalFormats && s.conditionalFormats.length > 0
                ? { conditionalFormats: s.conditionalFormats.map((r) => ({ ...r })) }
                : {}),
            ...(s.dataValidations && Object.keys(s.dataValidations).length > 0
                ? { dataValidations: { ...s.dataValidations } }
                : {}),
            ...(s.sheetProtection
                ? {
                    sheetProtection: {
                        ...s.sheetProtection,
                        ...(s.sheetProtection.allowedRanges
                            ? { allowedRanges: [...s.sheetProtection.allowedRanges] }
                            : {}),
                    },
                }
                : {}),
            tabColor: s.tabColor,
            selectedCell: s.selectedCell,
            selectionEnd: s.selectionEnd,
        })),
    };
    return JSON.stringify(payload, null, pretty ? 2 : 0);
}
function tryParseJsonOrNdjson(raw) {
    try {
        return JSON.parse(raw);
    }
    catch (err) {
        const lines = raw
            .split(/\r?\n/)
            .map((l) => l.trim())
            .filter(Boolean);
        if (lines.length > 1) {
            return lines.map((line) => JSON.parse(line));
        }
        throw err;
    }
}
function parseWorkbookJSON(input) {
    const parsed = typeof input === 'string' ? tryParseJsonOrNdjson(input) : input;
    // Format A: WorkbookExportData ({ sheets: SheetData[] })
    if (parsed && typeof parsed === 'object' && Array.isArray(parsed.sheets)) {
        const wb = parsed;
        const normalized = wb.sheets
            .filter((s) => s && typeof s === 'object')
            .map((s, idx) => {
            const data = {};
            const pendingDataFormats = {};
            if (s.data && typeof s.data === 'object') {
                for (const [k, v] of Object.entries(s.data)) {
                    const cellParsed = (0, formulaEngine_1.parseCellId)(k);
                    if (!cellParsed)
                        continue;
                    if (v !== null && typeof v === 'object' && !Array.isArray(v)) {
                        // Wrapped cell: { value, style?, numberFormat? }
                        const cellObj = v;
                        const cellValue = cellObj.value ?? cellObj.v;
                        if (cellValue !== null && cellValue !== undefined && String(cellValue) !== '') {
                            data[cellParsed.cellId] = String(cellValue);
                        }
                        const cellFormat = normalizeCellFormat(cellObj);
                        if (Object.keys(cellFormat).length > 0)
                            pendingDataFormats[cellParsed.cellId] = cellFormat;
                    }
                    else if (v !== null && v !== undefined && String(v) !== '') {
                        data[cellParsed.cellId] = String(v);
                    }
                }
            }
            const formats = { ...pendingDataFormats };
            if (s.formats && typeof s.formats === 'object') {
                const explicitRaw = {};
                for (const [k, fmt] of Object.entries(s.formats)) {
                    if (!fmt || typeof fmt !== 'object')
                        continue;
                    explicitRaw[k] = fmt;
                }
                const expanded = expandRangeFormats(explicitRaw);
                for (const [k, fmt] of Object.entries(expanded)) {
                    formats[k] = { ...(formats[k] || {}), ...fmt };
                }
            }
            const bounds = getPopulatedBounds(data, formats);
            return {
                name: typeof s.name === 'string' && s.name.trim() ? s.name.trim() : `Sheet${idx + 1}`,
                data,
                formats,
                rowCount: Math.max(s.rowCount || 50, bounds.maxRow),
                colCount: Math.max(s.colCount || 26, bounds.maxCol),
                colWidths: s.colWidths && typeof s.colWidths === 'object' ? { ...s.colWidths } : undefined,
                rowHeights: s.rowHeights && typeof s.rowHeights === 'object' ? { ...s.rowHeights } : undefined,
                tabColor: typeof s.tabColor === 'string' ? s.tabColor : undefined,
                mergedCells: normalizeMergedRanges(s.mergedCells ?? s.mergedRanges),
                freezeRows: typeof s.freezeRows === 'number' && s.freezeRows > 0
                    ? s.freezeRows
                    : undefined,
                filterState: normalizeFilterState(s.filterState),
                conditionalFormats: normalizeConditionalFormats(s.conditionalFormats),
                dataValidations: normalizeDataValidations(s.dataValidations),
                sheetProtection: normalizeSheetProtection(s.sheetProtection),
                selectedCell: typeof s.selectedCell === 'string' && (0, formulaEngine_1.parseCellId)(s.selectedCell)
                    ? (0, formulaEngine_1.parseCellId)(s.selectedCell).cellId
                    : undefined,
                selectionEnd: typeof s.selectionEnd === 'string' && (0, formulaEngine_1.parseCellId)(s.selectionEnd)
                    ? (0, formulaEngine_1.parseCellId)(s.selectionEnd).cellId
                    : undefined,
            };
        });
        const finalSheets = normalized.length > 0
            ? normalized
            : [{ name: 'Sheet1', data: {}, formats: {}, rowCount: 50, colCount: 26 }];
        const activeMatch = wb.sheets.find((s) => s && s.id === wb.activeSheetId);
        return {
            format: 'json',
            sheets: finalSheets,
            activeSheetName: activeMatch?.name,
        };
    }
    // Format B: Multi-sheet map ({ Sheet1: CellGrid | any[][], Q1: ... }) or single CellGrid ({ A1: '10' })
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        const entries = Object.entries(parsed);
        const isPrimitiveCellValue = (v) => v === null ||
            v === undefined ||
            typeof v === 'string' ||
            typeof v === 'number' ||
            typeof v === 'boolean';
        const isWrappedCellValue = (v) => !!v &&
            typeof v === 'object' &&
            !Array.isArray(v) &&
            ('value' in v || 'style' in v || 'numberFormat' in v);
        const looksLikeCellGrid = entries.length === 0 ||
            entries.every(([k, v]) => (0, formulaEngine_1.parseCellId)(k) !== null && (isPrimitiveCellValue(v) || isWrappedCellValue(v)));
        if (looksLikeCellGrid) {
            const data = {};
            const formats = {};
            for (const [k, v] of entries) {
                const p = (0, formulaEngine_1.parseCellId)(k);
                if (!p)
                    continue;
                if (isWrappedCellValue(v)) {
                    const cellObj = v;
                    const cellValue = cellObj.value ?? cellObj.v;
                    if (cellValue !== null && cellValue !== undefined && String(cellValue) !== '') {
                        data[p.cellId] = String(cellValue);
                    }
                    const cellFormat = normalizeCellFormat(cellObj);
                    if (Object.keys(cellFormat).length > 0)
                        formats[p.cellId] = cellFormat;
                }
                else if (v !== null && v !== undefined && String(v) !== '') {
                    data[p.cellId] = String(v);
                }
            }
            const bounds = getPopulatedBounds(data, formats);
            return {
                format: 'json',
                sheets: [
                    {
                        name: 'Imported Sheet',
                        data,
                        formats,
                        rowCount: bounds.maxRow,
                        colCount: bounds.maxCol,
                    },
                ],
            };
        }
        const sheetsFromDict = [];
        for (const [name, sheetVal] of entries) {
            if (Array.isArray(sheetVal)) {
                const first = sheetVal[0];
                const res = first && typeof first === 'object' && !Array.isArray(first)
                    ? recordsToCellGrid(sheetVal)
                    : aoaToCellGrid(sheetVal);
                sheetsFromDict.push({
                    name,
                    data: res.data,
                    formats: res.formats,
                    rowCount: res.rowCount,
                    colCount: res.colCount,
                });
            }
            else if (sheetVal && typeof sheetVal === 'object') {
                const sub = parseWorkbookJSON(sheetVal);
                if (sub.sheets[0]) {
                    sheetsFromDict.push({ ...sub.sheets[0], name });
                }
            }
        }
        if (sheetsFromDict.length > 0) {
            return { format: 'json', sheets: sheetsFromDict };
        }
    }
    // Format C: 2D array (AOA) or Array of Records
    if (Array.isArray(parsed)) {
        const first = parsed[0];
        const gridRes = first && typeof first === 'object' && !Array.isArray(first)
            ? recordsToCellGrid(parsed)
            : aoaToCellGrid(parsed);
        return {
            format: 'aoa',
            sheets: [
                {
                    name: 'Sheet1',
                    data: gridRes.data,
                    formats: gridRes.formats,
                    rowCount: gridRes.rowCount,
                    colCount: gridRes.colCount,
                },
            ],
        };
    }
    throw new Error('Unsupported JSON spreadsheet structure.');
}
// --- 7. Excel SpreadsheetML 2003 XML (.xls / .xml) Export & Import ---
function escapeXml(str) {
    return str
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}
function unescapeXml(str) {
    return str.replace(/&(lt|gt|quot|apos|amp);/g, (_full, ent) => {
        if (ent === 'lt')
            return '<';
        if (ent === 'gt')
            return '>';
        if (ent === 'quot')
            return '"';
        if (ent === 'apos')
            return "'";
        return '&';
    });
}
function formatKey(fmt) {
    if (!fmt)
        return '';
    return JSON.stringify({
        b: fmt.bold ? 1 : 0,
        i: fmt.italic ? 1 : 0,
        s: fmt.strikethrough ? 1 : 0,
        tc: fmt.textColor || '',
        bg: fmt.bgColor || '',
        al: fmt.align || '',
        nf: fmt.numberFormat || '',
    });
}
function sanitizeUniqueXmlSheetName(name, used, fallbackIndex) {
    const cleaned = (name || '').replace(/[\\/?*[\]:]/g, '_').trim();
    const base = (cleaned || `Sheet${fallbackIndex}`).slice(0, 31);
    let candidate = base;
    let n = 2;
    while (used.has(candidate.toLowerCase())) {
        const suffix = ` (${n++})`;
        candidate = `${base.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
    }
    used.add(candidate.toLowerCase());
    return candidate;
}
function serializeWorkbookExcelXML(sheets, computedBySheetId = {}) {
    const styleIdMap = new Map();
    const styleDefs = [];
    for (const sheet of sheets) {
        for (const fmt of Object.values(sheet.formats || {})) {
            const k = formatKey(fmt);
            if (!k || styleIdMap.has(k))
                continue;
            const id = `s${styleIdMap.size + 1}`;
            styleIdMap.set(k, id);
            const fontParts = [];
            if (fmt.bold)
                fontParts.push('ss:Bold="1"');
            if (fmt.italic)
                fontParts.push('ss:Italic="1"');
            if (fmt.strikethrough)
                fontParts.push('ss:StrikeThrough="1"');
            if (fmt.textColor)
                fontParts.push(`ss:Color="${escapeXml(fmt.textColor)}"`);
            const alignTag = fmt.align
                ? `<Alignment ss:Horizontal="${fmt.align === 'center' ? 'Center' : fmt.align === 'right' ? 'Right' : 'Left'}" />`
                : '';
            const fontTag = fontParts.length > 0 ? `<Font ${fontParts.join(' ')} />` : '';
            const bgTag = fmt.bgColor
                ? `<Interior ss:Color="${escapeXml(fmt.bgColor)}" ss:Pattern="Solid" />`
                : '';
            const numFmtTag = fmt.numberFormat === 'currency'
                ? '<NumberFormat ss:Format="Currency" />'
                : fmt.numberFormat === 'percent'
                    ? '<NumberFormat ss:Format="Percent" />'
                    : fmt.numberFormat === 'number'
                        ? '<NumberFormat ss:Format="0.00" />'
                        : '';
            styleDefs.push(`  <Style ss:ID="${id}">${alignTag}${fontTag}${bgTag}${numFmtTag}</Style>`);
        }
    }
    const usedXmlNames = new Set();
    const worksheetXmls = [];
    sheets.forEach((sheet, sIdx) => {
        const compMap = computedBySheetId[sheet.id] || {};
        const populatedRows = new Map();
        const addCoord = (key) => {
            const p = (0, formulaEngine_1.parseCellId)(key);
            if (!p)
                return;
            let cols = populatedRows.get(p.row);
            if (!cols) {
                cols = new Set();
                populatedRows.set(p.row, cols);
            }
            cols.add(p.colIndex);
        };
        for (const [k, v] of Object.entries(sheet.data || {})) {
            if (v !== undefined && v !== null && v !== '')
                addCoord(k);
        }
        for (const [k, fmt] of Object.entries(sheet.formats || {})) {
            if (fmt && Object.keys(fmt).length > 0)
                addCoord(k);
        }
        const sortedRowNums = Array.from(populatedRows.keys()).sort((a, b) => a - b);
        const rowsXml = [];
        for (const r of sortedRowNums) {
            const sortedColNums = Array.from(populatedRows.get(r)).sort((a, b) => a - b);
            const cellsXml = [];
            for (const c of sortedColNums) {
                const cellId = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                const raw = sheet.data?.[cellId] ?? '';
                const fmt = sheet.formats?.[cellId];
                if (!raw && !fmt)
                    continue;
                const sKey = formatKey(fmt);
                const sId = sKey ? styleIdMap.get(sKey) : undefined;
                const styleAttr = sId ? ` ss:StyleID="${sId}"` : '';
                const idxAttr = ` ss:Index="${c + 1}"`;
                if (raw.startsWith('=')) {
                    const comp = compMap[cellId] ?? '';
                    const numVal = isStrictFiniteNumberLiteral(comp);
                    const dataType = numVal !== null ? 'Number' : 'String';
                    cellsXml.push(`    <Cell${idxAttr}${styleAttr} ss:Formula="${escapeXml(raw)}"><Data ss:Type="${dataType}">${escapeXml(comp)}</Data></Cell>`);
                }
                else if (raw !== '') {
                    const numVal = isStrictFiniteNumberLiteral(raw);
                    const dataType = numVal !== null ? 'Number' : 'String';
                    cellsXml.push(`    <Cell${idxAttr}${styleAttr}><Data ss:Type="${dataType}">${escapeXml(raw)}</Data></Cell>`);
                }
                else if (styleAttr) {
                    cellsXml.push(`    <Cell${idxAttr}${styleAttr} />`);
                }
            }
            if (cellsXml.length > 0) {
                rowsXml.push(`   <Row ss:Index="${r}">\n${cellsXml.join('\n')}\n   </Row>`);
            }
        }
        const uniqueName = sanitizeUniqueXmlSheetName(sheet.name, usedXmlNames, sIdx + 1);
        worksheetXmls.push(` <Worksheet ss:Name="${escapeXml(uniqueName)}">\n  <Table>\n${rowsXml.join('\n')}\n  </Table>\n </Worksheet>`);
    });
    return [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<?mso-application progid="Excel.Sheet"?>',
        '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"',
        ' xmlns:o="urn:schemas-microsoft-com:office:office"',
        ' xmlns:x="urn:schemas-microsoft-com:office:excel"',
        ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">',
        ' <Styles>',
        ...styleDefs,
        ' </Styles>',
        ...worksheetXmls,
        '</Workbook>',
    ].join('\n');
}
function getXmlAttr(attrs, name) {
    const escapedName = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const m = attrs.match(new RegExp(`(?:^|\\s)${escapedName}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'i'));
    if (!m)
        return undefined;
    return unescapeXml(m[1] !== undefined ? m[1] : m[2] ?? '');
}
function parseWorkbookExcelXML(xmlText) {
    const styleMap = {};
    const styleRegex = /<Style\b((?:"[^"]*"|'[^']*'|[^>"'])*)>([\s\S]*?)<\/Style>/gi;
    let sm;
    while ((sm = styleRegex.exec(xmlText)) !== null) {
        const id = getXmlAttr(sm[1], 'ss:ID') || getXmlAttr(sm[1], 'ID');
        if (!id)
            continue;
        const body = sm[2];
        const fmt = {};
        const alignMatch = body.match(/<Alignment\b((?:"[^"]*"|'[^']*'|[^>"'])*)\/?>/i);
        if (alignMatch) {
            const h = (getXmlAttr(alignMatch[1], 'ss:Horizontal') || '').toLowerCase();
            if (h === 'center' || h === 'right' || h === 'left')
                fmt.align = h;
        }
        const fontMatch = body.match(/<Font\b((?:"[^"]*"|'[^']*'|[^>"'])*)\/?>/i);
        if (fontMatch) {
            if (getXmlAttr(fontMatch[1], 'ss:Bold') === '1')
                fmt.bold = true;
            if (getXmlAttr(fontMatch[1], 'ss:Italic') === '1')
                fmt.italic = true;
            if (getXmlAttr(fontMatch[1], 'ss:StrikeThrough') === '1')
                fmt.strikethrough = true;
            const color = getXmlAttr(fontMatch[1], 'ss:Color');
            if (color)
                fmt.textColor = color;
        }
        const bgMatch = body.match(/<Interior\b((?:"[^"]*"|'[^']*'|[^>"'])*)\/?>/i);
        if (bgMatch) {
            const bg = getXmlAttr(bgMatch[1], 'ss:Color');
            if (bg)
                fmt.bgColor = bg;
        }
        const nfMatch = body.match(/<NumberFormat\b((?:"[^"]*"|'[^']*'|[^>"'])*)\/?>/i);
        if (nfMatch) {
            const nf = (getXmlAttr(nfMatch[1], 'ss:Format') || '').toLowerCase();
            if (nf.includes('currency') || nf.includes('$'))
                fmt.numberFormat = 'currency';
            else if (nf.includes('percent') || nf.includes('%'))
                fmt.numberFormat = 'percent';
            else if (nf.includes('0.0') || nf.includes('#,##0'))
                fmt.numberFormat = 'number';
        }
        styleMap[id] = fmt;
    }
    const parsedSheets = [];
    const wsRegex = /<Worksheet\b((?:"[^"]*"|'[^']*'|[^>"'])*)>([\s\S]*?)<\/Worksheet>/gi;
    let wm;
    while ((wm = wsRegex.exec(xmlText)) !== null) {
        const sheetName = getXmlAttr(wm[1], 'ss:Name') ||
            getXmlAttr(wm[1], 'Name') ||
            `Sheet${parsedSheets.length + 1}`;
        const wsBody = wm[2];
        const data = {};
        const formats = {};
        let currentRow = 0;
        let maxRow = 1;
        let maxCol = 1;
        const rowRegex = /<Row\b((?:"[^"]*"|'[^']*'|[^>"'])*)>([\s\S]*?)<\/Row>/gi;
        let rm;
        while ((rm = rowRegex.exec(wsBody)) !== null) {
            const rowIdxAttr = getXmlAttr(rm[1], 'ss:Index') || getXmlAttr(rm[1], 'Index');
            currentRow = rowIdxAttr ? Math.max(1, parseInt(rowIdxAttr, 10) || currentRow + 1) : currentRow + 1;
            if (currentRow > maxRow)
                maxRow = currentRow;
            let currentCol = 0;
            const cellRegex = /<Cell\b((?:"[^"]*"|'[^']*'|[^>"'])*)(?:\/>|>([\s\S]*?)<\/Cell>)/gi;
            let cm;
            while ((cm = cellRegex.exec(rm[2])) !== null) {
                const cellAttrs = cm[1] || '';
                const cellBody = cm[2] || '';
                const colIdxAttr = getXmlAttr(cellAttrs, 'ss:Index') || getXmlAttr(cellAttrs, 'Index');
                currentCol = colIdxAttr ? Math.max(1, parseInt(colIdxAttr, 10) || currentCol + 1) : currentCol + 1;
                if (currentCol > maxCol)
                    maxCol = currentCol;
                const cellId = `${(0, formulaEngine_1.colIndexToLetter)(currentCol - 1)}${currentRow}`;
                const styleId = getXmlAttr(cellAttrs, 'ss:StyleID') || getXmlAttr(cellAttrs, 'StyleID');
                if (styleId && styleMap[styleId]) {
                    formats[cellId] = { ...styleMap[styleId] };
                }
                const formulaAttr = getXmlAttr(cellAttrs, 'ss:Formula') || getXmlAttr(cellAttrs, 'Formula');
                if (formulaAttr) {
                    data[cellId] = formulaAttr.startsWith('=') ? formulaAttr : `=${formulaAttr}`;
                    continue;
                }
                const dataMatch = cellBody.match(/<Data\b(?:"[^"]*"|'[^']*'|[^>"'])*>([\s\S]*?)<\/Data>/i);
                if (dataMatch) {
                    const val = unescapeXml(dataMatch[1]);
                    if (val !== '')
                        data[cellId] = val;
                }
            }
        }
        parsedSheets.push({
            name: sheetName,
            data,
            formats,
            rowCount: maxRow,
            colCount: maxCol,
        });
    }
    if (parsedSheets.length === 0) {
        return parseWorkbookXLSX(xmlText, 'excel-xml');
    }
    return {
        format: 'excel-xml',
        sheets: parsedSheets,
    };
}
// --- 8. Self-Written Pure-JS PDF 1.4 Generator (.pdf) ---
const DEVANAGARI_TRANSLIT = {
    0x0905: 'a', 0x0906: 'aa', 0x0907: 'i', 0x0908: 'ee', 0x0909: 'u', 0x090a: 'oo',
    0x090f: 'e', 0x0910: 'ai', 0x0913: 'o', 0x0914: 'au',
    0x0915: 'k', 0x0916: 'kh', 0x0917: 'g', 0x0918: 'gh', 0x091a: 'ch', 0x091b: 'chh',
    0x091c: 'j', 0x091d: 'jh', 0x091f: 't', 0x0920: 'th', 0x0921: 'd', 0x0922: 'dh', 0x0923: 'n',
    0x0924: 't', 0x0925: 'th', 0x0926: 'd', 0x0927: 'dh', 0x0928: 'n',
    0x092a: 'p', 0x092b: 'ph', 0x092c: 'b', 0x092d: 'bh', 0x092e: 'm',
    0x092f: 'y', 0x0930: 'r', 0x0932: 'l', 0x0935: 'v', 0x0936: 'sh', 0x0937: 'sh', 0x0938: 's', 0x0939: 'h',
    0x093e: 'a', 0x093f: 'i', 0x0940: 'i', 0x0941: 'u', 0x0942: 'oo', 0x0947: 'e', 0x0948: 'ai',
    0x094b: 'o', 0x094c: 'au', 0x094d: '', 0x0902: 'n', 0x0901: 'n',
    0x0966: '0', 0x0967: '1', 0x0968: '2', 0x0969: '3', 0x096a: '4',
    0x096b: '5', 0x096c: '6', 0x096d: '7', 0x096e: '8', 0x096f: '9',
};
function expandToWinAnsiPdfString(raw) {
    const pre = (raw || '')
        .normalize('NFC')
        .replace(/[\u200B-\u200D\uFEFF\u00AD\uFE0E\uFE0F]/g, '')
        .replace(/\u20B9/g, 'INR ')
        .replace(/\u20AC/g, 'EUR ')
        .replace(/\u00A3/g, 'GBP ')
        .replace(/\u00A5/g, 'JPY ')
        .replace(/\u2122/g, 'TM')
        .replace(/[\u2013\u2014]/g, '-')
        .replace(/[\u2018\u2019]/g, "'")
        .replace(/[\u201C\u201D]/g, '"')
        .replace(/\u2022/g, '*')
        .replace(/\u2026/g, '...')
        .replace(/\u{1F680}/gu, '[*]')
        .replace(/\u{1F4CA}/gu, '[Chart]');
    let out = '';
    for (const ch of pre) {
        const cp = ch.codePointAt(0);
        if (cp === undefined)
            continue;
        if ((cp >= 0x20 && cp <= 0x7e) || (cp >= 0xa0 && cp <= 0xff)) {
            out += ch;
        }
        else if (DEVANAGARI_TRANSLIT[cp] !== undefined) {
            out += DEVANAGARI_TRANSLIT[cp];
        }
        else if (cp > 0xff) {
            out += '?';
        }
    }
    return out;
}
function escapePdfLiteralText(expanded) {
    return expanded.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
}
function pdfNumber(n) {
    return Number.isInteger(n) ? String(n) : n.toFixed(2);
}
function stringToAsciiBytes(str) {
    const out = new Uint8Array(str.length);
    for (let i = 0; i < str.length; i++) {
        out[i] = str.charCodeAt(i) & 0xff;
    }
    return out;
}
function serializeWorkbookPDF(sheets, computedBySheetId = {}, options = {}) {
    const landscape = options.landscape ?? true;
    const includeHeaders = options.includeHeaders ?? true;
    const pageW = landscape ? 842 : 595;
    const pageH = landscape ? 595 : 842;
    const marginX = 28;
    const marginTop = 44;
    const marginBottom = 28;
    const headerBarH = 20;
    const rowH = 18;
    const rowNumColW = includeHeaders ? 34 : 0;
    const contentW = pageW - marginX * 2;
    const usableTopY = pageH - marginTop;
    const usableBottomY = marginBottom;
    const rowsPerPage = Math.max(1, Math.floor((usableTopY - usableBottomY - headerBarH) / rowH));
    const activeTarget = options.activeSheetId && sheets.length > 0
        ? sheets.find((s) => s.id === options.activeSheetId) || sheets[0]
        : sheets[0];
    const targetSheets = options.activeSheetOnly && sheets.length > 0 && activeTarget ? [activeTarget] : sheets;
    const pagePlans = [];
    targetSheets.forEach((sheet, sIdx) => {
        const bounds = getPopulatedBounds(sheet.data || {});
        const compMap = computedBySheetId[sheet.id] || {};
        const maxRow = Math.max(1, bounds.maxRow);
        const maxCol = Math.max(1, bounds.maxCol);
        const colWidthsAll = [];
        const sampleRows = Math.min(maxRow, 120);
        for (let c = 0; c < maxCol; c++) {
            let maxLen = Math.max(3, (0, formulaEngine_1.colIndexToLetter)(c).length);
            for (let r = 1; r <= sampleRows; r++) {
                const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                const raw = sheet.data?.[id] ?? '';
                const comp = compMap[id] ?? raw;
                const fmt = sheet.formats?.[id];
                const formatted = comp !== '' ? (0, formulaEngine_1.formatDisplayValue)(comp, fmt) : '';
                const expanded = expandToWinAnsiPdfString(formatted);
                if (expanded.length > maxLen)
                    maxLen = expanded.length;
            }
            colWidthsAll.push(Math.max(46, Math.min(150, Math.round(maxLen * 5.3 + 14))));
        }
        const colSlices = [];
        let curIndices = [];
        let curWidths = [];
        let curW = rowNumColW;
        for (let c = 0; c < maxCol; c++) {
            const w = Math.min(contentW - rowNumColW, colWidthsAll[c]);
            if (curIndices.length > 0 && curW + w > contentW) {
                colSlices.push({ indices: curIndices, widths: curWidths });
                curIndices = [c];
                curWidths = [w];
                curW = rowNumColW + w;
            }
            else {
                curIndices.push(c);
                curWidths.push(w);
                curW += w;
            }
        }
        if (curIndices.length > 0) {
            colSlices.push({ indices: curIndices, widths: curWidths });
        }
        for (let rStart = 1; rStart <= maxRow; rStart += rowsPerPage) {
            const rEnd = Math.min(maxRow, rStart + rowsPerPage - 1);
            for (const slice of colSlices) {
                pagePlans.push({
                    sheetName: sheet.name || `Sheet${sIdx + 1}`,
                    sheetIndex: sIdx,
                    rowStart: rStart,
                    rowEnd: rEnd,
                    colIndices: slice.indices,
                    colWidths: slice.widths,
                    compMap,
                    sheet,
                });
            }
        }
    });
    if (pagePlans.length === 0) {
        pagePlans.push({
            sheetName: 'Sheet1',
            sheetIndex: 0,
            rowStart: 1,
            rowEnd: 1,
            colIndices: [0],
            colWidths: [80],
            compMap: {},
            sheet: { id: 'sheet-1', name: 'Sheet1', data: {}, formats: {} },
        });
    }
    const totalPages = pagePlans.length;
    const docTitle = escapePdfLiteralText(expandToWinAnsiPdfString(options.title || 'rn-bahi Spreadsheet'));
    const exportStamp = escapePdfLiteralText(expandToWinAnsiPdfString(new Date().toISOString().slice(0, 10)));
    const objects = [];
    const pageObjIds = [];
    objects.push('');
    objects.push('');
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
    pagePlans.forEach((plan, pageIdx) => {
        const cmds = [];
        const safeSheetTitle = escapePdfLiteralText(expandToWinAnsiPdfString(plan.sheetName));
        cmds.push('0.08 0.11 0.20 rg');
        cmds.push(`BT /F2 10.5 Tf ${pdfNumber(marginX)} ${pdfNumber(pageH - 22)} Td (${docTitle}  -  ${safeSheetTitle}) Tj ET`);
        cmds.push('0.40 0.45 0.54 rg');
        const rightLabel = `Page ${pageIdx + 1} of ${totalPages}  (${exportStamp})`;
        const estRightW = rightLabel.length * 4.6;
        cmds.push(`BT /F1 8.5 Tf ${pdfNumber(pageW - marginX - estRightW)} ${pdfNumber(pageH - 22)} Td (${escapePdfLiteralText(rightLabel)}) Tj ET`);
        const totalTableW = rowNumColW + plan.colWidths.reduce((a, b) => a + b, 0);
        if (includeHeaders) {
            const hdrBottom = usableTopY - headerBarH;
            cmds.push('0.93 0.95 0.98 rg');
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(hdrBottom)} ${pdfNumber(totalTableW)} ${pdfNumber(headerBarH)} re f`);
            cmds.push('0.20 0.25 0.33 rg');
            cmds.push(`BT /F2 8.5 Tf ${pdfNumber(marginX + 12)} ${pdfNumber(hdrBottom + 6)} Td (#) Tj ET`);
            let curX = marginX + rowNumColW;
            for (let idx = 0; idx < plan.colIndices.length; idx++) {
                const colLetter = (0, formulaEngine_1.colIndexToLetter)(plan.colIndices[idx]);
                const cw = plan.colWidths[idx];
                const lx = curX + Math.max(4, cw / 2 - colLetter.length * 2.6);
                cmds.push(`BT /F2 8.5 Tf ${pdfNumber(lx)} ${pdfNumber(hdrBottom + 6)} Td (${colLetter}) Tj ET`);
                curX += cw;
            }
        }
        const tableTopY = includeHeaders ? usableTopY - headerBarH : usableTopY;
        for (let r = plan.rowStart; r <= plan.rowEnd; r++) {
            const rOffset = r - plan.rowStart;
            const cellBottomY = tableTopY - (rOffset + 1) * rowH;
            if (r % 2 === 0) {
                cmds.push('0.975 0.98 0.99 rg');
                cmds.push(`${pdfNumber(marginX)} ${pdfNumber(cellBottomY)} ${pdfNumber(totalTableW)} ${pdfNumber(rowH)} re f`);
            }
            if (includeHeaders) {
                cmds.push('0.95 0.96 0.98 rg');
                cmds.push(`${pdfNumber(marginX)} ${pdfNumber(cellBottomY)} ${pdfNumber(rowNumColW)} ${pdfNumber(rowH)} re f`);
                cmds.push('0.42 0.46 0.55 rg');
                const rStr = String(r);
                cmds.push(`BT /F1 8 Tf ${pdfNumber(marginX + Math.max(4, rowNumColW / 2 - rStr.length * 2.2))} ${pdfNumber(cellBottomY + 5.5)} Td (${rStr}) Tj ET`);
            }
            let curX = marginX + rowNumColW;
            for (let idx = 0; idx < plan.colIndices.length; idx++) {
                const c = plan.colIndices[idx];
                const cw = plan.colWidths[idx];
                const cellId = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                const raw = plan.sheet.data?.[cellId] ?? '';
                const comp = plan.compMap[cellId] ?? raw;
                const fmt = plan.sheet.formats?.[cellId];
                if (comp !== '') {
                    const formatted = (0, formulaEngine_1.formatDisplayValue)(comp, fmt);
                    const expanded = expandToWinAnsiPdfString(formatted);
                    const maxChars = Math.max(2, Math.floor((cw - 8) / 4.8));
                    const clipped = expanded.length > maxChars ? `${expanded.slice(0, Math.max(1, maxChars - 2))}..` : expanded;
                    const safeTxt = escapePdfLiteralText(clipped);
                    const fontRef = fmt?.bold ? '/F2' : '/F1';
                    const isNumeric = !fmt?.align && !isNaN(Number(comp.replace(/[$,%\s]/g, '')));
                    const align = fmt?.align || (isNumeric ? 'right' : 'left');
                    const textEstW = clipped.length * 4.6;
                    const tx = align === 'right'
                        ? Math.max(curX + 4, curX + cw - 5 - textEstW)
                        : align === 'center'
                            ? Math.max(curX + 4, curX + (cw - textEstW) / 2)
                            : curX + 5;
                    cmds.push('0.10 0.12 0.16 rg');
                    cmds.push(`BT ${fontRef} 8.5 Tf ${pdfNumber(tx)} ${pdfNumber(cellBottomY + 5.5)} Td (${safeTxt}) Tj ET`);
                }
                curX += cw;
            }
        }
        const numRowsOnPage = plan.rowEnd - plan.rowStart + 1;
        const totalTableH = (includeHeaders ? headerBarH : 0) + numRowsOnPage * rowH;
        const tableBottomY = usableTopY - totalTableH;
        cmds.push('0.80 0.84 0.89 RG');
        cmds.push('0.45 w');
        cmds.push(`${pdfNumber(marginX)} ${pdfNumber(tableBottomY)} ${pdfNumber(totalTableW)} ${pdfNumber(totalTableH)} re S`);
        if (includeHeaders) {
            const yHdr = usableTopY - headerBarH;
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(yHdr)} m ${pdfNumber(marginX + totalTableW)} ${pdfNumber(yHdr)} l S`);
        }
        for (let i = 1; i < numRowsOnPage; i++) {
            const yLine = tableTopY - i * rowH;
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(yLine)} m ${pdfNumber(marginX + totalTableW)} ${pdfNumber(yLine)} l S`);
        }
        let vx = marginX;
        if (includeHeaders) {
            vx += rowNumColW;
            cmds.push(`${pdfNumber(vx)} ${pdfNumber(tableBottomY)} m ${pdfNumber(vx)} ${pdfNumber(usableTopY)} l S`);
        }
        for (let idx = 0; idx < plan.colWidths.length - 1; idx++) {
            vx += plan.colWidths[idx];
            cmds.push(`${pdfNumber(vx)} ${pdfNumber(tableBottomY)} m ${pdfNumber(vx)} ${pdfNumber(usableTopY)} l S`);
        }
        const streamStr = cmds.join('\n');
        const contentObjNum = objects.length + 1;
        objects.push(`<< /Length ${streamStr.length} >>\nstream\n${streamStr}\nendstream`);
        const pageObjNum = objects.length + 1;
        pageObjIds.push(pageObjNum);
        objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentObjNum} 0 R >>`);
    });
    objects[0] = '<< /Type /Catalog /Pages 2 0 R >>';
    objects[1] = `<< /Type /Pages /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageObjIds.length} >>`;
    let pdf = '%PDF-1.4\n%\xE2\xE3\xCF\xD3\n';
    const offsets = [0];
    for (let i = 0; i < objects.length; i++) {
        offsets.push(pdf.length);
        pdf += `${i + 1} 0 obj\n${objects[i]}\nendobj\n`;
    }
    const xrefOffset = pdf.length;
    pdf += `xref\n0 ${objects.length + 1}\n`;
    pdf += '0000000000 65535 f \n';
    for (let i = 1; i < offsets.length; i++) {
        pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
    }
    pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;
    return stringToAsciiBytes(pdf);
}
// --- 9. Universal Auto-Detect Entrypoint ---
function detectAndParseSpreadsheet(rawText, hintFormat, options = {}) {
    const trimmed = rawText.replace(/^\uFEFF/, '').trim();
    if (!trimmed) {
        throw new Error('Import input is empty.');
    }
    const convertText = options.convertText ?? true;
    if (hintFormat === 'excel-xml' ||
        ((!hintFormat || hintFormat === 'xls') &&
            (trimmed.includes('<Workbook') || trimmed.includes('<Worksheet')))) {
        return parseWorkbookExcelXML(trimmed);
    }
    if (hintFormat === 'xlsx' || hintFormat === 'xls' || hintFormat === 'ods') {
        return parseWorkbookXLSX(trimmed, hintFormat);
    }
    if (hintFormat === 'html' || (!hintFormat && /<(?:html|table)[\s>]/i.test(trimmed))) {
        return parseWorkbookHTML(trimmed);
    }
    if (hintFormat === 'json' || (!hintFormat && (trimmed.startsWith('{') || trimmed.startsWith('[')))) {
        return parseWorkbookJSON(trimmed);
    }
    if (hintFormat === 'tsv' && !options.delimiter) {
        const parsedRows = parseDelimitedText(trimmed, '\t');
        const grid = aoaToCellGrid(parsedRows, { convertText });
        return {
            format: 'tsv',
            detectedDelimiter: '\t',
            sheets: [
                {
                    name: 'Imported Sheet',
                    data: grid.data,
                    formats: grid.formats,
                    rowCount: grid.rowCount,
                    colCount: grid.colCount,
                },
            ],
        };
    }
    const chosenDelim = options.delimiter && options.delimiter.length > 0
        ? options.delimiter
        : detectDelimiter(trimmed);
    const parsedRows = parseDelimitedText(trimmed, chosenDelim);
    const grid = aoaToCellGrid(parsedRows, { convertText });
    const resolvedFormat = hintFormat === 'txt'
        ? 'txt'
        : hintFormat === 'tsv' || chosenDelim === '\t'
            ? 'tsv'
            : 'csv';
    return {
        format: resolvedFormat,
        detectedDelimiter: chosenDelim,
        sheets: [
            {
                name: 'Imported Sheet',
                data: grid.data,
                formats: grid.formats,
                rowCount: grid.rowCount,
                colCount: grid.colCount,
            },
        ],
    };
}
function isDelimitedImportFormat(filenameOrFormat) {
    const lower = (filenameOrFormat || '').toLowerCase();
    return (lower === 'csv' ||
        lower === 'tsv' ||
        lower === 'txt' ||
        lower.endsWith('.csv') ||
        lower.endsWith('.tsv') ||
        lower.endsWith('.txt'));
}
function parseSpreadsheetInput(input, filenameOrHint, options = {}) {
    const lower = (filenameOrHint || '').toLowerCase();
    let hint;
    if (lower === 'xlsx' || lower.endsWith('.xlsx') || lower.endsWith('.xlsm') || lower.endsWith('.xlsb')) {
        hint = 'xlsx';
    }
    else if (lower === 'ods' || lower.endsWith('.ods')) {
        hint = 'ods';
    }
    else if (lower === 'xls' || lower.endsWith('.xls')) {
        hint = 'xls';
    }
    else if (lower === 'html' || lower.endsWith('.html') || lower.endsWith('.htm')) {
        hint = 'html';
    }
    else if (lower === 'csv' || lower.endsWith('.csv')) {
        hint = 'csv';
    }
    else if (lower === 'tsv' || lower.endsWith('.tsv')) {
        hint = 'tsv';
    }
    else if (lower === 'txt' || lower.endsWith('.txt')) {
        hint = 'txt';
    }
    else if (lower === 'json' || lower.endsWith('.json')) {
        hint = 'json';
    }
    else if (lower === 'excel-xml' || lower.endsWith('.xml')) {
        hint = 'excel-xml';
    }
    else if (lower === 'aoa') {
        hint = 'aoa';
    }
    if (typeof input === 'string') {
        return detectAndParseSpreadsheet(input, hint, options);
    }
    const bytes = toUint8Array(input);
    if (bytes.length === 0) {
        throw new Error('Selected file is empty.');
    }
    if (isBinarySpreadsheetBytes(bytes) || hint === 'xlsx' || hint === 'ods') {
        return parseWorkbookXLSX(bytes, hint === 'ods' ? 'ods' : hint === 'xls' ? 'xls' : 'xlsx');
    }
    const decoded = bytesToUtf8(bytes);
    return detectAndParseSpreadsheet(decoded, hint === 'xls' ? undefined : hint, options);
}
