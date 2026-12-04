import * as XLSX from '@e965/xlsx';
import { colIndexToLetter, parseCellId } from './formulaEngine';
// --- 1. Extent Measurement & UTF-8 / Conversion Helpers ---
export function getPopulatedBounds(data) {
    let maxRow = 1;
    let maxCol = 1;
    for (const [key, val] of Object.entries(data)) {
        if (val === undefined || val === null || val === '')
            continue;
        const parsed = parseCellId(key);
        if (!parsed)
            continue;
        if (parsed.row > maxRow)
            maxRow = parsed.row;
        if (parsed.colIndex + 1 > maxCol)
            maxCol = parsed.colIndex + 1;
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
    // ZIP archive (.xlsx, .xlsm, .xlsb, .ods) starts with PK\x03\x04
    if (bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
        return true;
    }
    // Legacy OLE2 Compound Document (.xls) starts with D0 CF 11 E0
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
        return true;
    }
    return false;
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
    // Percent like "42.5%" or "-10%"
    if (/^[+-]?\d[\d,]*(\.\d+)?%$/.test(trimmed)) {
        const cleaned = trimmed.slice(0, -1).replace(/,/g, '');
        const num = Number(cleaned);
        if (!isNaN(num) && isFinite(num)) {
            return {
                value: String(num / 100),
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
                format: { numberFormat: 'currency' },
            };
        }
    }
    // Thousand-separated numbers like "1,234.56" (avoid matching malformed strings)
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
    // Plain numbers (avoid stripping leading zeros on IDs like "00123")
    if (/^[+-]?(\d+|\d*\.\d+)$/.test(trimmed)) {
        if (!(trimmed.length > 1 && trimmed.startsWith('0') && !trimmed.startsWith('0.'))) {
            return { value: trimmed };
        }
    }
    return { value: raw };
}
// --- 2. Array-of-Arrays (AOA) & Record[] Interop (SheetJS / Standard Sheets Compatible) ---
/**
 * Converts a Bahi CellGrid into a 2D array (`string[][]`), directly compatible
 * with `XLSX.utils.aoa_to_sheet(...)`, CSV writers, and Google Sheets API `values`.
 */
export function sheetToAOA(data, computedValues = {}, options = {}) {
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
            const id = `${colIndexToLetter(c)}${r}`;
            const raw = data[id] ?? '';
            const val = options.includeFormulas ? raw : (computedValues[id] ?? raw);
            rowArr.push(val);
        }
        matrix.push(rowArr);
    }
    return matrix;
}
/**
 * Converts a 2D array into a sparse `CellGrid` (+ detected formats when `convertText` is enabled).
 */
export function aoaToCellGrid(rows, options = {}) {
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
            const str = String(raw);
            if (str === '')
                continue;
            const cellId = `${colIndexToLetter(startCol + cIdx)}${targetRow}`;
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
/**
 * Converts a grid to an array of keyed objects using Row 1 as column headers,
 * matching standard `XLSX.utils.sheet_to_json(ws)` output.
 */
export function cellGridToRecords(data, computedValues = {}, options = {}) {
    const aoa = sheetToAOA(data, computedValues, options);
    if (aoa.length <= 1)
        return [];
    const headers = aoa[0].map((h, idx) => (h && h.trim() ? h.trim() : colIndexToLetter(idx)));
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
/**
 * Converts an array of keyed objects into a sparse `CellGrid` with a header row.
 */
export function recordsToCellGrid(records, headers) {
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
// --- 3. Custom Built-In RFC 4180 CSV / TSV / TXT Engine (Zero external dependency) ---
function escapeDelimitedField(field, delimiter) {
    if (field.includes(delimiter) ||
        field.includes('"') ||
        field.includes('\n') ||
        field.includes('\r')) {
        return `"${field.replace(/"/g, '""')}"`;
    }
    return field;
}
export function serializeDelimited(data, computedValues = {}, options = {}) {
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
export function exportCSV(data, computedValues = {}, options = {}) {
    return serializeDelimited(data, computedValues, {
        ...options,
        delimiter: options.delimiter ?? ',',
    });
}
export function exportTSV(data, computedValues = {}, options = {}) {
    return serializeDelimited(data, computedValues, {
        ...options,
        delimiter: '\t',
    });
}
/**
 * Quote-aware delimiter detector across the first 15 non-empty lines.
 * Supports `,`, `\t`, `;`, and `|`.
 */
export function detectDelimiter(text) {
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
        // Reward high consistency across rows + multiple columns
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
/**
 * Custom fast RFC-4180 parser with BOM stripping, quoted multiline values,
 * `""` unescaping, and single- or multi-character custom delimiter support.
 */
export function parseDelimitedText(text, delimiter) {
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
            if (row.some((v) => v !== '')) {
                rows.push(row);
            }
            row = [];
            if (ch === '\r' && clean[i + 1] === '\n') {
                i++;
            }
            fieldStart = i + 1;
            continue;
        }
        atFieldStart = false;
    }
    // Flush final field & row
    const lastVal = fieldBuf + clean.slice(fieldStart);
    if (lastVal !== '' || row.length > 0) {
        row.push(lastVal);
        if (row.some((v) => v !== '')) {
            rows.push(row);
        }
    }
    return rows;
}
export function csvToCellGrid(csvText, options = {}) {
    const parsedRows = parseDelimitedText(csvText, options.delimiter);
    return aoaToCellGrid(parsedRows, {
        startRow: options.startRow,
        startCol: options.startCol,
        convertText: options.convertText,
    });
}
export function tsvToCellGrid(tsvText, options = {}) {
    const parsedRows = parseDelimitedText(tsvText, '\t');
    return aoaToCellGrid(parsedRows, {
        startRow: options.startRow,
        startCol: options.startCol,
        convertText: options.convertText,
    });
}
// --- 4. Self-Written HTML <table> Parser (.html / .htm) ---
function decodeHtmlEntities(str) {
    return str
        .replace(/&nbsp;/gi, ' ')
        .replace(/&amp;/gi, '&')
        .replace(/&lt;/gi, '<')
        .replace(/&gt;/gi, '>')
        .replace(/&quot;/gi, '"')
        .replace(/&#39;|&apos;/gi, "'")
        .replace(/&#(\d+);/g, (_, dec) => {
        const cp = parseInt(dec, 10);
        return !isNaN(cp) ? String.fromCodePoint(cp) : '';
    })
        .replace(/&#x([0-9a-f]+);/gi, (_, hex) => {
        const cp = parseInt(hex, 16);
        return !isNaN(cp) ? String.fromCodePoint(cp) : '';
    });
}
function stripHtmlTags(raw) {
    const withBreaks = raw.replace(/<br\s*\/?>/gi, '\n');
    const noTags = withBreaks.replace(/<[^>]+>/g, '');
    return decodeHtmlEntities(noTags)
        .replace(/[ \t\r\n]+/g, ' ')
        .trim();
}
export function parseWorkbookHTML(htmlText) {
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
                const cellId = `${colIndexToLetter(colIndex)}${rowIndex}`;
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
    // Graceful fallback if HTML has plain text without <table>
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
    const base = (name.replace(/[\\/?*[\]:]/g, '_').trim() || `Sheet${fallbackIndex}`).slice(0, 31);
    let candidate = base;
    let n = 2;
    while (used.has(candidate.toLowerCase())) {
        const suffix = ` (${n++})`;
        candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    }
    used.add(candidate.toLowerCase());
    return candidate;
}
/**
 * Exports workbook sheets (including live formulas and cached numeric/text values)
 * as a binary `.xlsx`, `.xls`, or `.ods` file (`Uint8Array`) via SheetJS (`@e965/xlsx`).
 */
export function serializeWorkbookXLSX(sheets, computedBySheetId = {}, options = {}) {
    const wb = XLSX.utils.book_new();
    const usedNames = new Set();
    sheets.forEach((sheet, idx) => {
        const bounds = getPopulatedBounds(sheet.data);
        const compMap = computedBySheetId[sheet.id] || {};
        const ws = {};
        let hasCell = false;
        for (let r = 1; r <= bounds.maxRow; r++) {
            for (let c = 0; c < bounds.maxCol; c++) {
                const cellId = `${colIndexToLetter(c)}${r}`;
                const raw = sheet.data[cellId] ?? '';
                const fmt = sheet.formats?.[cellId];
                if (!raw)
                    continue;
                hasCell = true;
                const addr = XLSX.utils.encode_cell({ r: r - 1, c });
                const numFmtZ = fmt?.numberFormat === 'currency'
                    ? '$#,##0.00'
                    : fmt?.numberFormat === 'percent'
                        ? '0.00%'
                        : undefined;
                if (raw.startsWith('=')) {
                    const comp = compMap[cellId] ?? '';
                    const numVal = Number(comp);
                    const isNum = comp !== '' && !isNaN(numVal) && isFinite(numVal);
                    const cellObj = {
                        f: raw.slice(1),
                        t: isNum ? 'n' : 's',
                        v: isNum ? numVal : comp,
                    };
                    if (numFmtZ)
                        cellObj.z = numFmtZ;
                    ws[addr] = cellObj;
                }
                else {
                    const numVal = Number(raw);
                    const isNum = raw.trim() !== '' && !isNaN(numVal) && isFinite(numVal);
                    const cellObj = isNum
                        ? { t: 'n', v: numVal }
                        : { t: 's', v: raw };
                    if (numFmtZ && isNum)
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
        const safeName = sanitizeExcelSheetName(sheet.name, usedNames, idx + 1);
        XLSX.utils.book_append_sheet(wb, ws, safeName);
    });
    const written = XLSX.write(wb, {
        type: 'array',
        bookType: options.bookType ?? 'xlsx',
    });
    return written instanceof Uint8Array ? written : new Uint8Array(written);
}
/**
 * Parses binary or base64 workbooks (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`)
 * into multi-sheet `ParsedSheetResult` via SheetJS (`@e965/xlsx`), preserving formulas.
 */
export function parseWorkbookXLSX(input, formatHint = 'xlsx') {
    const wb = typeof input === 'string'
        ? XLSX.read(input, {
            type: input.trim().startsWith('<') ? 'string' : 'base64',
            cellFormula: true,
            cellNF: true,
        })
        : XLSX.read(toUint8Array(input), {
            type: 'array',
            cellFormula: true,
            cellNF: true,
        });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
        throw new Error('No worksheets found in workbook file.');
    }
    const parsedSheets = wb.SheetNames.map((sheetName) => {
        const ws = wb.Sheets[sheetName];
        const data = {};
        const formats = {};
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
                    const bahiId = `${colIndexToLetter(c)}${r + 1}`;
                    if (cell.f) {
                        data[bahiId] = cell.f.startsWith('=') ? cell.f : `=${cell.f}`;
                    }
                    else if (cell.t === 'd') {
                        const val = cell.w || (cell.v instanceof Date ? cell.v.toISOString().slice(0, 10) : String(cell.v ?? ''));
                        if (val !== '')
                            data[bahiId] = val;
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
                    const nf = typeof cell.z === 'string' ? cell.z : '';
                    if (nf) {
                        if (nf.includes('%')) {
                            formats[bahiId] = { numberFormat: 'percent' };
                        }
                        else if (nf.includes('$') || /[£€₹¥]/.test(nf)) {
                            formats[bahiId] = { numberFormat: 'currency' };
                        }
                    }
                }
            }
        }
        return {
            name: sheetName,
            data,
            formats,
            rowCount: maxRow,
            colCount: maxCol,
        };
    });
    return {
        format: formatHint,
        sheets: parsedSheets,
    };
}
// --- 6. Lossless Multi-Sheet JSON Workbook Serialization & Parsing ---
export function serializeWorkbookJSON(sheets, activeSheetId, pretty = true) {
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
        // Support newline-delimited JSON objects (NDJSON)
        const lines = raw
            .split(/\r?\n/)
            .map((l) => l.trim())
            .filter(Boolean);
        if (lines.length > 1) {
            const items = lines.map((line) => JSON.parse(line));
            return items;
        }
        throw err;
    }
}
export function parseWorkbookJSON(input) {
    const parsed = typeof input === 'string' ? tryParseJsonOrNdjson(input) : input;
    // Format A: WorkbookExportData ({ sheets: SheetData[] })
    if (parsed && typeof parsed === 'object' && Array.isArray(parsed.sheets)) {
        const wb = parsed;
        const normalized = wb.sheets
            .filter((s) => s && typeof s === 'object')
            .map((s, idx) => {
            const data = {};
            if (s.data && typeof s.data === 'object') {
                for (const [k, v] of Object.entries(s.data)) {
                    if (v !== null && v !== undefined && String(v) !== '') {
                        data[k.toUpperCase()] = String(v);
                    }
                }
            }
            const bounds = getPopulatedBounds(data);
            const formats = s.formats && typeof s.formats === 'object' ? { ...s.formats } : {};
            return {
                name: typeof s.name === 'string' && s.name.trim() ? s.name.trim() : `Sheet${idx + 1}`,
                data,
                formats,
                rowCount: Math.max(s.rowCount || 50, bounds.maxRow),
                colCount: Math.max(s.colCount || 26, bounds.maxCol),
                tabColor: typeof s.tabColor === 'string' ? s.tabColor : undefined,
            };
        });
        if (normalized.length > 0) {
            const activeMatch = wb.sheets.find((s) => s.id === wb.activeSheetId);
            return {
                format: 'json',
                sheets: normalized,
                activeSheetName: activeMatch?.name,
            };
        }
    }
    // Format B: Multi-sheet map ({ Sheet1: CellGrid | any[][], Sheet2: ... }) or single CellGrid ({ A1: '10' })
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        const entries = Object.entries(parsed);
        const looksLikeCellGrid = entries.some(([k]) => parseCellId(k) !== null);
        if (looksLikeCellGrid || entries.length === 0) {
            const data = {};
            for (const [k, v] of entries) {
                if (parseCellId(k) && v !== null && v !== undefined && String(v) !== '') {
                    data[k.toUpperCase()] = String(v);
                }
            }
            const bounds = getPopulatedBounds(data);
            return {
                format: 'json',
                sheets: [
                    {
                        name: 'Imported Sheet',
                        data,
                        formats: {},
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
    // Format C: 2D array (AOA) or Array of Records ([{ Name: 'A', Cost: 10 }])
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
    return str
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&');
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
function sanitizeXmlSheetName(name) {
    const cleaned = name.replace(/[\\/?*[\]:]/g, '_').trim();
    return (cleaned || 'Sheet').slice(0, 31);
}
/**
 * Exports all workbook sheets, formulas, computed values, and core styling
 * as Excel SpreadsheetML 2003 XML (opens cleanly in Microsoft Excel, LibreOffice, and Google Sheets).
 */
export function serializeWorkbookExcelXML(sheets, computedBySheetId = {}) {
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
                    : '';
            styleDefs.push(`  <Style ss:ID="${id}">${alignTag}${fontTag}${bgTag}${numFmtTag}</Style>`);
        }
    }
    const worksheetXmls = [];
    for (const sheet of sheets) {
        const bounds = getPopulatedBounds(sheet.data);
        const compMap = computedBySheetId[sheet.id] || {};
        const rowsXml = [];
        for (let r = 1; r <= bounds.maxRow; r++) {
            const cellsXml = [];
            for (let c = 0; c < bounds.maxCol; c++) {
                const cellId = `${colIndexToLetter(c)}${r}`;
                const raw = sheet.data[cellId] ?? '';
                const fmt = sheet.formats?.[cellId];
                if (!raw && !fmt)
                    continue;
                const sKey = formatKey(fmt);
                const sId = sKey ? styleIdMap.get(sKey) : undefined;
                const styleAttr = sId ? ` ss:StyleID="${sId}"` : '';
                const idxAttr = ` ss:Index="${c + 1}"`;
                if (raw.startsWith('=')) {
                    const comp = compMap[cellId] ?? '';
                    const numVal = Number(comp);
                    const isNum = comp !== '' && !isNaN(numVal) && isFinite(numVal);
                    const dataType = isNum ? 'Number' : 'String';
                    cellsXml.push(`    <Cell${idxAttr}${styleAttr} ss:Formula="${escapeXml(raw)}"><Data ss:Type="${dataType}">${escapeXml(comp)}</Data></Cell>`);
                }
                else if (raw !== '') {
                    const numVal = Number(raw);
                    const isNum = !isNaN(numVal) && isFinite(numVal) && raw.trim() !== '';
                    const dataType = isNum ? 'Number' : 'String';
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
        worksheetXmls.push(` <Worksheet ss:Name="${escapeXml(sanitizeXmlSheetName(sheet.name))}">\n  <Table>\n${rowsXml.join('\n')}\n  </Table>\n </Worksheet>`);
    }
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
    const m = attrs.match(new RegExp(`(?:^|\\s)${escapedName}=["']([^"']*)["']`, 'i'));
    return m ? unescapeXml(m[1]) : undefined;
}
/**
 * Parses Excel SpreadsheetML XML (`.xml` / `.xls`) back into multi-sheet `ParsedSheetResult`.
 */
export function parseWorkbookExcelXML(xmlText) {
    const styleMap = {};
    const styleRegex = /<Style\b([^>]*)>([\s\S]*?)<\/Style>/gi;
    let sm;
    while ((sm = styleRegex.exec(xmlText)) !== null) {
        const id = getXmlAttr(sm[1], 'ss:ID') || getXmlAttr(sm[1], 'ID');
        if (!id)
            continue;
        const body = sm[2];
        const fmt = {};
        const alignMatch = body.match(/<Alignment\b([^>]*)\/?>/i);
        if (alignMatch) {
            const h = (getXmlAttr(alignMatch[1], 'ss:Horizontal') || '').toLowerCase();
            if (h === 'center' || h === 'right' || h === 'left')
                fmt.align = h;
        }
        const fontMatch = body.match(/<Font\b([^>]*)\/?>/i);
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
        const bgMatch = body.match(/<Interior\b([^>]*)\/?>/i);
        if (bgMatch) {
            const bg = getXmlAttr(bgMatch[1], 'ss:Color');
            if (bg)
                fmt.bgColor = bg;
        }
        const nfMatch = body.match(/<NumberFormat\b([^>]*)\/?>/i);
        if (nfMatch) {
            const nf = (getXmlAttr(nfMatch[1], 'ss:Format') || '').toLowerCase();
            if (nf.includes('currency') || nf.includes('$'))
                fmt.numberFormat = 'currency';
            else if (nf.includes('percent') || nf.includes('%'))
                fmt.numberFormat = 'percent';
        }
        styleMap[id] = fmt;
    }
    const parsedSheets = [];
    const wsRegex = /<Worksheet\b([^>]*)>([\s\S]*?)<\/Worksheet>/gi;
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
        const rowRegex = /<Row\b([^>]*)>([\s\S]*?)<\/Row>/gi;
        let rm;
        while ((rm = rowRegex.exec(wsBody)) !== null) {
            const rowIdxAttr = getXmlAttr(rm[1], 'ss:Index') || getXmlAttr(rm[1], 'Index');
            currentRow = rowIdxAttr ? Math.max(1, parseInt(rowIdxAttr, 10) || currentRow + 1) : currentRow + 1;
            if (currentRow > maxRow)
                maxRow = currentRow;
            let currentCol = 0;
            const cellRegex = /<Cell\b([^>]*?)(?:\/>|>([\s\S]*?)<\/Cell>)/gi;
            let cm;
            while ((cm = cellRegex.exec(rm[2])) !== null) {
                const cellAttrs = cm[1] || '';
                const cellBody = cm[2] || '';
                const colIdxAttr = getXmlAttr(cellAttrs, 'ss:Index') || getXmlAttr(cellAttrs, 'Index');
                currentCol = colIdxAttr ? Math.max(1, parseInt(colIdxAttr, 10) || currentCol + 1) : currentCol + 1;
                if (currentCol > maxCol)
                    maxCol = currentCol;
                const cellId = `${colIndexToLetter(currentCol - 1)}${currentRow}`;
                const styleId = getXmlAttr(cellAttrs, 'ss:StyleID') || getXmlAttr(cellAttrs, 'StyleID');
                if (styleId && styleMap[styleId]) {
                    formats[cellId] = { ...styleMap[styleId] };
                }
                const formulaAttr = getXmlAttr(cellAttrs, 'ss:Formula') || getXmlAttr(cellAttrs, 'Formula');
                if (formulaAttr) {
                    data[cellId] = formulaAttr.startsWith('=') ? formulaAttr : `=${formulaAttr}`;
                    continue;
                }
                const dataMatch = cellBody.match(/<Data\b[^>]*>([\s\S]*?)<\/Data>/i);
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
function sanitizePdfText(raw) {
    const mapped = raw
        .replace(/\u20B9/g, 'INR ')
        .replace(/\u20AC/g, 'EUR ')
        .replace(/\u00A3/g, 'GBP ')
        .replace(/\u00A5/g, 'JPY ')
        .replace(/[\u2013\u2014]/g, '-')
        .replace(/[\u2018\u2019]/g, "'")
        .replace(/[\u201C\u201D]/g, '"')
        .replace(/\u2022/g, '*')
        .replace(/\u2026/g, '...')
        .replace(/[^\x20-\x7E]/g, ' ');
    return mapped.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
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
/**
 * Generates a valid multi-page PDF 1.4 binary (`Uint8Array`) of the spreadsheet workbook
 * without any native dependencies — ready for instant browser download or mobile sharing.
 */
export function serializeWorkbookPDF(sheets, computedBySheetId = {}, options = {}) {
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
    const targetSheets = options.activeSheetOnly && sheets.length > 0 ? [sheets[0]] : sheets;
    const pagePlans = [];
    targetSheets.forEach((sheet, sIdx) => {
        const bounds = getPopulatedBounds(sheet.data);
        const compMap = computedBySheetId[sheet.id] || {};
        const maxRow = Math.max(1, bounds.maxRow);
        const maxCol = Math.max(1, bounds.maxCol);
        // Measure column widths cleanly from header + sampled cells
        const colWidthsAll = [];
        const sampleRows = Math.min(maxRow, 120);
        for (let c = 0; c < maxCol; c++) {
            let maxLen = Math.max(3, colIndexToLetter(c).length);
            for (let r = 1; r <= sampleRows; r++) {
                const id = `${colIndexToLetter(c)}${r}`;
                const txt = compMap[id] ?? sheet.data[id] ?? '';
                if (txt.length > maxLen)
                    maxLen = txt.length;
            }
            colWidthsAll.push(Math.max(46, Math.min(150, Math.round(maxLen * 5.3 + 14))));
        }
        // Group columns into horizontal slices fitting within contentW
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
    const docTitle = sanitizePdfText(options.title || 'rn-bahi Spreadsheet');
    const exportStamp = sanitizePdfText(new Date().toISOString().slice(0, 10));
    // Build PDF object streams:
    // 1: Catalog, 2: Pages, 3: Helvetica (/F1), 4: Helvetica-Bold (/F2),
    // then for each page i: content stream object + Page object
    const objects = [];
    const pageObjIds = [];
    // Placeholder slots 0..3 -> object numbers 1..4
    objects.push(''); // 1: Catalog
    objects.push(''); // 2: Pages
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'); // 3
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>'); // 4
    pagePlans.forEach((plan, pageIdx) => {
        const cmds = [];
        // Page title & metadata header
        cmds.push('0.08 0.11 0.20 rg');
        cmds.push(`BT /F2 10.5 Tf ${pdfNumber(marginX)} ${pdfNumber(pageH - 22)} Td (${docTitle}  -  ${sanitizePdfText(plan.sheetName)}) Tj ET`);
        cmds.push('0.40 0.45 0.54 rg');
        const rightLabel = `Page ${pageIdx + 1} of ${totalPages}  (${exportStamp})`;
        const estRightW = rightLabel.length * 4.6;
        cmds.push(`BT /F1 8.5 Tf ${pdfNumber(pageW - marginX - estRightW)} ${pdfNumber(pageH - 22)} Td (${sanitizePdfText(rightLabel)}) Tj ET`);
        const totalTableW = rowNumColW + plan.colWidths.reduce((a, b) => a + b, 0);
        // Column Header Row background
        if (includeHeaders) {
            const hdrBottom = usableTopY - headerBarH;
            cmds.push('0.93 0.95 0.98 rg');
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(hdrBottom)} ${pdfNumber(totalTableW)} ${pdfNumber(headerBarH)} re f`);
            // Header text labels
            cmds.push('0.20 0.25 0.33 rg');
            cmds.push(`BT /F2 8.5 Tf ${pdfNumber(marginX + 12)} ${pdfNumber(hdrBottom + 6)} Td (#) Tj ET`);
            let curX = marginX + rowNumColW;
            for (let idx = 0; idx < plan.colIndices.length; idx++) {
                const colLetter = colIndexToLetter(plan.colIndices[idx]);
                const cw = plan.colWidths[idx];
                const lx = curX + Math.max(4, cw / 2 - colLetter.length * 2.6);
                cmds.push(`BT /F2 8.5 Tf ${pdfNumber(lx)} ${pdfNumber(hdrBottom + 6)} Td (${colLetter}) Tj ET`);
                curX += cw;
            }
        }
        // Data Rows
        const tableTopY = includeHeaders ? usableTopY - headerBarH : usableTopY;
        for (let r = plan.rowStart; r <= plan.rowEnd; r++) {
            const rOffset = r - plan.rowStart;
            const cellBottomY = tableTopY - (rOffset + 1) * rowH;
            // Subtle zebra row tint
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
                const cellId = `${colIndexToLetter(c)}${r}`;
                const raw = plan.sheet.data[cellId] ?? '';
                const comp = plan.compMap[cellId] ?? raw;
                const fmt = plan.sheet.formats?.[cellId];
                if (comp !== '') {
                    const maxChars = Math.max(2, Math.floor((cw - 8) / 4.8));
                    const clipped = comp.length > maxChars ? `${comp.slice(0, Math.max(1, maxChars - 2))}..` : comp;
                    const safeTxt = sanitizePdfText(clipped);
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
        // Crisp Gridlines
        const numRowsOnPage = plan.rowEnd - plan.rowStart + 1;
        const totalTableH = (includeHeaders ? headerBarH : 0) + numRowsOnPage * rowH;
        const tableBottomY = usableTopY - totalTableH;
        cmds.push('0.80 0.84 0.89 RG');
        cmds.push('0.45 w');
        // Outer border
        cmds.push(`${pdfNumber(marginX)} ${pdfNumber(tableBottomY)} ${pdfNumber(totalTableW)} ${pdfNumber(totalTableH)} re S`);
        // Horizontal lines
        if (includeHeaders) {
            const yHdr = usableTopY - headerBarH;
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(yHdr)} m ${pdfNumber(marginX + totalTableW)} ${pdfNumber(yHdr)} l S`);
        }
        for (let i = 1; i < numRowsOnPage; i++) {
            const yLine = tableTopY - i * rowH;
            cmds.push(`${pdfNumber(marginX)} ${pdfNumber(yLine)} m ${pdfNumber(marginX + totalTableW)} ${pdfNumber(yLine)} l S`);
        }
        // Vertical lines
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
    // Assemble PDF + exact byte-offset xref table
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
// --- 9. Universal Auto-Detect Entrypoint (Text + Binary .xlsx/.xls/.ods/.csv/.tsv/.txt/.json/.xml/.html) ---
export function detectAndParseSpreadsheet(rawText, hintFormat, options = {}) {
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
/**
 * Inspects a file extension/MIME type to tell UI whether it is a delimited text format
 * (which displays Google Sheets Separator Type & Convert Text controls).
 */
export function isDelimitedImportFormat(filenameOrFormat) {
    const lower = (filenameOrFormat || '').toLowerCase();
    return (lower === 'csv' ||
        lower === 'tsv' ||
        lower === 'txt' ||
        lower.endsWith('.csv') ||
        lower.endsWith('.tsv') ||
        lower.endsWith('.txt'));
}
/**
 * Accepts either raw text (`string`) or binary bytes (`ArrayBuffer | Uint8Array`)
 * along with an optional filename or format hint (`.xlsx`, `.xls`, `.ods`, `.csv`, `.tsv`, `.txt`, `.json`, `.xml`, `.html`)
 * and routes to SheetJS (`@e965/xlsx`), JSON, XML, HTML, or built-in RFC-4180 delimited parsers automatically.
 */
export function parseSpreadsheetInput(input, filenameOrHint, options = {}) {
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
    // Note: `.xls` files can be either binary OLE2 OR SpreadsheetML XML/HTML text.
    const decoded = bytesToUtf8(bytes);
    return detectAndParseSpreadsheet(decoded, hint === 'xls' ? undefined : hint, options);
}
