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
exports.BahiSpreadsheet = void 0;
const jsx_runtime_1 = require("react/jsx-runtime");
const react_1 = __importStar(require("react"));
const react_native_1 = require("react-native");
const constants_1 = require("./constants");
const formulaEngine_1 = require("./formulaEngine");
const gridOperations_1 = require("./gridOperations");
const interop_1 = require("./interop");
const storage_1 = require("./storage");
const icons_1 = require("./icons");
function findOffsetIndex(offsets, pos) {
    const n = offsets.length - 1;
    if (n <= 0)
        return 0;
    if (pos <= offsets[0])
        return 0;
    if (pos >= offsets[n])
        return n - 1;
    let lo = 0;
    let hi = n - 1;
    while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        if (offsets[mid + 1] <= pos) {
            lo = mid + 1;
        }
        else if (offsets[mid] > pos) {
            hi = mid - 1;
        }
        else {
            return mid;
        }
    }
    return Math.max(0, Math.min(n - 1, lo));
}
function computeVisibleOffsetWindow(offsets, scrollPos, viewSpan, totalCount, overscan) {
    if (totalCount <= 0)
        return { start: 0, end: 0 };
    const first = findOffsetIndex(offsets, Math.max(0, scrollPos));
    const last = findOffsetIndex(offsets, Math.max(0, scrollPos + Math.max(40, viewSpan)));
    return {
        start: Math.max(0, first - overscan),
        end: Math.min(totalCount - 1, last + overscan),
    };
}
function renderCellEdgeBars(top, bottom, left, right, thickness, color, zIndex) {
    if (!top && !bottom && !left && !right)
        return null;
    return ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [top && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: { position: 'absolute', top: 0, left: 0, right: -1, height: thickness, backgroundColor: color, zIndex } })), bottom && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: { position: 'absolute', bottom: -1, left: 0, right: -1, height: thickness, backgroundColor: color, zIndex } })), left && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: { position: 'absolute', left: 0, top: 0, bottom: -1, width: thickness, backgroundColor: color, zIndex } })), right && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: { position: 'absolute', right: -1, top: 0, bottom: -1, width: thickness, backgroundColor: color, zIndex } }))] }));
}
// Bitmask flags for range border edges (avoids allocating objects per cell)
const EDGE_TOP = 1;
const EDGE_BOTTOM = 2;
const EDGE_LEFT = 4;
const EDGE_RIGHT = 8;
const OVERSCAN_COLS = 3;
const OVERSCAN_ROWS = 14;
function getSelectionBounds(startId, endId) {
    const s = (0, formulaEngine_1.parseCellId)(startId);
    if (!s)
        return null;
    const e = endId ? (0, formulaEngine_1.parseCellId)(endId) : s;
    if (!e)
        return { minCol: s.colIndex, maxCol: s.colIndex, minRow: s.row, maxRow: s.row };
    return {
        minCol: Math.min(s.colIndex, e.colIndex),
        maxCol: Math.max(s.colIndex, e.colIndex),
        minRow: Math.min(s.row, e.row),
        maxRow: Math.max(s.row, e.row),
    };
}
function getSelectedCellIds(startId, endId) {
    const bounds = getSelectionBounds(startId, endId);
    if (!bounds)
        return [startId];
    const total = (bounds.maxCol - bounds.minCol + 1) * (bounds.maxRow - bounds.minRow + 1);
    if (total > 10000)
        return [startId];
    const ids = [];
    for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
        const col = (0, formulaEngine_1.colIndexToLetter)(c);
        for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
            ids.push(`${col}${r}`);
        }
    }
    return ids;
}
function formatSelectionLabel(startId, endId) {
    if (!endId || endId === startId)
        return startId;
    const bounds = getSelectionBounds(startId, endId);
    if (!bounds)
        return startId;
    const tl = `${(0, formulaEngine_1.colIndexToLetter)(bounds.minCol)}${bounds.minRow}`;
    const br = `${(0, formulaEngine_1.colIndexToLetter)(bounds.maxCol)}${bounds.maxRow}`;
    return tl === br ? tl : `${tl}:${br}`;
}
/** Parse a range label like 'B2:B50', '$A$1:$A$10' or 'Sheet1!A1:B2' into bounds. */
function parseRangeLabel(label) {
    if (!label)
        return null;
    const clean = label.includes('!') ? label.slice(label.lastIndexOf('!') + 1) : label;
    const parts = clean.split(':');
    const a = (0, formulaEngine_1.parseCellId)(parts[0]?.trim() || '');
    if (!a)
        return null;
    const b = parts[1] ? (0, formulaEngine_1.parseCellId)(parts[1].trim()) : a;
    if (!b)
        return null;
    return {
        minCol: Math.min(a.colIndex, b.colIndex),
        maxCol: Math.max(a.colIndex, b.colIndex),
        minRow: Math.min(a.row, b.row),
        maxRow: Math.max(a.row, b.row),
    };
}
function isCellInBounds(cellId, bounds) {
    if (!bounds)
        return false;
    const p = (0, formulaEngine_1.parseCellId)(cellId);
    if (!p)
        return false;
    return (p.colIndex >= bounds.minCol &&
        p.colIndex <= bounds.maxCol &&
        p.row >= bounds.minRow &&
        p.row <= bounds.maxRow);
}
function formatBoundsLabel(b) {
    const tl = `${(0, formulaEngine_1.colIndexToLetter)(b.minCol)}${b.minRow}`;
    const br = `${(0, formulaEngine_1.colIndexToLetter)(b.maxCol)}${b.maxRow}`;
    return tl === br ? tl : `${tl}:${br}`;
}
/** Insert: indexes >= at move down/right; a range containing the insert point expands. */
function shiftBoundsForInsert(b, axis, at, count) {
    if (axis === 'row') {
        return {
            ...b,
            minRow: b.minRow >= at ? b.minRow + count : b.minRow,
            maxRow: b.maxRow >= at ? b.maxRow + count : b.maxRow,
        };
    }
    return {
        ...b,
        minCol: b.minCol >= at ? b.minCol + count : b.minCol,
        maxCol: b.maxCol >= at ? b.maxCol + count : b.maxCol,
    };
}
/** Delete [at, at+count): indexes after shift back; range fully inside deletion -> null. */
function shiftBoundsForDelete(b, axis, at, count) {
    const mapMin = (v) => (v < at ? v : v >= at + count ? v - count : at);
    const mapMax = (v) => (v < at ? v : v >= at + count ? v - count : at - 1);
    if (axis === 'row') {
        const minRow = mapMin(b.minRow);
        const maxRow = mapMax(b.maxRow);
        return maxRow < minRow ? null : { ...b, minRow, maxRow };
    }
    const minCol = mapMin(b.minCol);
    const maxCol = mapMax(b.maxCol);
    return maxCol < minCol ? null : { ...b, minCol, maxCol };
}
function shiftRangeLabelForInsert(label, axis, at, count) {
    const b = parseRangeLabel(label);
    return b ? formatBoundsLabel(shiftBoundsForInsert(b, axis, at, count)) : label;
}
function shiftRangeLabelForDelete(label, axis, at, count) {
    const b = parseRangeLabel(label);
    if (!b)
        return label;
    const nb = shiftBoundsForDelete(b, axis, at, count);
    return nb ? formatBoundsLabel(nb) : null;
}
/** Map one index through a block move, mirroring moveRowsInGrid/moveColsInGrid semantics. */
function mapIndexForMove(idx, start, count, dest, minIdx, total) {
    const avail = Math.max(1, total + minIdx - start);
    const safeCount = Math.max(1, Math.min(avail, total, Math.floor(count) || 1));
    const maxStart = Math.max(minIdx, minIdx + total - safeCount);
    const clampedDest = Math.max(minIdx, Math.min(maxStart, dest));
    const end = start + safeCount - 1;
    if (clampedDest === start)
        return idx;
    if (idx >= start && idx <= end)
        return clampedDest + (idx - start);
    if (clampedDest < start) {
        if (idx >= clampedDest && idx < start)
            return idx + safeCount;
    }
    else {
        const shiftEnd = clampedDest + safeCount - 1;
        if (idx > end && idx <= shiftEnd)
            return idx - safeCount;
    }
    return idx;
}
function shiftSheetMetaInsert(sheet, axis, at, count) {
    // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
    const out = {};
    if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
        out.conditionalFormats = sheet.conditionalFormats.map((r) => ({
            ...r,
            range: shiftRangeLabelForInsert(r.range, axis, at, count),
        }));
    }
    if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
        const next = {};
        for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
            const p = (0, formulaEngine_1.parseCellId)(cellId);
            if (!p) {
                next[cellId] = v;
                continue;
            }
            next[axis === 'row' ? `${p.col}${p.row >= at ? p.row + count : p.row}` : `${(0, formulaEngine_1.colIndexToLetter)(p.colIndex >= at ? p.colIndex + count : p.colIndex)}${p.row}`] = v;
        }
        out.dataValidations = next;
    }
    if (axis === 'col' && sheet.filterState && sheet.filterState.colIndex >= at) {
        out.filterState = { ...sheet.filterState, colIndex: sheet.filterState.colIndex + count };
    }
    return out;
}
function shiftSheetMetaDelete(sheet, axis, at, count) {
    // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
    const out = {};
    if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
        out.conditionalFormats = sheet.conditionalFormats
            .map((r) => {
            const nr = shiftRangeLabelForDelete(r.range, axis, at, count);
            return nr ? { ...r, range: nr } : null;
        })
            .filter(Boolean);
    }
    if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
        const next = {};
        for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
            const p = (0, formulaEngine_1.parseCellId)(cellId);
            if (!p) {
                next[cellId] = v;
                continue;
            }
            if (axis === 'row') {
                if (p.row >= at && p.row < at + count)
                    continue;
                next[`${p.col}${p.row >= at + count ? p.row - count : p.row}`] = v;
            }
            else {
                if (p.colIndex >= at && p.colIndex < at + count)
                    continue;
                next[`${(0, formulaEngine_1.colIndexToLetter)(p.colIndex >= at + count ? p.colIndex - count : p.colIndex)}${p.row}`] = v;
            }
        }
        out.dataValidations = next;
    }
    if (axis === 'col' && sheet.filterState) {
        const fc = sheet.filterState.colIndex;
        if (fc >= at && fc < at + count)
            out.filterState = null;
        else if (fc >= at + count)
            out.filterState = { ...sheet.filterState, colIndex: fc - count };
    }
    return out;
}
function shiftSheetMetaMove(sheet, axis, start, count, dest, total) {
    const minIdx = axis === 'row' ? 1 : 0;
    const avail = Math.max(1, total + minIdx - start);
    const safeCount = Math.max(1, Math.min(avail, total, Math.floor(count) || 1));
    const blockEnd = start + safeCount - 1;
    const out = {};
    const remapBounds = (b) => {
        const lo = axis === 'row' ? b.minRow : b.minCol;
        const hi = axis === 'row' ? b.maxRow : b.maxCol;
        const loIn = lo >= start && lo <= blockEnd;
        const hiIn = hi >= start && hi <= blockEnd;
        if (loIn !== hiIn)
            return null; // partially moved: drop merge/rule rather than distort it
        const nLo = mapIndexForMove(lo, start, count, dest, minIdx, total);
        const nHi = mapIndexForMove(hi, start, count, dest, minIdx, total);
        const nMin = Math.min(nLo, nHi);
        const nMax = Math.max(nLo, nHi);
        return axis === 'row' ? { ...b, minRow: nMin, maxRow: nMax } : { ...b, minCol: nMin, maxCol: nMax };
    };
    // Note: mergedCells are adjusted separately via adjustMergedCellsFor* in gridOperations.
    if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
        out.conditionalFormats = sheet.conditionalFormats
            .map((r) => {
            const b = parseRangeLabel(r.range);
            if (!b)
                return r;
            const nb = remapBounds(b);
            return nb ? { ...r, range: formatBoundsLabel(nb) } : null;
        })
            .filter(Boolean);
    }
    if (sheet.dataValidations && Object.keys(sheet.dataValidations).length > 0) {
        const next = {};
        for (const [cellId, v] of Object.entries(sheet.dataValidations)) {
            const p = (0, formulaEngine_1.parseCellId)(cellId);
            if (!p) {
                next[cellId] = v;
                continue;
            }
            if (axis === 'row') {
                next[`${p.col}${mapIndexForMove(p.row, start, count, dest, 1, total)}`] = v;
            }
            else {
                next[`${(0, formulaEngine_1.colIndexToLetter)(mapIndexForMove(p.colIndex, start, count, dest, 0, total))}${p.row}`] = v;
            }
        }
        out.dataValidations = next;
    }
    if (axis === 'col' && sheet.filterState) {
        out.filterState = {
            ...sheet.filterState,
            colIndex: mapIndexForMove(sheet.filterState.colIndex, start, count, dest, 0, total),
        };
    }
    return out;
}
/** Shift a defined-name reference if it points at `sheetName` (or is unqualified). */
function shiftNamedRangeRef(ref, sheetName, transform) {
    const bang = ref.lastIndexOf('!');
    const prefix = bang >= 0 ? ref.slice(0, bang + 1) : '';
    if (bang >= 0 && sheetName) {
        const sheetPart = ref.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
        if (sheetPart.toLowerCase() !== sheetName.toLowerCase())
            return ref;
    }
    const b = parseRangeLabel(ref);
    if (!b)
        return ref;
    const nb = transform(b);
    return nb ? prefix + formatBoundsLabel(nb) : '#REF!';
}
/** Returns an error message when `value` breaks the validation rule, or null when valid. Empty is always valid. */
function getCellValidationError(validation, value) {
    if (!validation)
        return null;
    const v = (value ?? '').trim();
    if (v === '')
        return null;
    if (validation.type === 'list') {
        const opts = validation.options || [];
        if (opts.length > 0 && !opts.some((o) => o.trim().toLowerCase() === v.toLowerCase())) {
            return validation.message || `Pick one of: ${opts.join(', ')}`;
        }
        return null;
    }
    if (validation.type === 'checkbox') {
        return /^(true|false|✓|✔|yes|no|1|0)$/i.test(v)
            ? null
            : validation.message || 'Use TRUE or FALSE';
    }
    if (validation.type === 'number') {
        const n = (0, formulaEngine_1.parseSpreadsheetNumber)(v);
        if (n === null)
            return validation.message || 'Enter a number';
        if (typeof validation.min === 'number' && n < validation.min) {
            return validation.message || `Must be at least ${validation.min}`;
        }
        if (typeof validation.max === 'number' && n > validation.max) {
            return validation.message || `Must be at most ${validation.max}`;
        }
        return null;
    }
    if (validation.type === 'date') {
        const d = new Date(v.replace(/\//g, '-'));
        const ok = !Number.isNaN(d.getTime()) || (0, formulaEngine_1.parseSpreadsheetNumber)(v) !== null;
        return ok ? null : validation.message || 'Enter a valid date';
    }
    if (validation.type === 'textLength') {
        if (typeof validation.min === 'number' && v.length < validation.min) {
            return validation.message || `At least ${validation.min} characters`;
        }
        if (typeof validation.max === 'number' && v.length > validation.max) {
            return validation.message || `At most ${validation.max} characters`;
        }
        return null;
    }
    return null;
}
function isCellLockedOnSheet(sheet, cellId) {
    const prot = sheet.sheetProtection;
    if (!prot || !prot.locked)
        return false;
    const allowed = prot.allowedRanges || [];
    return !allowed.some((range) => isCellInBounds(cellId, parseRangeLabel(range)));
}
function matchesConditionalRule(rule, computedValue, duplicateCount) {
    const raw = computedValue ?? '';
    if (rule.operator === 'duplicate')
        return (duplicateCount ?? 0) > 1;
    if (rule.operator === 'contains') {
        return raw.toLowerCase().includes(String(rule.value ?? '').toLowerCase());
    }
    const num = (0, formulaEngine_1.parseSpreadsheetNumber)(raw);
    const target = typeof rule.value === 'number' ? rule.value : (0, formulaEngine_1.parseSpreadsheetNumber)(String(rule.value ?? ''));
    if (num !== null && target !== null) {
        if (rule.operator === 'gt')
            return num > target;
        if (rule.operator === 'lt')
            return num < target;
        if (rule.operator === 'gte')
            return num >= target;
        if (rule.operator === 'lte')
            return num <= target;
        if (rule.operator === 'eq')
            return num === target;
        if (rule.operator === 'between') {
            const target2 = typeof rule.value2 === 'number'
                ? rule.value2
                : (0, formulaEngine_1.parseSpreadsheetNumber)(String(rule.value2 ?? ''));
            return target2 !== null && num >= target && num <= target2;
        }
        return false;
    }
    if (rule.operator === 'eq')
        return raw.trim() === String(rule.value ?? '').trim();
    return false;
}
function findCurrentRegionBounds(data, seed, maxCols, maxRows) {
    const populated = [];
    for (const [k, v] of Object.entries(data)) {
        if (v === undefined || v === null || v === '')
            continue;
        const parsed = (0, formulaEngine_1.parseCellId)(k);
        if (!parsed)
            continue;
        if (parsed.colIndex < 0 || parsed.colIndex >= maxCols)
            continue;
        if (parsed.row < 1 || parsed.row > maxRows)
            continue;
        populated.push({ c: parsed.colIndex, r: parsed.row });
    }
    if (populated.length === 0)
        return null;
    let minCol = seed.minCol;
    let maxCol = seed.maxCol;
    let minRow = seed.minRow;
    let maxRow = seed.maxRow;
    let hasTouch = false;
    for (let i = 0; i < populated.length; i++) {
        const pt = populated[i];
        if (pt.c >= minCol - 1 &&
            pt.c <= maxCol + 1 &&
            pt.r >= minRow - 1 &&
            pt.r <= maxRow + 1) {
            if (!hasTouch) {
                hasTouch = true;
                minCol = pt.c;
                maxCol = pt.c;
                minRow = pt.r;
                maxRow = pt.r;
            }
            else {
                if (pt.c < minCol)
                    minCol = pt.c;
                if (pt.c > maxCol)
                    maxCol = pt.c;
                if (pt.r < minRow)
                    minRow = pt.r;
                if (pt.r > maxRow)
                    maxRow = pt.r;
            }
        }
    }
    if (!hasTouch)
        return null;
    let expanded = true;
    while (expanded) {
        expanded = false;
        for (let i = 0; i < populated.length; i++) {
            const pt = populated[i];
            if (pt.c >= minCol - 1 &&
                pt.c <= maxCol + 1 &&
                pt.r >= minRow - 1 &&
                pt.r <= maxRow + 1) {
                if (pt.c < minCol) {
                    minCol = pt.c;
                    expanded = true;
                }
                if (pt.c > maxCol) {
                    maxCol = pt.c;
                    expanded = true;
                }
                if (pt.r < minRow) {
                    minRow = pt.r;
                    expanded = true;
                }
                if (pt.r > maxRow) {
                    maxRow = pt.r;
                    expanded = true;
                }
            }
        }
    }
    return { minCol, maxCol, minRow, maxRow };
}
const ToolButton = (0, react_1.memo)(({ label, shortcut, onPress, disabled, style, accessibilityLabel, onShowTooltip, children, }) => {
    const hoverHandlers = react_native_1.Platform.OS === 'web' && onShowTooltip
        ? {
            onMouseEnter: (e) => {
                onShowTooltip({ label, shortcut, x: 0, y: 0 }, e?.currentTarget);
            },
            onMouseLeave: () => {
                onShowTooltip(null);
            },
        }
        : {};
    return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: (e) => {
            onShowTooltip?.(null);
            onPress(e);
        }, disabled: disabled, style: style, accessibilityLabel: accessibilityLabel || label, ...hoverHandlers, children: children }));
});
ToolButton.displayName = 'ToolButton';
function isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask) {
    const target = e?.currentTarget;
    if (!target?.getBoundingClientRect)
        return false;
    const rect = target.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const y = e.clientY - rect.top;
    const w = rect.width;
    const h = rect.height;
    // Avoid bottom-right fill handle corner
    if (x >= w - 9 && y >= h - 9)
        return false;
    const threshold = 3.5;
    const hasTop = isSelected || (rangeEdgeMask & EDGE_TOP) !== 0;
    const hasBottom = isSelected || (rangeEdgeMask & EDGE_BOTTOM) !== 0;
    const hasLeft = isSelected || (rangeEdgeMask & EDGE_LEFT) !== 0;
    const hasRight = isSelected || (rangeEdgeMask & EDGE_RIGHT) !== 0;
    return ((hasTop && y <= threshold) ||
        (hasBottom && y >= h - threshold) ||
        (hasLeft && x <= threshold) ||
        (hasRight && x >= w - threshold));
}
// Align / Freeze / Filter / Merge / Wrap icons live in ./icons (shared vector set).
const BORDER_PRESETS = [
    { type: 'all', label: 'All' },
    { type: 'inner', label: 'Inner' },
    { type: 'horizontal', label: 'Horiz' },
    { type: 'vertical', label: 'Vert' },
    { type: 'box', label: 'Outer' },
    { type: 'left', label: 'Left' },
    { type: 'top', label: 'Top' },
    { type: 'right', label: 'Right' },
    { type: 'bottom', label: 'Bottom' },
    { type: 'none', label: 'Clear' },
];
const BORDER_SWATCHES = [
    '#000000',
    '#52525b',
    '#ef4444',
    '#f97316',
    '#eab308',
    '#16a34a',
    '#0ea5e9',
    '#4f46e5',
    '#9333ea',
];
const SHEET_TAB_COLORS = [
    '#ef4444',
    '#f97316',
    '#eab308',
    '#22c55e',
    '#14b8a6',
    '#3b82f6',
    '#6366f1',
    '#a855f7',
    '#ec4899',
    '#64748b',
];
const BorderDiagramIcon = (0, react_1.memo)(({ type, color, faintColor }) => {
    const top = type === 'all' || type === 'box' || type === 'top';
    const bottom = type === 'all' || type === 'box' || type === 'bottom';
    const left = type === 'all' || type === 'box' || type === 'left';
    const right = type === 'all' || type === 'box' || type === 'right';
    const innerH = type === 'all' || type === 'inner' || type === 'horizontal';
    const innerV = type === 'all' || type === 'inner' || type === 'vertical';
    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.borderDiagWrap, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [styles.borderDiagBase, { borderColor: faintColor }], children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagGuideH, { backgroundColor: faintColor }] }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagGuideV, { backgroundColor: faintColor }] })] }), top && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagTop, { backgroundColor: color }] }), bottom && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagBottom, { backgroundColor: color }] }), left && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagLeft, { backgroundColor: color }] }), right && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagRight, { backgroundColor: color }] }), innerH && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagInnerH, { backgroundColor: color }] }), innerV && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagInnerV, { backgroundColor: color }] }), type === 'none' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.borderDiagSlash, { backgroundColor: '#ef4444' }] }))] }));
});
BorderDiagramIcon.displayName = 'BorderDiagramIcon';
const ColHeaderCell = (0, react_1.memo)(({ col, colIndex, width, height, isActive, isPrimaryCol, isDropColTarget, palette, onPressCol, onColMouseDown, onColMouseEnter, onStartColResize, onAutoFitCol, onOpenColMenu, }) => {
    const [hovered, setHovered] = (0, react_1.useState)(false);
    const [grabHover, setGrabHover] = (0, react_1.useState)(false);
    const [resizeHover, setResizeHover] = (0, react_1.useState)(false);
    const edgeClickRef = (0, react_1.useRef)(0);
    const showCaret = (react_native_1.Platform.OS === 'web' ? hovered || isPrimaryCol : isPrimaryCol) && width >= 44;
    const isNarrow = width < 64;
    (0, react_1.useEffect)(() => {
        if (!isActive && grabHover)
            setGrabHover(false);
    }, [isActive, grabHover]);
    const webProps = react_native_1.Platform.OS === 'web'
        ? {
            onMouseMove: (e) => {
                if (!e?.currentTarget?.getBoundingClientRect) {
                    if (grabHover)
                        setGrabHover(false);
                    if (resizeHover)
                        setResizeHover(false);
                    return;
                }
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const onResizeEdge = x >= rect.width - 6;
                if (onResizeEdge !== resizeHover)
                    setResizeHover(onResizeEdge);
                const caretW = isNarrow ? 18 : 24;
                const inCaretArea = showCaret && x >= rect.width - caretW - 4 && x < rect.width - 6 && y >= 2 && y <= rect.height - 2;
                const canGrab = isActive && !onResizeEdge && !inCaretArea;
                if (canGrab !== grabHover)
                    setGrabHover(canGrab);
            },
            onMouseEnter: () => {
                setHovered(true);
                onColMouseEnter(colIndex);
            },
            onMouseLeave: () => {
                setHovered(false);
                if (grabHover)
                    setGrabHover(false);
                if (resizeHover)
                    setResizeHover(false);
            },
            onMouseDown: (e) => {
                if (e?.button !== 0)
                    return;
                // Touch compat mousedown: let Pressable handle taps/long-press.
                if (e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents)
                    return;
                if (e?.currentTarget?.getBoundingClientRect) {
                    const rect = e.currentTarget.getBoundingClientRect();
                    const x = e.clientX - rect.left;
                    const y = e.clientY - rect.top;
                    const onResizeEdge = x >= rect.width - 6;
                    if (onResizeEdge) {
                        e?.preventDefault?.();
                        e?.stopPropagation?.();
                        const now = Date.now();
                        if (now - edgeClickRef.current < 320) {
                            edgeClickRef.current = 0;
                            onAutoFitCol(colIndex);
                            return;
                        }
                        edgeClickRef.current = now;
                        onStartColResize(colIndex, e.clientX);
                        return;
                    }
                    const caretW = isNarrow ? 18 : 24;
                    const inCaretArea = showCaret && x >= rect.width - caretW - 4 && y >= 2 && y <= rect.height - 2;
                    if (isActive && !inCaretArea && !e?.shiftKey) {
                        e?.preventDefault?.();
                        onColMouseDown(colIndex, true, false, { clientX: e?.clientX, clientY: e?.clientY });
                        return;
                    }
                }
                onColMouseDown(colIndex, false, Boolean(e?.shiftKey), {
                    clientX: e?.clientX,
                    clientY: e?.clientY,
                });
            },
            onContextMenu: (e) => {
                e?.preventDefault?.();
                e?.stopPropagation?.();
                onOpenColMenu(col, colIndex, e?.clientX ?? 200, e?.clientY ?? 140, e?.button === 0);
            },
        }
        : {};
    return ((0, jsx_runtime_1.jsxs)(react_native_1.Pressable, { onPress: (e) => onPressCol(col, Boolean(e?.nativeEvent?.shiftKey)), onLongPress: () => onOpenColMenu(col, colIndex, 100, 140, true), style: [
            styles.colHeaderCell,
            {
                width,
                height,
                backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
                borderColor: palette.gridBorder,
            },
            react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0 },
            react_native_1.Platform.OS === 'web' && resizeHover && { cursor: 'col-resize' },
            react_native_1.Platform.OS === 'web' && !resizeHover && grabHover && { cursor: 'grab' },
        ], ...webProps, children: [isActive && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: 0,
                    right: 0,
                    bottom: 0,
                    height: 2,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 10,
                } })), isDropColTarget && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: 0,
                    top: 0,
                    bottom: 0,
                    width: 3,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 12,
                } })), (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [
                    styles.headerText,
                    showCaret && isNarrow && { paddingRight: 16 },
                    { color: isActive ? palette.activeHeaderText : palette.headerText },
                    isActive && styles.headerTextBold,
                ], children: col }), resizeHover && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    right: -1,
                    top: 0,
                    bottom: 0,
                    width: 3,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 30,
                } })), showCaret && ((0, jsx_runtime_1.jsx)(react_native_1.Pressable, { onPress: (e) => {
                    e?.stopPropagation?.();
                    let x = 200;
                    let y = 140;
                    if (react_native_1.Platform.OS === 'web' && e?.currentTarget?.getBoundingClientRect) {
                        const rect = e.currentTarget.getBoundingClientRect();
                        const winW = globalThis.window?.innerWidth || 1000;
                        // Anchor cleanly below the caret; if column widened past ~160px or near right edge, align menu right edge with caret right edge
                        x =
                            width > 160 || rect.left + 266 > winW
                                ? Math.max(8, rect.right - 262)
                                : rect.left;
                        y = rect.bottom + 4;
                    }
                    onOpenColMenu(col, colIndex, x, y);
                }, ...(react_native_1.Platform.OS === 'web' ? { onMouseDown: (e) => e?.stopPropagation?.() } : {}), hitSlop: react_native_1.Platform.OS === 'web' ? { top: 4, bottom: 4, left: 4, right: 2 } : { top: 10, bottom: 10, left: 10, right: 8 }, style: [
                    styles.colCaretBtn,
                    isNarrow && { width: 14, height: 14, borderRadius: 7, right: 5 },
                    !isNarrow && { right: 6 },
                    {
                        zIndex: 25,
                        backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                        borderColor: palette.toolbarDivider,
                    },
                    react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0, cursor: 'pointer' },
                ], children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.cellText, size: isNarrow ? 9 : 11 }) }))] }));
});
ColHeaderCell.displayName = 'ColHeaderCell';
const RowHeaderCell = (0, react_1.memo)(({ rowNum, width, height, isActive, isPrimaryRow, isDropRowTarget, palette, onPressRow, onRowMouseDown, onRowMouseEnter, onStartRowResize, onResetRowHeight, onOpenRowMenu, }) => {
    const [hovered, setHovered] = (0, react_1.useState)(false);
    const [grabHover, setGrabHover] = (0, react_1.useState)(false);
    const [resizeHover, setResizeHover] = (0, react_1.useState)(false);
    const edgeClickRef = (0, react_1.useRef)(0);
    const showCaret = react_native_1.Platform.OS === 'web' ? hovered || isPrimaryRow : isPrimaryRow;
    (0, react_1.useEffect)(() => {
        if (!isActive && grabHover)
            setGrabHover(false);
    }, [isActive, grabHover]);
    const webProps = react_native_1.Platform.OS === 'web'
        ? {
            onMouseMove: (e) => {
                if (!e?.currentTarget?.getBoundingClientRect) {
                    if (grabHover)
                        setGrabHover(false);
                    if (resizeHover)
                        setResizeHover(false);
                    return;
                }
                const rect = e.currentTarget.getBoundingClientRect();
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                const onResizeEdge = y >= rect.height - 5;
                if (onResizeEdge !== resizeHover)
                    setResizeHover(onResizeEdge);
                const inCaretArea = showCaret && x >= rect.width - 18 && y >= 2 && y < rect.height - 5;
                const canGrab = isActive && !onResizeEdge && !inCaretArea;
                if (canGrab !== grabHover)
                    setGrabHover(canGrab);
            },
            onMouseEnter: () => {
                setHovered(true);
                onRowMouseEnter(rowNum);
            },
            onMouseLeave: () => {
                setHovered(false);
                if (grabHover)
                    setGrabHover(false);
                if (resizeHover)
                    setResizeHover(false);
            },
            onMouseDown: (e) => {
                if (e?.button !== 0)
                    return;
                if (e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents)
                    return;
                if (e?.currentTarget?.getBoundingClientRect) {
                    const rect = e.currentTarget.getBoundingClientRect();
                    const x = e.clientX - rect.left;
                    const y = e.clientY - rect.top;
                    const onResizeEdge = y >= rect.height - 5;
                    if (onResizeEdge) {
                        e?.preventDefault?.();
                        e?.stopPropagation?.();
                        const now = Date.now();
                        if (now - edgeClickRef.current < 320) {
                            edgeClickRef.current = 0;
                            onResetRowHeight(rowNum);
                            return;
                        }
                        edgeClickRef.current = now;
                        onStartRowResize(rowNum, e.clientY);
                        return;
                    }
                    const inCaretArea = showCaret && x >= rect.width - 18 && y >= 2 && y < rect.height - 5;
                    if (isActive && !inCaretArea && !e?.shiftKey) {
                        e?.preventDefault?.();
                        onRowMouseDown(rowNum, true, false, { clientX: e?.clientX, clientY: e?.clientY });
                        return;
                    }
                }
                onRowMouseDown(rowNum, false, Boolean(e?.shiftKey), {
                    clientX: e?.clientX,
                    clientY: e?.clientY,
                });
            },
            onContextMenu: (e) => {
                e?.preventDefault?.();
                e?.stopPropagation?.();
                onOpenRowMenu(rowNum, e?.clientX ?? 80, e?.clientY ?? 200, e?.button === 0);
            },
        }
        : {};
    return ((0, jsx_runtime_1.jsxs)(react_native_1.Pressable, { onPress: (e) => onPressRow(rowNum, Boolean(e?.nativeEvent?.shiftKey)), onLongPress: () => onOpenRowMenu(rowNum, 80, 200, true), style: [
            styles.rowHeaderCell,
            {
                width,
                height,
                backgroundColor: isActive ? palette.activeHeaderBg : palette.headerBg,
                borderColor: palette.gridBorder,
            },
            react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0 },
            react_native_1.Platform.OS === 'web' && resizeHover && { cursor: 'row-resize' },
            react_native_1.Platform.OS === 'web' && !resizeHover && grabHover && { cursor: 'grab' },
        ], ...webProps, children: [isActive && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    bottom: 0,
                    right: 0,
                    width: 2,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 10,
                } })), isDropRowTarget && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: 0,
                    right: 0,
                    top: 0,
                    height: 2.5,
                    backgroundColor: palette.selectionBorder,
                    zIndex: 12,
                } })), (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, adjustsFontSizeToFit: react_native_1.Platform.OS !== 'web', minimumFontScale: 0.75, style: [
                    styles.headerText,
                    showCaret && { paddingRight: 13 },
                    { color: isActive ? palette.activeHeaderText : palette.headerText },
                    isActive && styles.headerTextBold,
                ], children: rowNum }), showCaret && ((0, jsx_runtime_1.jsx)(react_native_1.Pressable, { onPress: (e) => {
                    e?.stopPropagation?.();
                    let x = 76;
                    let y = 200;
                    if (react_native_1.Platform.OS === 'web' && e?.currentTarget?.getBoundingClientRect) {
                        const rect = e.currentTarget.getBoundingClientRect();
                        x = rect.right + 4;
                        y = rect.top;
                    }
                    onOpenRowMenu(rowNum, x, y);
                }, ...(react_native_1.Platform.OS === 'web' ? { onMouseDown: (e) => e?.stopPropagation?.() } : {}), hitSlop: react_native_1.Platform.OS === 'web' ? { top: 5, bottom: 5, left: 4, right: 4 } : { top: 10, bottom: 10, left: 10, right: 10 }, style: [
                    styles.rowCaretBtn,
                    {
                        zIndex: 25,
                        backgroundColor: isActive ? palette.cellBg : palette.toolbarBtnBg,
                        borderColor: palette.toolbarDivider,
                    },
                    react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0 },
                ], children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.cellText, size: 11 }) }))] }));
});
RowHeaderCell.displayName = 'RowHeaderCell';
const GridCell = (0, react_1.memo)(({ cellId, width, height, displayText, rawText, cellFormat, sparklineValues, isMergedCovered, isMergedAnchor, readOnly, collaborators, isSelected, isMultiRange, isRangeCorner, isInRange, rangeEdgeMask, isDropTarget, isAutofillTarget, isEditing, editingText, stickyTextColor, isCompact = false, inlineInputRef, zoomScale, palette, onPressCell, onCellMouseDown, onCellMouseEnter, onStartFillHandle, onCellTouchHoldStart, onOpenCellContextMenu, onChangeInline, onInlineKeyAction, onBlurInline, }) => {
    const [grabHover, setGrabHover] = (0, react_1.useState)(false);
    const touchDownPosRef = (0, react_1.useRef)(null);
    const touchMovedTooFarRef = (0, react_1.useRef)(false);
    const inlineComposingRef = (0, react_1.useRef)(false);
    (0, react_1.useEffect)(() => {
        if (!isSelected && !isInRange && grabHover)
            setGrabHover(false);
    }, [isSelected, isInRange, grabHover]);
    const isFormula = rawText.startsWith('=');
    const isErrorVal = displayText.startsWith('#');
    const enterHandledRef = (0, react_1.useRef)(false);
    const isNumeric = !cellFormat?.align &&
        displayText !== '' &&
        !isErrorVal &&
        !isNaN(Number(displayText.replace(/[$,%\s]/g, '')));
    const textAlign = cellFormat?.align || (isNumeric ? 'right' : 'left');
    const baseFontSize = cellFormat?.fontSize ?? 12;
    const scaledFontSize = Math.max(9, Math.round(baseFontSize * 1.3 * zoomScale));
    // Inline editor input: >=16px on compact web stops iOS Safari focus-zoom; native uses true scaled size so text fits cell height.
    const editorFontSize = react_native_1.Platform.OS === 'web' && isCompact ? Math.max(16, scaledFontSize) : scaledFontSize;
    const showRangeTint = isInRange && isMultiRange;
    const bgColor = cellFormat?.bgColor
        ? cellFormat.bgColor
        : showRangeTint
            ? palette.selectedRangeBg
            : palette.cellBg;
    const textColor = isErrorVal
        ? palette.errorText
        : cellFormat?.hyperlink && !isEditing
            ? palette.selectionBorder
            : cellFormat?.textColor
                ? cellFormat.textColor
                : isFormula
                    ? palette.formulaText
                    : palette.cellText;
    const editorTextColor = cellFormat?.textColor ||
        (isEditing && stickyTextColor ? stickyTextColor : null) ||
        palette.cellText;
    const decorationLine = [
        cellFormat?.strikethrough ? 'line-through' : null,
        cellFormat?.underline || cellFormat?.hyperlink ? 'underline' : null,
    ]
        .filter(Boolean)
        .join(' ');
    const sparklineMax = sparklineValues && sparklineValues.length > 0
        ? Math.max(...sparklineValues.map((v) => Math.abs(v)), 0)
        : 0;
    const fmtBorderColor = cellFormat?.borderColor || palette.cellText;
    const hasExplicitSides = cellFormat?.borderTop !== undefined ||
        cellFormat?.borderBottom !== undefined ||
        cellFormat?.borderLeft !== undefined ||
        cellFormat?.borderRight !== undefined;
    const legacyBox = cellFormat?.border === 'all' || (cellFormat?.border === 'box' && !hasExplicitSides);
    const customTop = Boolean(cellFormat?.borderTop || legacyBox || cellFormat?.border === 'top');
    const customBottom = Boolean(cellFormat?.borderBottom || legacyBox || cellFormat?.border === 'bottom');
    const customLeft = Boolean(cellFormat?.borderLeft || legacyBox || cellFormat?.border === 'left');
    const customRight = Boolean(cellFormat?.borderRight || legacyBox || cellFormat?.border === 'right');
    const hasCustomBorder = customTop || customBottom || customLeft || customRight;
    const edgeTop = (rangeEdgeMask & EDGE_TOP) !== 0;
    const edgeBottom = (rangeEdgeMask & EDGE_BOTTOM) !== 0;
    const edgeLeft = (rangeEdgeMask & EDGE_LEFT) !== 0;
    const edgeRight = (rangeEdgeMask & EDGE_RIGHT) !== 0;
    const selTop = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeTop);
    const selBottom = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeBottom);
    const selLeft = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeLeft);
    const selRight = (isSelected && !isMultiRange) || ((isSelected || isInRange) && edgeRight);
    const webCellEvents = react_native_1.Platform.OS === 'web'
        ? {
            onMouseMove: (e) => {
                if (isEditing || (!isSelected && !isInRange)) {
                    if (grabHover)
                        setGrabHover(false);
                    return;
                }
                const onEdge = isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask);
                if (onEdge !== grabHover)
                    setGrabHover(onEdge);
            },
            onMouseLeave: () => {
                if (grabHover)
                    setGrabHover(false);
            },
            onMouseDown: (e) => {
                if (isEditing)
                    return;
                // Touch-generated compatibility mouse events (firesTouchEvents):
                // let the Pressable touch path own taps (select, tap-again-to-edit,
                // long-press) instead of the mouse path suppressing it.
                const compatFromTouch = e?.sourceCapabilities?.firesTouchEvents || e?.nativeEvent?.sourceCapabilities?.firesTouchEvents;
                if (compatFromTouch)
                    return;
                if (e?.button === 0) {
                    e?.preventDefault?.();
                    const startMove = !readOnly &&
                        (isSelected || isInRange) &&
                        isPointerOnSelectionEdge(e, isSelected, rangeEdgeMask);
                    onCellMouseDown(cellId, Boolean(e?.shiftKey), startMove, e?.detail ?? 1, {
                        clientX: e?.clientX,
                        clientY: e?.clientY,
                    });
                }
            },
            onMouseEnter: () => {
                onCellMouseEnter(cellId);
            },
            onContextMenu: (e) => {
                if (isEditing)
                    return;
                e?.preventDefault?.();
                e?.stopPropagation?.();
                onOpenCellContextMenu(cellId, e?.clientX ?? 200, e?.clientY ?? 200, e?.button === 0);
            },
        }
        : {};
    return ((0, jsx_runtime_1.jsxs)(react_native_1.Pressable, { delayLongPress: 300, onPress: (e) => {
            onPressCell(cellId, Boolean(e?.nativeEvent?.shiftKey));
        }, onPressIn: (e) => {
            touchMovedTooFarRef.current = false;
            const ne = e?.nativeEvent;
            if (ne && typeof ne.pageX === 'number' && typeof ne.pageY === 'number') {
                touchDownPosRef.current = {
                    x: ne.pageX,
                    y: ne.pageY,
                    lx: typeof ne.locationX === 'number' ? ne.locationX : undefined,
                    ly: typeof ne.locationY === 'number' ? ne.locationY : undefined,
                };
            }
            else {
                touchDownPosRef.current = null;
            }
        }, onTouchMove: (e) => {
            const origin = touchDownPosRef.current;
            const t = e?.nativeEvent?.touches?.[0] || e?.nativeEvent;
            if (origin && t && typeof t.pageX === 'number' && typeof t.pageY === 'number') {
                const dx = t.pageX - origin.x;
                const dy = t.pageY - origin.y;
                if (dx * dx + dy * dy > 36) {
                    touchMovedTooFarRef.current = true;
                }
            }
        }, onLongPress: (e) => {
            if (!isEditing && !touchMovedTooFarRef.current) {
                const ne = e?.nativeEvent;
                const origin = touchDownPosRef.current;
                const pt = ne && typeof ne.pageX === 'number' && typeof ne.pageY === 'number'
                    ? {
                        pageX: ne.pageX,
                        pageY: ne.pageY,
                        clientX: ne.clientX,
                        clientY: ne.clientY,
                        locationX: typeof ne.locationX === 'number' ? ne.locationX : origin?.lx,
                        locationY: typeof ne.locationY === 'number' ? ne.locationY : origin?.ly,
                    }
                    : origin
                        ? { pageX: origin.x, pageY: origin.y, locationX: origin.lx, locationY: origin.ly }
                        : undefined;
                onCellTouchHoldStart(cellId, pt);
            }
        }, style: [
            styles.cell,
            {
                width,
                height,
                backgroundColor: bgColor,
                borderTopWidth: 0,
                borderLeftWidth: 0,
                borderBottomWidth: isMergedCovered ? 0 : 1,
                borderRightWidth: isMergedCovered ? 0 : 1,
                borderColor: palette.gridBorder,
                zIndex: isRangeCorner
                    ? 25
                    : isSelected && !isMultiRange
                        ? 20
                        : isSelected || isInRange
                            ? 15
                            : hasCustomBorder
                                ? 5
                                : 1,
            },
            (isSelected || isInRange || isRangeCorner || isMergedAnchor || hasCustomBorder) && {
                overflow: 'visible',
            },
            isMergedAnchor && {
                zIndex: 18,
            },
            isMergedCovered && {
                backgroundColor: 'transparent',
                zIndex: 0,
            },
            (isDropTarget || isAutofillTarget) && {
                zIndex: 12,
            },
            !isSelected &&
                !isInRange &&
                collaborators &&
                collaborators.length > 0 && {
                zIndex: 14,
            },
            react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0 },
            react_native_1.Platform.OS === 'web' && !isEditing && { userSelect: 'none' },
            react_native_1.Platform.OS === 'web' && grabHover && !isEditing && { cursor: 'grab' },
        ], ...webCellEvents, children: [!isMergedCovered &&
                renderCellEdgeBars(customTop, customBottom, customLeft, customRight, 1.5, fmtBorderColor, 16), !isMergedCovered &&
                renderCellEdgeBars(selTop, selBottom, selLeft, selRight, 2, palette.selectionBorder, 22), (isDropTarget || isAutofillTarget) && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    right: -1,
                    bottom: -1,
                    borderWidth: 2,
                    borderStyle: 'dashed',
                    borderColor: isDropTarget ? palette.emeraldAccent : palette.selectionBorder,
                    backgroundColor: palette.selectedRangeBg,
                    zIndex: 12,
                } })), !isSelected &&
                !isInRange &&
                collaborators &&
                collaborators.length > 0 && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    right: -1,
                    bottom: -1,
                    borderWidth: 2,
                    borderColor: collaborators[0].user.color || '#ec4899',
                    zIndex: 14,
                } })), showRangeTint && cellFormat?.bgColor && !isEditing ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    right: 0,
                    bottom: 0,
                    left: 0,
                    backgroundColor: palette.selectedRangeBg,
                } })) : null, collaborators && collaborators.length > 0 && !isEditing ? ((0, jsx_runtime_1.jsxs)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    right: 0,
                    backgroundColor: collaborators[0].user.color || '#ec4899',
                    paddingHorizontal: 4,
                    paddingVertical: 1,
                    borderBottomLeftRadius: 3,
                    zIndex: 30,
                    maxWidth: Math.max(24, width - 4),
                    flexDirection: 'row',
                    alignItems: 'center',
                    gap: 3,
                }, children: [collaborators[0].editingCell === cellId ? ((0, jsx_runtime_1.jsx)(icons_1.PencilIcon, { color: "#ffffff", size: 9 })) : null, (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: { color: '#ffffff', fontSize: 9, fontWeight: '700' }, children: collaborators[0].user.name })] })) : null, isEditing ? ((0, jsx_runtime_1.jsx)(react_native_1.TextInput, { ref: inlineInputRef, autoFocus: true, value: editingText, onChangeText: onChangeInline, blurOnSubmit: react_native_1.Platform.OS === 'web', ...(react_native_1.Platform.OS === 'web'
                    ? {
                        onCompositionStart: () => {
                            inlineComposingRef.current = true;
                        },
                        onCompositionEnd: () => {
                            inlineComposingRef.current = false;
                        },
                    }
                    : {}), onKeyPress: (e) => {
                    const ne = e?.nativeEvent;
                    if (inlineComposingRef.current || ne?.isComposing || ne?.keyCode === 229)
                        return;
                    const key = ne?.key;
                    if (key === 'Enter' || key === 'Tab' || key === 'Escape') {
                        e?.preventDefault?.();
                        e?.stopPropagation?.();
                        enterHandledRef.current = true;
                        onInlineKeyAction(key, Boolean(ne?.shiftKey));
                    }
                }, onSubmitEditing: () => {
                    if (enterHandledRef.current) {
                        enterHandledRef.current = false;
                        return;
                    }
                    onInlineKeyAction('Enter', false);
                }, onBlur: () => {
                    if (enterHandledRef.current) {
                        enterHandledRef.current = false;
                        return;
                    }
                    onBlurInline();
                }, autoCapitalize: "none", autoCorrect: false, multiline: Boolean(cellFormat?.wrapText), returnKeyType: "next", style: [
                    styles.inlineInput,
                    {
                        color: editorTextColor,
                        fontSize: editorFontSize,
                        fontWeight: cellFormat?.bold ? '700' : '400',
                        fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                        fontFamily: cellFormat?.fontFamily,
                        textDecorationLine: decorationLine || 'none',
                        textAlign,
                    },
                    react_native_1.Platform.OS === 'android' && { textAlignVertical: 'center', includeFontPadding: false },
                    react_native_1.Platform.OS === 'web' && { outlineStyle: 'none' },
                ] })) : displayText !== '' ? ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [!isEditing && sparklineValues && sparklineValues.length > 0 && sparklineMax > 0 ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                            position: 'absolute',
                            left: 3,
                            right: 3,
                            bottom: 2,
                            height: Math.max(10, Math.round(height * 0.45)),
                            flexDirection: 'row',
                            alignItems: 'flex-end',
                            gap: 1,
                        }, children: sparklineValues.map((v, idx) => ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                flex: 1,
                                height: `${Math.max(8, Math.round((Math.abs(v) / sparklineMax) * 100))}%`,
                                backgroundColor: textColor,
                                opacity: 0.45,
                                borderRadius: 1,
                            } }, idx))) })) : null, (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: cellFormat?.wrapText ? 0 : 1, style: [
                            styles.cellText,
                            {
                                color: textColor,
                                fontSize: scaledFontSize,
                                fontWeight: cellFormat?.bold ? '700' : '400',
                                fontStyle: cellFormat?.italic ? 'italic' : 'normal',
                                fontFamily: cellFormat?.fontFamily,
                                textDecorationLine: decorationLine,
                                textAlign,
                            },
                        ], children: displayText })] })) : null, !isEditing && cellFormat?.comment ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    top: 0,
                    right: 0,
                    width: 0,
                    height: 0,
                    borderTopWidth: 7,
                    borderLeftWidth: 7,
                    borderTopColor: palette.selectionBorder,
                    borderLeftColor: 'transparent',
                    zIndex: 28,
                } })) : null, isRangeCorner && !isEditing && !readOnly && ((0, jsx_runtime_1.jsx)(react_native_1.Pressable, { hitSlop: { top: 8, bottom: 8, left: 8, right: 8 }, onPressIn: (e) => {
                    e?.stopPropagation?.();
                    if (react_native_1.Platform.OS !== 'web') {
                        onStartFillHandle(cellId, e?.nativeEvent);
                    }
                }, ...(react_native_1.Platform.OS === 'web'
                    ? {
                        onMouseDown: (e) => {
                            if (e?.button === 0) {
                                e?.preventDefault?.();
                                e?.stopPropagation?.();
                                onStartFillHandle(cellId, { clientX: e.clientX, clientY: e.clientY });
                            }
                        },
                    }
                    : {}), style: [
                    styles.fillHandle,
                    {
                        backgroundColor: palette.selectionBorder,
                        borderColor: palette.cellBg,
                    },
                    react_native_1.Platform.OS === 'web' && { cursor: 'crosshair' },
                ] }))] }));
});
GridCell.displayName = 'GridCell';
const EMPTY_MERGED_INFO_MAP = new Map();
const EMPTY_CONDITIONAL_BOUNDS = [];
const GridRow = (0, react_1.memo)(({ rowNum, visibleColStart, visibleColEnd, colLetters, colWidths, showFormulas, conditionalBounds, mergedInfoByCell, isCompact = false, leftSpacerWidth, cellHeight, data, computedValues, formats, selectedCol, isMultiRange, rangeCornerCol, editingCol, editingText, stickyTextColor, inlineInputRef, readOnly, collaboratorsByCell, rangeMinCol, rangeMaxCol, rangeRowEdgeMask, dropMinCol, dropMaxCol, autofillMinCol, autofillMaxCol, zoomScale, palette, onPressCell, onCellMouseDown, onCellMouseEnter, onStartFillHandle, onCellTouchHoldStart, onOpenCellContextMenu, onChangeInline, onInlineKeyAction, onBlurInline, }) => {
    const rowInRange = rangeMinCol !== -1;
    const slicedCols = colLetters.slice(visibleColStart, visibleColEnd + 1);
    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [styles.row, { height: cellHeight }], children: [leftSpacerWidth > 0 && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: leftSpacerWidth, height: cellHeight } }), slicedCols.map((col, offsetIdx) => {
                const colIdx = visibleColStart + offsetIdx;
                const colW = colWidths[colIdx] ?? 108;
                const cellId = `${col}${rowNum}`;
                const rawVal = data[cellId] || '';
                const compVal = computedValues[cellId] ?? rawVal;
                const baseFmt = formats[cellId];
                let fmt = baseFmt;
                if (conditionalBounds.length > 0 && !showFormulas) {
                    for (const { rule, bounds: rb } of conditionalBounds) {
                        if (!rb || !isCellInBounds(cellId, rb))
                            continue;
                        let dupCount;
                        if (rule.operator === 'duplicate') {
                            dupCount = 0;
                            const targetVal = compVal;
                            for (let c = rb.minCol; c <= rb.maxCol; c++) {
                                for (let r = rb.minRow; r <= rb.maxRow; r++) {
                                    const cid = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                                    if ((computedValues[cid] ?? data[cid] ?? '') === targetVal && targetVal !== '')
                                        dupCount++;
                                }
                            }
                        }
                        if (matchesConditionalRule(rule, compVal, dupCount)) {
                            fmt = {
                                ...(fmt || {}),
                                bgColor: rule.bgColor ?? fmt?.bgColor,
                                textColor: rule.textColor ?? fmt?.textColor,
                                bold: rule.bold ?? fmt?.bold,
                            };
                        }
                    }
                }
                const mergedInfo = mergedInfoByCell.get(cellId);
                const displayText = mergedInfo?.covered
                    ? ''
                    : showFormulas
                        ? rawVal
                        : compVal
                            ? (0, formulaEngine_1.formatDisplayValue)(compVal, fmt)
                            : '';
                let sparklineVals;
                if (baseFmt?.sparkline && !mergedInfo?.covered) {
                    const sb = parseRangeLabel(baseFmt.sparkline);
                    if (sb) {
                        sparklineVals = [];
                        for (let c = sb.minCol; c <= sb.maxCol; c++) {
                            for (let r = sb.minRow; r <= sb.maxRow; r++) {
                                const cid = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                                const n = (0, formulaEngine_1.parseSpreadsheetNumber)(computedValues[cid] ?? data[cid] ?? '');
                                sparklineVals.push(n ?? 0);
                            }
                        }
                    }
                }
                const isSelected = selectedCol === colIdx;
                const isEditing = editingCol === colIdx;
                const isInRange = rowInRange && colIdx >= rangeMinCol && colIdx <= rangeMaxCol;
                const isDropTarget = dropMinCol !== -1 && colIdx >= dropMinCol && colIdx <= dropMaxCol;
                const isAutofillTarget = autofillMinCol !== -1 && colIdx >= autofillMinCol && colIdx <= autofillMaxCol;
                let rangeEdgeMask = 0;
                if (isInRange) {
                    rangeEdgeMask = rangeRowEdgeMask;
                    if (colIdx === rangeMinCol)
                        rangeEdgeMask |= EDGE_LEFT;
                    if (colIdx === rangeMaxCol)
                        rangeEdgeMask |= EDGE_RIGHT;
                }
                return ((0, jsx_runtime_1.jsx)(GridCell, { cellId: cellId, width: mergedInfo?.anchor ? mergedInfo.spanW : colW, height: mergedInfo?.anchor ? mergedInfo.spanH : cellHeight, displayText: displayText, rawText: rawVal, cellFormat: fmt, sparklineValues: sparklineVals, isMergedCovered: mergedInfo?.covered, isMergedAnchor: mergedInfo?.anchor, readOnly: readOnly, collaborators: collaboratorsByCell[cellId], isSelected: isSelected, isMultiRange: isMultiRange, isRangeCorner: rangeCornerCol === colIdx, isInRange: isInRange, rangeEdgeMask: rangeEdgeMask, isDropTarget: isDropTarget, isAutofillTarget: isAutofillTarget, isEditing: isEditing, editingText: isEditing ? editingText : '', stickyTextColor: isEditing ? stickyTextColor : null, isCompact: isCompact, inlineInputRef: isEditing ? inlineInputRef : undefined, zoomScale: zoomScale, palette: palette, onPressCell: onPressCell, onCellMouseDown: onCellMouseDown, onCellMouseEnter: onCellMouseEnter, onStartFillHandle: onStartFillHandle, onCellTouchHoldStart: onCellTouchHoldStart, onOpenCellContextMenu: onOpenCellContextMenu, onChangeInline: onChangeInline, onInlineKeyAction: onInlineKeyAction, onBlurInline: onBlurInline }, cellId));
            })] }));
});
GridRow.displayName = 'GridRow';
const snapLayoutPx = (v) => react_native_1.Platform.OS === 'web' ? Math.round(v) : react_native_1.PixelRatio.roundToNearestPixel(v);
function findFirstGe(arr, target) {
    let lo = 0;
    let hi = arr.length;
    while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (arr[mid] < target)
            lo = mid + 1;
        else
            hi = mid;
    }
    return lo;
}
function findLastLe(arr, target) {
    let lo = 0;
    let hi = arr.length;
    while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (arr[mid] <= target)
            lo = mid + 1;
        else
            hi = mid;
    }
    return lo - 1;
}
/**
 * Isolated Name Box input so drag-selection label updates re-render only this
 * tiny field instead of the full spreadsheet component.
 */
const NameBoxField = (0, react_1.memo)((0, react_1.forwardRef)(({ selectionLabel, isFocused, isCompact, palette, onFocusChange, onSubmitAddress }, ref) => {
    const [draftText, setDraftText] = (0, react_1.useState)(selectionLabel);
    const [dragLabel, setDragLabel] = (0, react_1.useState)(null);
    (0, react_1.useImperativeHandle)(ref, () => ({
        setDragLabel: (next) => {
            setDragLabel((prev) => (prev === next ? prev : next));
        },
    }), []);
    const displayValue = isFocused ? draftText : (dragLabel ?? selectionLabel);
    const charCount = displayValue?.length || 2;
    return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
            styles.nameBoxContainer,
            {
                backgroundColor: 'transparent',
                borderRightColor: palette.toolbarDivider,
            },
            isCompact && {
                width: Math.max(isFocused ? 76 : 58, Math.min(112, charCount * (react_native_1.Platform.OS === 'web' ? 10 : 8.5) + 16)),
                height: 24,
            },
        ], children: (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: displayValue, onChangeText: setDraftText, onFocus: () => {
                setDraftText(dragLabel ?? selectionLabel);
                onFocusChange(true);
            }, onBlur: () => onSubmitAddress(draftText), onSubmitEditing: () => onSubmitAddress(draftText), autoCapitalize: "characters", autoCorrect: false, style: [
                styles.nameBoxInput,
                { color: palette.cellText },
                // 16px on compact web stops iOS Safari focus-zoom (inputs <16px zoom)
                isCompact && react_native_1.Platform.OS === 'web' && { fontSize: 16 },
                react_native_1.Platform.OS === 'android' &&
                    { textAlignVertical: 'center', includeFontPadding: false },
                react_native_1.Platform.OS === 'web' && { outlineStyle: 'none' },
            ] }) }));
}));
NameBoxField.displayName = 'NameBoxField';
/**
 * Hardware-clipped overlay that renders live drag selection, header highlights,
 * autofill previews, and selection badge at 60fps with zero grid row re-renders.
 */
const DragSelectionOverlay = (0, react_1.memo)((0, react_1.forwardRef)(({ colOffsets, rowOffsets, displayedRowNums, displayedOffsets, freezeCount, frozenTotalHeight, headerWidth, colHeaderHeight, gridWidth, gridHeight, palette, accentColor, }, ref) => {
    const [preview, setPreviewState] = (0, react_1.useState)(null);
    const [scrollPos, setScrollPos] = (0, react_1.useState)({ sx: 0, sy: 0 });
    const activeRef = (0, react_1.useRef)(false);
    (0, react_1.useImperativeHandle)(ref, () => ({
        setPreview: (next, sx, sy) => {
            activeRef.current = next !== null;
            setPreviewState(next);
            if (typeof sx === 'number' && typeof sy === 'number') {
                setScrollPos((prev) => (prev.sx === sx && prev.sy === sy ? prev : { sx, sy }));
            }
        },
        syncScroll: (sx, sy) => {
            if (!activeRef.current)
                return;
            setScrollPos((prev) => Math.abs(prev.sx - sx) < 0.5 && Math.abs(prev.sy - sy) < 0.5 ? prev : { sx, sy });
        },
    }), []);
    if (!preview)
        return null;
    const bodyHeight = Math.max(0, gridHeight - colHeaderHeight);
    const minCol = Math.min(preview.anchorCol, preview.focusCol);
    const maxCol = Math.max(preview.anchorCol, preview.focusCol);
    const minRow = Math.min(preview.anchorRow, preview.focusRow);
    const maxRow = Math.max(preview.anchorRow, preview.focusRow);
    const x0 = colOffsets[minCol] ?? 0;
    const x1 = colOffsets[maxCol + 1] ?? x0;
    const relLeft = snapLayoutPx(x0 - scrollPos.sx);
    const boxW = Math.max(2, snapLayoutPx(x1 - x0));
    const computeVertSpan = (rMin, rMax) => {
        const spansFrozenTop = rMin <= freezeCount && freezeCount > 0;
        const spansFrozenOnly = rMax <= freezeCount && freezeCount > 0;
        if (spansFrozenOnly) {
            const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
            const b = snapLayoutPx(rowOffsets[rMax] ?? t);
            return {
                clipTop: colHeaderHeight,
                clipHeight: frozenTotalHeight,
                relTop: t,
                boxH: Math.max(2, b - t),
            };
        }
        const iMin = findFirstGe(displayedRowNums, Math.max(rMin, freezeCount + 1));
        const iMax = findLastLe(displayedRowNums, rMax);
        if (iMin >= displayedRowNums.length || iMax < iMin) {
            if (!spansFrozenTop)
                return null;
            const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
            const b = snapLayoutPx(frozenTotalHeight);
            return {
                clipTop: colHeaderHeight,
                clipHeight: bodyHeight,
                relTop: t,
                boxH: Math.max(2, b - t),
            };
        }
        const scrollBottomPx = frozenTotalHeight + displayedOffsets[iMax + 1] - scrollPos.sy;
        if (spansFrozenTop) {
            const t = snapLayoutPx(rowOffsets[rMin - 1] ?? 0);
            const b = snapLayoutPx(Math.max(frozenTotalHeight, scrollBottomPx));
            return {
                clipTop: colHeaderHeight,
                clipHeight: bodyHeight,
                relTop: t,
                boxH: Math.max(2, b - t),
            };
        }
        const scrollTopPx = displayedOffsets[iMin] - scrollPos.sy;
        const scrollBotRel = displayedOffsets[iMax + 1] - scrollPos.sy;
        return {
            clipTop: colHeaderHeight + frozenTotalHeight,
            clipHeight: Math.max(0, bodyHeight - frozenTotalHeight),
            relTop: snapLayoutPx(scrollTopPx),
            boxH: Math.max(2, snapLayoutPx(scrollBotRel - scrollTopPx)),
        };
    };
    const vSpan = computeVertSpan(minRow, maxRow);
    const afBounds = preview.mode === 'autofill' ? preview.autofillBounds : null;
    const afSpan = afBounds ? computeVertSpan(afBounds.minRow, afBounds.maxRow) : null;
    const afX0 = afBounds ? (colOffsets[afBounds.minCol] ?? 0) : 0;
    const afX1 = afBounds ? (colOffsets[afBounds.maxCol + 1] ?? afX0) : 0;
    const afRelLeft = snapLayoutPx(afX0 - scrollPos.sx);
    const afBoxW = Math.max(2, snapLayoutPx(afX1 - afX0));
    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { pointerEvents: "none", style: { position: 'absolute', top: 0, right: 0, bottom: 0, left: 0, zIndex: 42 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: headerWidth,
                    top: 0,
                    width: gridWidth,
                    height: colHeaderHeight,
                    overflow: 'hidden',
                }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                        position: 'absolute',
                        left: relLeft,
                        top: 0,
                        width: boxW,
                        height: colHeaderHeight,
                        backgroundColor: palette.selectedRangeBg,
                        borderBottomWidth: 2,
                        borderBottomColor: palette.selectionBorder,
                    } }) }), vSpan && vSpan.clipHeight > 0 && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: 0,
                    top: vSpan.clipTop,
                    width: headerWidth,
                    height: vSpan.clipHeight,
                    overflow: 'hidden',
                }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                        position: 'absolute',
                        left: 0,
                        top: vSpan.relTop,
                        width: headerWidth,
                        height: vSpan.boxH,
                        backgroundColor: palette.selectedRangeBg,
                        borderRightWidth: 2,
                        borderRightColor: palette.selectionBorder,
                    } }) })), vSpan && vSpan.clipHeight > 0 && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: headerWidth,
                    top: vSpan.clipTop,
                    width: gridWidth,
                    height: vSpan.clipHeight,
                    overflow: 'hidden',
                }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                            position: 'absolute',
                            left: relLeft,
                            top: vSpan.relTop,
                            width: boxW,
                            height: vSpan.boxH,
                            backgroundColor: palette.selectedRangeBg,
                            borderWidth: 2,
                            borderStyle: 'solid',
                            borderColor: palette.selectionBorder,
                        } }), preview.mode !== 'autofill' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                            position: 'absolute',
                            left: relLeft + boxW - 5,
                            top: vSpan.relTop + vSpan.boxH - 5,
                            width: 9,
                            height: 9,
                            borderRadius: 2,
                            backgroundColor: palette.selectionBorder,
                            borderWidth: 1.5,
                            borderColor: palette.cellBg,
                        } }))] })), afSpan && afSpan.clipHeight > 0 && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                    position: 'absolute',
                    left: headerWidth,
                    top: afSpan.clipTop,
                    width: gridWidth,
                    height: afSpan.clipHeight,
                    overflow: 'hidden',
                }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                        position: 'absolute',
                        left: afRelLeft,
                        top: afSpan.relTop,
                        width: afBoxW,
                        height: afSpan.boxH,
                        backgroundColor: palette.selectedRangeBg,
                        borderWidth: 2,
                        borderStyle: 'dashed',
                        borderColor: palette.selectionBorder,
                    } }) })), !!preview.pillText && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: [
                    styles.touchSelectingPill,
                    { backgroundColor: palette.toolbarActiveBg, borderColor: accentColor },
                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.touchSelectingPillText, { color: palette.toolbarActiveText }], children: preview.pillText }) }))] }));
}));
DragSelectionOverlay.displayName = 'DragSelectionOverlay';
// --- Main Spreadsheet Component ---
exports.BahiSpreadsheet = (0, react_1.forwardRef)(({ rows = 50, columns = 26, initialData = {}, initialSheets, initialDefinedNames, onChange, onSheetsChange, onSelectCell, onThemeChange, onExport, onExportFile, onPickImportFile, onImport, enableFormulas = true, accentColor, cellWidth = 108, cellHeight = 32, headerWidth = 52, showToolbar = true, showFormulaBar = true, showSheetTabs = true, showThemeToggle = true, showToolbarToggle = true, initialToolbarHidden = false, onToolbarHiddenChange, persistKey = 'rn-bahi-workbook-v1', storageAdapter, enableMultiTabSync = true, user, collaborators, onPresenceChange, onOperation, style, bottomInset, readOnly = false, theme, isDark, }, ref) => {
    const { width: windowWidth, height: windowHeight } = (0, react_native_1.useWindowDimensions)();
    const isCompact = react_native_1.Platform.OS !== 'web' || windowWidth < 680;
    const initialThemeProp = isDark || theme === 'dark' ? 'dark' : 'light';
    const defaultColCount = Array.isArray(columns) ? columns.length : Math.max(1, columns);
    // Initialize workbook from persisted store -> initialSheets -> initialData
    const buildFallbackWorkbook = (0, react_1.useCallback)(() => {
        if (initialSheets && initialSheets.length > 0) {
            return {
                sheets: initialSheets.map((s) => ({
                    ...s,
                    data: { ...(s.data || {}) },
                    formats: { ...(s.formats || {}) },
                    rowCount: s.rowCount ?? rows,
                    colCount: s.colCount ?? defaultColCount,
                    selectedCell: s.selectedCell || 'A1',
                })),
                activeSheetId: initialSheets[0].id,
                zoom: 90,
                themeMode: initialThemeProp,
            };
        }
        const firstSheet = {
            id: 'sheet-1',
            name: 'Sheet1',
            data: { ...(initialData || {}) },
            formats: {},
            rowCount: rows,
            colCount: defaultColCount,
            selectedCell: 'A1',
        };
        return {
            sheets: [firstSheet],
            activeSheetId: firstSheet.id,
            zoom: 90,
            themeMode: initialThemeProp,
        };
    }, [initialSheets, initialData, rows, defaultColCount, initialThemeProp]);
    const initialWorkbook = (0, react_1.useMemo)(() => {
        const persisted = (0, storage_1.loadWorkbook)(persistKey, storageAdapter);
        if (persisted && persisted.sheets.length > 0) {
            const hasActive = persisted.sheets.some((s) => s.id === persisted.activeSheetId);
            return {
                ...persisted,
                // 75% was a shipped default (not a user choice); migrate it to the current 90% default.
                zoom: persisted.zoom === 75 ? 90 : persisted.zoom,
                activeSheetId: hasActive ? persisted.activeSheetId : persisted.sheets[0].id,
            };
        }
        return buildFallbackWorkbook();
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);
    const [sheets, setSheets] = (0, react_1.useState)(initialWorkbook.sheets);
    const [activeSheetId, setActiveSheetId] = (0, react_1.useState)(initialWorkbook.activeSheetId);
    const [zoom, setZoom] = (0, react_1.useState)(initialWorkbook.zoom || 90);
    const [themeMode, setThemeMode] = (0, react_1.useState)(initialWorkbook.themeMode || initialThemeProp);
    const [tabPresences, setTabPresences] = (0, react_1.useState)({});
    const [autofillPreviewBounds, setAutofillPreviewBounds] = (0, react_1.useState)(null);
    const [namedRanges, setNamedRanges] = (0, react_1.useState)(() => ({
        ...(initialDefinedNames || {}),
        ...(initialWorkbook.namedRanges || {}),
    }));
    const namedRangesRef = (0, react_1.useRef)(namedRanges);
    (0, react_1.useEffect)(() => {
        namedRangesRef.current = namedRanges;
    }, [namedRanges]);
    // --- Compact tools state (icon toolbar + one shared modal) ---
    const [toolbarHidden, setToolbarHidden] = (0, react_1.useState)(!!initialToolbarHidden);
    const [showFormulas, setShowFormulas] = (0, react_1.useState)(false);
    const [formulaCategory, setFormulaCategory] = (0, react_1.useState)('All');
    const [painterFormat, setPainterFormat] = (0, react_1.useState)(null);
    const painterFormatRef = (0, react_1.useRef)(null);
    const [toolModal, setToolModal] = (0, react_1.useState)(null);
    const [findText, setFindText] = (0, react_1.useState)('');
    const [replaceText, setReplaceText] = (0, react_1.useState)('');
    const [filterModalText, setFilterModalText] = (0, react_1.useState)('');
    const [condOperator, setCondOperator] = (0, react_1.useState)('gt');
    const [condValue, setCondValue] = (0, react_1.useState)('');
    const [condValue2, setCondValue2] = (0, react_1.useState)('');
    const [condColor, setCondColor] = (0, react_1.useState)('#dcfce7');
    const [valType, setValType] = (0, react_1.useState)('list');
    const [valOptions, setValOptions] = (0, react_1.useState)('');
    const [valMin, setValMin] = (0, react_1.useState)('');
    const [valMax, setValMax] = (0, react_1.useState)('');
    const [noteText, setNoteText] = (0, react_1.useState)('');
    const [linkText, setLinkText] = (0, react_1.useState)('');
    const [namedName, setNamedName] = (0, react_1.useState)('');
    const [namedRefText, setNamedRefText] = (0, react_1.useState)('');
    const [chartType, setChartType] = (0, react_1.useState)('bar');
    const [chartSelectionLabel, setChartSelectionLabel] = (0, react_1.useState)('');
    const [toolError, setToolError] = (0, react_1.useState)('');
    const instanceIdRef = (0, react_1.useRef)(`bahi-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`);
    const localPresenceTabIdRef = (0, react_1.useRef)(`${(0, storage_1.getLocalTabId)()}:${instanceIdRef.current}`);
    const sheetsRef = (0, react_1.useRef)(initialWorkbook.sheets);
    const activeSheetIdRef = (0, react_1.useRef)(initialWorkbook.activeSheetId);
    const zoomRef = (0, react_1.useRef)(initialWorkbook.zoom || 90);
    zoomRef.current = zoom;
    const themeModeRef = (0, react_1.useRef)(initialWorkbook.themeMode || initialThemeProp);
    themeModeRef.current = themeMode;
    const hasLocalEditRef = (0, react_1.useRef)(false);
    const pendingSaveRef = (0, react_1.useRef)(false);
    const applyingRemoteRef = (0, react_1.useRef)(false);
    const instanceFocusedRef = (0, react_1.useRef)(false);
    const isComposingRef = (0, react_1.useRef)(false);
    const onChangeRef = (0, react_1.useRef)(onChange);
    onChangeRef.current = onChange;
    const onSheetsChangeRef = (0, react_1.useRef)(onSheetsChange);
    onSheetsChangeRef.current = onSheetsChange;
    const onOperationRef = (0, react_1.useRef)(onOperation);
    onOperationRef.current = onOperation;
    const onPresenceChangeRef = (0, react_1.useRef)(onPresenceChange);
    onPresenceChangeRef.current = onPresenceChange;
    const readOnlyRef = (0, react_1.useRef)(readOnly);
    readOnlyRef.current = readOnly;
    const prevPersistSigRef = (0, react_1.useRef)(persistKey);
    // Sync if parent explicitly changes theme/isDark props
    (0, react_1.useEffect)(() => {
        if (isDark === undefined && theme === undefined)
            return;
        setThemeMode(isDark || theme === 'dark' ? 'dark' : 'light');
    }, [isDark, theme]);
    const darkMode = themeMode === 'dark';
    const resolvedAccent = accentColor || (darkMode ? '#6366f1' : '#4f46e5');
    // Undo/Redo stacks keyed by sheetId
    const [undoMap, setUndoMap] = (0, react_1.useState)({});
    const [redoMap, setRedoMap] = (0, react_1.useState)({});
    const undoMapRef = (0, react_1.useRef)({});
    const redoMapRef = (0, react_1.useRef)({});
    const editingCellRef = (0, react_1.useRef)(null);
    const formulaPointRef = (0, react_1.useRef)(null);
    // Local editing draft state
    const [editingCell, setEditingCell] = (0, react_1.useState)(null);
    const [inlineText, setInlineText] = (0, react_1.useState)('');
    const [formulaDraft, setFormulaDraft] = (0, react_1.useState)(null);
    const nameBoxRef = (0, react_1.useRef)(null);
    const dragOverlayRef = (0, react_1.useRef)(null);
    const [isDragOverlayActive, setIsDragOverlayActive] = (0, react_1.useState)(false);
    const [isNameBoxFocused, setIsNameBoxFocused] = (0, react_1.useState)(false);
    const [isFormulaBarFocused, setIsFormulaBarFocused] = (0, react_1.useState)(false);
    const [stickyTextColor, setStickyTextColor] = (0, react_1.useState)(null);
    const stickyTextColorRef = (0, react_1.useRef)(null);
    const [keyboardHeight, setKeyboardHeight] = (0, react_1.useState)(0);
    const [containerBottom, setContainerBottom] = (0, react_1.useState)(null);
    // Vicharhub-style collapsible Formulas Help banner & quick row adder
    const [showFormulasHelp, setShowFormulasHelp] = (0, react_1.useState)(false);
    const [hoveredFormulaName, setHoveredFormulaName] = (0, react_1.useState)(null);
    const [formulaSearch, setFormulaSearch] = (0, react_1.useState)('');
    const filteredFormulaCatalog = (0, react_1.useMemo)(() => {
        const q = formulaSearch.trim().toLowerCase();
        return constants_1.FORMULA_CATALOG.filter((item) => {
            if (formulaCategory !== 'All' && (0, constants_1.getFormulaCategory)(item.name) !== formulaCategory) {
                return false;
            }
            if (!q)
                return true;
            return (item.name.toLowerCase().includes(q) ||
                item.signature.toLowerCase().includes(q) ||
                item.description.toLowerCase().includes(q) ||
                (0, constants_1.getFormulaCategory)(item.name).toLowerCase().includes(q));
        });
    }, [formulaSearch, formulaCategory]);
    const [rowsToAddText, setRowsToAddText] = (0, react_1.useState)('10');
    // Popover / Menu states
    const [activePopover, setActivePopover] = (0, react_1.useState)('none');
    const [selectedBorderColor, setSelectedBorderColor] = (0, react_1.useState)(null);
    const [csvExportText, setCsvExportText] = (0, react_1.useState)('');
    const [exportPreviewMeta, setExportPreviewMeta] = (0, react_1.useState)({ title: 'CSV Export', filename: 'Sheet.csv', mime: 'text/csv;charset=utf-8;' });
    const [exportCopyFeedback, setExportCopyFeedback] = (0, react_1.useState)(false);
    const [stagedImportFile, setStagedImportFile] = (0, react_1.useState)(null);
    const [importTargetMode, setImportTargetMode] = (0, react_1.useState)('replace-workbook');
    const [importSeparatorMode, setImportSeparatorMode] = (0, react_1.useState)('auto');
    const [importCustomSeparator, setImportCustomSeparator] = (0, react_1.useState)('|');
    const [importConvertText, setImportConvertText] = (0, react_1.useState)(true);
    const [importOpenMenu, setImportOpenMenu] = (0, react_1.useState)('none');
    const [importError, setImportError] = (0, react_1.useState)(null);
    const [colStats, setColStats] = (0, react_1.useState)(null);
    const [contextMenu, setContextMenu] = (0, react_1.useState)(null);
    const [tooltip, setTooltip] = (0, react_1.useState)(null);
    const [tooltipWidth, setTooltipWidth] = (0, react_1.useState)(null);
    const [dropPreviewBounds, setDropPreviewBounds] = (0, react_1.useState)(null);
    const [dropRowTarget, setDropRowTarget] = (0, react_1.useState)(null);
    const [dropColTarget, setDropColTarget] = (0, react_1.useState)(null);
    const [resizeGuide, setResizeGuide] = (0, react_1.useState)(null);
    const [resizeModalState, setResizeModalState] = (0, react_1.useState)(null);
    const [menuSheetId, setMenuSheetId] = (0, react_1.useState)(null);
    const [popoverAnchor, setPopoverAnchor] = (0, react_1.useState)(null);
    const [showSheetColorPicker, setShowSheetColorPicker] = (0, react_1.useState)(false);
    const [menuFocusIdx, setMenuFocusIdx] = (0, react_1.useState)(-1);
    const [isTouchSelecting, setIsTouchSelecting] = (0, react_1.useState)(false);
    const [renamingSheetId, setRenamingSheetId] = (0, react_1.useState)(null);
    const [renameText, setRenameText] = (0, react_1.useState)('');
    // 2D Virtualization viewport & window states
    const [gridSize, setGridSize] = (0, react_1.useState)({
        width: 960,
        height: 600,
    });
    const [colWindow, setColWindow] = (0, react_1.useState)({
        start: 0,
        end: Math.min(defaultColCount - 1, 16),
    });
    const colWindowRef = (0, react_1.useRef)(colWindow);
    colWindowRef.current = colWindow;
    const [rowWindow, setRowWindow] = (0, react_1.useState)({
        start: 0,
        end: Math.min(rows - 1, 36),
    });
    const rowWindowRef = (0, react_1.useRef)(rowWindow);
    rowWindowRef.current = rowWindow;
    // Refs
    const containerRef = (0, react_1.useRef)(null);
    const flatListRef = (0, react_1.useRef)(null);
    const rowHeaderScrollRef = (0, react_1.useRef)(null);
    const horizontalScrollRef = (0, react_1.useRef)(null);
    const formulaInputRef = (0, react_1.useRef)(null);
    const inlineInputRef = (0, react_1.useRef)(null);
    const isFormulaBarFocusedRef = (0, react_1.useRef)(false);
    const activePopoverRef = (0, react_1.useRef)(activePopover);
    activePopoverRef.current = activePopover;
    const toolModalRef = (0, react_1.useRef)(toolModal);
    toolModalRef.current = toolModal;
    const contextMenuRef = (0, react_1.useRef)(contextMenu);
    contextMenuRef.current = contextMenu;
    const suppressBlurExitRef = (0, react_1.useRef)(false);
    const pendingEditRestoreRef = (0, react_1.useRef)(null);
    const lastTapRef = (0, react_1.useRef)({ cellId: '', time: 0 });
    const inlineTextRef = (0, react_1.useRef)('');
    const formulaDraftRef = (0, react_1.useRef)(null);
    const formulaEnterHandledRef = (0, react_1.useRef)(false);
    const scrollXRef = (0, react_1.useRef)(0);
    const scrollYRef = (0, react_1.useRef)(0);
    const clipboardRef = (0, react_1.useRef)(null);
    const isDraggingRef = (0, react_1.useRef)(false);
    const dragAnchorRef = (0, react_1.useRef)(null);
    const dragMovedRef = (0, react_1.useRef)(false);
    const lastDragHoverRef = (0, react_1.useRef)(null);
    const suppressNextPressRef = (0, react_1.useRef)(false);
    const rowDragAnchorRef = (0, react_1.useRef)(null);
    const colDragAnchorRef = (0, react_1.useRef)(null);
    const touchSelectingRef = (0, react_1.useRef)(false);
    const sheetLongPressAtRef = (0, react_1.useRef)(0);
    const menuOpenedAtRef = (0, react_1.useRef)(0);
    const menuOpenedViaTouchRef = (0, react_1.useRef)(false);
    const lastMenuCellIdRef = (0, react_1.useRef)(null);
    const touchAnchorRef = (0, react_1.useRef)(null);
    const touchHoldPointRef = (0, react_1.useRef)(null);
    const touchDragMovedRef = (0, react_1.useRef)(false);
    const gridRightPaneRef = (0, react_1.useRef)(null);
    const gridPaneOriginRef = (0, react_1.useRef)({ x: 0, y: 0 });
    const dragOverlayActiveRef = (0, react_1.useRef)(false);
    const activeSelectionDragRef = (0, react_1.useRef)(null);
    const dragPointerRef = (0, react_1.useRef)(null);
    const dragStartPointerRef = (0, react_1.useRef)(null);
    const dragMoveRafRef = (0, react_1.useRef)(null);
    const autoScrollRafRef = (0, react_1.useRef)(null);
    const autoScrollLastTsRef = (0, react_1.useRef)(0);
    const handleWebKeyDownRef = (0, react_1.useRef)(() => { });
    const moveDragRef = (0, react_1.useRef)(null);
    const tooltipTimerRef = (0, react_1.useRef)(null);
    const menuFocusIdxRef = (0, react_1.useRef)(-1);
    menuFocusIdxRef.current = menuFocusIdx;
    const menuScrollRef = (0, react_1.useRef)(null);
    const menuScrollOffsetRef = (0, react_1.useRef)(0);
    const menuScrollViewportHRef = (0, react_1.useRef)(260);
    const menuItemPosRef = (0, react_1.useRef)({});
    const menuSubGridYRef = (0, react_1.useRef)(0);
    const menuControllerRef = (0, react_1.useRef)(null);
    if (activePopover === 'none' && !contextMenu) {
        menuControllerRef.current = null;
    }
    const activeSheet = (0, react_1.useMemo)(() => sheets.find((s) => s.id === activeSheetId) || sheets[0], [sheets, activeSheetId]);
    const currentRows = activeSheet.rowCount ?? rows;
    const currentCols = activeSheet.colCount ?? defaultColCount;
    const colLetters = (0, react_1.useMemo)(() => {
        if (Array.isArray(columns)) {
            if (currentCols <= columns.length)
                return columns.slice(0, currentCols);
            const extra = Array.from({ length: currentCols - columns.length }, (_, i) => (0, formulaEngine_1.colIndexToLetter)(columns.length + i));
            return [...columns, ...extra];
        }
        return Array.from({ length: currentCols }, (_, i) => (0, formulaEngine_1.colIndexToLetter)(i));
    }, [columns, currentCols]);
    const rowIndices = (0, react_1.useMemo)(() => Array.from({ length: currentRows }, (_, i) => i + 1), [currentRows]);
    const selectedCell = activeSheet.selectedCell || 'A1';
    const selectionEnd = activeSheet.selectionEnd;
    const data = activeSheet.data;
    const formats = activeSheet.formats;
    const zoomScale = zoom / 100;
    const scaledCellWidth = snapLayoutPx(cellWidth * zoomScale);
    const scaledCellHeight = snapLayoutPx(cellHeight * zoomScale);
    const scaledHeaderWidth = snapLayoutPx(headerWidth * zoomScale);
    const scaledCellWidthRef = (0, react_1.useRef)(scaledCellWidth);
    const scaledCellHeightRef = (0, react_1.useRef)(scaledCellHeight);
    scaledCellWidthRef.current = scaledCellWidth;
    scaledCellHeightRef.current = scaledCellHeight;
    const sheetColWidths = activeSheet.colWidths;
    const sheetRowHeights = activeSheet.rowHeights;
    const scaledColWidths = (0, react_1.useMemo)(() => {
        const arr = new Array(currentCols);
        for (let i = 0; i < currentCols; i++) {
            const base = sheetColWidths?.[i];
            arr[i] = typeof base === 'number' && base > 0 ? snapLayoutPx(base * zoomScale) : scaledCellWidth;
        }
        return arr;
    }, [currentCols, sheetColWidths, zoomScale, scaledCellWidth]);
    const colOffsets = (0, react_1.useMemo)(() => {
        const offs = new Array(currentCols + 1);
        offs[0] = 0;
        for (let i = 0; i < currentCols; i++) {
            offs[i + 1] = offs[i] + scaledColWidths[i];
        }
        return offs;
    }, [currentCols, scaledColWidths]);
    const scaledRowHeights = (0, react_1.useMemo)(() => {
        const arr = new Array(currentRows);
        for (let i = 0; i < currentRows; i++) {
            const base = sheetRowHeights?.[i + 1];
            arr[i] = typeof base === 'number' && base > 0 ? snapLayoutPx(base * zoomScale) : scaledCellHeight;
        }
        // Wrapped cells grow their row unless an explicit height is set,
        // so wrapped text no longer spills over the rows below.
        if (formats) {
            for (const [cellId, fmt] of Object.entries(formats)) {
                if (!fmt?.wrapText)
                    continue;
                const parsed = (0, formulaEngine_1.parseCellId)(cellId);
                if (!parsed)
                    continue;
                if (typeof sheetRowHeights?.[parsed.row] === 'number')
                    continue;
                const text = data?.[cellId] ?? '';
                if (!text || text.startsWith('='))
                    continue;
                const colW = scaledColWidths[parsed.colIndex] ?? scaledCellWidth;
                const fontPx = Math.max(9, Math.round(((fmt.fontSize ?? 12) * 1.3) * zoomScale));
                const charsPerLine = Math.max(4, Math.floor((colW - 16) / (fontPx * 0.5)));
                let lines = 0;
                for (const seg of String(text).split('\n')) {
                    lines += Math.max(1, Math.ceil(seg.length / charsPerLine));
                }
                const needed = Math.min(scaledCellHeight * 12, Math.ceil(lines * fontPx * 1.35) + 8);
                const idx = parsed.row - 1;
                if (idx >= 0 && idx < arr.length && needed > arr[idx])
                    arr[idx] = needed;
            }
        }
        return arr;
    }, [currentRows, sheetRowHeights, zoomScale, scaledCellHeight, formats, data, scaledColWidths, scaledCellWidth]);
    const rowOffsets = (0, react_1.useMemo)(() => {
        const offs = new Array(currentRows + 1);
        offs[0] = 0;
        for (let i = 0; i < currentRows; i++) {
            offs[i + 1] = offs[i] + scaledRowHeights[i];
        }
        return offs;
    }, [currentRows, scaledRowHeights]);
    // Recompute visible col/row windows when viewport, zoom, sizes, or row/col counts change
    (0, react_1.useEffect)(() => {
        const nextColWin = computeVisibleOffsetWindow(colOffsets, scrollXRef.current, gridSize.width, currentCols, OVERSCAN_COLS);
        setColWindow((prev) => prev.start === nextColWin.start && prev.end === nextColWin.end ? prev : nextColWin);
        // Row window is recomputed after displayedRowNums (freeze/filter) is derived below.
    }, [gridSize.width, colOffsets, currentCols]);
    // Re-hydrate on persistKey / storageAdapter changes (supports Expo AsyncStorage/MMKV)
    (0, react_1.useEffect)(() => {
        let cancelled = false;
        const keyChanged = prevPersistSigRef.current !== persistKey;
        prevPersistSigRef.current = persistKey;
        if (keyChanged) {
            hasLocalEditRef.current = false;
            pendingSaveRef.current = false;
            const syncLoaded = (0, storage_1.loadWorkbook)(persistKey, storageAdapter);
            const nextWb = syncLoaded && syncLoaded.sheets.length > 0 ? syncLoaded : buildFallbackWorkbook();
            const hasActive = nextWb.sheets.some((s) => s.id === nextWb.activeSheetId);
            const safeActiveId = hasActive ? nextWb.activeSheetId : nextWb.sheets[0].id;
            applyingRemoteRef.current = true;
            sheetsRef.current = nextWb.sheets;
            activeSheetIdRef.current = safeActiveId;
            setSheets(nextWb.sheets);
            setActiveSheetId(safeActiveId);
            setNamedRanges(nextWb.namedRanges ? { ...nextWb.namedRanges } : {});
            if (nextWb.zoom)
                setZoom(nextWb.zoom);
            if (nextWb.themeMode)
                setThemeMode(nextWb.themeMode);
            setTimeout(() => { applyingRemoteRef.current = false; }, 0);
        }
        if (persistKey && storageAdapter) {
            (0, storage_1.loadWorkbookAsync)(persistKey, storageAdapter)
                .then((loaded) => {
                if (cancelled || !loaded || loaded.sheets.length === 0 || hasLocalEditRef.current)
                    return;
                const hasActive = loaded.sheets.some((s) => s.id === loaded.activeSheetId);
                const safeActiveId = hasActive ? loaded.activeSheetId : loaded.sheets[0].id;
                applyingRemoteRef.current = true;
                sheetsRef.current = loaded.sheets;
                activeSheetIdRef.current = safeActiveId;
                setSheets(loaded.sheets);
                setActiveSheetId(safeActiveId);
                setNamedRanges(loaded.namedRanges ? { ...loaded.namedRanges } : {});
                if (loaded.zoom)
                    setZoom(loaded.zoom);
                if (loaded.themeMode)
                    setThemeMode(loaded.themeMode);
                setTimeout(() => { applyingRemoteRef.current = false; }, 0);
            })
                .catch(() => { });
        }
        return () => { cancelled = true; };
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [persistKey, storageAdapter]);
    // Persist ONLY when local edits are pending (prevents idle-tab clobbering)
    (0, react_1.useEffect)(() => {
        if (pendingSaveRef.current && !applyingRemoteRef.current) {
            pendingSaveRef.current = false;
            (0, storage_1.saveWorkbook)(persistKey, { sheets, activeSheetId, zoom, themeMode, namedRanges }, storageAdapter);
        }
        if (onSheetsChange) {
            onSheetsChange(sheets, activeSheetId);
        }
    }, [sheets, activeSheetId, zoom, themeMode, namedRanges, persistKey, storageAdapter, onSheetsChange]);
    // Cross-tab & in-process real-time sync (BroadcastChannel + storage + presence)
    (0, react_1.useEffect)(() => {
        if (!persistKey || !enableMultiTabSync)
            return;
        return (0, storage_1.subscribeWorkbookSync)(persistKey, (ev) => {
            if (ev.type === 'presence') {
                const p = ev.presence;
                if (!p || p.tabId === localPresenceTabIdRef.current)
                    return;
                const now = Date.now();
                setTabPresences((prev) => {
                    const next = {};
                    for (const [k, ex] of Object.entries(prev)) {
                        if (now - (ex.updatedAt || 0) < 30000)
                            next[k] = ex;
                    }
                    next[p.tabId || p.user.id] = p;
                    return next;
                });
                return;
            }
            if (ev.senderId === (0, storage_1.getLocalTabId)())
                return;
            if (ev.type === 'clear') {
                const fallback = buildFallbackWorkbook();
                applyingRemoteRef.current = true;
                sheetsRef.current = fallback.sheets;
                activeSheetIdRef.current = fallback.activeSheetId;
                setSheets(fallback.sheets);
                setActiveSheetId(fallback.activeSheetId);
                setNamedRanges({});
                setTimeout(() => { applyingRemoteRef.current = false; }, 0);
                return;
            }
            if (ev.type === 'workbook' && ev.workbook && ev.workbook.sheets.length > 0) {
                const incoming = ev.workbook;
                const prevById = new Map(sheetsRef.current.map((s) => [s.id, s]));
                const nextSheets = incoming.sheets.map((rs) => {
                    const localSheet = prevById.get(rs.id);
                    const maxR = rs.rowCount ?? rows;
                    const maxC = rs.colCount ?? defaultColCount;
                    const clampCell = (id) => {
                        if (!id)
                            return undefined;
                        const p = (0, formulaEngine_1.parseCellId)(id);
                        if (!p)
                            return 'A1';
                        return `${(0, formulaEngine_1.colIndexToLetter)(Math.min(maxC - 1, Math.max(0, p.colIndex)))}${Math.min(maxR, Math.max(1, p.row))}`;
                    };
                    return {
                        ...rs,
                        data: { ...(rs.data || {}) },
                        formats: { ...(rs.formats || {}) },
                        colWidths: rs.colWidths ? { ...rs.colWidths } : undefined,
                        rowHeights: rs.rowHeights ? { ...rs.rowHeights } : undefined,
                        selectedCell: localSheet ? clampCell(localSheet.selectedCell) || 'A1' : rs.selectedCell || 'A1',
                        selectionEnd: localSheet ? clampCell(localSheet.selectionEnd) : rs.selectionEnd,
                    };
                });
                const curActiveId = activeSheetIdRef.current;
                const activeExists = nextSheets.some((s) => s.id === curActiveId);
                const nextActiveId = activeExists
                    ? curActiveId
                    : nextSheets.some((s) => s.id === incoming.activeSheetId)
                        ? incoming.activeSheetId
                        : nextSheets[0].id;
                applyingRemoteRef.current = true;
                sheetsRef.current = nextSheets;
                activeSheetIdRef.current = nextActiveId;
                setSheets(nextSheets);
                setNamedRanges(incoming.namedRanges ? { ...incoming.namedRanges } : {});
                if (!activeExists)
                    setActiveSheetId(nextActiveId);
                setTimeout(() => { applyingRemoteRef.current = false; }, 0);
            }
        });
    }, [persistKey, enableMultiTabSync, buildFallbackWorkbook, rows, defaultColCount]);
    // Handle Web mousemove & mouseup to finalize drag selection, border drag-to-move, and col/row resize
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const g = globalThis;
        const onMouseMove = (e) => {
            const drag = moveDragRef.current;
            if (drag) {
                const st = stateRef.current;
                if (drag.kind === 'col-resize') {
                    const z = st.zoomScale || 1;
                    const nextW = Math.round(Math.max(44, Math.min(640, drag.startWidth + (e.clientX - drag.startX) / z)));
                    if (nextW !== drag.currentWidth) {
                        drag.currentWidth = nextW;
                    }
                    const colStart = st.colOffsets[drag.colIndex] ?? 0;
                    const pos = Math.max(20, colStart + Math.round(drag.currentWidth * z) - scrollXRef.current);
                    setResizeGuide({ kind: 'col', pos, sizePx: drag.currentWidth });
                    return;
                }
                if (drag.kind === 'row-resize') {
                    const z = st.zoomScale || 1;
                    const nextH = Math.round(Math.max(24, Math.min(320, drag.startHeight + (e.clientY - drag.startY) / z)));
                    if (nextH !== drag.currentHeight) {
                        drag.currentHeight = nextH;
                    }
                    const rowStart = st.rowOffsets[drag.rowNum - 1] ?? 0;
                    const pos = Math.max(st.scaledCellHeight + 12, rowStart + Math.round(drag.currentHeight * z) - scrollYRef.current + st.scaledCellHeight);
                    setResizeGuide({ kind: 'row', pos, sizePx: drag.currentHeight });
                    return;
                }
                // Autofill, cell-move, row-move, and col-move share the rAF pointer + edge auto-scroll engine.
                dragPointerRef.current = { px: e.clientX, py: e.clientY };
                if (!dragStartPointerRef.current) {
                    dragStartPointerRef.current = { px: e.clientX, py: e.clientY };
                }
                schedulePointerDragUpdateRef.current();
                ensureAutoScrollLoopRef.current();
                return;
            }
            if (isDraggingRef.current && activeSelectionDragRef.current) {
                dragPointerRef.current = { px: e.clientX, py: e.clientY };
                if (!dragStartPointerRef.current) {
                    dragStartPointerRef.current = { px: e.clientX, py: e.clientY };
                }
                schedulePointerDragUpdateRef.current();
                ensureAutoScrollLoopRef.current();
            }
        };
        const onMouseUp = () => {
            stopDragLoopsRef.current();
            dragPointerRef.current = null;
            dragStartPointerRef.current = null;
            if (moveDragRef.current) {
                const drag = moveDragRef.current;
                moveDragRef.current = null;
                setDropPreviewBounds(null);
                setDropRowTarget(null);
                setDropColTarget(null);
                setResizeGuide(null);
                suppressNextPressRef.current = true;
                setTimeout(() => {
                    suppressNextPressRef.current = false;
                }, 60);
                if (drag.kind === 'cell') {
                    if (drag.destCol !== drag.sourceBounds.minCol || drag.destRow !== drag.sourceBounds.minRow) {
                        stateRef.current.commitCellRangeMove(drag.sourceBounds, drag.destCol, drag.destRow);
                    }
                }
                else if (drag.kind === 'row') {
                    if (drag.destRow !== drag.startRow) {
                        stateRef.current.commitRowBlockMove(drag.startRow, drag.count, drag.destRow);
                    }
                }
                else if (drag.kind === 'col') {
                    if (drag.destCol !== drag.startCol) {
                        stateRef.current.commitColBlockMove(drag.startCol, drag.count, drag.destCol);
                    }
                }
                else if (drag.kind === 'col-resize') {
                    if (drag.currentWidth !== drag.startWidth) {
                        stateRef.current.setColWidthsBase([drag.colIndex], drag.currentWidth);
                    }
                }
                else if (drag.kind === 'row-resize') {
                    if (drag.currentHeight !== drag.startHeight) {
                        stateRef.current.setRowHeightsBase([drag.rowNum], drag.currentHeight);
                    }
                }
                else if (drag.kind === 'autofill') {
                    clearDragVisualsRef.current();
                    setIsTouchSelecting(false);
                    setAutofillPreviewBounds(null);
                    if (drag.targetBounds.minCol !== drag.sourceBounds.minCol ||
                        drag.targetBounds.maxCol !== drag.sourceBounds.maxCol ||
                        drag.targetBounds.minRow !== drag.sourceBounds.minRow ||
                        drag.targetBounds.maxRow !== drag.sourceBounds.maxRow) {
                        stateRef.current.commitAutofillRange(drag.sourceBounds, drag.targetBounds);
                    }
                }
                return;
            }
            if (isDraggingRef.current) {
                isDraggingRef.current = false;
                rowDragAnchorRef.current = null;
                colDragAnchorRef.current = null;
                const hadMoved = dragMovedRef.current || Boolean(activeSelectionDragRef.current?.moved);
                commitSelectionDragRef.current();
                if (hadMoved) {
                    suppressNextPressRef.current = true;
                    setTimeout(() => {
                        suppressNextPressRef.current = false;
                    }, 60);
                }
                dragMovedRef.current = false;
                lastDragHoverRef.current = null;
            }
        };
        g.addEventListener?.('mousemove', onMouseMove);
        g.addEventListener?.('mouseup', onMouseUp);
        return () => {
            stopDragLoopsRef.current();
            g.removeEventListener?.('mousemove', onMouseMove);
            g.removeEventListener?.('mouseup', onMouseUp);
        };
    }, []);
    // Flush storage ONLY on unmount, pagehide/beforeunload, or visibility === 'hidden'
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS === 'web') {
            const g = globalThis;
            const handleUnloadFlush = () => (0, storage_1.flushWorkbook)(persistKey, storageAdapter);
            const handleVisibilityFlush = () => {
                if (g.document?.visibilityState === 'hidden') {
                    (0, storage_1.flushWorkbook)(persistKey, storageAdapter);
                }
            };
            g.addEventListener?.('beforeunload', handleUnloadFlush);
            g.addEventListener?.('pagehide', handleUnloadFlush);
            g.document?.addEventListener?.('visibilitychange', handleVisibilityFlush);
            return () => {
                handleUnloadFlush();
                g.removeEventListener?.('beforeunload', handleUnloadFlush);
                g.removeEventListener?.('pagehide', handleUnloadFlush);
                g.document?.removeEventListener?.('visibilitychange', handleVisibilityFlush);
            };
        }
        return () => {
            (0, storage_1.flushWorkbook)(persistKey, storageAdapter);
        };
    }, [persistKey, storageAdapter]);
    // Cross-sheet map for formulas like =Sheet2!A1 (stabilized by sheet name + data ref so cursor moves do not recompute 2000+ cells)
    const prevSheetsByNameRef = (0, react_1.useRef)({ sigs: [], map: {} });
    const sheetsByName = (0, react_1.useMemo)(() => {
        const prev = prevSheetsByNameRef.current;
        const prevSigs = prev?.sigs;
        const same = !!prevSigs &&
            prevSigs.length === sheets.length &&
            sheets.every((s, idx) => prevSigs[idx].name === s.name && prevSigs[idx].data === s.data);
        if (same)
            return prev.map;
        const map = {};
        const sigs = [];
        for (const s of sheets) {
            map[s.name] = s.data;
            sigs.push({ name: s.name, data: s.data });
        }
        prevSheetsByNameRef.current = { sigs, map };
        return map;
    }, [sheets]);
    // Compute all formulas on active sheet once per data commit
    const computedValues = (0, react_1.useMemo)(() => {
        if (!enableFormulas)
            return data;
        return (0, formulaEngine_1.computeSheetValues)(data, sheetsByName, activeSheet.name, namedRanges);
    }, [enableFormulas, data, sheetsByName, activeSheet.name, namedRanges]);
    const latestDataRef = (0, react_1.useRef)(data);
    const latestComputedRef = (0, react_1.useRef)(computedValues);
    const onSelectCellRef = (0, react_1.useRef)(onSelectCell);
    latestDataRef.current = data;
    latestComputedRef.current = computedValues;
    onSelectCellRef.current = onSelectCell;
    const selectionBounds = (0, react_1.useMemo)(() => getSelectionBounds(selectedCell, selectionEnd), [selectedCell, selectionEnd]);
    const selectedParsed = (0, react_1.useMemo)(() => (0, formulaEngine_1.parseCellId)(selectedCell), [selectedCell]);
    // --- Freeze panes + AutoFilter: rows shown in the scrolling list ---
    const freezeCount = Math.min(Math.max(0, activeSheet.freezeRows || 0), Math.max(0, currentRows - 1));
    const frozenRowNums = (0, react_1.useMemo)(() => Array.from({ length: freezeCount }, (_, i) => i + 1), [freezeCount]);
    const displayedRowNums = (0, react_1.useMemo)(() => {
        const rest = rowIndices.slice(freezeCount);
        const f = activeSheet.filterState;
        if (!f || !f.text.trim())
            return rest;
        const letter = (0, formulaEngine_1.colIndexToLetter)(Math.max(0, f.colIndex));
        const q = f.text.trim().toLowerCase();
        return rest.filter((r) => String(computedValues[`${letter}${r}`] ?? data[`${letter}${r}`] ?? '')
            .toLowerCase()
            .includes(q));
    }, [rowIndices, freezeCount, activeSheet.filterState, computedValues, data]);
    const displayedOffsets = (0, react_1.useMemo)(() => {
        const offs = new Array(displayedRowNums.length + 1);
        offs[0] = 0;
        for (let i = 0; i < displayedRowNums.length; i++) {
            const rn = displayedRowNums[i];
            offs[i + 1] = offs[i] + (scaledRowHeights[rn - 1] ?? scaledCellHeight);
        }
        return offs;
    }, [displayedRowNums, scaledRowHeights, scaledCellHeight]);
    const displayedTotalHeight = displayedOffsets[displayedRowNums.length] ?? 0;
    const frozenTotalHeight = rowOffsets[freezeCount] ?? 0;
    (0, react_1.useEffect)(() => {
        const nextRowWin = computeVisibleOffsetWindow(displayedOffsets, scrollYRef.current, gridSize.height, displayedRowNums.length, OVERSCAN_ROWS);
        setRowWindow((prev) => prev.start === nextRowWin.start && prev.end === nextRowWin.end ? prev : nextRowWin);
    }, [gridSize.height, displayedOffsets, displayedRowNums.length]);
    const localPresenceSnapshot = (0, react_1.useMemo)(() => ({
        user: user || {
            id: localPresenceTabIdRef.current,
            name: `Tab ${instanceIdRef.current.slice(-4)}`,
            color: resolvedAccent,
        },
        tabId: localPresenceTabIdRef.current,
        sheetId: activeSheetId,
        selectedCell,
        selectionEnd,
        editingCell: editingCell || undefined,
        updatedAt: Date.now(),
    }), [user, resolvedAccent, activeSheetId, selectedCell, selectionEnd, editingCell]);
    const localPresenceRef = (0, react_1.useRef)(localPresenceSnapshot);
    localPresenceRef.current = localPresenceSnapshot;
    (0, react_1.useEffect)(() => {
        onPresenceChangeRef.current?.(localPresenceSnapshot);
        if (persistKey && enableMultiTabSync) {
            (0, storage_1.broadcastTabPresence)(persistKey, localPresenceSnapshot);
        }
    }, [localPresenceSnapshot, persistKey, enableMultiTabSync]);
    const { collaboratorsByCell, collaboratorsBySheet } = (0, react_1.useMemo)(() => {
        const byCell = {};
        const bySheet = {};
        const seenKey = new Set();
        const all = [...(collaborators || []), ...Object.values(tabPresences)];
        const now = Date.now();
        for (const c of all) {
            if (!c || !c.user)
                continue;
            if (c.tabId && c.tabId === localPresenceTabIdRef.current)
                continue;
            if (!c.tabId && user?.id && c.user.id === user.id)
                continue;
            if (c.updatedAt && now - c.updatedAt > 60000)
                continue;
            const dedup = c.tabId || c.user.id;
            if (seenKey.has(dedup))
                continue;
            seenKey.add(dedup);
            const sId = c.sheetId || activeSheetId;
            if (!bySheet[sId])
                bySheet[sId] = [];
            bySheet[sId].push(c);
            if (sId === activeSheetId && c.selectedCell) {
                if (!byCell[c.selectedCell])
                    byCell[c.selectedCell] = [];
                byCell[c.selectedCell].push(c);
            }
        }
        return { collaboratorsByCell: byCell, collaboratorsBySheet: bySheet };
    }, [collaborators, tabPresences, activeSheetId, user?.id]);
    (0, react_1.useEffect)(() => {
        rowHeaderScrollRef.current?.scrollTo({ y: scrollYRef.current, animated: false });
    }, [zoom, activeSheetId]);
    const editingParsed = (0, react_1.useMemo)(() => (editingCell ? (0, formulaEngine_1.parseCellId)(editingCell) : null), [editingCell]);
    // Vicharhub-inspired crisp Zinc + Indigo/Emerald Palette
    const palette = (0, react_1.useMemo)(() => ({
        bg: darkMode ? '#09090b' : '#ffffff',
        toolbarBg: darkMode ? '#18181b' : '#f4f4f5',
        toolbarBtnBg: darkMode ? '#27272a' : '#ffffff',
        toolbarBorder: darkMode ? '#27272a' : '#e4e4e7',
        toolbarDivider: darkMode ? '#3f3f46' : '#d4d4d8',
        toolbarIcon: darkMode ? '#e4e4e7' : '#27272a',
        toolbarActiveBg: darkMode ? 'rgba(99, 102, 241, 0.28)' : '#e0e7ff',
        toolbarActiveText: darkMode ? '#a5b4fc' : '#4338ca',
        formulaBarBg: darkMode ? '#09090b' : '#ffffff',
        border: darkMode ? '#27272a' : '#e4e4e7',
        gridBorder: darkMode ? '#2e2e33' : '#d4d4d8',
        headerBg: darkMode ? '#09090b' : '#f4f4f5',
        headerText: darkMode ? '#a1a1aa' : '#52525b',
        activeHeaderBg: darkMode ? 'rgba(99, 102, 241, 0.25)' : '#e0e7ff',
        activeHeaderText: darkMode ? '#c7d2fe' : '#3730a3',
        cellBg: darkMode ? '#18181b' : '#ffffff',
        cellText: darkMode ? '#f4f4f5' : '#18181b',
        selectedRangeBg: darkMode ? 'rgba(99, 102, 241, 0.20)' : 'rgba(79, 70, 229, 0.08)',
        selectionBorder: resolvedAccent,
        formulaText: darkMode ? '#f4f4f5' : '#18181b',
        errorText: '#ef4444',
        sheetBarBg: darkMode ? '#18181b' : '#f4f4f5',
        sheetTabActiveBg: darkMode ? '#09090b' : '#ffffff',
        sheetTabInactiveBg: darkMode ? '#27272a' : '#e4e4e7',
        sheetTabActiveText: darkMode ? '#f4f4f5' : '#18181b',
        sheetTabText: darkMode ? '#a1a1aa' : '#52525b',
        emeraldAccent: darkMode ? '#34d399' : '#059669',
        popoverBg: darkMode ? '#18181b' : '#ffffff',
        inputBg: darkMode ? '#18181b' : '#fafafa',
        mutedText: darkMode ? '#a1a1aa' : '#71717a',
        helpBg: darkMode ? 'rgba(49, 46, 129, 0.22)' : '#eef2ff',
        helpBorder: darkMode ? '#312e81' : '#c7d2fe',
        helpTitle: darkMode ? '#a5b4fc' : '#312e81',
    }), [darkMode, resolvedAccent]);
    const focusGridContainer = (0, react_1.useCallback)(() => {
        if (react_native_1.Platform.OS === 'web') {
            requestAnimationFrame(() => {
                const doc = globalThis.document;
                const active = doc?.activeElement;
                const tag = active?.tagName?.toUpperCase?.();
                if (active && active !== doc.body && tag !== 'INPUT' && tag !== 'TEXTAREA' && !active.isContentEditable) {
                    active.blur?.();
                }
                containerRef.current?.focus?.();
            });
        }
    }, []);
    // --- History / Mutation Helpers ---
    const pushUndoSnapshot = (0, react_1.useCallback)((sheetId, snapshot) => {
        const curUndo = undoMapRef.current;
        const stack = curUndo[sheetId] || [];
        const nextUndo = {
            ...curUndo,
            [sheetId]: [
                ...stack.slice(-49),
                {
                    data: { ...snapshot.data },
                    formats: { ...snapshot.formats },
                    colWidths: snapshot.colWidths ? { ...snapshot.colWidths } : undefined,
                    rowHeights: snapshot.rowHeights ? { ...snapshot.rowHeights } : undefined,
                },
            ],
        };
        const nextRedo = { ...redoMapRef.current, [sheetId]: [] };
        undoMapRef.current = nextUndo;
        redoMapRef.current = nextRedo;
        setUndoMap(nextUndo);
        setRedoMap(nextRedo);
    }, []);
    const emitLocalOperation = (0, react_1.useCallback)((opWithoutBase) => {
        if (applyingRemoteRef.current || !onOperationRef.current)
            return;
        const op = {
            ...opWithoutBase,
            actorId: user?.id || localPresenceTabIdRef.current,
            timestamp: Date.now(),
        };
        onOperationRef.current(op);
    }, [user?.id]);
    const commitSheetsSync = (0, react_1.useCallback)((nextSheets, nextActiveId, opts = {}) => {
        const safeSheets = nextSheets.length > 0 ? nextSheets : sheetsRef.current;
        let resolvedActiveId = nextActiveId ?? activeSheetIdRef.current;
        if (!safeSheets.some((s) => s.id === resolvedActiveId)) {
            resolvedActiveId = safeSheets[0].id;
        }
        sheetsRef.current = safeSheets;
        activeSheetIdRef.current = resolvedActiveId;
        if (!opts.isRemote && !opts.skipPersist) {
            hasLocalEditRef.current = true;
            pendingSaveRef.current = true;
        }
        setSheets(safeSheets);
        setActiveSheetId(resolvedActiveId);
    }, []);
    const updateSheetById = (0, react_1.useCallback)((sheetId, updater, recordUndo = false) => {
        const curSheets = sheetsRef.current;
        const target = curSheets.find((s) => s.id === sheetId);
        if (!target)
            return;
        if (recordUndo) {
            pushUndoSnapshot(target.id, {
                data: target.data,
                formats: target.formats,
                colWidths: target.colWidths,
                rowHeights: target.rowHeights,
                mergedCells: target.mergedCells,
                conditionalFormats: target.conditionalFormats,
                dataValidations: target.dataValidations,
                freezeRows: target.freezeRows,
                filterState: target.filterState,
                sheetProtection: target.sheetProtection,
            });
        }
        const next = updater(target);
        if (next === target)
            return;
        const nextSheets = curSheets.map((s) => (s.id === sheetId ? next : s));
        const contentMutated = next.data !== target.data ||
            next.formats !== target.formats ||
            next.colWidths !== target.colWidths ||
            next.rowHeights !== target.rowHeights ||
            next.rowCount !== target.rowCount ||
            next.colCount !== target.colCount ||
            next.name !== target.name ||
            next.tabColor !== target.tabColor ||
            next.mergedCells !== target.mergedCells ||
            next.conditionalFormats !== target.conditionalFormats ||
            next.dataValidations !== target.dataValidations ||
            next.freezeRows !== target.freezeRows ||
            next.filterState !== target.filterState ||
            next.sheetProtection !== target.sheetProtection;
        commitSheetsSync(nextSheets, undefined, { skipPersist: !contentMutated });
        if (next.data !== target.data || next.formats !== target.formats) {
            onChangeRef.current?.(next.data, next);
            if (!applyingRemoteRef.current && onOperationRef.current) {
                const changedCells = {};
                const changedFormats = {};
                const allDataKeys = new Set([...Object.keys(target.data), ...Object.keys(next.data)]);
                for (const k of allDataKeys) {
                    if ((target.data[k] || '') !== (next.data[k] || '')) {
                        changedCells[k] = next.data[k] ?? null;
                    }
                }
                const allFmtKeys = new Set([...Object.keys(target.formats), ...Object.keys(next.formats)]);
                for (const k of allFmtKeys) {
                    if (target.formats[k] !== next.formats[k]) {
                        changedFormats[k] = next.formats[k] ?? null;
                    }
                }
                if (Object.keys(changedCells).length > 0 || Object.keys(changedFormats).length > 0) {
                    emitLocalOperation({
                        type: 'set_cells',
                        sheetId: next.id,
                        cells: changedCells,
                        formats: Object.keys(changedFormats).length > 0 ? changedFormats : undefined,
                    });
                }
            }
        }
    }, [commitSheetsSync, emitLocalOperation, pushUndoSnapshot]);
    const updateActiveSheet = (0, react_1.useCallback)((updater, recordUndo = false) => {
        const curId = activeSheetIdRef.current;
        const target = sheetsRef.current.find((s) => s.id === curId) || sheetsRef.current[0];
        if (!target)
            return;
        updateSheetById(target.id, updater, recordUndo);
    }, [updateSheetById]);
    const writeCellValueWithStickyColor = (0, react_1.useCallback)((s, cellId, val) => {
        const existing = s.data[cellId] || '';
        const stickyColor = stickyTextColorRef.current;
        const curFmt = s.formats[cellId];
        const cellBg = curFmt?.bgColor || (themeModeRef.current === 'dark' ? '#18181b' : '#ffffff');
        const applySticky = Boolean(stickyColor) &&
            val !== '' &&
            !curFmt?.textColor &&
            stickyColor.toLowerCase() !== cellBg.toLowerCase();
        if (existing === val && !applySticky)
            return s;
        const nextData = { ...s.data };
        if (val === '')
            delete nextData[cellId];
        else
            nextData[cellId] = val;
        if (!applySticky) {
            return { ...s, data: nextData };
        }
        return {
            ...s,
            data: nextData,
            formats: {
                ...s.formats,
                [cellId]: { ...(curFmt || {}), textColor: stickyColor },
            },
        };
    }, []);
    const setCellValueDirect = (0, react_1.useCallback)((cellId, val, withUndo = true, bypassLock = false) => {
        if (readOnlyRef.current)
            return;
        if (!bypassLock) {
            const sheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            if (sheet && isCellLockedOnSheet(sheet, cellId))
                return;
        }
        updateActiveSheet((s) => writeCellValueWithStickyColor(s, cellId, val), withUndo);
    }, [updateActiveSheet, writeCellValueWithStickyColor]);
    const commitPendingEdits = (0, react_1.useCallback)((keepEditing = false) => {
        const stayEditing = keepEditing === true;
        const origin = formulaPointRef.current;
        if (!stayEditing) {
            formulaPointRef.current = null;
        }
        const commitTargetDraft = (targetSheetId, targetCell, val) => {
            const targetSheet = sheetsRef.current.find((s) => s.id === targetSheetId);
            if (!targetSheet ||
                readOnlyRef.current ||
                isCellLockedOnSheet(targetSheet, targetCell) ||
                getCellValidationError(targetSheet.dataValidations?.[targetCell], val)) {
                return;
            }
            updateSheetById(targetSheetId, (s) => writeCellValueWithStickyColor(s, targetCell, val), true);
        };
        if (editingCellRef.current) {
            commitTargetDraft(origin?.originSheetId || activeSheetIdRef.current, origin?.targetCellId || editingCellRef.current, inlineTextRef.current);
            if (!stayEditing) {
                editingCellRef.current = null;
                setEditingCell(null);
                inlineTextRef.current = '';
                setInlineText('');
            }
        }
        if (formulaDraftRef.current !== null) {
            const targetSheetId = origin?.originSheetId || activeSheetIdRef.current;
            const targetSheet = sheetsRef.current.find((s) => s.id === targetSheetId);
            commitTargetDraft(targetSheetId, origin?.targetCellId || targetSheet?.selectedCell || selectedCell, formulaDraftRef.current);
            if (!stayEditing) {
                formulaDraftRef.current = null;
                setFormulaDraft(null);
            }
        }
    }, [selectedCell, updateSheetById, writeCellValueWithStickyColor]);
    const updateStickyTextColor = (0, react_1.useCallback)((color) => {
        stickyTextColorRef.current = color;
        setStickyTextColor(color);
    }, []);
    const beginFormatModalPreserveEdit = (0, react_1.useCallback)(() => {
        if (react_native_1.Platform.OS === 'web')
            return;
        if (editingCellRef.current) {
            pendingEditRestoreRef.current = { kind: 'inline', cellId: editingCellRef.current };
            suppressBlurExitRef.current = true;
        }
        else if (isFormulaBarFocusedRef.current) {
            const curActive = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            pendingEditRestoreRef.current = {
                kind: 'formula',
                cellId: curActive?.selectedCell || 'A1',
            };
            suppressBlurExitRef.current = true;
        }
    }, []);
    const restoreEditFocusIfPending = (0, react_1.useCallback)(() => {
        if (react_native_1.Platform.OS === 'web')
            return;
        const pending = pendingEditRestoreRef.current;
        pendingEditRestoreRef.current = null;
        setTimeout(() => {
            suppressBlurExitRef.current = false;
            if (!pending)
                return;
            if (activePopoverRef.current !== 'none' ||
                toolModalRef.current !== null ||
                contextMenuRef.current !== null) {
                return;
            }
            if (pending.kind === 'inline') {
                if (!editingCellRef.current) {
                    const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
                    const val = curSheet?.data[pending.cellId] || '';
                    inlineTextRef.current = val;
                    setInlineText(val);
                    editingCellRef.current = pending.cellId;
                    setEditingCell(pending.cellId);
                }
                setTimeout(() => inlineInputRef.current?.focus?.(), 30);
            }
            else if (pending.kind === 'formula') {
                formulaInputRef.current?.focus?.();
            }
        }, 80);
    }, []);
    const scrollToCellIfNeeded = (0, react_1.useCallback)((cellId) => {
        const parsed = (0, formulaEngine_1.parseCellId)(cellId);
        if (!parsed)
            return;
        // Vertical scroll check over displayed (non-frozen, filtered) rows
        const dispIdx = displayedRowNums.indexOf(parsed.row);
        if (dispIdx >= 0) {
            const targetTop = displayedOffsets[dispIdx] ?? 0;
            const rowH = scaledRowHeights[parsed.row - 1] ?? scaledCellHeight;
            const targetBottom = targetTop + rowH;
            const curY = scrollYRef.current;
            const viewH = Math.max(40, gridSize.height - scaledCellHeight - frozenTotalHeight);
            if (targetTop < curY || targetBottom > curY + viewH) {
                const nextY = targetTop < curY ? targetTop : Math.max(0, targetBottom - viewH);
                scrollYRef.current = nextY;
                flatListRef.current?.scrollToOffset({ offset: nextY, animated: false });
                rowHeaderScrollRef.current?.scrollTo({ y: nextY, animated: false });
                setRowWindow(computeVisibleOffsetWindow(displayedOffsets, nextY, gridSize.height, displayedRowNums.length, OVERSCAN_ROWS));
            }
        }
        // Horizontal scroll check: respects custom colWidths
        const colIdx = Math.max(0, Math.min(currentCols - 1, parsed.colIndex));
        const targetLeft = colOffsets[colIdx] ?? 0;
        const colW = scaledColWidths[colIdx] ?? scaledCellWidth;
        const targetRight = targetLeft + colW;
        const curX = scrollXRef.current;
        const viewW = gridSize.width;
        if (targetLeft < curX || targetRight > curX + viewW) {
            const nextX = targetLeft < curX ? targetLeft : Math.max(0, targetRight - viewW);
            scrollXRef.current = nextX;
            horizontalScrollRef.current?.scrollTo({ x: nextX, animated: false });
            setColWindow(computeVisibleOffsetWindow(colOffsets, nextX, viewW, currentCols, OVERSCAN_COLS));
        }
    }, [
        currentRows,
        currentCols,
        scaledCellHeight,
        scaledCellWidth,
        scaledRowHeights,
        colOffsets,
        scaledColWidths,
        gridSize.height,
        gridSize.width,
        displayedRowNums,
        displayedOffsets,
        frozenTotalHeight,
    ]);
    const selectCellTarget = (0, react_1.useCallback)((cellId, extendRange = false, shouldScroll = false) => {
        updateActiveSheet((s) => ({
            ...s,
            selectedCell: extendRange ? s.selectedCell || cellId : cellId,
            selectionEnd: extendRange ? cellId : undefined,
        }));
        if (shouldScroll) {
            scrollToCellIfNeeded(cellId);
        }
        if (onSelectCellRef.current) {
            const raw = latestDataRef.current[cellId] || '';
            const comp = latestComputedRef.current[cellId] ?? raw;
            onSelectCellRef.current(cellId, raw, comp);
        }
    }, [updateActiveSheet, scrollToCellIfNeeded]);
    const [screenMetricTick, setScreenMetricTick] = (0, react_1.useState)(0);
    const measureContainerBottom = (0, react_1.useCallback)(() => {
        if (react_native_1.Platform.OS === 'web')
            return;
        containerRef.current?.measureInWindow?.((_x, y, _w, h) => {
            if (typeof y === 'number' && typeof h === 'number' && h > 0) {
                const nextBottom = y + h;
                setContainerBottom((prev) => (prev !== null && Math.abs(prev - nextBottom) < 2 ? prev : nextBottom));
            }
        });
    }, []);
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS === 'web')
            return;
        const sub = react_native_1.Dimensions.addEventListener?.('change', () => {
            setScreenMetricTick((t) => t + 1);
            requestAnimationFrame(() => measureContainerBottom());
        });
        return () => sub?.remove?.();
    }, [measureContainerBottom]);
    const effectiveBottomInset = (0, react_1.useMemo)(() => {
        if (typeof bottomInset === 'number')
            return Math.max(0, bottomInset);
        if (react_native_1.Platform.OS === 'web' || keyboardHeight > 0)
            return 0;
        const scrH = react_native_1.Dimensions.get('screen').height;
        const winH = react_native_1.Dimensions.get('window').height;
        if (react_native_1.Platform.OS === 'android') {
            // React Native's DeviceInfoModule only skips subtracting system bars when its
            // isEdgeToEdgeFeatureFlagOn flag is enabled. On Expo Go / Android 15 edge-to-edge,
            // DecorFitsSystemWindows=false lets our root extend behind the nav bar while winH
            // still excludes statusBars + navBars, and measureInWindow only excludes top bars.
            const winExcludesSystemBars = scrH - winH > 12;
            if (containerBottom === null) {
                return winExcludesSystemBars ? 0 : 48;
            }
            if (winExcludesSystemBars) {
                const overlap = containerBottom - winH;
                return overlap > 6 ? Math.min(64, Math.ceil(overlap)) : 0;
            }
            return scrH - containerBottom < 20 ? 48 : 0;
        }
        if (react_native_1.Platform.OS === 'ios') {
            if (containerBottom !== null && containerBottom < scrH - 20)
                return 0;
            return 20;
        }
        return 0;
    }, [bottomInset, keyboardHeight, containerBottom, screenMetricTick]);
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS === 'web')
            return;
        const showEvt = react_native_1.Platform.OS === 'ios' ? 'keyboardWillShow' : 'keyboardDidShow';
        const hideEvt = react_native_1.Platform.OS === 'ios' ? 'keyboardWillHide' : 'keyboardDidHide';
        const subShow = react_native_1.Keyboard.addListener(showEvt, (ev) => {
            setKeyboardHeight(ev?.endCoordinates?.height || 0);
        });
        const subHide = react_native_1.Keyboard.addListener(hideEvt, () => {
            setKeyboardHeight(0);
            if (!suppressBlurExitRef.current &&
                activePopoverRef.current === 'none' &&
                toolModalRef.current === null &&
                contextMenuRef.current === null &&
                !pendingEditRestoreRef.current) {
                if (editingCellRef.current ||
                    formulaDraftRef.current !== null ||
                    isFormulaBarFocusedRef.current) {
                    commitPendingEdits();
                    formulaInputRef.current?.blur?.();
                    isFormulaBarFocusedRef.current = false;
                    setIsFormulaBarFocused(false);
                }
            }
        });
        return () => {
            subShow.remove();
            subHide.remove();
        };
    }, [commitPendingEdits]);
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS === 'web' || keyboardHeight <= 0)
            return;
        const target = editingCell || selectedCell;
        if (target) {
            const timer = setTimeout(() => scrollToCellIfNeeded(target), 60);
            return () => clearTimeout(timer);
        }
    }, [keyboardHeight, editingCell, selectedCell, scrollToCellIfNeeded]);
    const handleUndo = (0, react_1.useCallback)(() => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        const sheetId = activeSheetIdRef.current;
        const curSheet = sheetsRef.current.find((s) => s.id === sheetId);
        const stack = undoMapRef.current[sheetId] || [];
        if (!curSheet || stack.length === 0)
            return;
        const previous = stack[stack.length - 1];
        const nextUndo = { ...undoMapRef.current, [sheetId]: stack.slice(0, -1) };
        const nextRedo = {
            ...redoMapRef.current,
            [sheetId]: [
                ...(redoMapRef.current[sheetId] || []),
                {
                    data: { ...curSheet.data },
                    formats: { ...curSheet.formats },
                    colWidths: curSheet.colWidths ? { ...curSheet.colWidths } : undefined,
                    rowHeights: curSheet.rowHeights ? { ...curSheet.rowHeights } : undefined,
                    mergedCells: curSheet.mergedCells,
                    conditionalFormats: curSheet.conditionalFormats,
                    dataValidations: curSheet.dataValidations,
                    freezeRows: curSheet.freezeRows,
                    filterState: curSheet.filterState,
                    sheetProtection: curSheet.sheetProtection,
                },
            ],
        };
        undoMapRef.current = nextUndo;
        redoMapRef.current = nextRedo;
        setUndoMap(nextUndo);
        setRedoMap(nextRedo);
        updateSheetById(sheetId, (s) => ({
            ...s,
            data: previous.data,
            formats: previous.formats,
            colWidths: previous.colWidths,
            rowHeights: previous.rowHeights,
            mergedCells: previous.mergedCells,
            conditionalFormats: previous.conditionalFormats,
            dataValidations: previous.dataValidations,
            freezeRows: previous.freezeRows,
            filterState: previous.filterState,
            sheetProtection: previous.sheetProtection,
        }));
    }, [commitPendingEdits, updateSheetById]);
    const handleRedo = (0, react_1.useCallback)(() => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        const sheetId = activeSheetIdRef.current;
        const curSheet = sheetsRef.current.find((s) => s.id === sheetId);
        const stack = redoMapRef.current[sheetId] || [];
        if (!curSheet || stack.length === 0)
            return;
        const next = stack[stack.length - 1];
        const nextRedo = { ...redoMapRef.current, [sheetId]: stack.slice(0, -1) };
        const nextUndo = {
            ...undoMapRef.current,
            [sheetId]: [
                ...(undoMapRef.current[sheetId] || []),
                {
                    data: { ...curSheet.data },
                    formats: { ...curSheet.formats },
                    colWidths: curSheet.colWidths ? { ...curSheet.colWidths } : undefined,
                    rowHeights: curSheet.rowHeights ? { ...curSheet.rowHeights } : undefined,
                    mergedCells: curSheet.mergedCells,
                    conditionalFormats: curSheet.conditionalFormats,
                    dataValidations: curSheet.dataValidations,
                    freezeRows: curSheet.freezeRows,
                    filterState: curSheet.filterState,
                    sheetProtection: curSheet.sheetProtection,
                },
            ],
        };
        undoMapRef.current = nextUndo;
        redoMapRef.current = nextRedo;
        setUndoMap(nextUndo);
        setRedoMap(nextRedo);
        updateSheetById(sheetId, (s) => ({
            ...s,
            data: next.data,
            formats: next.formats,
            colWidths: next.colWidths,
            rowHeights: next.rowHeights,
            mergedCells: next.mergedCells,
            conditionalFormats: next.conditionalFormats,
            dataValidations: next.dataValidations,
            freezeRows: next.freezeRows,
            filterState: next.filterState,
            sheetProtection: next.sheetProtection,
        }));
    }, [commitPendingEdits, updateSheetById]);
    // --- Add Rows & Columns ---
    const handleAddRows = (0, react_1.useCallback)((count = 10) => {
        if (readOnly)
            return;
        const n = Math.max(1, Math.min(5000, Math.floor(count) || 10));
        commitPendingEdits();
        updateActiveSheet((s) => ({
            ...s,
            rowCount: (s.rowCount ?? rows) + n,
        }));
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows]);
    const handleAddColumns = (0, react_1.useCallback)((count = 1) => {
        if (readOnly)
            return;
        const n = Math.max(1, Math.min(1000, Math.floor(count) || 1));
        commitPendingEdits();
        updateActiveSheet((s) => ({
            ...s,
            colCount: (s.colCount ?? defaultColCount) + n,
        }));
    }, [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount]);
    const capturePopoverAnchor = (0, react_1.useCallback)((e, placement, offsetX = 0) => {
        if (react_native_1.Platform.OS !== 'web') {
            setPopoverAnchor(null);
            return;
        }
        const rect = e?.currentTarget?.getBoundingClientRect?.();
        if (rect) {
            setPopoverAnchor({
                x: Math.max(8, rect.left + offsetX),
                y: placement === 'above' ? rect.top - 4 : rect.bottom + 4,
                placement,
            });
        }
        else {
            setPopoverAnchor(null);
        }
    }, []);
    // Open a compact tool dropdown anchored under its toolbar button (not a center modal).
    // Keyboard: the global menu controller handles ArrowUp/ArrowDown + Enter + Escape
    // whenever activePopover is a tool popover and a menu controller is registered.
    const closeTool = (0, react_1.useCallback)(() => {
        setToolModal(null);
        setToolError('');
        setActivePopover('none');
        setPopoverAnchor(null);
        restoreEditFocusIfPending();
    }, [restoreEditFocusIfPending]);
    const openTool = (0, react_1.useCallback)((kind, e) => {
        if (kind !== 'font') {
            pendingEditRestoreRef.current = null;
            suppressBlurExitRef.current = false;
        }
        setToolError('');
        setToolModal(kind);
        setActivePopover(('tool' + kind.charAt(0).toUpperCase() + kind.slice(1)));
        if (react_native_1.Platform.OS === 'web') {
            const rect = e?.currentTarget?.getBoundingClientRect?.();
            if (rect) {
                setPopoverAnchor({
                    x: Math.max(8, rect.left),
                    y: rect.bottom + 4,
                    placement: 'below',
                });
            }
            else {
                const cRect = containerRef.current?.getBoundingClientRect?.();
                if (cRect) {
                    setPopoverAnchor({ x: cRect.left + 8, y: cRect.top + 56, placement: 'below' });
                }
                else {
                    setPopoverAnchor({ x: 8, y: 56, placement: 'below' });
                }
            }
        }
        else {
            setPopoverAnchor({ x: 8, y: 56, placement: 'below' });
        }
    }, []);
    const scrollMenuHighlightIntoView = (0, react_1.useCallback)((idx) => {
        const info = menuItemPosRef.current[idx];
        const scroller = menuScrollRef.current;
        if (!info || !scroller)
            return;
        const viewH = menuScrollViewportHRef.current || 260;
        const curY = menuScrollOffsetRef.current;
        if (info.y < curY) {
            const nextY = Math.max(0, info.y - 6);
            menuScrollOffsetRef.current = nextY;
            scroller.scrollTo({ y: nextY, animated: false });
        }
        else if (info.y + info.h > curY + viewH) {
            const nextY = Math.max(0, info.y + info.h - viewH + 6);
            menuScrollOffsetRef.current = nextY;
            scroller.scrollTo({ y: nextY, animated: false });
        }
    }, []);
    // Reset focus index & scroll tracking when opening a dropdown/menu
    (0, react_1.useEffect)(() => {
        menuScrollOffsetRef.current = 0;
        menuItemPosRef.current = {};
        menuSubGridYRef.current = 0;
        if (contextMenu) {
            setMenuFocusIdx(-1);
            return;
        }
        if (activePopover === 'sheetList') {
            const idx = sheets.findIndex((s) => s.id === activeSheetId);
            const startIdx = idx >= 0 ? idx : 0;
            setMenuFocusIdx(startIdx);
            requestAnimationFrame(() => scrollMenuHighlightIntoView(startIdx));
        }
        else if (activePopover === 'zoom') {
            const idx = constants_1.ZOOM_LEVELS.indexOf(zoom);
            setMenuFocusIdx(idx >= 0 ? idx : 2);
        }
        else if (activePopover !== 'none') {
            setMenuFocusIdx(-1);
        }
    }, [activePopover, contextMenu, importOpenMenu]); // eslint-disable-line react-hooks/exhaustive-deps
    // Global Web keyboard controller for all open dropdowns & context menus
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        if ((activePopover === 'none' && !contextMenu) || renamingSheetId)
            return;
        const g = globalThis;
        const onWindowKeyDown = (e) => {
            const ctrl = menuControllerRef.current;
            if (!ctrl)
                return;
            const key = e.key;
            const activeEl = g.document?.activeElement;
            const activeTag = activeEl?.tagName?.toUpperCase?.();
            const isTypingInInput = activeTag === 'INPUT' ||
                activeTag === 'TEXTAREA' ||
                activeTag === 'SELECT' ||
                Boolean(activeEl?.isContentEditable);
            if (isTypingInInput && key !== 'Escape')
                return;
            const total = ctrl.actions.length;
            const cols = ctrl.cols || 1;
            if (key === 'Escape') {
                e.preventDefault();
                e.stopPropagation();
                ctrl.close();
                return;
            }
            if (total === 0) {
                if (activePopover === 'importModal')
                    return;
                if (key === 'ArrowDown' || key === 'PageDown') {
                    e.preventDefault();
                    menuScrollRef.current?.scrollTo({
                        y: menuScrollOffsetRef.current + (key === 'PageDown' ? 140 : 40),
                        animated: false,
                    });
                }
                else if (key === 'ArrowUp' || key === 'PageUp') {
                    e.preventDefault();
                    menuScrollRef.current?.scrollTo({
                        y: Math.max(0, menuScrollOffsetRef.current - (key === 'PageUp' ? 140 : 40)),
                        animated: false,
                    });
                }
                return;
            }
            const rawCur = menuFocusIdxRef.current;
            const cur = rawCur < 0 ? -1 : Math.min(total - 1, rawCur);
            let next = cur;
            let handled = false;
            if (key === 'ArrowDown') {
                handled = true;
                if (cur < 0) {
                    next = 0;
                }
                else if (cols === 1) {
                    next = (cur + 1) % total;
                }
                else {
                    next = cur + cols < total ? cur + cols : cur % cols;
                }
            }
            else if (key === 'ArrowUp') {
                handled = true;
                if (cur < 0) {
                    next = total - 1;
                }
                else if (cols === 1) {
                    next = (cur - 1 + total) % total;
                }
                else if (cur - cols >= 0) {
                    next = cur - cols;
                }
                else {
                    const colOffset = cur % cols;
                    const lastRowIdx = Math.floor((total - 1) / cols) * cols + colOffset;
                    next = lastRowIdx < total ? lastRowIdx : Math.max(0, lastRowIdx - cols);
                }
            }
            else if (key === 'ArrowRight') {
                if (cols > 1) {
                    handled = true;
                    next = cur < 0 ? 0 : (cur + 1) % total;
                }
            }
            else if (key === 'ArrowLeft') {
                if (cols > 1) {
                    handled = true;
                    next = cur < 0 ? total - 1 : (cur - 1 + total) % total;
                }
            }
            else if (key === 'PageDown') {
                handled = true;
                next = cur < 0 ? 0 : Math.min(total - 1, cur + (cols > 1 ? cols * 3 : 6));
            }
            else if (key === 'PageUp') {
                handled = true;
                next = cur < 0 ? total - 1 : Math.max(0, cur - (cols > 1 ? cols * 3 : 6));
            }
            else if (key === 'Home') {
                handled = true;
                next = 0;
            }
            else if (key === 'End') {
                handled = true;
                next = total - 1;
            }
            else if (key === 'Enter' || key === ' ') {
                if (cur >= 0) {
                    e.preventDefault();
                    e.stopPropagation();
                    ctrl.actions[cur]?.();
                }
                return;
            }
            if (handled) {
                e.preventDefault();
                e.stopPropagation();
                menuFocusIdxRef.current = next;
                setMenuFocusIdx(next);
                scrollMenuHighlightIntoView(next);
            }
        };
        g.addEventListener?.('keydown', onWindowKeyDown, true);
        return () => {
            g.removeEventListener?.('keydown', onWindowKeyDown, true);
        };
    }, [activePopover, contextMenu, renamingSheetId, scrollMenuHighlightIntoView]);
    // --- Web-only Hover Tooltip Helper ---
    const handleShowTooltip = (0, react_1.useCallback)((tip, targetEl) => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        if (tooltipTimerRef.current) {
            clearTimeout(tooltipTimerRef.current);
            tooltipTimerRef.current = null;
        }
        if (!tip || !targetEl?.getBoundingClientRect) {
            setTooltip(null);
            setTooltipWidth(null);
            return;
        }
        const initialRect = targetEl.getBoundingClientRect();
        const estW = Math.min(320, Math.max(72, tip.label.length * 6.8 + (tip.shortcut ? tip.shortcut.length * 6.6 + 22 : 0) + 24));
        tooltipTimerRef.current = setTimeout(() => {
            const g = globalThis;
            const winH = g.window?.innerHeight || 800;
            const btnRect = targetEl?.isConnected !== false && targetEl?.getBoundingClientRect
                ? targetEl.getBoundingClientRect()
                : initialRect;
            const centerX = btnRect.left + btnRect.width / 2;
            const top = btnRect.bottom + 6 <= winH - 36
                ? btnRect.bottom + 6
                : Math.max(8, btnRect.top - 34);
            setTooltipWidth(null);
            setTooltip({ label: tip.label, shortcut: tip.shortcut, x: centerX, y: top, estW });
        }, 160);
    }, []);
    // --- Clipboard (Cut / Copy / Paste / Paste Values) ---
    const handleCopyOrCutSelection = (0, react_1.useCallback)((isCut) => {
        if (isCut && readOnly)
            return;
        commitPendingEdits();
        if (isCut) {
            const sheet = sheetsRef.current.find((x) => x.id === activeSheetIdRef.current);
            const ids = getSelectedCellIds(selectedCell, selectionEnd);
            if (sheet && ids.length > 0 && ids.every((id) => isCellLockedOnSheet(sheet, id)))
                return;
        }
        const bounds = selectionBounds || {
            minCol: selectedParsed?.colIndex ?? 0,
            maxCol: selectedParsed?.colIndex ?? 0,
            minRow: selectedParsed?.row ?? 1,
            maxRow: selectedParsed?.row ?? 1,
        };
        const payload = (0, gridOperations_1.buildClipboardPayload)(bounds, data, computedValues, formats, isCut);
        if (!payload)
            return;
        clipboardRef.current = payload;
        if (react_native_1.Platform.OS === 'web') {
            const tsv = (0, gridOperations_1.payloadToTSV)(payload);
            try {
                globalThis.navigator?.clipboard?.writeText?.(tsv)?.catch?.(() => { });
            }
            catch {
                // ignore clipboard permission denial
            }
        }
        if (isCut) {
            const ids = getSelectedCellIds(selectedCell, selectionEnd);
            updateActiveSheet((s) => {
                const nextData = { ...s.data };
                for (const id of ids) {
                    if (!isCellLockedOnSheet(s, id))
                        delete nextData[id];
                }
                return { ...s, data: nextData };
            }, true);
        }
    }, [readOnly, commitPendingEdits, selectionBounds, selectedParsed, data, computedValues, formats, selectedCell, selectionEnd, updateActiveSheet]);
    const applyPastedGrid = (0, react_1.useCallback)((rawGrid, fmtGrid, valuesOnly, sourceOrigin) => {
        if (readOnly)
            return;
        commitPendingEdits();
        const anchor = selectedParsed || { colIndex: 0, row: 1 };
        const pRows = rawGrid.length;
        const pCols = rawGrid.reduce((m, r) => Math.max(m, r.length), 0);
        if (pRows === 0 || pCols === 0)
            return;
        const dCol = sourceOrigin ? anchor.colIndex - sourceOrigin.colIndex : 0;
        const dRow = sourceOrigin ? anchor.row - sourceOrigin.row : 0;
        updateActiveSheet((s) => {
            const nextData = { ...s.data };
            const nextFormats = { ...s.formats };
            const neededRows = Math.max(s.rowCount ?? rows, anchor.row + pRows - 1);
            const neededCols = Math.max(s.colCount ?? defaultColCount, anchor.colIndex + pCols);
            for (let rOff = 0; rOff < pRows; rOff++) {
                for (let cOff = 0; cOff < rawGrid[rOff].length; cOff++) {
                    const targetId = `${(0, formulaEngine_1.colIndexToLetter)(anchor.colIndex + cOff)}${anchor.row + rOff}`;
                    if (isCellLockedOnSheet(s, targetId))
                        continue;
                    let val = rawGrid[rOff][cOff] ?? '';
                    if (!valuesOnly && sourceOrigin && val.startsWith('=') && (dCol !== 0 || dRow !== 0)) {
                        val = (0, gridOperations_1.shiftFormulaByOffset)(val, dCol, dRow, true);
                    }
                    if (val === '') {
                        delete nextData[targetId];
                    }
                    else {
                        nextData[targetId] = val;
                    }
                    if (!valuesOnly && fmtGrid && fmtGrid[rOff]?.[cOff]) {
                        nextFormats[targetId] = { ...fmtGrid[rOff][cOff] };
                    }
                }
            }
            const endId = `${(0, formulaEngine_1.colIndexToLetter)(anchor.colIndex + pCols - 1)}${anchor.row + pRows - 1}`;
            return {
                ...s,
                data: nextData,
                formats: nextFormats,
                rowCount: neededRows,
                colCount: neededCols,
                selectedCell: `${(0, formulaEngine_1.colIndexToLetter)(anchor.colIndex)}${anchor.row}`,
                selectionEnd: pRows === 1 && pCols === 1 ? undefined : endId,
            };
        }, true);
    }, [readOnly, commitPendingEdits, selectedParsed, updateActiveSheet, rows, defaultColCount]);
    const handlePasteSelection = (0, react_1.useCallback)(async (valuesOnly = false) => {
        if (readOnly)
            return;
        const internal = clipboardRef.current;
        if (internal) {
            const srcOrigin = !internal.isCut && internal.sourceBounds
                ? { colIndex: internal.sourceBounds.minCol, row: internal.sourceBounds.minRow }
                : null;
            applyPastedGrid(valuesOnly ? internal.computedValues : internal.rawValues, valuesOnly ? null : internal.formats, valuesOnly, srcOrigin);
            if (internal.isCut) {
                clipboardRef.current = null;
            }
            return;
        }
        if (react_native_1.Platform.OS === 'web') {
            try {
                const txt = await globalThis.navigator?.clipboard?.readText?.();
                if (typeof txt === 'string' && txt.length > 0) {
                    applyPastedGrid((0, gridOperations_1.parseTSVToGrid)(txt), null, valuesOnly);
                }
            }
            catch {
                // ignore clipboard permission denial
            }
        }
    }, [readOnly, applyPastedGrid]);
    // --- Excel-style Move Cell Range & Move Rows / Columns ---
    const commitCellRangeMove = (0, react_1.useCallback)((sourceBounds, destCol, destRow) => {
        if (readOnly)
            return;
        commitPendingEdits();
        updateActiveSheet((s) => {
            const res = (0, gridOperations_1.moveRangeInGrid)(s.data, s.formats, sourceBounds, destCol, destRow, s.rowCount ?? rows, s.colCount ?? defaultColCount, s.name);
            return {
                ...s,
                data: res.data,
                formats: res.formats,
                rowCount: res.rowCount,
                colCount: res.colCount,
                mergedCells: (0, gridOperations_1.dropMergedCellsIntersecting)(s.mergedCells, [
                    sourceBounds,
                    {
                        minCol: destCol,
                        maxCol: destCol + (sourceBounds.maxCol - sourceBounds.minCol),
                        minRow: destRow,
                        maxRow: destRow + (sourceBounds.maxRow - sourceBounds.minRow),
                    },
                ]),
                selectedCell: res.newSelectedCell,
                selectionEnd: res.newSelectionEnd,
            };
        }, true);
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]);
    const shiftNamedRangesWith = (0, react_1.useCallback)((fn) => {
        const cur = namedRangesRef.current;
        if (!cur || Object.keys(cur).length === 0)
            return;
        const sheetName = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current)?.name;
        const next = {};
        let changed = false;
        for (const [k, v] of Object.entries(cur)) {
            const nv = fn(v, sheetName);
            next[k] = nv;
            if (nv !== v)
                changed = true;
        }
        if (changed) {
            namedRangesRef.current = next;
            setNamedRanges(next);
            pendingSaveRef.current = true;
        }
    }, []);
    const commitRowBlockMove = (0, react_1.useCallback)((startRow, count, destRow) => {
        if (readOnly)
            return;
        commitPendingEdits();
        let movedDest = destRow;
        updateActiveSheet((s) => {
            const totalR = s.rowCount ?? rows;
            const totalC = s.colCount ?? defaultColCount;
            const res = (0, gridOperations_1.moveRowsInGrid)(s.data, s.formats, totalR, startRow, count, destRow, s.rowHeights, s.name);
            movedDest = res.newStartRow;
            const lastCol = (0, formulaEngine_1.colIndexToLetter)(totalC - 1);
            const newEndRow = res.newStartRow + count - 1;
            return {
                ...s,
                data: res.data,
                formats: res.formats,
                rowHeights: res.rowHeights,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForMoveRows)(s.mergedCells, startRow, count, destRow, totalR),
                ...shiftSheetMetaMove(s, 'row', startRow, count, res.newStartRow, totalR),
                selectedCell: `A${res.newStartRow}`,
                selectionEnd: `${lastCol}${newEndRow}`,
            };
        }, true);
        shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => {
            const totalR2 = sheetsRef.current.find((x) => x.id === activeSheetIdRef.current)?.rowCount ?? rows;
            const lo = mapIndexForMove(b.minRow, startRow, count, movedDest, 1, totalR2);
            const hi = mapIndexForMove(b.maxRow, startRow, count, movedDest, 1, totalR2);
            return { ...b, minRow: Math.min(lo, hi), maxRow: Math.max(lo, hi) };
        }));
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]);
    const commitColBlockMove = (0, react_1.useCallback)((startCol, count, destCol) => {
        if (readOnly)
            return;
        commitPendingEdits();
        let movedDestCol = destCol;
        updateActiveSheet((s) => {
            const totalR = s.rowCount ?? rows;
            const totalC = s.colCount ?? defaultColCount;
            const res = (0, gridOperations_1.moveColsInGrid)(s.data, s.formats, totalC, startCol, count, destCol, s.colWidths, s.name);
            movedDestCol = res.newStartCol;
            const startL = (0, formulaEngine_1.colIndexToLetter)(res.newStartCol);
            const endL = (0, formulaEngine_1.colIndexToLetter)(res.newStartCol + count - 1);
            return {
                ...s,
                data: res.data,
                formats: res.formats,
                colWidths: res.colWidths,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForMoveCols)(s.mergedCells, startCol, count, destCol, totalC),
                ...shiftSheetMetaMove(s, 'col', startCol, count, res.newStartCol, totalC),
                selectedCell: `${startL}1`,
                selectionEnd: `${endL}${totalR}`,
            };
        }, true);
        shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => {
            const totalC2 = sheetsRef.current.find((x) => x.id === activeSheetIdRef.current)?.colCount ??
                defaultColCount;
            const lo = mapIndexForMove(b.minCol, startCol, count, movedDestCol, 0, totalC2);
            const hi = mapIndexForMove(b.maxCol, startCol, count, movedDestCol, 0, totalC2);
            return { ...b, minCol: Math.min(lo, hi), maxCol: Math.max(lo, hi) };
        }));
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount]);
    // --- Column Width & Row Height Resize Helpers ---
    const setColWidthsBase = (0, react_1.useCallback)((colIndices, baseWidth) => {
        if (readOnly || colIndices.length === 0)
            return;
        const clamped = baseWidth === null ? null : Math.round(Math.max(44, Math.min(640, baseWidth)));
        updateActiveSheet((s) => {
            const nextWidths = { ...(s.colWidths || {}) };
            for (const cIdx of colIndices) {
                if (clamped === null || clamped === cellWidth) {
                    delete nextWidths[cIdx];
                }
                else {
                    nextWidths[cIdx] = clamped;
                }
            }
            return {
                ...s,
                colWidths: Object.keys(nextWidths).length > 0 ? nextWidths : undefined,
            };
        }, true);
    }, [readOnly, cellWidth, updateActiveSheet]);
    const setRowHeightsBase = (0, react_1.useCallback)((rowNums, baseHeight) => {
        if (readOnly || rowNums.length === 0)
            return;
        const clamped = baseHeight === null ? null : Math.round(Math.max(24, Math.min(320, baseHeight)));
        updateActiveSheet((s) => {
            const nextHeights = { ...(s.rowHeights || {}) };
            for (const rNum of rowNums) {
                if (clamped === null || clamped === cellHeight) {
                    delete nextHeights[rNum];
                }
                else {
                    nextHeights[rNum] = clamped;
                }
            }
            return {
                ...s,
                rowHeights: Object.keys(nextHeights).length > 0 ? nextHeights : undefined,
            };
        }, true);
    }, [readOnly, cellHeight, updateActiveSheet]);
    const computeAutoFitColWidth = (0, react_1.useCallback)((colIdx) => {
        const colLetter = (0, formulaEngine_1.colIndexToLetter)(colIdx);
        let maxPx = Math.max(64, colLetter.length * 10 + 36);
        for (const [key, raw] of Object.entries(data)) {
            if (!raw)
                continue;
            const p = (0, formulaEngine_1.parseCellId)(key);
            if (!p || p.colIndex !== colIdx)
                continue;
            const fmt = formats[key];
            const comp = computedValues[key] ?? raw;
            const text = comp ? (0, formulaEngine_1.formatDisplayValue)(comp, fmt) : '';
            if (!text)
                continue;
            const fontBoost = (fmt?.fontSize ?? 12) / 12;
            const boldBoost = fmt?.bold ? 1.08 : 1;
            const est = Math.round(text.length * 7.8 * fontBoost * boldBoost + 24);
            if (est > maxPx)
                maxPx = est;
        }
        return Math.max(56, Math.min(480, maxPx));
    }, [data, formats, computedValues]);
    const handleAutoFitCols = (0, react_1.useCallback)((colIndices) => {
        if (readOnly || colIndices.length === 0)
            return;
        updateActiveSheet((s) => {
            const nextWidths = { ...(s.colWidths || {}) };
            for (const cIdx of colIndices) {
                nextWidths[cIdx] = computeAutoFitColWidth(cIdx);
            }
            return { ...s, colWidths: nextWidths };
        }, true);
    }, [readOnly, computeAutoFitColWidth, updateActiveSheet]);
    const handleStartColResize = (0, react_1.useCallback)((colIndex, clientX) => {
        if (readOnly)
            return;
        commitPendingEdits();
        setContextMenu(null);
        const startWidth = activeSheet.colWidths?.[colIndex] ?? cellWidth;
        moveDragRef.current = {
            kind: 'col-resize',
            colIndex,
            startX: clientX,
            startWidth,
            currentWidth: startWidth,
        };
        const z = zoom / 100;
        const pos = Math.max(20, (colOffsets[colIndex] ?? 0) + Math.round(startWidth * z) - scrollXRef.current);
        setResizeGuide({ kind: 'col', pos, sizePx: startWidth });
    }, [readOnly, commitPendingEdits, activeSheet.colWidths, cellWidth, zoom, colOffsets]);
    const handleStartRowResize = (0, react_1.useCallback)((rowNum, clientY) => {
        if (readOnly)
            return;
        commitPendingEdits();
        setContextMenu(null);
        const startHeight = activeSheet.rowHeights?.[rowNum] ?? cellHeight;
        moveDragRef.current = {
            kind: 'row-resize',
            rowNum,
            startY: clientY,
            startHeight,
            currentHeight: startHeight,
        };
        const z = zoom / 100;
        const pos = Math.max(scaledCellHeight + 12, (rowOffsets[rowNum - 1] ?? 0) +
            Math.round(startHeight * z) -
            scrollYRef.current +
            scaledCellHeight);
        setResizeGuide({ kind: 'row', pos, sizePx: startHeight });
    }, [
        readOnly,
        commitPendingEdits,
        activeSheet.rowHeights,
        cellHeight,
        zoom,
        scaledCellHeight,
        rowOffsets,
    ]);
    // --- Fill Handle Autofill & Row / Col Insert, Delete, Clear, Sort, Stats ---
    const commitAutofillRange = (0, react_1.useCallback)((sourceBounds, targetBounds) => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        updateActiveSheet((s) => {
            const res = (0, gridOperations_1.computeAutofillGrid)(s.data, s.formats, sourceBounds, targetBounds);
            const startId = `${(0, formulaEngine_1.colIndexToLetter)(targetBounds.minCol)}${targetBounds.minRow}`;
            const endId = `${(0, formulaEngine_1.colIndexToLetter)(targetBounds.maxCol)}${targetBounds.maxRow}`;
            return {
                ...s,
                data: res.data,
                formats: res.formats,
                rowCount: Math.max(s.rowCount ?? rows, targetBounds.maxRow),
                colCount: Math.max(s.colCount ?? defaultColCount, targetBounds.maxCol + 1),
                selectedCell: startId,
                selectionEnd: startId === endId ? undefined : endId,
            };
        }, true);
    }, [commitPendingEdits, updateActiveSheet, rows, defaultColCount]);
    const applyCrossSheetRefShift = (0, react_1.useCallback)((mutatedSheetId, axis, atIndex, delta) => {
        const curSheets = sheetsRef.current;
        if (curSheets.length <= 1 || delta === 0)
            return;
        const mutated = curSheets.find((s) => s.id === mutatedSheetId);
        if (!mutated)
            return;
        const shifted = (0, gridOperations_1.shiftFormulaReferencesInWorkbook)(curSheets, mutatedSheetId, axis, atIndex, delta);
        const nextSheets = shifted.map((s) => s.id === mutatedSheetId ? curSheets.find((c) => c.id === mutatedSheetId) || s : s);
        if (nextSheets.some((s, idx) => s !== curSheets[idx])) {
            commitSheetsSync(nextSheets);
        }
    }, [commitSheetsSync]);
    const handleInsertRowsAt = (0, react_1.useCallback)((atRow1Based, count) => {
        if (readOnly)
            return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        const n = Math.max(1, Math.floor(count));
        updateActiveSheet((s) => {
            const res = (0, gridOperations_1.insertRowsInGrid)(s.data, s.formats, s.rowCount ?? rows, atRow1Based, n, s.rowHeights, s.name);
            return {
                ...s,
                ...res,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForInsertRows)(s.mergedCells, atRow1Based, n),
                ...shiftSheetMetaInsert(s, 'row', atRow1Based, n),
            };
        }, true);
        applyCrossSheetRefShift(targetId, 'row', atRow1Based, n);
        shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForInsert(b, 'row', atRow1Based, n)));
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, applyCrossSheetRefShift]);
    const handleDeleteRowsRange = (0, react_1.useCallback)((startRow1Based, count) => {
        if (readOnly)
            return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        let actualDelta = 0;
        updateActiveSheet((s) => {
            const totalR = s.rowCount ?? rows;
            if (totalR <= 1)
                return s;
            const res = (0, gridOperations_1.deleteRowsInGrid)(s.data, s.formats, totalR, startRow1Based, count, s.rowHeights, s.name);
            actualDelta = res.rowCount - totalR;
            const safeRow = Math.min(startRow1Based, res.rowCount);
            const col = selectedParsed?.col || 'A';
            return {
                ...s,
                ...res,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForDeleteRows)(s.mergedCells, startRow1Based, Math.max(1, totalR - res.rowCount)),
                ...shiftSheetMetaDelete(s, 'row', startRow1Based, Math.max(1, totalR - res.rowCount)),
                selectedCell: `${col}${safeRow}`,
                selectionEnd: undefined,
            };
        }, true);
        if (actualDelta < 0) {
            applyCrossSheetRefShift(targetId, 'row', startRow1Based, actualDelta);
            const delCount = -actualDelta;
            shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForDelete(b, 'row', startRow1Based, delCount)));
        }
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, selectedParsed, applyCrossSheetRefShift]);
    const handleInsertColsAt = (0, react_1.useCallback)((atCol0Based, count) => {
        if (readOnly)
            return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        const n = Math.max(1, Math.floor(count));
        updateActiveSheet((s) => {
            const res = (0, gridOperations_1.insertColsInGrid)(s.data, s.formats, s.colCount ?? defaultColCount, atCol0Based, n, s.colWidths, s.name);
            return {
                ...s,
                ...res,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForInsertCols)(s.mergedCells, atCol0Based, n),
                ...shiftSheetMetaInsert(s, 'col', atCol0Based, n),
            };
        }, true);
        applyCrossSheetRefShift(targetId, 'col', atCol0Based, n);
        shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForInsert(b, 'col', atCol0Based, n)));
    }, [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount, applyCrossSheetRefShift]);
    const handleDeleteColsRange = (0, react_1.useCallback)((startCol0Based, count) => {
        if (readOnly)
            return;
        commitPendingEdits();
        const targetId = activeSheetIdRef.current;
        let actualDelta = 0;
        updateActiveSheet((s) => {
            const totalC = s.colCount ?? defaultColCount;
            if (totalC <= 1)
                return s;
            const res = (0, gridOperations_1.deleteColsInGrid)(s.data, s.formats, totalC, startCol0Based, count, s.colWidths, s.name);
            actualDelta = res.colCount - totalC;
            const safeCol = (0, formulaEngine_1.colIndexToLetter)(Math.min(startCol0Based, res.colCount - 1));
            const row = selectedParsed?.row || 1;
            return {
                ...s,
                ...res,
                mergedCells: (0, gridOperations_1.adjustMergedCellsForDeleteCols)(s.mergedCells, startCol0Based, Math.max(1, totalC - res.colCount)),
                ...shiftSheetMetaDelete(s, 'col', startCol0Based, Math.max(1, totalC - res.colCount)),
                selectedCell: `${safeCol}${row}`,
                selectionEnd: undefined,
            };
        }, true);
        if (actualDelta < 0) {
            applyCrossSheetRefShift(targetId, 'col', startCol0Based, actualDelta);
            const delCount = -actualDelta;
            shiftNamedRangesWith((ref, sheetName) => shiftNamedRangeRef(ref, sheetName, (b) => shiftBoundsForDelete(b, 'col', startCol0Based, delCount)));
        }
    }, [readOnly, commitPendingEdits, updateActiveSheet, defaultColCount, selectedParsed, applyCrossSheetRefShift]);
    const handleClearSelectedCells = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        commitPendingEdits();
        const ids = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (const id of ids) {
                if (!isCellLockedOnSheet(s, id))
                    delete nextData[id];
            }
            return { ...s, data: nextData };
        }, true);
    }, [readOnly, commitPendingEdits, selectedCell, selectionEnd, updateActiveSheet]);
    const handleSortColumn = (0, react_1.useCallback)((col0Based, direction) => {
        if (readOnly)
            return;
        commitPendingEdits();
        updateActiveSheet((s) => {
            const sorted = (0, gridOperations_1.sortSheetByColumn)(s.data, s.formats, col0Based, direction, computedValues, {
                rowHeights: s.rowHeights,
                sheetName: s.name,
            });
            // Sorting reorders rows/cells, which would strand merges on wrong content — clear them (like Excel).
            return { ...s, ...sorted, mergedCells: undefined, dataValidations: undefined };
        }, true);
    }, [readOnly, commitPendingEdits, updateActiveSheet, computedValues]);
    const handleShowColStats = (0, react_1.useCallback)((col0Based) => {
        setColStats((0, gridOperations_1.computeColumnStats)(data, computedValues, col0Based, currentRows));
        setActivePopover('colStats');
    }, [data, computedValues, currentRows]);
    // --- Stable Callback Refs for Zero-Churn Memoization ---
    const stateRef = (0, react_1.useRef)({
        editingCell,
        selectedCell,
        selectionEnd,
        selectionBounds,
        readOnly,
        data,
        currentRows,
        currentCols,
        colLetters,
        colOffsets,
        rowOffsets,
        freezeCount,
        frozenTotalHeight,
        displayedRowNums,
        displayedOffsets,
        displayedTotalHeight,
        gridSize,
        zoomScale,
        scaledCellHeight,
        activePopover,
        commitPendingEdits,
        selectCellTarget,
        setCellValueDirect,
        updateActiveSheet,
        focusGridContainer,
        commitAutofillRange,
        commitCellRangeMove,
        commitRowBlockMove,
        commitColBlockMove,
        setColWidthsBase,
        setRowHeightsBase,
    });
    stateRef.current = {
        editingCell,
        selectedCell,
        selectionEnd,
        selectionBounds,
        readOnly,
        data,
        currentRows,
        currentCols,
        colLetters,
        colOffsets,
        rowOffsets,
        freezeCount,
        frozenTotalHeight,
        displayedRowNums,
        displayedOffsets,
        displayedTotalHeight,
        gridSize,
        zoomScale,
        scaledCellHeight,
        activePopover,
        commitPendingEdits,
        selectCellTarget,
        setCellValueDirect,
        updateActiveSheet,
        focusGridContainer,
        commitAutofillRange,
        commitCellRangeMove,
        commitRowBlockMove,
        commitColBlockMove,
        setColWidthsBase,
        setRowHeightsBase,
    };
    const tryUpdateFormulaPointRef = (0, react_1.useCallback)((startCellId, endCellId) => {
        const origin = formulaPointRef.current;
        const isInline = Boolean(editingCellRef.current);
        const curText = isInline ? inlineTextRef.current : (formulaDraftRef.current ?? '');
        if (!curText.startsWith('='))
            return false;
        if (!origin) {
            // Only engage formula pointing if formula ends right after an operator or '(' or ',' or ';'
            if (!/[=(,;:+\-*/^&<>]\s*$/.test(curText))
                return false;
        }
        const curActiveSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
        const baseOrigin = origin || {
            originSheetId: curActiveSheet.id,
            originSheetName: curActiveSheet.name,
            targetCellId: editingCellRef.current || curActiveSheet.selectedCell || 'A1',
            baseFormula: curText,
            viaFormulaBar: !isInline,
            lastInsertedLen: 0,
        };
        if (!origin &&
            baseOrigin.originSheetId === curActiveSheet.id &&
            startCellId === baseOrigin.targetCellId &&
            (!endCellId || endCellId === startCellId)) {
            return false;
        }
        const prefix = curActiveSheet.id !== baseOrigin.originSheetId ? (0, formulaEngine_1.formatSheetPrefix)(curActiveSheet.name) : '';
        const refStr = endCellId && endCellId !== startCellId
            ? `${prefix}${formatSelectionLabel(startCellId, endCellId)}`
            : `${prefix}${startCellId}`;
        const nextText = baseOrigin.baseFormula + refStr;
        formulaPointRef.current = { ...baseOrigin, lastInsertedLen: refStr.length };
        if (baseOrigin.viaFormulaBar) {
            formulaDraftRef.current = nextText;
            setFormulaDraft(nextText);
        }
        else {
            inlineTextRef.current = nextText;
            setInlineText(nextText);
        }
        return true;
    }, []);
    const computeAutofillTargetBounds = (0, react_1.useCallback)((src, hoverCol, hoverRow) => {
        const dDown = Math.max(0, hoverRow - src.maxRow);
        const dUp = Math.max(0, src.minRow - hoverRow);
        const dRight = Math.max(0, hoverCol - src.maxCol);
        const dLeft = Math.max(0, src.minCol - hoverCol);
        const maxV = Math.max(dDown, dUp);
        const maxH = Math.max(dRight, dLeft);
        if (maxV === 0 && maxH === 0)
            return { ...src };
        if (maxV >= maxH) {
            return {
                minCol: src.minCol,
                maxCol: src.maxCol,
                minRow: dUp >= dDown ? Math.max(1, hoverRow) : src.minRow,
                maxRow: dUp >= dDown ? src.maxRow : hoverRow,
            };
        }
        return {
            minCol: dLeft >= dRight ? Math.max(0, hoverCol) : src.minCol,
            maxCol: dLeft >= dRight ? src.maxCol : hoverCol,
            minRow: src.minRow,
            maxRow: src.maxRow,
        };
    }, []);
    const stopDragLoops = (0, react_1.useCallback)(() => {
        if (autoScrollRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
            cancelAnimationFrame(autoScrollRafRef.current);
        }
        autoScrollRafRef.current = null;
        if (dragMoveRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
            cancelAnimationFrame(dragMoveRafRef.current);
        }
        dragMoveRafRef.current = null;
        autoScrollLastTsRef.current = 0;
    }, []);
    const stopDragLoopsRef = (0, react_1.useRef)(stopDragLoops);
    stopDragLoopsRef.current = stopDragLoops;
    const clearDragVisuals = (0, react_1.useCallback)(() => {
        dragOverlayRef.current?.setPreview(null);
        nameBoxRef.current?.setDragLabel(null);
        if (dragOverlayActiveRef.current) {
            dragOverlayActiveRef.current = false;
            setIsDragOverlayActive(false);
        }
    }, []);
    const clearDragVisualsRef = (0, react_1.useRef)(clearDragVisuals);
    clearDragVisualsRef.current = clearDragVisuals;
    const refreshWebPaneOrigin = (0, react_1.useCallback)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const rect = gridRightPaneRef.current?.getBoundingClientRect?.();
        if (rect) {
            gridPaneOriginRef.current = { x: rect.left, y: rect.top };
        }
    }, []);
    const resolveGridCoordsAtPoint = (0, react_1.useCallback)((px, py) => {
        const st = stateRef.current;
        const origin = gridPaneOriginRef.current;
        const headerH = st.scaledCellHeight || 32;
        const frozenH = st.frozenTotalHeight || 0;
        const relX = Math.max(0, px - origin.x + scrollXRef.current);
        const colIdx = Math.max(0, Math.min(st.currentCols - 1, findOffsetIndex(st.colOffsets, relX)));
        const localYFromBodyTop = py - (origin.y + headerH);
        let rowNum;
        if (st.freezeCount > 0 && localYFromBodyTop >= 0 && localYFromBodyTop < frozenH) {
            const fIdx = findOffsetIndex(st.rowOffsets, localYFromBodyTop);
            rowNum = Math.max(1, Math.min(st.freezeCount, fIdx + 1));
        }
        else {
            const scrollBodyTop = origin.y + headerH + frozenH;
            const relY = py - scrollBodyTop + scrollYRef.current;
            if (relY < 0 && st.freezeCount > 0) {
                rowNum = 1;
            }
            else if (st.displayedRowNums.length > 0) {
                const dispIdx = Math.max(0, Math.min(st.displayedRowNums.length - 1, findOffsetIndex(st.displayedOffsets, Math.max(0, relY))));
                rowNum = st.displayedRowNums[dispIdx] ?? 1;
            }
            else {
                rowNum = Math.max(1, Math.min(st.currentRows, findOffsetIndex(st.rowOffsets, Math.max(0, relY)) + 1));
            }
        }
        return { colIdx, rowNum };
    }, []);
    const applyPointerDragUpdate = (0, react_1.useCallback)((px, py) => {
        refreshWebPaneOrigin();
        const st = stateRef.current;
        const { colIdx, rowNum } = resolveGridCoordsAtPoint(px, py);
        const moveDrag = moveDragRef.current;
        if (moveDrag) {
            if (moveDrag.kind === 'autofill') {
                const nextTarget = computeAutofillTargetBounds(moveDrag.sourceBounds, colIdx, rowNum);
                moveDrag.targetBounds = nextTarget;
                if (!dragOverlayActiveRef.current) {
                    dragOverlayActiveRef.current = true;
                    setIsDragOverlayActive(true);
                }
                const label = formatSelectionLabel(`${(0, formulaEngine_1.colIndexToLetter)(nextTarget.minCol)}${nextTarget.minRow}`, `${(0, formulaEngine_1.colIndexToLetter)(nextTarget.maxCol)}${nextTarget.maxRow}`);
                dragOverlayRef.current?.setPreview({
                    mode: 'autofill',
                    anchorCol: moveDrag.sourceBounds.minCol,
                    anchorRow: moveDrag.sourceBounds.minRow,
                    focusCol: moveDrag.sourceBounds.maxCol,
                    focusRow: moveDrag.sourceBounds.maxRow,
                    autofillBounds: nextTarget,
                    pillText: `Fill ${label}`,
                }, scrollXRef.current, scrollYRef.current);
                nameBoxRef.current?.setDragLabel(label);
                return;
            }
            if (moveDrag.kind === 'cell') {
                const nextDestCol = Math.max(0, colIdx - moveDrag.grabOffsetCol);
                const nextDestRow = Math.max(1, rowNum - moveDrag.grabOffsetRow);
                if (nextDestCol !== moveDrag.destCol || nextDestRow !== moveDrag.destRow) {
                    moveDrag.destCol = nextDestCol;
                    moveDrag.destRow = nextDestRow;
                    const w = moveDrag.sourceBounds.maxCol - moveDrag.sourceBounds.minCol;
                    const h = moveDrag.sourceBounds.maxRow - moveDrag.sourceBounds.minRow;
                    setDropPreviewBounds({
                        minCol: nextDestCol,
                        maxCol: nextDestCol + w,
                        minRow: nextDestRow,
                        maxRow: nextDestRow + h,
                    });
                }
                return;
            }
            if (moveDrag.kind === 'row') {
                const maxStart = Math.max(1, st.currentRows - moveDrag.count + 1);
                const clamped = Math.max(1, Math.min(maxStart, rowNum));
                if (clamped !== moveDrag.destRow) {
                    moveDrag.destRow = clamped;
                    setDropRowTarget(clamped);
                }
                return;
            }
            if (moveDrag.kind === 'col') {
                const maxStart = Math.max(0, st.currentCols - moveDrag.count);
                const clamped = Math.max(0, Math.min(maxStart, colIdx));
                if (clamped !== moveDrag.destCol) {
                    moveDrag.destCol = clamped;
                    setDropColTarget(clamped);
                }
                return;
            }
        }
        const selDrag = activeSelectionDragRef.current;
        if (!selDrag)
            return;
        if (selDrag.kind === 'cell') {
            const hoverCellId = `${(0, formulaEngine_1.colIndexToLetter)(colIdx)}${rowNum}`;
            const focusChanged = hoverCellId !== selDrag.focusId;
            selDrag.focusCol = colIdx;
            selDrag.focusRow = rowNum;
            selDrag.focusId = hoverCellId;
            if (hoverCellId !== selDrag.anchorId) {
                selDrag.moved = true;
                if (touchSelectingRef.current)
                    touchDragMovedRef.current = true;
                if (isDraggingRef.current)
                    dragMovedRef.current = true;
            }
            if (!selDrag.moved && !touchSelectingRef.current)
                return;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const label = formatSelectionLabel(selDrag.anchorId, selDrag.focusId);
            dragOverlayRef.current?.setPreview({
                mode: 'cell',
                anchorCol: selDrag.anchorCol,
                anchorRow: selDrag.anchorRow,
                focusCol: selDrag.focusCol,
                focusRow: selDrag.focusRow,
                pillText: touchSelectingRef.current ? `Selecting ${label}` : null,
            }, scrollXRef.current, scrollYRef.current);
            if (selDrag.formulaMode) {
                if (focusChanged) {
                    tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
                }
            }
            else {
                nameBoxRef.current?.setDragLabel(label);
            }
            return;
        }
        if (selDrag.kind === 'row') {
            selDrag.focusRow = rowNum;
            if (rowNum !== selDrag.anchorRow) {
                selDrag.moved = true;
                dragMovedRef.current = true;
            }
            if (!selDrag.moved)
                return;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const minR = Math.min(selDrag.anchorRow, selDrag.focusRow);
            const maxR = Math.max(selDrag.anchorRow, selDrag.focusRow);
            const firstCol = st.colLetters[0] || 'A';
            const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
            dragOverlayRef.current?.setPreview({
                mode: 'row',
                anchorCol: 0,
                anchorRow: minR,
                focusCol: Math.max(0, st.currentCols - 1),
                focusRow: maxR,
            }, scrollXRef.current, scrollYRef.current);
            nameBoxRef.current?.setDragLabel(`${firstCol}${minR}:${lastCol}${maxR}`);
            return;
        }
        if (selDrag.kind === 'col') {
            selDrag.focusCol = colIdx;
            if (colIdx !== selDrag.anchorCol) {
                selDrag.moved = true;
                dragMovedRef.current = true;
            }
            if (!selDrag.moved)
                return;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const minC = Math.min(selDrag.anchorCol, selDrag.focusCol);
            const maxC = Math.max(selDrag.anchorCol, selDrag.focusCol);
            dragOverlayRef.current?.setPreview({
                mode: 'col',
                anchorCol: minC,
                anchorRow: 1,
                focusCol: maxC,
                focusRow: st.currentRows,
            }, scrollXRef.current, scrollYRef.current);
            nameBoxRef.current?.setDragLabel(`${(0, formulaEngine_1.colIndexToLetter)(minC)}1:${(0, formulaEngine_1.colIndexToLetter)(maxC)}${st.currentRows}`);
        }
    }, [refreshWebPaneOrigin, resolveGridCoordsAtPoint, computeAutofillTargetBounds, tryUpdateFormulaPointRef]);
    const computeEdgeScrollVelocity = (0, react_1.useCallback)((px, py) => {
        const selDrag = activeSelectionDragRef.current;
        const moveDrag = moveDragRef.current;
        if (!selDrag && (!moveDrag || moveDrag.kind === 'col-resize' || moveDrag.kind === 'row-resize')) {
            return { vx: 0, vy: 0, maxX: 0, maxY: 0, viewW: 0, bodyViewH: 0 };
        }
        const kind = moveDrag ? moveDrag.kind : selDrag.kind;
        const allowX = kind !== 'row';
        const allowY = kind !== 'col';
        const st = stateRef.current;
        const origin = gridPaneOriginRef.current;
        const viewW = Math.max(40, st.gridSize.width);
        const headerH = st.scaledCellHeight || 32;
        const frozenH = st.frozenTotalHeight || 0;
        const bodyTop = origin.y + headerH;
        const scrollBodyTop = bodyTop + frozenH;
        const bodyViewH = Math.max(40, st.gridSize.height - headerH - frozenH);
        const bodyBottom = origin.y + Math.max(headerH + frozenH + 40, st.gridSize.height);
        const totalColsW = st.colOffsets[st.currentCols] ?? st.currentCols * scaledCellWidthRef.current;
        const maxX = Math.max(0, totalColsW - viewW);
        const maxY = Math.max(0, st.displayedTotalHeight + 28 - bodyViewH);
        const EDGE_ZONE = react_native_1.Platform.OS === 'web' ? 28 : 34;
        const startPtr = dragStartPointerRef.current;
        const calcSpeed = (penetration) => {
            const t = Math.max(0, Math.min(1, penetration / 56));
            return 4 + t * t * 24;
        };
        let vx = 0;
        if (allowX && maxX > 0) {
            const rightTrigger = origin.x + viewW - EDGE_ZONE;
            const leftTrigger = origin.x + EDGE_ZONE;
            if (px >= rightTrigger && scrollXRef.current < maxX) {
                const allowRight = !startPtr ||
                    startPtr.px < rightTrigger ||
                    px > origin.x + viewW - 6 ||
                    px - startPtr.px >= 6;
                if (allowRight)
                    vx = calcSpeed(px - rightTrigger);
            }
            else if (px <= leftTrigger && scrollXRef.current > 0) {
                const allowLeft = !startPtr ||
                    startPtr.px > leftTrigger ||
                    px < origin.x + 6 ||
                    startPtr.px - px >= 6;
                if (allowLeft)
                    vx = -calcSpeed(leftTrigger - px);
            }
        }
        let vy = 0;
        if (allowY && maxY > 0) {
            const bottomTrigger = bodyBottom - EDGE_ZONE;
            const anchorRow = selDrag && selDrag.kind !== 'col' ? selDrag.anchorRow : 999;
            const topTrigger = st.freezeCount > 0 && anchorRow <= st.freezeCount
                ? bodyTop + 8
                : scrollBodyTop + EDGE_ZONE;
            if (py >= bottomTrigger && scrollYRef.current < maxY) {
                const allowDown = !startPtr ||
                    startPtr.py < bottomTrigger ||
                    py > bodyBottom - 6 ||
                    py - startPtr.py >= 6;
                if (allowDown)
                    vy = calcSpeed(py - bottomTrigger);
            }
            else if (py <= topTrigger && scrollYRef.current > 0) {
                const allowUp = !startPtr ||
                    startPtr.py > topTrigger ||
                    py < topTrigger - 12 ||
                    startPtr.py - py >= 6;
                if (allowUp)
                    vy = -calcSpeed(topTrigger - py);
            }
        }
        return { vx, vy, maxX, maxY, viewW, bodyViewH };
    }, []);
    const ensureAutoScrollLoop = (0, react_1.useCallback)(() => {
        if (autoScrollRafRef.current !== null || typeof requestAnimationFrame !== 'function')
            return;
        const ptr = dragPointerRef.current;
        if (!ptr)
            return;
        refreshWebPaneOrigin();
        const initialVel = computeEdgeScrollVelocity(ptr.px, ptr.py);
        if (initialVel.vx === 0 && initialVel.vy === 0)
            return;
        const tick = (ts) => {
            const curPtr = dragPointerRef.current;
            if (!curPtr || (!activeSelectionDragRef.current && !moveDragRef.current)) {
                autoScrollRafRef.current = null;
                autoScrollLastTsRef.current = 0;
                return;
            }
            refreshWebPaneOrigin();
            const { vx, vy, maxX, maxY, viewW, bodyViewH } = computeEdgeScrollVelocity(curPtr.px, curPtr.py);
            if (vx === 0 && vy === 0) {
                autoScrollRafRef.current = null;
                autoScrollLastTsRef.current = 0;
                return;
            }
            const prevTs = autoScrollLastTsRef.current || ts;
            autoScrollLastTsRef.current = ts;
            const dt = ts - prevTs;
            const scale = dt > 0 ? Math.max(0.25, Math.min(3, dt / 16.67)) : 1;
            const st = stateRef.current;
            let scrolled = false;
            if (vx !== 0) {
                const nextX = Math.max(0, Math.min(maxX, scrollXRef.current + vx * scale));
                if (Math.abs(nextX - scrollXRef.current) > 0.25) {
                    scrollXRef.current = nextX;
                    horizontalScrollRef.current?.scrollTo({ x: nextX, animated: false });
                    const nextColWin = computeVisibleOffsetWindow(st.colOffsets, nextX, viewW, st.currentCols, OVERSCAN_COLS);
                    if (nextColWin.start < colWindowRef.current.start + 1 ||
                        nextColWin.end > colWindowRef.current.end - 1) {
                        setColWindow((prev) => prev.start === nextColWin.start && prev.end === nextColWin.end ? prev : nextColWin);
                    }
                    scrolled = true;
                }
            }
            if (vy !== 0) {
                const nextY = Math.max(0, Math.min(maxY, scrollYRef.current + vy * scale));
                if (Math.abs(nextY - scrollYRef.current) > 0.25) {
                    scrollYRef.current = nextY;
                    flatListRef.current?.scrollToOffset({ offset: nextY, animated: false });
                    rowHeaderScrollRef.current?.scrollTo({ y: nextY, animated: false });
                    const firstVis = findOffsetIndex(st.displayedOffsets, nextY);
                    const lastVis = findOffsetIndex(st.displayedOffsets, nextY + bodyViewH);
                    if (firstVis < rowWindowRef.current.start + 3 || lastVis > rowWindowRef.current.end - 3) {
                        const nextRowWin = computeVisibleOffsetWindow(st.displayedOffsets, nextY, st.gridSize.height, st.displayedRowNums.length, OVERSCAN_ROWS);
                        setRowWindow((prev) => prev.start === nextRowWin.start && prev.end === nextRowWin.end ? prev : nextRowWin);
                    }
                    scrolled = true;
                }
            }
            applyPointerDragUpdate(curPtr.px, curPtr.py);
            if (scrolled) {
                dragOverlayRef.current?.syncScroll(scrollXRef.current, scrollYRef.current);
            }
            autoScrollRafRef.current = requestAnimationFrame(tick);
        };
        autoScrollLastTsRef.current = 0;
        autoScrollRafRef.current = requestAnimationFrame(tick);
    }, [refreshWebPaneOrigin, computeEdgeScrollVelocity, applyPointerDragUpdate]);
    const ensureAutoScrollLoopRef = (0, react_1.useRef)(ensureAutoScrollLoop);
    ensureAutoScrollLoopRef.current = ensureAutoScrollLoop;
    const schedulePointerDragUpdate = (0, react_1.useCallback)(() => {
        const ptr = dragPointerRef.current;
        if (!ptr)
            return;
        if (typeof requestAnimationFrame !== 'function') {
            applyPointerDragUpdate(ptr.px, ptr.py);
            return;
        }
        if (dragMoveRafRef.current !== null)
            return;
        dragMoveRafRef.current = requestAnimationFrame(() => {
            dragMoveRafRef.current = null;
            const latest = dragPointerRef.current;
            if (latest) {
                applyPointerDragUpdate(latest.px, latest.py);
            }
        });
    }, [applyPointerDragUpdate]);
    const schedulePointerDragUpdateRef = (0, react_1.useRef)(schedulePointerDragUpdate);
    schedulePointerDragUpdateRef.current = schedulePointerDragUpdate;
    const commitSelectionDrag = (0, react_1.useCallback)(() => {
        const selDrag = activeSelectionDragRef.current;
        activeSelectionDragRef.current = null;
        clearDragVisuals();
        if (!selDrag)
            return;
        const st = stateRef.current;
        if (selDrag.kind === 'cell') {
            if (selDrag.moved) {
                if (selDrag.formulaMode) {
                    tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
                }
                else {
                    st.updateActiveSheet((s) => ({
                        ...s,
                        selectedCell: selDrag.anchorId,
                        selectionEnd: selDrag.focusId === selDrag.anchorId ? undefined : selDrag.focusId,
                    }));
                }
            }
        }
        else if (selDrag.kind === 'row') {
            if (selDrag.moved) {
                const firstCol = st.colLetters[0] || 'A';
                const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
                const minR = Math.min(selDrag.anchorRow, selDrag.focusRow);
                const maxR = Math.max(selDrag.anchorRow, selDrag.focusRow);
                st.updateActiveSheet((s) => ({
                    ...s,
                    selectedCell: `${firstCol}${minR}`,
                    selectionEnd: `${lastCol}${maxR}`,
                }));
            }
        }
        else if (selDrag.kind === 'col') {
            if (selDrag.moved) {
                const minC = Math.min(selDrag.anchorCol, selDrag.focusCol);
                const maxC = Math.max(selDrag.anchorCol, selDrag.focusCol);
                st.updateActiveSheet((s) => ({
                    ...s,
                    selectedCell: `${(0, formulaEngine_1.colIndexToLetter)(minC)}1`,
                    selectionEnd: `${(0, formulaEngine_1.colIndexToLetter)(maxC)}${st.currentRows}`,
                }));
            }
        }
    }, [clearDragVisuals, tryUpdateFormulaPointRef]);
    const commitSelectionDragRef = (0, react_1.useRef)(commitSelectionDrag);
    commitSelectionDragRef.current = commitSelectionDrag;
    const handleStartFillHandle = (0, react_1.useCallback)((_cellId, point) => {
        const st = stateRef.current;
        if (st.readOnly || st.editingCell)
            return;
        const b = st.selectionBounds ||
            (() => {
                const p = (0, formulaEngine_1.parseCellId)(st.selectedCell);
                return p ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row } : null;
            })();
        if (!b)
            return;
        setContextMenu(null);
        const px = react_native_1.Platform.OS === 'web' ? (point?.clientX ?? point?.pageX) : point?.pageX;
        const py = react_native_1.Platform.OS === 'web' ? (point?.clientY ?? point?.pageY) : point?.pageY;
        if (react_native_1.Platform.OS === 'web') {
            refreshWebPaneOrigin();
        }
        else if (typeof px === 'number' && typeof py === 'number') {
            const cornerRelX = (st.colOffsets[b.maxCol + 1] ?? 0) - scrollXRef.current;
            const headerH = st.scaledCellHeight || 32;
            let cornerRelY;
            if (st.freezeCount > 0 && b.maxRow <= st.freezeCount) {
                cornerRelY = headerH + (st.rowOffsets[b.maxRow] ?? 0);
            }
            else {
                const dispIdx = findFirstGe(st.displayedRowNums, b.maxRow);
                cornerRelY =
                    headerH +
                        st.frozenTotalHeight +
                        (st.displayedOffsets[dispIdx + 1] ?? 0) -
                        scrollYRef.current;
            }
            gridPaneOriginRef.current = { x: px - cornerRelX, y: py - cornerRelY };
        }
        else {
            gridRightPaneRef.current?.measureInWindow?.((rx, ry) => {
                gridPaneOriginRef.current = { x: rx, y: ry };
            });
        }
        if (typeof px === 'number' && typeof py === 'number') {
            dragStartPointerRef.current = { px, py };
            dragPointerRef.current = { px, py };
        }
        else {
            dragStartPointerRef.current = null;
            dragPointerRef.current = null;
        }
        moveDragRef.current = {
            kind: 'autofill',
            sourceBounds: b,
            targetBounds: b,
        };
        if (react_native_1.Platform.OS !== 'web') {
            setIsTouchSelecting(true);
        }
        dragOverlayActiveRef.current = true;
        setIsDragOverlayActive(true);
        const label = formatSelectionLabel(`${(0, formulaEngine_1.colIndexToLetter)(b.minCol)}${b.minRow}`, `${(0, formulaEngine_1.colIndexToLetter)(b.maxCol)}${b.maxRow}`);
        dragOverlayRef.current?.setPreview({
            mode: 'autofill',
            anchorCol: b.minCol,
            anchorRow: b.minRow,
            focusCol: b.maxCol,
            focusRow: b.maxRow,
            autofillBounds: b,
            pillText: `Fill ${label}`,
        }, scrollXRef.current, scrollYRef.current);
        nameBoxRef.current?.setDragLabel(label);
        suppressNextPressRef.current = true;
        setTimeout(() => {
            suppressNextPressRef.current = false;
        }, 350);
        st.focusGridContainer();
    }, [refreshWebPaneOrigin]);
    const handleCellMouseDown = (0, react_1.useCallback)((cellId, shiftKey, startMove, clickCount = 1, point) => {
        // Compatibility mousedown right after a long-press release on this cell
        // must not dismiss the just-opened context menu.
        if (menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800 && lastMenuCellIdRef.current === cellId)
            return;
        const st = stateRef.current;
        setContextMenu(null);
        if (st.activePopover !== 'none')
            setActivePopover('none');
        refreshWebPaneOrigin();
        const pt = point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;
        // Excel formula pointing on click or shift-range while typing =SUM(
        if (!startMove && tryUpdateFormulaPointRef(cellId)) {
            const parsedAnchor = (0, formulaEngine_1.parseCellId)(cellId);
            dragAnchorRef.current = cellId;
            isDraggingRef.current = true;
            dragMovedRef.current = false;
            lastDragHoverRef.current = cellId;
            dragStartPointerRef.current = pt;
            dragPointerRef.current = pt;
            if (parsedAnchor) {
                activeSelectionDragRef.current = {
                    kind: 'cell',
                    anchorCol: parsedAnchor.colIndex,
                    anchorRow: parsedAnchor.row,
                    anchorId: cellId,
                    focusCol: parsedAnchor.colIndex,
                    focusRow: parsedAnchor.row,
                    focusId: cellId,
                    moved: false,
                    formulaMode: true,
                };
            }
            suppressNextPressRef.current = true;
            return;
        }
        if (st.editingCell && st.editingCell !== cellId) {
            st.commitPendingEdits();
        }
        else if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
            st.commitPendingEdits();
        }
        // Format Painter must run here: the normal mouse path below sets
        // suppressNextPressRef, which would otherwise block the press handler.
        if (painterFormatRef.current && !st.readOnly) {
            const painted = painterFormatRef.current;
            painterFormatRef.current = null;
            setPainterFormat(null);
            st.updateActiveSheet((s) => ({
                ...s,
                formats: {
                    ...s.formats,
                    [cellId]: { ...(s.formats[cellId] || {}), ...painted },
                },
            }), true);
            st.selectCellTarget(cellId, false, false);
            suppressNextPressRef.current = true;
            st.focusGridContainer();
            return;
        }
        // Clicking a covered merged cell selects its anchor (mouse path).
        {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            const mergedHit = (curSheet?.mergedCells || []).find((m) => {
                const b = parseRangeLabel(`${m.start}:${m.end}`);
                return b && isCellInBounds(cellId, b) && m.start !== cellId;
            });
            if (mergedHit) {
                st.selectCellTarget(mergedHit.start, false, false);
                suppressNextPressRef.current = true;
                st.focusGridContainer();
                return;
            }
        }
        if (startMove && !st.readOnly) {
            const parsed = (0, formulaEngine_1.parseCellId)(cellId);
            const bounds = st.selectionBounds ||
                (parsed
                    ? {
                        minCol: parsed.colIndex,
                        maxCol: parsed.colIndex,
                        minRow: parsed.row,
                        maxRow: parsed.row,
                    }
                    : null);
            if (parsed && bounds) {
                dragStartPointerRef.current = pt;
                dragPointerRef.current = pt;
                moveDragRef.current = {
                    kind: 'cell',
                    grabOffsetCol: parsed.colIndex - bounds.minCol,
                    grabOffsetRow: parsed.row - bounds.minRow,
                    sourceBounds: bounds,
                    destCol: bounds.minCol,
                    destRow: bounds.minRow,
                };
                setDropPreviewBounds(bounds);
                suppressNextPressRef.current = true;
                st.focusGridContainer();
                return;
            }
        }
        if (shiftKey) {
            st.selectCellTarget(cellId, true, false);
            suppressNextPressRef.current = true;
            setTimeout(() => {
                suppressNextPressRef.current = false;
            }, 60);
            st.focusGridContainer();
            return;
        }
        const now = Date.now();
        const isDoubleTap = clickCount >= 2 ||
            (lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 420);
        lastTapRef.current = { cellId, time: now };
        if (isDoubleTap && !st.readOnly) {
            const val = st.data[cellId] || '';
            inlineTextRef.current = val;
            setInlineText(val);
            editingCellRef.current = cellId;
            setEditingCell(cellId);
            suppressNextPressRef.current = true;
            return;
        }
        const parsedAnchor = (0, formulaEngine_1.parseCellId)(cellId);
        dragAnchorRef.current = cellId;
        isDraggingRef.current = true;
        dragMovedRef.current = false;
        lastDragHoverRef.current = cellId;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        if (parsedAnchor) {
            activeSelectionDragRef.current = {
                kind: 'cell',
                anchorCol: parsedAnchor.colIndex,
                anchorRow: parsedAnchor.row,
                anchorId: cellId,
                focusCol: parsedAnchor.colIndex,
                focusRow: parsedAnchor.row,
                focusId: cellId,
                moved: false,
                formulaMode: false,
            };
        }
        st.selectCellTarget(cellId, false, false);
        suppressNextPressRef.current = true;
        st.focusGridContainer();
    }, [refreshWebPaneOrigin, tryUpdateFormulaPointRef]);
    const handleCellMouseEnter = (0, react_1.useCallback)((cellId) => {
        // On desktop Web, window mousemove + rAF coordinate mapping handles cell/autofill/move drags
        // including edge auto-scrolling. Keep this fallback only for synthetic events without pointer coords.
        if (dragPointerRef.current)
            return;
        if (moveDragRef.current && moveDragRef.current.kind === 'autofill') {
            const parsed = (0, formulaEngine_1.parseCellId)(cellId);
            if (!parsed)
                return;
            const drag = moveDragRef.current;
            const nextTarget = computeAutofillTargetBounds(drag.sourceBounds, parsed.colIndex, parsed.row);
            drag.targetBounds = nextTarget;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const label = formatSelectionLabel(`${(0, formulaEngine_1.colIndexToLetter)(nextTarget.minCol)}${nextTarget.minRow}`, `${(0, formulaEngine_1.colIndexToLetter)(nextTarget.maxCol)}${nextTarget.maxRow}`);
            dragOverlayRef.current?.setPreview({
                mode: 'autofill',
                anchorCol: drag.sourceBounds.minCol,
                anchorRow: drag.sourceBounds.minRow,
                focusCol: drag.sourceBounds.maxCol,
                focusRow: drag.sourceBounds.maxRow,
                autofillBounds: nextTarget,
                pillText: `Fill ${label}`,
            }, scrollXRef.current, scrollYRef.current);
            nameBoxRef.current?.setDragLabel(label);
            return;
        }
        if (moveDragRef.current && moveDragRef.current.kind === 'cell') {
            const parsed = (0, formulaEngine_1.parseCellId)(cellId);
            if (!parsed)
                return;
            const drag = moveDragRef.current;
            const nextDestCol = Math.max(0, parsed.colIndex - drag.grabOffsetCol);
            const nextDestRow = Math.max(1, parsed.row - drag.grabOffsetRow);
            if (nextDestCol !== drag.destCol || nextDestRow !== drag.destRow) {
                drag.destCol = nextDestCol;
                drag.destRow = nextDestRow;
                const w = drag.sourceBounds.maxCol - drag.sourceBounds.minCol;
                const h = drag.sourceBounds.maxRow - drag.sourceBounds.minRow;
                setDropPreviewBounds({
                    minCol: nextDestCol,
                    maxCol: nextDestCol + w,
                    minRow: nextDestRow,
                    maxRow: nextDestRow + h,
                });
            }
            return;
        }
        if (!isDraggingRef.current || !dragAnchorRef.current)
            return;
        if (lastDragHoverRef.current === cellId)
            return;
        lastDragHoverRef.current = cellId;
        dragMovedRef.current = true;
        const selDrag = activeSelectionDragRef.current;
        const parsed = (0, formulaEngine_1.parseCellId)(cellId);
        if (selDrag && selDrag.kind === 'cell' && parsed) {
            selDrag.focusCol = parsed.colIndex;
            selDrag.focusRow = parsed.row;
            selDrag.focusId = cellId;
            selDrag.moved = cellId !== selDrag.anchorId;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const label = formatSelectionLabel(selDrag.anchorId, selDrag.focusId);
            dragOverlayRef.current?.setPreview({
                mode: 'cell',
                anchorCol: selDrag.anchorCol,
                anchorRow: selDrag.anchorRow,
                focusCol: selDrag.focusCol,
                focusRow: selDrag.focusRow,
                pillText: null,
            }, scrollXRef.current, scrollYRef.current);
            if (selDrag.formulaMode) {
                tryUpdateFormulaPointRef(selDrag.anchorId, selDrag.focusId);
            }
            else {
                nameBoxRef.current?.setDragLabel(label);
            }
        }
    }, [computeAutofillTargetBounds, tryUpdateFormulaPointRef]);
    const handleCellTouchHoldStart = (0, react_1.useCallback)((cellId, point) => {
        const px = react_native_1.Platform.OS === 'web' ? (point?.clientX ?? point?.pageX) : point?.pageX;
        const py = react_native_1.Platform.OS === 'web' ? (point?.clientY ?? point?.pageY) : point?.pageY;
        touchHoldPointRef.current = typeof px === 'number' && typeof py === 'number' ? { x: px, y: py } : null;
        if (isDraggingRef.current)
            return;
        const st = stateRef.current;
        if (st.editingCell)
            return;
        setContextMenu(null);
        if (st.activePopover !== 'none')
            setActivePopover('none');
        if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
            st.commitPendingEdits();
        }
        const parsedAnchor = (0, formulaEngine_1.parseCellId)(cellId);
        if (!parsedAnchor)
            return;
        if (react_native_1.Platform.OS === 'web') {
            refreshWebPaneOrigin();
        }
        else if (typeof px === 'number' &&
            typeof py === 'number' &&
            typeof point?.locationX === 'number' &&
            typeof point?.locationY === 'number') {
            // Calibrate directly in ReactRootView pageX/pageY space (immune to Android statusBar measureInWindow shift).
            const cellRelX = (st.colOffsets[parsedAnchor.colIndex] ?? 0) - scrollXRef.current;
            const headerH = st.scaledCellHeight || 32;
            let cellRelY;
            if (st.freezeCount > 0 && parsedAnchor.row <= st.freezeCount) {
                cellRelY = headerH + (st.rowOffsets[parsedAnchor.row - 1] ?? 0);
            }
            else {
                const dispIdx = findFirstGe(st.displayedRowNums, parsedAnchor.row);
                cellRelY =
                    headerH +
                        st.frozenTotalHeight +
                        (st.displayedOffsets[dispIdx] ?? 0) -
                        scrollYRef.current;
            }
            gridPaneOriginRef.current = {
                x: px - (cellRelX + point.locationX),
                y: py - (cellRelY + point.locationY),
            };
        }
        else {
            gridRightPaneRef.current?.measureInWindow?.((rx, ry) => {
                gridPaneOriginRef.current = { x: rx, y: ry };
            });
        }
        touchSelectingRef.current = true;
        touchAnchorRef.current = cellId;
        // Consume the release press now: on web the cell's onPress can fire BEFORE
        // the container's onTouchEnd that opens the context menu, which would
        // otherwise clear the just-opened menu (and start an edit).
        suppressNextPressRef.current = true;
        touchDragMovedRef.current = false;
        lastDragHoverRef.current = cellId;
        if (typeof px === 'number' && typeof py === 'number') {
            dragStartPointerRef.current = { px, py };
            dragPointerRef.current = { px, py };
        }
        else {
            dragStartPointerRef.current = null;
            dragPointerRef.current = null;
        }
        activeSelectionDragRef.current = {
            kind: 'cell',
            anchorCol: parsedAnchor.colIndex,
            anchorRow: parsedAnchor.row,
            anchorId: cellId,
            focusCol: parsedAnchor.colIndex,
            focusRow: parsedAnchor.row,
            focusId: cellId,
            moved: false,
            formulaMode: false,
        };
        setIsTouchSelecting(true);
        dragOverlayActiveRef.current = true;
        setIsDragOverlayActive(true);
        dragOverlayRef.current?.setPreview({
            mode: 'cell',
            anchorCol: parsedAnchor.colIndex,
            anchorRow: parsedAnchor.row,
            focusCol: parsedAnchor.colIndex,
            focusRow: parsedAnchor.row,
            pillText: `Selecting ${cellId}`,
        }, scrollXRef.current, scrollYRef.current);
        nameBoxRef.current?.setDragLabel(cellId);
        st.selectCellTarget(cellId, false, false);
    }, [refreshWebPaneOrigin]);
    const handleGridTouchMove = (0, react_1.useCallback)((e) => {
        const isAutofill = moveDragRef.current?.kind === 'autofill';
        if (!isAutofill && (!touchSelectingRef.current || !touchAnchorRef.current))
            return;
        const touch = e?.nativeEvent?.touches?.[0] || e?.nativeEvent;
        if (!touch)
            return;
        const px = react_native_1.Platform.OS === 'web' ? (touch.clientX ?? touch.pageX) : touch.pageX;
        const py = react_native_1.Platform.OS === 'web' ? (touch.clientY ?? touch.pageY) : touch.pageY;
        if (typeof px !== 'number' || typeof py !== 'number')
            return;
        dragPointerRef.current = { px, py };
        if (!dragStartPointerRef.current) {
            dragStartPointerRef.current = { px, py };
        }
        schedulePointerDragUpdate();
        ensureAutoScrollLoop();
    }, [schedulePointerDragUpdate, ensureAutoScrollLoop]);
    const handleRowMouseDown = (0, react_1.useCallback)((rowNum, startMove, shiftKey = false, point) => {
        const st = stateRef.current;
        setContextMenu(null);
        refreshWebPaneOrigin();
        const pt = point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;
        if (startMove && !st.readOnly && st.selectionBounds) {
            const count = st.selectionBounds.maxRow - st.selectionBounds.minRow + 1;
            dragStartPointerRef.current = pt;
            dragPointerRef.current = pt;
            moveDragRef.current = {
                kind: 'row',
                startRow: st.selectionBounds.minRow,
                count,
                destRow: st.selectionBounds.minRow,
            };
            setDropRowTarget(st.selectionBounds.minRow);
            suppressNextPressRef.current = true;
            return;
        }
        if (shiftKey) {
            const anchorRow = rowDragAnchorRef.current ?? st.selectionBounds?.minRow ?? rowNum;
            const firstCol = st.colLetters[0] || 'A';
            const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${firstCol}${Math.min(anchorRow, rowNum)}`,
                selectionEnd: `${lastCol}${Math.max(anchorRow, rowNum)}`,
            }));
            suppressNextPressRef.current = true;
            return;
        }
        isDraggingRef.current = true;
        rowDragAnchorRef.current = rowNum;
        dragMovedRef.current = false;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        activeSelectionDragRef.current = {
            kind: 'row',
            anchorRow: rowNum,
            focusRow: rowNum,
            moved: false,
        };
    }, [refreshWebPaneOrigin]);
    const handleRowMouseEnter = (0, react_1.useCallback)((rowNum) => {
        if (dragPointerRef.current)
            return;
        if (moveDragRef.current && moveDragRef.current.kind === 'row') {
            const drag = moveDragRef.current;
            const maxStart = Math.max(1, stateRef.current.currentRows - drag.count + 1);
            const clamped = Math.max(1, Math.min(maxStart, rowNum));
            if (clamped !== drag.destRow) {
                drag.destRow = clamped;
                setDropRowTarget(clamped);
            }
            return;
        }
        if (isDraggingRef.current && rowDragAnchorRef.current !== null) {
            const anchorRow = rowDragAnchorRef.current;
            const st = stateRef.current;
            dragMovedRef.current = true;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            const minR = Math.min(anchorRow, rowNum);
            const maxR = Math.max(anchorRow, rowNum);
            const firstCol = st.colLetters[0] || 'A';
            const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
            activeSelectionDragRef.current = { kind: 'row', anchorRow, focusRow: rowNum, moved: true };
            dragOverlayRef.current?.setPreview({
                mode: 'row',
                anchorCol: 0,
                anchorRow: minR,
                focusCol: Math.max(0, st.currentCols - 1),
                focusRow: maxR,
            }, scrollXRef.current, scrollYRef.current);
            nameBoxRef.current?.setDragLabel(`${firstCol}${minR}:${lastCol}${maxR}`);
        }
    }, []);
    const handleColMouseDown = (0, react_1.useCallback)((colIndex, startMove, shiftKey = false, point) => {
        const st = stateRef.current;
        setContextMenu(null);
        refreshWebPaneOrigin();
        const pt = point && typeof point.clientX === 'number' && typeof point.clientY === 'number'
            ? { px: point.clientX, py: point.clientY }
            : null;
        if (startMove && !st.readOnly && st.selectionBounds) {
            const count = st.selectionBounds.maxCol - st.selectionBounds.minCol + 1;
            dragStartPointerRef.current = pt;
            dragPointerRef.current = pt;
            moveDragRef.current = {
                kind: 'col',
                startCol: st.selectionBounds.minCol,
                count,
                destCol: st.selectionBounds.minCol,
            };
            setDropColTarget(st.selectionBounds.minCol);
            suppressNextPressRef.current = true;
            return;
        }
        if (shiftKey) {
            const anchorCol = colDragAnchorRef.current ?? st.selectionBounds?.minCol ?? colIndex;
            const minC = Math.min(anchorCol, colIndex);
            const maxC = Math.max(anchorCol, colIndex);
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${(0, formulaEngine_1.colIndexToLetter)(minC)}1`,
                selectionEnd: `${(0, formulaEngine_1.colIndexToLetter)(maxC)}${st.currentRows}`,
            }));
            suppressNextPressRef.current = true;
            return;
        }
        isDraggingRef.current = true;
        colDragAnchorRef.current = colIndex;
        dragMovedRef.current = false;
        dragStartPointerRef.current = pt;
        dragPointerRef.current = pt;
        activeSelectionDragRef.current = {
            kind: 'col',
            anchorCol: colIndex,
            focusCol: colIndex,
            moved: false,
        };
    }, [refreshWebPaneOrigin]);
    const handleColMouseEnter = (0, react_1.useCallback)((colIndex) => {
        if (dragPointerRef.current)
            return;
        if (moveDragRef.current && moveDragRef.current.kind === 'col') {
            const drag = moveDragRef.current;
            const maxStart = Math.max(0, stateRef.current.currentCols - drag.count);
            const clamped = Math.max(0, Math.min(maxStart, colIndex));
            if (clamped !== drag.destCol) {
                drag.destCol = clamped;
                setDropColTarget(clamped);
            }
            return;
        }
        if (isDraggingRef.current && colDragAnchorRef.current !== null) {
            const anchorCol = colDragAnchorRef.current;
            const st = stateRef.current;
            const minC = Math.min(anchorCol, colIndex);
            const maxC = Math.max(anchorCol, colIndex);
            dragMovedRef.current = true;
            if (!dragOverlayActiveRef.current) {
                dragOverlayActiveRef.current = true;
                setIsDragOverlayActive(true);
            }
            activeSelectionDragRef.current = {
                kind: 'col',
                anchorCol,
                focusCol: colIndex,
                moved: true,
            };
            dragOverlayRef.current?.setPreview({
                mode: 'col',
                anchorCol: minC,
                anchorRow: 1,
                focusCol: maxC,
                focusRow: st.currentRows,
            }, scrollXRef.current, scrollYRef.current);
            nameBoxRef.current?.setDragLabel(`${(0, formulaEngine_1.colIndexToLetter)(minC)}1:${(0, formulaEngine_1.colIndexToLetter)(maxC)}${st.currentRows}`);
        }
    }, []);
    const handleGridTouchEnd = (0, react_1.useCallback)((e) => {
        // Prevent the compatibility mouse/click sequence after a touch-select or
        // autofill drag: the just-opened context menu (from the long-press
        // contextmenu event) sits under the release point and the compat click
        // would otherwise activate its first item (e.g. Cut) and clear the cell.
        if (touchSelectingRef.current || moveDragRef.current?.kind === 'autofill') {
            if (e?.cancelable)
                e.preventDefault?.();
        }
        stopDragLoops();
        dragPointerRef.current = null;
        dragStartPointerRef.current = null;
        if (moveDragRef.current && moveDragRef.current.kind === 'autofill') {
            const drag = moveDragRef.current;
            moveDragRef.current = null;
            clearDragVisuals();
            setIsTouchSelecting(false);
            setAutofillPreviewBounds(null);
            if (drag.targetBounds.minCol !== drag.sourceBounds.minCol ||
                drag.targetBounds.maxCol !== drag.sourceBounds.maxCol ||
                drag.targetBounds.minRow !== drag.sourceBounds.minRow ||
                drag.targetBounds.maxRow !== drag.sourceBounds.maxRow) {
                stateRef.current.commitAutofillRange(drag.sourceBounds, drag.targetBounds);
            }
            return;
        }
        if (!touchSelectingRef.current)
            return;
        const moved = touchDragMovedRef.current || Boolean(activeSelectionDragRef.current?.moved);
        const anchor = touchAnchorRef.current;
        const holdPoint = touchHoldPointRef.current;
        touchSelectingRef.current = false;
        touchAnchorRef.current = null;
        touchHoldPointRef.current = null;
        touchDragMovedRef.current = false;
        lastDragHoverRef.current = null;
        setIsTouchSelecting(false);
        commitSelectionDrag();
        suppressNextPressRef.current = true;
        setTimeout(() => {
            suppressNextPressRef.current = false;
        }, 350);
        if (!moved && anchor) {
            const st = stateRef.current;
            st.commitPendingEdits();
            const parsed = (0, formulaEngine_1.parseCellId)(anchor);
            if (parsed) {
                // Web (mobile browsers): anchor the menu at the long-press point.
                // Native keeps the centered placement (0,0 clamped by the renderer).
                const hold = holdPoint;
                const isWebHold = react_native_1.Platform.OS === 'web';
                setContextMenu({
                    kind: 'cell',
                    x: isWebHold && hold ? hold.x : 0,
                    y: isWebHold && hold ? hold.y : 0,
                    targetRow: parsed.row,
                    targetCol: parsed.colIndex,
                });
                menuOpenedAtRef.current = Date.now();
                menuOpenedViaTouchRef.current = true;
                lastMenuCellIdRef.current = anchor;
            }
        }
    }, [stopDragLoops, clearDragVisuals, commitSelectionDrag]);
    const handleOpenCellContextMenu = (0, react_1.useCallback)((cellId, clientX, clientY, viaTouch) => {
        const st = stateRef.current;
        st.commitPendingEdits();
        const parsed = (0, formulaEngine_1.parseCellId)(cellId);
        if (!parsed)
            return;
        const b = st.selectionBounds;
        const isInsideExistingRange = b !== null &&
            parsed.colIndex >= b.minCol &&
            parsed.colIndex <= b.maxCol &&
            parsed.row >= b.minRow &&
            parsed.row <= b.maxRow;
        if (!isInsideExistingRange) {
            st.selectCellTarget(cellId, false, false);
        }
        setContextMenu({
            kind: 'cell',
            x: clientX,
            y: clientY,
            targetRow: parsed.row,
            targetCol: parsed.colIndex,
        });
        menuOpenedAtRef.current = Date.now();
        menuOpenedViaTouchRef.current = !!viaTouch;
        lastMenuCellIdRef.current = cellId;
    }, []);
    const handleOpenColMenu = (0, react_1.useCallback)((col, colIndex, clientX, clientY, viaTouch) => {
        // RN Web fires onPress after onLongPress on release; consume it so the
        // header press doesn't immediately dismiss this menu. Touch-web only:
        // native mobile doesn't emit a compat press and desktop right-click must not suppress.
        if (viaTouch && react_native_1.Platform.OS === 'web') {
            suppressNextPressRef.current = true;
            setTimeout(() => {
                suppressNextPressRef.current = false;
            }, 350);
        }
        const st = stateRef.current;
        st.commitPendingEdits();
        const b = st.selectionBounds;
        const fullColSelected = b !== null &&
            b.minRow === 1 &&
            b.maxRow === st.currentRows &&
            colIndex >= b.minCol &&
            colIndex <= b.maxCol;
        if (!fullColSelected) {
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${col}1`,
                selectionEnd: `${col}${st.currentRows}`,
            }));
        }
        setContextMenu({
            kind: 'col',
            x: clientX,
            y: clientY,
            targetRow: 1,
            targetCol: colIndex,
        });
        menuOpenedAtRef.current = Date.now();
        menuOpenedViaTouchRef.current = !!viaTouch;
    }, []);
    const handleOpenRowMenu = (0, react_1.useCallback)((rowNum, clientX, clientY, viaTouch) => {
        if (viaTouch && react_native_1.Platform.OS === 'web') {
            suppressNextPressRef.current = true;
            setTimeout(() => {
                suppressNextPressRef.current = false;
            }, 350);
        }
        const st = stateRef.current;
        st.commitPendingEdits();
        const b = st.selectionBounds;
        const firstCol = st.colLetters[0] || 'A';
        const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
        const fullRowSelected = b !== null &&
            b.minCol === 0 &&
            b.maxCol === st.colLetters.length - 1 &&
            rowNum >= b.minRow &&
            rowNum <= b.maxRow;
        if (!fullRowSelected) {
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${firstCol}${rowNum}`,
                selectionEnd: `${lastCol}${rowNum}`,
            }));
        }
        setContextMenu({
            kind: 'row',
            x: clientX,
            y: clientY,
            targetRow: rowNum,
            targetCol: 0,
        });
        menuOpenedAtRef.current = Date.now();
        menuOpenedViaTouchRef.current = !!viaTouch;
    }, []);
    const handlePressCell = (0, react_1.useCallback)((cellId, shiftKey) => {
        if (suppressNextPressRef.current || dragMovedRef.current) {
            suppressNextPressRef.current = false;
            return;
        }
        // Compatibility press right after a long-press release on this cell (web touch) must
        // not dismiss the just-opened context menu (or start an edit).
        if (react_native_1.Platform.OS === 'web' &&
            menuOpenedViaTouchRef.current &&
            Date.now() - menuOpenedAtRef.current < 800 &&
            lastMenuCellIdRef.current === cellId) {
            return;
        }
        setContextMenu(null);
        const st = stateRef.current;
        if (st.activePopover !== 'none')
            setActivePopover('none');
        if (tryUpdateFormulaPointRef(cellId)) {
            if (react_native_1.Platform.OS !== 'web' && isFormulaBarFocusedRef.current) {
                setTimeout(() => formulaInputRef.current?.focus?.(), 20);
            }
            st.focusGridContainer();
            return;
        }
        // Format Painter: apply copied format to the tapped cell, then stop.
        if (painterFormatRef.current && !st.readOnly) {
            const painted = painterFormatRef.current;
            painterFormatRef.current = null;
            setPainterFormat(null);
            st.updateActiveSheet((s) => ({
                ...s,
                formats: {
                    ...s.formats,
                    [cellId]: { ...(s.formats[cellId] || {}), ...painted },
                },
            }), true);
            st.selectCellTarget(cellId, false, false);
            st.focusGridContainer();
            return;
        }
        // Tapping a covered merged cell selects its anchor instead.
        {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            const mergedHit = (curSheet?.mergedCells || []).find((m) => {
                const b = parseRangeLabel(`${m.start}:${m.end}`);
                return b && isCellInBounds(cellId, b) && m.start !== cellId;
            });
            if (mergedHit) {
                st.selectCellTarget(mergedHit.start, false, false);
                st.focusGridContainer();
                return;
            }
        }
        const wasInlineEditingOther = Boolean(st.editingCell && st.editingCell !== cellId);
        const wasFormulaFocusedOther = Boolean(react_native_1.Platform.OS !== 'web' && isFormulaBarFocusedRef.current && st.selectedCell !== cellId);
        if (wasInlineEditingOther) {
            if (react_native_1.Platform.OS !== 'web') {
                suppressBlurExitRef.current = true;
                setTimeout(() => {
                    suppressBlurExitRef.current = false;
                }, 260);
            }
            st.commitPendingEdits();
        }
        else if (formulaDraftRef.current !== null && st.selectedCell !== cellId) {
            st.commitPendingEdits();
        }
        if (shiftKey) {
            st.selectCellTarget(cellId, true, false);
            st.focusGridContainer();
            return;
        }
        const now = Date.now();
        const isSecondTap = lastTapRef.current.cellId === cellId && now - lastTapRef.current.time < 450;
        const alreadySelected = st.selectedCell === cellId && !st.selectionEnd;
        lastTapRef.current = { cellId, time: now };
        const editLocked = (() => {
            const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
            return curSheet ? isCellLockedOnSheet(curSheet, cellId) : false;
        })();
        if ((alreadySelected || isSecondTap || (react_native_1.Platform.OS !== 'web' && wasInlineEditingOther)) &&
            !st.readOnly &&
            !editLocked) {
            if (react_native_1.Platform.OS !== 'web' && wasInlineEditingOther) {
                st.selectCellTarget(cellId, false, false);
            }
            const val = st.data[cellId] || '';
            inlineTextRef.current = val;
            setInlineText(val);
            editingCellRef.current = cellId;
            setEditingCell(cellId);
            return;
        }
        st.selectCellTarget(cellId, false, false);
        if (wasFormulaFocusedOther) {
            const val = st.data[cellId] || '';
            formulaDraftRef.current = val;
            setFormulaDraft(val);
            setTimeout(() => formulaInputRef.current?.focus?.(), 20);
        }
        st.focusGridContainer();
    }, []);
    const handleChangeInline = (0, react_1.useCallback)((text) => {
        inlineTextRef.current = text;
        setInlineText(text);
    }, []);
    const handleInlineKeyAction = (0, react_1.useCallback)((key, shiftKey) => {
        const st = stateRef.current;
        const current = st.editingCell || st.selectedCell;
        if (key === 'Escape') {
            formulaPointRef.current = null;
            editingCellRef.current = null;
            setEditingCell(null);
            inlineTextRef.current = '';
            setInlineText('');
            st.focusGridContainer();
            return;
        }
        if (react_native_1.Platform.OS !== 'web') {
            suppressBlurExitRef.current = true;
            setTimeout(() => {
                suppressBlurExitRef.current = false;
            }, 260);
        }
        st.commitPendingEdits();
        const parsed = (0, formulaEngine_1.parseCellId)(current);
        if (parsed) {
            let nextCellId = null;
            if (key === 'Enter') {
                const nextRow = shiftKey
                    ? Math.max(1, parsed.row - 1)
                    : Math.min(st.currentRows, parsed.row + 1);
                nextCellId = `${parsed.col}${nextRow}`;
            }
            else if (key === 'Tab') {
                const nextCol = shiftKey
                    ? Math.max(0, parsed.colIndex - 1)
                    : Math.min(st.currentCols - 1, parsed.colIndex + 1);
                nextCellId = `${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${parsed.row}`;
            }
            if (nextCellId) {
                st.selectCellTarget(nextCellId, false, true);
                if (react_native_1.Platform.OS !== 'web' && !st.readOnly) {
                    const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
                    const locked = curSheet ? isCellLockedOnSheet(curSheet, nextCellId) : false;
                    if (!locked) {
                        const nextVal = curSheet?.data[nextCellId] || '';
                        inlineTextRef.current = nextVal;
                        setInlineText(nextVal);
                        editingCellRef.current = nextCellId;
                        setEditingCell(nextCellId);
                        setTimeout(() => inlineInputRef.current?.focus?.(), 30);
                        return;
                    }
                }
            }
        }
        st.focusGridContainer();
    }, []);
    const handleBlurInline = (0, react_1.useCallback)(() => {
        if (formulaPointRef.current)
            return;
        if (react_native_1.Platform.OS !== 'web' &&
            (suppressBlurExitRef.current ||
                activePopoverRef.current !== 'none' ||
                toolModalRef.current !== null ||
                contextMenuRef.current !== null)) {
            stateRef.current.commitPendingEdits(true);
            return;
        }
        stateRef.current.commitPendingEdits();
    }, []);
    const handlePressColHeader = (0, react_1.useCallback)((col, shiftKey = false) => {
        if (suppressNextPressRef.current) {
            suppressNextPressRef.current = false;
            return;
        }
        const st = stateRef.current;
        st.commitPendingEdits();
        if (shiftKey && st.selectionBounds) {
            const colIdx = (0, formulaEngine_1.colLetterToIndex)(col);
            const minC = Math.min(st.selectionBounds.minCol, colIdx);
            const maxC = Math.max(st.selectionBounds.maxCol, colIdx);
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${(0, formulaEngine_1.colIndexToLetter)(minC)}1`,
                selectionEnd: `${(0, formulaEngine_1.colIndexToLetter)(maxC)}${st.currentRows}`,
            }));
        }
        else {
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${col}1`,
                selectionEnd: `${col}${st.currentRows}`,
            }));
        }
        st.focusGridContainer();
    }, []);
    const handlePressRowHeader = (0, react_1.useCallback)((rowNum, shiftKey = false) => {
        if (suppressNextPressRef.current) {
            suppressNextPressRef.current = false;
            return;
        }
        const st = stateRef.current;
        st.commitPendingEdits();
        const firstCol = st.colLetters[0] || 'A';
        const lastCol = st.colLetters[st.colLetters.length - 1] || 'Z';
        if (shiftKey && st.selectionBounds) {
            const minR = Math.min(st.selectionBounds.minRow, rowNum);
            const maxR = Math.max(st.selectionBounds.maxRow, rowNum);
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${firstCol}${minR}`,
                selectionEnd: `${lastCol}${maxR}`,
            }));
        }
        else {
            st.updateActiveSheet((s) => ({
                ...s,
                selectedCell: `${firstCol}${rowNum}`,
                selectionEnd: `${lastCol}${rowNum}`,
            }));
        }
        st.focusGridContainer();
    }, []);
    // --- Formula Bar Handlers ---
    const handleFormulaBarChange = (0, react_1.useCallback)((text) => {
        if (readOnly)
            return;
        formulaDraftRef.current = text;
        setFormulaDraft(text);
        if (editingCell === selectedCell) {
            inlineTextRef.current = text;
            setInlineText(text);
        }
    }, [readOnly, editingCell, selectedCell]);
    const handleFormulaBarSubmit = (0, react_1.useCallback)((shiftKey = false) => {
        commitPendingEdits();
        const parsed = (0, formulaEngine_1.parseCellId)(selectedCell);
        if (parsed) {
            const nextRow = shiftKey
                ? Math.max(1, parsed.row - 1)
                : Math.min(currentRows, parsed.row + 1);
            const nextCellId = `${parsed.col}${nextRow}`;
            selectCellTarget(nextCellId, false, true);
            if (react_native_1.Platform.OS !== 'web') {
                const curSheet = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current);
                const nextVal = curSheet?.data[nextCellId] || '';
                formulaDraftRef.current = nextVal;
                setFormulaDraft(nextVal);
                setTimeout(() => formulaInputRef.current?.focus?.(), 20);
                return;
            }
        }
        focusGridContainer();
    }, [commitPendingEdits, selectedCell, currentRows, selectCellTarget, focusGridContainer]);
    // --- Export & Import Engine (CSV, TSV, AOA, Excel XML, Lossless JSON) ---
    const buildLiveComputedContext = (0, react_1.useCallback)(() => {
        const liveSheets = sheetsRef.current;
        const liveActiveId = activeSheetIdRef.current;
        const liveActive = liveSheets.find((s) => s.id === liveActiveId) || liveSheets[0];
        const liveSheetsByName = {};
        for (const s of liveSheets)
            liveSheetsByName[s.name] = s.data;
        const computedBySheetId = {};
        for (const s of liveSheets) {
            if (!enableFormulas) {
                computedBySheetId[s.id] = s.data;
            }
            else if (s.id === activeSheet.id && s.data === activeSheet.data && liveSheets.length === sheets.length) {
                computedBySheetId[s.id] = computedValues;
            }
            else {
                computedBySheetId[s.id] = (0, formulaEngine_1.computeSheetValues)(s.data, liveSheetsByName, s.name, namedRangesRef.current);
            }
        }
        return { liveSheets, liveActive, liveActiveId: liveActive.id, computedBySheetId };
    }, [enableFormulas, activeSheet.id, activeSheet.data, sheets.length, computedValues]);
    const generateCSV = (0, react_1.useCallback)((options) => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.exportCSV)(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, options);
    }, [buildLiveComputedContext]);
    const generateTSV = (0, react_1.useCallback)((options) => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.exportTSV)(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, options);
    }, [buildLiveComputedContext]);
    const generateAOA = (0, react_1.useCallback)((options) => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.sheetToAOA)(ctx.liveActive.data, ctx.computedBySheetId[ctx.liveActiveId] || {}, {
            ...options,
            rowCount: ctx.liveActive.rowCount ?? rows,
            colCount: ctx.liveActive.colCount ?? defaultColCount,
        });
    }, [buildLiveComputedContext, rows, defaultColCount]);
    const generateWorkbookSnapshot = (0, react_1.useCallback)(() => {
        const liveSheets = sheetsRef.current;
        const liveActive = liveSheets.find((s) => s.id === activeSheetIdRef.current) || liveSheets[0];
        return {
            version: 1,
            app: 'rn-bahi',
            exportedAt: new Date().toISOString(),
            activeSheetId: liveActive.id,
            sheets: liveSheets,
            namedRanges: { ...namedRangesRef.current },
        };
    }, []);
    const generateJSON = (0, react_1.useCallback)((pretty = true) => {
        const liveSheets = sheetsRef.current;
        const liveActive = liveSheets.find((s) => s.id === activeSheetIdRef.current) || liveSheets[0];
        return (0, interop_1.serializeWorkbookJSON)(liveSheets, liveActive.id, pretty);
    }, []);
    const generateExcelXML = (0, react_1.useCallback)(() => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.serializeWorkbookExcelXML)(ctx.liveSheets, ctx.computedBySheetId);
    }, [buildLiveComputedContext]);
    const generateXLSX = (0, react_1.useCallback)((options) => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.serializeWorkbookXLSX)(ctx.liveSheets, ctx.computedBySheetId, {
            ...options,
            activeSheetId: options?.activeSheetId ?? ctx.liveActiveId,
        });
    }, [buildLiveComputedContext]);
    const generatePDF = (0, react_1.useCallback)((options) => {
        const ctx = buildLiveComputedContext();
        return (0, interop_1.serializeWorkbookPDF)(ctx.liveSheets, ctx.computedBySheetId, {
            ...options,
            activeSheetId: options?.activeSheetId ?? ctx.liveActiveId,
        });
    }, [buildLiveComputedContext]);
    const triggerWebDownload = (0, react_1.useCallback)((content, filename, mime) => {
        if (react_native_1.Platform.OS !== 'web')
            return false;
        try {
            const g = globalThis;
            const doc = g.document;
            if (doc && g.Blob && g.URL) {
                const blob = new g.Blob([content], { type: mime });
                const url = g.URL.createObjectURL(blob);
                const link = doc.createElement('a');
                link.href = url;
                link.download = filename;
                doc.body.appendChild(link);
                link.click();
                doc.body.removeChild(link);
                setTimeout(() => {
                    try {
                        g.URL.revokeObjectURL(url);
                    }
                    catch {
                        // ignore
                    }
                }, 1000);
                return true;
            }
        }
        catch {
            // Fall back to preview modal
        }
        return false;
    }, []);
    const handleExportFormat = (0, react_1.useCallback)(async (format, forcePreview = false) => {
        commitPendingEdits();
        const safeName = (activeSheet.name || 'Sheet').replace(/[^a-zA-Z0-9_-]+/g, '_');
        let content = '';
        let filename = `${safeName}.csv`;
        let mime = 'text/csv;charset=utf-8;';
        let title = `CSV Export (${activeSheet.name})`;
        if (format === 'xlsx') {
            content = generateXLSX();
            filename = 'workbook.xlsx';
            mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
            title = 'Excel Workbook (.xlsx)';
        }
        else if (format === 'pdf') {
            content = generatePDF({ title: activeSheet.name || 'rn-bahi Workbook' });
            filename = `${safeName || 'workbook'}.pdf`;
            mime = 'application/pdf';
            title = `PDF Document (${activeSheet.name})`;
        }
        else if (format === 'csv') {
            content = generateCSV({ includeFormulas: false });
            filename = `${safeName}.csv`;
            mime = 'text/csv;charset=utf-8;';
            title = `CSV Export (${activeSheet.name})`;
        }
        else if (format === 'csv-formulas') {
            content = generateCSV({ includeFormulas: true });
            filename = `${safeName}-formulas.csv`;
            mime = 'text/csv;charset=utf-8;';
            title = `CSV Formulas (${activeSheet.name})`;
        }
        else if (format === 'tsv') {
            content = generateTSV({ includeFormulas: false });
            filename = `${safeName}.tsv`;
            mime = 'text/tab-separated-values;charset=utf-8;';
            title = `TSV Export (${activeSheet.name})`;
        }
        else if (format === 'excel-xml') {
            content = generateExcelXML();
            filename = 'workbook.xls';
            mime = 'application/vnd.ms-excel;charset=utf-8;';
            title = 'Excel Workbook (.xls XML)';
        }
        else {
            content = generateJSON(true);
            filename = 'workbook.json';
            mime = 'application/json;charset=utf-8;';
            title = 'JSON Workbook (Lossless)';
        }
        const payload = {
            format,
            content,
            filename,
            mimeType: mime,
            sheetName: activeSheet.name,
        };
        onExport?.(payload);
        if (!forcePreview && triggerWebDownload(content, filename, mime)) {
            setActivePopover('none');
            focusGridContainer();
            return;
        }
        if (!forcePreview && onExportFile) {
            try {
                const handled = await onExportFile(payload);
                if (handled === true) {
                    setActivePopover('none');
                    focusGridContainer();
                    return;
                }
            }
            catch {
                // Fall through to preview modal
            }
        }
        setCsvExportText(typeof content === 'string'
            ? content
            : `${format === 'pdf' ? 'PDF document' : 'Excel workbook'} (${filename}, ${content.byteLength} bytes) ready.\n\nPass onExportFile on native mobile (e.g. expo-file-system + expo-sharing) or export from a browser to download binary files directly.`);
        setExportPreviewMeta({ title, filename, mime });
        setExportCopyFeedback(false);
        setActivePopover('csvModal');
    }, [
        commitPendingEdits,
        activeSheet.name,
        generateXLSX,
        generatePDF,
        generateCSV,
        generateTSV,
        generateExcelXML,
        generateJSON,
        onExport,
        onExportFile,
        triggerWebDownload,
        focusGridContainer,
    ]);
    const shiftSheetPayload = (0, react_1.useCallback)((srcData, srcFormats, rowOffset, colOffset) => {
        const nextData = {};
        const nextFormats = {};
        let maxRow = Math.max(1, rowOffset + 1);
        let maxCol = Math.max(1, colOffset + 1);
        for (const [k, v] of Object.entries(srcData)) {
            const p = (0, formulaEngine_1.parseCellId)(k);
            if (!p)
                continue;
            const r = p.row + rowOffset;
            const c = p.colIndex + colOffset;
            const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
            nextData[id] = v;
            if (r > maxRow)
                maxRow = r;
            if (c + 1 > maxCol)
                maxCol = c + 1;
        }
        for (const [k, fmt] of Object.entries(srcFormats)) {
            const p = (0, formulaEngine_1.parseCellId)(k);
            if (!p)
                continue;
            const r = p.row + rowOffset;
            const c = p.colIndex + colOffset;
            const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
            nextFormats[id] = fmt;
            if (r > maxRow)
                maxRow = r;
            if (c + 1 > maxCol)
                maxCol = c + 1;
        }
        return { data: nextData, formats: nextFormats, maxRow, maxCol };
    }, []);
    const applyGridToActiveSheet = (0, react_1.useCallback)((importedData, importedFormats, neededRows, neededCols, options = {}, format = 'csv') => {
        if (readOnly)
            return;
        commitPendingEdits();
        const startRow = Math.max(1, options.startRow ?? 1);
        const startCol = Math.max(0, options.startCol ?? 0);
        const shouldReplace = options.replaceExisting ?? (startRow === 1 && startCol === 0);
        updateActiveSheet((s) => {
            const nextData = shouldReplace
                ? { ...importedData }
                : { ...s.data, ...importedData };
            const nextFormats = shouldReplace
                ? { ...importedFormats }
                : { ...s.formats, ...importedFormats };
            return {
                ...s,
                data: nextData,
                formats: nextFormats,
                rowCount: Math.max(s.rowCount ?? rows, neededRows),
                colCount: Math.max(s.colCount ?? defaultColCount, neededCols),
                selectedCell: shouldReplace ? 'A1' : `${(0, formulaEngine_1.colIndexToLetter)(startCol)}${startRow}`,
                selectionEnd: undefined,
            };
        }, true);
        onImport?.({
            format,
            sheetCount: 1,
            rowCount: neededRows,
            colCount: neededCols,
        });
    }, [readOnly, commitPendingEdits, updateActiveSheet, rows, defaultColCount, onImport]);
    const applyParsedResult = (0, react_1.useCallback)((parsed, mode, sheetOpts = {}, appendWorkbook = false) => {
        if (readOnly || parsed.sheets.length === 0)
            return;
        commitPendingEdits();
        const first = parsed.sheets[0];
        if (mode === 'replace-sheet') {
            applyGridToActiveSheet(first.data, first.formats || {}, first.rowCount, first.colCount, { replaceExisting: true }, parsed.format);
            return;
        }
        if (mode === 'append-sheet') {
            const hasAnyExisting = Object.keys(activeSheet.data).some((k) => Boolean(activeSheet.data[k]));
            const existingBounds = hasAnyExisting ? (0, interop_1.getPopulatedBounds)(activeSheet.data) : { maxRow: 0, maxCol: 1 };
            const startRow = hasAnyExisting ? existingBounds.maxRow + 1 : 1;
            const shifted = shiftSheetPayload(first.data, first.formats || {}, startRow - 1, 0);
            applyGridToActiveSheet(shifted.data, shifted.formats, shifted.maxRow, shifted.maxCol, { startRow, startCol: 0, replaceExisting: false }, parsed.format);
            return;
        }
        if (mode === 'at-selection') {
            const startRow = Math.max(1, sheetOpts.startRow ?? selectedParsed?.row ?? 1);
            const startCol = Math.max(0, sheetOpts.startCol ?? selectedParsed?.colIndex ?? 0);
            const shifted = shiftSheetPayload(first.data, first.formats || {}, startRow - 1, startCol);
            applyGridToActiveSheet(shifted.data, shifted.formats, shifted.maxRow, shifted.maxCol, { startRow, startCol, replaceExisting: false }, parsed.format);
            return;
        }
        if (mode === 'new-sheet' || (mode === 'replace-workbook' && appendWorkbook)) {
            const prev = sheetsRef.current;
            const ts = Date.now();
            const existingNames = new Set(prev.map((s) => s.name.toLowerCase()));
            const renamePairs = [];
            const added = parsed.sheets.map((imp, idx) => {
                const baseName = imp.name || `Imported${prev.length + idx + 1}`;
                let candidate = baseName;
                let suffix = 2;
                while (existingNames.has(candidate.toLowerCase())) {
                    candidate = `${baseName} (${suffix++})`;
                }
                existingNames.add(candidate.toLowerCase());
                if (candidate !== baseName) {
                    renamePairs.push({ oldName: baseName, newName: candidate });
                }
                return {
                    id: `sheet-${ts}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
                    name: candidate,
                    data: { ...(imp.data || {}) },
                    formats: { ...(imp.formats || {}) },
                    rowCount: Math.max(rows, imp.rowCount || 1),
                    colCount: Math.max(defaultColCount, imp.colCount || 1),
                    colWidths: imp.colWidths ? { ...imp.colWidths } : undefined,
                    rowHeights: imp.rowHeights ? { ...imp.rowHeights } : undefined,
                    tabColor: imp.tabColor,
                    mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
                    freezeRows: imp.freezeRows,
                    filterState: imp.filterState ?? undefined,
                    conditionalFormats: imp.conditionalFormats && imp.conditionalFormats.length > 0
                        ? imp.conditionalFormats
                        : undefined,
                    dataValidations: imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                        ? imp.dataValidations
                        : undefined,
                    sheetProtection: imp.sheetProtection,
                    selectedCell: 'A1',
                };
            });
            if (renamePairs.length > 0) {
                for (const s of added) {
                    for (const [k, raw] of Object.entries(s.data)) {
                        if (typeof raw === 'string' && raw.startsWith('=')) {
                            let updated = raw;
                            for (const rp of renamePairs) {
                                updated = (0, gridOperations_1.renameSheetInFormula)(updated, rp.oldName, rp.newName);
                            }
                            s.data[k] = updated;
                        }
                    }
                }
            }
            const createdFirstId = added[0]?.id;
            commitSheetsSync([...prev, ...added], createdFirstId);
            for (const ns of added) {
                emitLocalOperation({ type: 'add_sheet', sheet: ns });
            }
            const maxR = Math.max(...parsed.sheets.map((s) => s.rowCount || 1));
            const maxC = Math.max(...parsed.sheets.map((s) => s.colCount || 1));
            onImport?.({
                format: parsed.format,
                sheetCount: parsed.sheets.length,
                rowCount: maxR,
                colCount: maxC,
            });
            return;
        }
        if (mode === 'create-new') {
            const tsNew = Date.now();
            const usedNew = new Set();
            const freshSheets = parsed.sheets.map((imp, idx) => {
                const baseName = imp.name || `Sheet${idx + 1}`;
                let candidate = baseName;
                let suffix = 2;
                while (usedNew.has(candidate.toLowerCase())) {
                    candidate = `${baseName} (${suffix++})`;
                }
                usedNew.add(candidate.toLowerCase());
                return {
                    id: `sheet-${tsNew}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
                    name: candidate,
                    data: imp.data || {},
                    formats: imp.formats || {},
                    rowCount: Math.max(rows, imp.rowCount || 1),
                    colCount: Math.max(defaultColCount, imp.colCount || 1),
                    tabColor: imp.tabColor,
                    mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
                    freezeRows: imp.freezeRows,
                    filterState: imp.filterState ?? undefined,
                    conditionalFormats: imp.conditionalFormats && imp.conditionalFormats.length > 0
                        ? imp.conditionalFormats
                        : undefined,
                    dataValidations: imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                        ? imp.dataValidations
                        : undefined,
                    sheetProtection: imp.sheetProtection,
                    selectedCell: 'A1',
                };
            });
            undoMapRef.current = {};
            redoMapRef.current = {};
            commitSheetsSync(freshSheets, freshSheets[0].id);
            setUndoMap({});
            setRedoMap({});
            emitLocalOperation({
                type: 'replace_workbook',
                sheets: freshSheets,
                activeSheetId: freshSheets[0].id,
            });
            onImport?.({
                format: parsed.format,
                sheetCount: freshSheets.length,
                rowCount: Math.max(...freshSheets.map((s) => s.rowCount || 1)),
                colCount: Math.max(...freshSheets.map((s) => s.colCount || 1)),
            });
            return;
        }
        // 'replace-workbook'
        const ts = Date.now();
        const usedNames = new Set();
        const nextSheets = parsed.sheets.map((imp, idx) => {
            const baseName = imp.name || `Sheet${idx + 1}`;
            let candidate = baseName;
            let suffix = 2;
            while (usedNames.has(candidate.toLowerCase())) {
                candidate = `${baseName} (${suffix++})`;
            }
            usedNames.add(candidate.toLowerCase());
            return {
                id: `sheet-${ts}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
                name: candidate,
                data: imp.data || {},
                formats: imp.formats || {},
                rowCount: Math.max(rows, imp.rowCount || 1),
                colCount: Math.max(defaultColCount, imp.colCount || 1),
                tabColor: imp.tabColor,
                mergedCells: imp.mergedCells && imp.mergedCells.length > 0 ? imp.mergedCells : undefined,
                freezeRows: imp.freezeRows,
                filterState: imp.filterState ?? undefined,
                conditionalFormats: imp.conditionalFormats && imp.conditionalFormats.length > 0
                    ? imp.conditionalFormats
                    : undefined,
                dataValidations: imp.dataValidations && Object.keys(imp.dataValidations).length > 0
                    ? imp.dataValidations
                    : undefined,
                sheetProtection: imp.sheetProtection,
                selectedCell: 'A1',
            };
        });
        const matchByName = parsed.activeSheetName
            ? nextSheets.find((s) => s.name === parsed.activeSheetName)
            : undefined;
        const nextActiveId = (matchByName || nextSheets[0]).id;
        undoMapRef.current = {};
        redoMapRef.current = {};
        commitSheetsSync(nextSheets, nextActiveId);
        setUndoMap({});
        setRedoMap({});
        emitLocalOperation({
            type: 'replace_workbook',
            sheets: nextSheets,
            activeSheetId: nextActiveId,
        });
        const maxR = Math.max(...nextSheets.map((s) => s.rowCount || 1));
        const maxC = Math.max(...nextSheets.map((s) => s.colCount || 1));
        onImport?.({
            format: parsed.format,
            sheetCount: nextSheets.length,
            rowCount: maxR,
            colCount: maxC,
        });
    }, [
        readOnly,
        commitPendingEdits,
        applyGridToActiveSheet,
        activeSheet.data,
        selectedParsed,
        shiftSheetPayload,
        rows,
        defaultColCount,
        onImport,
    ]);
    const isBinaryImportPayload = (0, react_1.useCallback)((name, data) => {
        if (typeof data === 'string')
            return false;
        const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
        if (bytes.length >= 4 &&
            ((bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) ||
                (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0))) {
            return true;
        }
        return /\.(xlsx|xlsm|xlsb|ods)$/i.test(name);
    }, []);
    const decodeImportText = (0, react_1.useCallback)((raw) => {
        const bytes = raw instanceof Uint8Array ? raw : new Uint8Array(raw);
        const TD = globalThis.TextDecoder;
        if (typeof TD === 'function') {
            try {
                return new TD('utf-8').decode(bytes);
            }
            catch {
                // fall through to manual UTF-8 decoder
            }
        }
        let out = '';
        let i = 0;
        while (i < bytes.length) {
            const b1 = bytes[i++];
            if (b1 < 0x80) {
                out += String.fromCharCode(b1);
            }
            else if (b1 >= 0xc0 && b1 < 0xe0 && i < bytes.length) {
                const b2 = bytes[i++];
                out += String.fromCharCode(((b1 & 0x1f) << 6) | (b2 & 0x3f));
            }
            else if (b1 >= 0xe0 && b1 < 0xf0 && i + 1 < bytes.length) {
                const b2 = bytes[i++];
                const b3 = bytes[i++];
                out += String.fromCharCode(((b1 & 0x0f) << 12) | ((b2 & 0x3f) << 6) | (b3 & 0x3f));
            }
            else if (b1 >= 0xf0 && i + 2 < bytes.length) {
                const b2 = bytes[i++];
                const b3 = bytes[i++];
                const b4 = bytes[i++];
                const cp = (((b1 & 0x07) << 18) | ((b2 & 0x3f) << 12) | ((b3 & 0x3f) << 6) | (b4 & 0x3f)) - 0x10000;
                out += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
            }
            else {
                out += String.fromCharCode(b1);
            }
        }
        return out;
    }, []);
    const resolveImportDelimiter = (0, react_1.useCallback)((mode, customVal) => {
        if (mode === 'tab')
            return '\t';
        if (mode === 'comma')
            return ',';
        if (mode === 'semicolon')
            return ';';
        if (mode === 'custom')
            return customVal || ',';
        return undefined;
    }, []);
    const stageImportFileAndOpenDialog = (0, react_1.useCallback)((name, payloadData) => {
        commitPendingEdits();
        const isBinary = isBinaryImportPayload(name, payloadData);
        const normalizedData = isBinary
            ? payloadData
            : typeof payloadData === 'string'
                ? payloadData
                : decodeImportText(payloadData);
        try {
            const preview = (0, interop_1.parseSpreadsheetInput)(normalizedData, name);
            const first = preview.sheets[0];
            const isDelimited = (0, interop_1.isDelimitedImportFormat)(name) ||
                preview.format === 'csv' ||
                preview.format === 'tsv' ||
                preview.format === 'txt';
            const totalCells = preview.sheets.reduce((sum, s) => sum + Object.keys(s.data).length, 0);
            setStagedImportFile({
                name,
                data: normalizedData,
                isBinary,
                isDelimited,
                detectedFormat: preview.format,
                sheetCount: preview.sheets.length,
                rowCount: first?.rowCount || 1,
                colCount: first?.colCount || 1,
                cellCount: totalCells,
            });
            setImportTargetMode('replace-workbook');
            setImportSeparatorMode(preview.format === 'tsv' && name.toLowerCase().endsWith('.tsv') ? 'tab' : 'auto');
            setImportCustomSeparator('|');
            setImportConvertText(true);
            setImportOpenMenu('none');
            setImportError(null);
            setActivePopover('importModal');
        }
        catch (err) {
            setStagedImportFile({
                name,
                data: normalizedData,
                isBinary,
                isDelimited: (0, interop_1.isDelimitedImportFormat)(name),
                detectedFormat: 'csv',
                sheetCount: 1,
                rowCount: 1,
                colCount: 1,
                cellCount: 0,
            });
            setImportTargetMode('replace-workbook');
            setImportSeparatorMode('auto');
            setImportConvertText(true);
            setImportOpenMenu('none');
            setImportError(err?.message || 'Could not inspect selected file.');
            setActivePopover('importModal');
        }
    }, [commitPendingEdits, isBinaryImportPayload, decodeImportText]);
    const handleConfirmStagedImport = (0, react_1.useCallback)(() => {
        if (readOnly || !stagedImportFile)
            return;
        try {
            const delim = stagedImportFile.isDelimited
                ? resolveImportDelimiter(importSeparatorMode, importCustomSeparator)
                : undefined;
            const parsed = (0, interop_1.parseSpreadsheetInput)(stagedImportFile.data, stagedImportFile.name, {
                delimiter: delim,
                convertText: stagedImportFile.isDelimited ? importConvertText : true,
            });
            applyParsedResult(parsed, importTargetMode);
            setImportError(null);
            setStagedImportFile(null);
            setImportOpenMenu('none');
            setActivePopover('none');
            focusGridContainer();
        }
        catch (err) {
            setImportError(err?.message || 'Could not import selected file.');
        }
    }, [
        readOnly,
        stagedImportFile,
        resolveImportDelimiter,
        importSeparatorMode,
        importCustomSeparator,
        importConvertText,
        importTargetMode,
        applyParsedResult,
        focusGridContainer,
    ]);
    const handleWebFileSelected = (0, react_1.useCallback)(async (file) => {
        if (!file || readOnly)
            return;
        try {
            const name = String(file.name || 'workbook');
            if (typeof file.arrayBuffer === 'function') {
                const buf = await file.arrayBuffer();
                stageImportFileAndOpenDialog(name, buf);
                return;
            }
            const g = globalThis;
            if (g.FileReader) {
                const reader = new g.FileReader();
                const likelyBinary = /\.(xlsx|xlsm|xlsb|xls|ods)$/i.test(name);
                reader.onload = () => {
                    if (reader.result instanceof ArrayBuffer || typeof reader.result === 'string') {
                        stageImportFileAndOpenDialog(name, reader.result);
                    }
                    else {
                        setImportError('Unsupported file result.');
                        setActivePopover('importModal');
                    }
                };
                reader.onerror = () => {
                    setImportError('Failed to read selected file.');
                    setActivePopover('importModal');
                };
                if (likelyBinary) {
                    reader.readAsArrayBuffer(file);
                }
                else {
                    reader.readAsText(file);
                }
            }
        }
        catch {
            setImportError('Failed to read selected file.');
            setActivePopover('importModal');
        }
    }, [readOnly, stageImportFileAndOpenDialog]);
    const handleMobilePickImportFile = (0, react_1.useCallback)(async () => {
        if (readOnly)
            return;
        if (!onPickImportFile) {
            setStagedImportFile(null);
            setImportError('Pass onPickImportFile prop (e.g. expo-document-picker + expo-file-system) to pick files from device storage.');
            setActivePopover('importModal');
            return;
        }
        try {
            const picked = await onPickImportFile();
            if (!picked)
                return;
            stageImportFileAndOpenDialog(picked.name || 'workbook', picked.data);
        }
        catch (err) {
            setStagedImportFile(null);
            setImportError(err?.message || 'Failed to pick file from device storage.');
            setActivePopover('importModal');
        }
    }, [readOnly, onPickImportFile, stageImportFileAndOpenDialog]);
    // --- Toggle Theme ---
    const handleToggleTheme = (0, react_1.useCallback)(() => {
        const next = darkMode ? 'light' : 'dark';
        setThemeMode(next);
        onThemeChange?.(next);
    }, [darkMode, onThemeChange]);
    // --- Hide / show the top toolbar (grid then takes the freed space) ---
    const handleToggleToolbarHidden = (0, react_1.useCallback)(() => {
        const next = !toolbarHidden;
        if (next) {
            // Close anything anchored to the toolbar so no orphan popover stays open.
            setActivePopover('none');
            setShowFormulasHelp(false);
            setToolModal(null);
        }
        setToolbarHidden(next);
        onToolbarHiddenChange?.(next);
    }, [toolbarHidden, onToolbarHiddenChange]);
    // --- Imperative Ref API ---
    const applyRemoteOperationsImpl = (0, react_1.useCallback)((opsInput) => {
        const ops = Array.isArray(opsInput) ? opsInput : [opsInput];
        if (ops.length === 0)
            return;
        applyingRemoteRef.current = true;
        try {
            let nextSheets = [...sheetsRef.current];
            let nextActiveId = activeSheetIdRef.current;
            for (const op of ops) {
                if (!op)
                    continue;
                if (op.type === 'set_cells') {
                    nextSheets = nextSheets.map((s) => {
                        if (s.id !== op.sheetId)
                            return s;
                        const nextData = { ...s.data };
                        const nextFormats = { ...s.formats };
                        for (const [cid, val] of Object.entries(op.cells || op.data || {})) {
                            if (val === null || val === '')
                                delete nextData[cid];
                            else
                                nextData[cid] = val;
                        }
                        if (op.formats) {
                            for (const [cid, fmt] of Object.entries(op.formats)) {
                                if (fmt === null)
                                    delete nextFormats[cid];
                                else
                                    nextFormats[cid] = { ...(nextFormats[cid] || {}), ...fmt };
                            }
                        }
                        return { ...s, data: nextData, formats: nextFormats };
                    });
                }
                else if (op.type === 'clear_cells') {
                    nextSheets = nextSheets.map((s) => {
                        if (s.id !== op.sheetId)
                            return s;
                        if (op.clearAll) {
                            return { ...s, data: {}, formats: op.clearFormats ? {} : s.formats };
                        }
                        const nextData = { ...s.data };
                        const nextFormats = { ...s.formats };
                        for (const cid of op.cellIds || op.cells || []) {
                            delete nextData[cid];
                            if (op.clearFormats)
                                delete nextFormats[cid];
                        }
                        return { ...s, data: nextData, formats: nextFormats };
                    });
                }
                else if (op.type === 'set_sheet_meta') {
                    const prevSheet = nextSheets.find((s) => s.id === op.sheetId);
                    const oldName = prevSheet?.name;
                    const nextName = op.name ?? op.meta?.name;
                    nextSheets = nextSheets.map((s) => {
                        if (s.id !== op.sheetId)
                            return s;
                        return {
                            ...s,
                            ...(op.meta || {}),
                            ...(op.name !== undefined ? { name: op.name } : {}),
                            ...(op.tabColor !== undefined ? { tabColor: op.tabColor ?? undefined } : {}),
                            ...(op.rowCount !== undefined ? { rowCount: op.rowCount } : {}),
                            ...(op.colCount !== undefined ? { colCount: op.colCount } : {}),
                            ...(op.colWidths !== undefined ? { colWidths: op.colWidths } : {}),
                            ...(op.rowHeights !== undefined ? { rowHeights: op.rowHeights } : {}),
                        };
                    });
                    if (nextName !== undefined && oldName && oldName !== nextName) {
                        nextSheets = nextSheets.map((s) => {
                            const nd = {};
                            let changed = false;
                            for (const [k, raw] of Object.entries(s.data)) {
                                if (typeof raw === 'string' && raw.startsWith('=')) {
                                    const renamed = (0, gridOperations_1.renameSheetInFormula)(raw, oldName, nextName);
                                    if (renamed !== raw)
                                        changed = true;
                                    nd[k] = renamed;
                                }
                                else {
                                    nd[k] = raw;
                                }
                            }
                            return changed ? { ...s, data: nd } : s;
                        });
                    }
                }
                else if (op.type === 'add_sheet') {
                    const incomingId = op.sheet?.id ||
                        op.sheetId ||
                        `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
                    if (!nextSheets.some((s) => s.id === incomingId)) {
                        const insertIdx = typeof op.index === 'number'
                            ? Math.max(0, Math.min(nextSheets.length, op.index))
                            : nextSheets.length;
                        const copy = [...nextSheets];
                        const baseSheet = op.sheet;
                        copy.splice(insertIdx, 0, {
                            id: incomingId,
                            name: baseSheet?.name || op.name || `Sheet${nextSheets.length + 1}`,
                            data: { ...(baseSheet?.data || {}) },
                            formats: { ...(baseSheet?.formats || {}) },
                            rowCount: baseSheet?.rowCount ?? rows,
                            colCount: baseSheet?.colCount ?? defaultColCount,
                            colWidths: baseSheet?.colWidths ? { ...baseSheet.colWidths } : undefined,
                            rowHeights: baseSheet?.rowHeights ? { ...baseSheet.rowHeights } : undefined,
                            tabColor: baseSheet?.tabColor ?? op.tabColor,
                            selectedCell: baseSheet?.selectedCell || 'A1',
                        });
                        nextSheets = copy;
                    }
                }
                else if (op.type === 'delete_sheet') {
                    if (nextSheets.length > 1) {
                        const idx = nextSheets.findIndex((s) => s.id === op.sheetId);
                        nextSheets = nextSheets.filter((s) => s.id !== op.sheetId);
                        if (nextActiveId === op.sheetId) {
                            nextActiveId = (nextSheets[Math.max(0, idx - 1)] || nextSheets[0]).id;
                        }
                    }
                }
                else if (op.type === 'reorder_sheets') {
                    const byId = new Map(nextSheets.map((s) => [s.id, s]));
                    const reordered = [];
                    for (const id of op.sheetIds || []) {
                        const s = byId.get(id);
                        if (s) {
                            reordered.push(s);
                            byId.delete(id);
                        }
                    }
                    for (const rem of byId.values())
                        reordered.push(rem);
                    if (reordered.length > 0)
                        nextSheets = reordered;
                }
                else if (op.type === 'replace_workbook' && Array.isArray(op.sheets) && op.sheets.length > 0) {
                    nextSheets = op.sheets.map((s) => ({
                        ...s,
                        data: { ...(s.data || {}) },
                        formats: { ...(s.formats || {}) },
                    }));
                    if (op.activeSheetId && nextSheets.some((s) => s.id === op.activeSheetId)) {
                        nextActiveId = op.activeSheetId;
                    }
                    else if (!nextSheets.some((s) => s.id === nextActiveId)) {
                        nextActiveId = nextSheets[0].id;
                    }
                }
            }
            commitSheetsSync(nextSheets, nextActiveId, { isRemote: true, skipPersist: true });
        }
        finally {
            setTimeout(() => {
                applyingRemoteRef.current = false;
            }, 0);
        }
    }, [commitSheetsSync]);
    (0, react_1.useImperativeHandle)(ref, () => ({
        getCellValue: (cellId) => {
            const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
            return cur?.data[cellId] || '';
        },
        getComputedValue: (cellId) => {
            const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
            const map = {};
            for (const s of sheetsRef.current)
                map[s.name] = s.data;
            const d = cur?.data || {};
            return enableFormulas
                ? computedValues[cellId] ??
                    (0, formulaEngine_1.evaluateFormula)(d[cellId] || '', d, {
                        sheetsByName: map,
                        currentSheetName: cur?.name,
                        namedRanges: namedRangesRef.current,
                    })
                : d[cellId] || '';
        },
        setCellValue: (cellId, val) => {
            setCellValueDirect(cellId, val, true, true);
        },
        setSheetCellValue: (sheetId, cellId, val) => {
            if (readOnlyRef.current)
                return;
            updateSheetById(sheetId, (s) => {
                const existing = s.data[cellId] || '';
                if (existing === val)
                    return s;
                const nextData = { ...s.data };
                if (val === '')
                    delete nextData[cellId];
                else
                    nextData[cellId] = val;
                return { ...s, data: nextData };
            }, true);
        },
        getCellFormat: (cellId) => formats[cellId] || {},
        setCellFormat: (cellId, fmt) => {
            if (readOnlyRef.current)
                return;
            updateActiveSheet((s) => ({
                ...s,
                formats: {
                    ...s.formats,
                    [cellId]: { ...(s.formats[cellId] || {}), ...fmt },
                },
            }), true);
        },
        getData: () => {
            const cur = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
            return cur?.data || data;
        },
        setData: (newData) => {
            if (readOnlyRef.current)
                return;
            updateActiveSheet((s) => ({ ...s, data: newData }), true);
        },
        selectCell: (cellId) => {
            selectCellTarget(cellId, false, true);
        },
        clear: () => {
            if (readOnlyRef.current)
                return;
            updateActiveSheet((s) => ({ ...s, data: {}, formats: {} }), true);
        },
        undo: handleUndo,
        redo: handleRedo,
        addRows: handleAddRows,
        addColumns: handleAddColumns,
        getSheets: () => sheetsRef.current,
        setActiveSheet: (idOrName) => {
            const target = sheetsRef.current.find((s) => s.id === idOrName || s.name.toLowerCase() === idOrName.toLowerCase());
            if (target) {
                commitPendingEdits();
                activeSheetIdRef.current = target.id;
                setActiveSheetId(target.id);
            }
        },
        addSheet: (name) => {
            if (readOnlyRef.current)
                return;
            handleAddSheet(name);
        },
        applyRemoteOperations: applyRemoteOperationsImpl,
        getDefinedNames: () => ({ ...namedRangesRef.current }),
        setDefinedName: (name, ref) => {
            if (readOnlyRef.current)
                return;
            const key = (name || '').trim();
            const value = (ref || '').trim();
            if (!key || !value)
                return;
            const next = { ...namedRangesRef.current, [key]: value };
            namedRangesRef.current = next;
            setNamedRanges(next);
            pendingSaveRef.current = true;
        },
        removeDefinedName: (name) => {
            if (readOnlyRef.current)
                return;
            const next = { ...namedRangesRef.current };
            delete next[name];
            namedRangesRef.current = next;
            setNamedRanges(next);
            pendingSaveRef.current = true;
        },
        getPresence: () => localPresenceRef.current,
        exportXLSX: generateXLSX,
        exportPDF: generatePDF,
        exportCSV: generateCSV,
        exportTSV: generateTSV,
        exportJSON: generateJSON,
        exportExcelXML: generateExcelXML,
        exportAOA: generateAOA,
        exportWorkbook: generateWorkbookSnapshot,
        importXLSX: (binaryOrBase64, options) => {
            if (readOnlyRef.current)
                return;
            const parsed = (0, interop_1.parseWorkbookXLSX)(binaryOrBase64, 'xlsx');
            applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
        },
        importCSV: (csvText, options) => {
            if (readOnlyRef.current)
                return;
            const parsed = (0, interop_1.detectAndParseSpreadsheet)(csvText, 'csv');
            const hasOffset = (options?.startRow ?? 1) > 1 || (options?.startCol ?? 0) > 0;
            applyParsedResult(parsed, hasOffset || options?.replaceExisting === false ? 'at-selection' : 'replace-sheet', options);
        },
        importTSV: (tsvText, options) => {
            if (readOnlyRef.current)
                return;
            const parsed = (0, interop_1.detectAndParseSpreadsheet)(tsvText, 'tsv');
            const hasOffset = (options?.startRow ?? 1) > 1 || (options?.startCol ?? 0) > 0;
            applyParsedResult(parsed, hasOffset || options?.replaceExisting === false ? 'at-selection' : 'replace-sheet', options);
        },
        importAOA: (aoaRows, options) => {
            if (readOnlyRef.current)
                return;
            const startRow = Math.max(1, options?.startRow ?? 1);
            const startCol = Math.max(0, options?.startCol ?? 0);
            const gridRes = (0, interop_1.aoaToCellGrid)(aoaRows, { startRow, startCol });
            applyGridToActiveSheet(gridRes.data, {}, gridRes.rowCount, gridRes.colCount, options, 'aoa');
        },
        importJSON: (jsonTextOrWorkbook, options) => {
            if (readOnlyRef.current)
                return;
            const parsed = (0, interop_1.parseWorkbookJSON)(jsonTextOrWorkbook);
            applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
        },
        importWorkbook: (workbook, options) => {
            if (readOnlyRef.current)
                return;
            if (workbook.namedRanges) {
                namedRangesRef.current = { ...workbook.namedRanges };
                setNamedRanges({ ...workbook.namedRanges });
                pendingSaveRef.current = true;
            }
            const parsed = (0, interop_1.parseWorkbookJSON)(workbook);
            applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
        },
        importExcelXML: (xmlText, options) => {
            if (readOnlyRef.current)
                return;
            const parsed = (0, interop_1.parseWorkbookExcelXML)(xmlText);
            applyParsedResult(parsed, 'replace-workbook', {}, Boolean(options?.append));
        },
    }));
    // --- Formatting Actions ---
    const applyFormatToSelection = (0, react_1.useCallback)((updater) => {
        if (readOnly)
            return;
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        commitPendingEdits(keepEditing);
        const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
            const nextFormats = { ...s.formats };
            for (const id of targetIds) {
                nextFormats[id] = updater(nextFormats[id] || {});
            }
            return { ...s, formats: nextFormats };
        }, true);
    }, [readOnly, commitPendingEdits, selectedCell, selectionEnd, updateActiveSheet]);
    const applyBorderToSelection = (0, react_1.useCallback)((mode, explicitColor) => {
        if (readOnly)
            return;
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        commitPendingEdits(keepEditing);
        const b = selectionBounds || {
            minCol: selectedParsed?.colIndex ?? 0,
            maxCol: selectedParsed?.colIndex ?? 0,
            minRow: selectedParsed?.row ?? 1,
            maxRow: selectedParsed?.row ?? 1,
        };
        const total = (b.maxCol - b.minCol + 1) * (b.maxRow - b.minRow + 1);
        if (total > 10000)
            return;
        const colorToUse = explicitColor ?? selectedBorderColor ?? undefined;
        updateActiveSheet((s) => {
            const nextFormats = { ...s.formats };
            for (let c = b.minCol; c <= b.maxCol; c++) {
                const colL = (0, formulaEngine_1.colIndexToLetter)(c);
                const isLeft = c === b.minCol;
                const isRight = c === b.maxCol;
                for (let r = b.minRow; r <= b.maxRow; r++) {
                    const id = `${colL}${r}`;
                    const isTop = r === b.minRow;
                    const isBottom = r === b.maxRow;
                    const prev = nextFormats[id] || {};
                    if (mode === 'none') {
                        const updated = { ...prev };
                        delete updated.border;
                        delete updated.borderColor;
                        delete updated.borderTop;
                        delete updated.borderBottom;
                        delete updated.borderLeft;
                        delete updated.borderRight;
                        nextFormats[id] = updated;
                        // Clear adjoining outer neighbor cell border flags so shared edges vanish cleanly
                        if (isTop && r > 1) {
                            const topN = `${colL}${r - 1}`;
                            if (nextFormats[topN]?.borderBottom) {
                                const cp = { ...nextFormats[topN] };
                                delete cp.borderBottom;
                                if (cp.border === 'box' || cp.border === 'all')
                                    delete cp.border;
                                nextFormats[topN] = cp;
                            }
                        }
                        if (isBottom) {
                            const botN = `${colL}${r + 1}`;
                            if (nextFormats[botN]?.borderTop) {
                                const cp = { ...nextFormats[botN] };
                                delete cp.borderTop;
                                if (cp.border === 'box' || cp.border === 'all')
                                    delete cp.border;
                                nextFormats[botN] = cp;
                            }
                        }
                        if (isLeft && c > 0) {
                            const leftN = `${(0, formulaEngine_1.colIndexToLetter)(c - 1)}${r}`;
                            if (nextFormats[leftN]?.borderRight) {
                                const cp = { ...nextFormats[leftN] };
                                delete cp.borderRight;
                                if (cp.border === 'box' || cp.border === 'all')
                                    delete cp.border;
                                nextFormats[leftN] = cp;
                            }
                        }
                        if (isRight) {
                            const rightN = `${(0, formulaEngine_1.colIndexToLetter)(c + 1)}${r}`;
                            if (nextFormats[rightN]?.borderLeft) {
                                const cp = { ...nextFormats[rightN] };
                                delete cp.borderLeft;
                                if (cp.border === 'box' || cp.border === 'all')
                                    delete cp.border;
                                nextFormats[rightN] = cp;
                            }
                        }
                        continue;
                    }
                    let addTop = false;
                    let addBottom = false;
                    let addLeft = false;
                    let addRight = false;
                    if (mode === 'all') {
                        addTop = true;
                        addBottom = true;
                        addLeft = true;
                        addRight = true;
                    }
                    else if (mode === 'box') {
                        addTop = isTop;
                        addBottom = isBottom;
                        addLeft = isLeft;
                        addRight = isRight;
                    }
                    else if (mode === 'inner') {
                        addTop = !isTop;
                        addBottom = !isBottom;
                        addLeft = !isLeft;
                        addRight = !isRight;
                    }
                    else if (mode === 'horizontal') {
                        addTop = !isTop;
                        addBottom = !isBottom;
                    }
                    else if (mode === 'vertical') {
                        addLeft = !isLeft;
                        addRight = !isRight;
                    }
                    else if (mode === 'left') {
                        addLeft = isLeft;
                    }
                    else if (mode === 'right') {
                        addRight = isRight;
                    }
                    else if (mode === 'top') {
                        addTop = isTop;
                    }
                    else if (mode === 'bottom') {
                        addBottom = isBottom;
                    }
                    if (addTop || addBottom || addLeft || addRight) {
                        const keepLegacy = prev.border === 'all' ? 'all' : undefined;
                        nextFormats[id] = {
                            ...prev,
                            border: mode === 'box' ? keepLegacy : mode,
                            borderColor: colorToUse ?? prev.borderColor,
                            borderTop: prev.borderTop || (prev.border === 'all') || addTop || undefined,
                            borderBottom: prev.borderBottom || (prev.border === 'all') || addBottom || undefined,
                            borderLeft: prev.borderLeft || (prev.border === 'all') || addLeft || undefined,
                            borderRight: prev.borderRight || (prev.border === 'all') || addRight || undefined,
                        };
                    }
                }
            }
            return { ...s, formats: nextFormats };
        }, true);
    }, [readOnly, commitPendingEdits, selectionBounds, selectedParsed, selectedBorderColor, updateActiveSheet]);
    const clearFormattingOnSelection = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        updateStickyTextColor(null);
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        if (keepEditing)
            commitPendingEdits(true);
        const targetIds = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
            const nextFormats = { ...s.formats };
            for (const id of targetIds) {
                delete nextFormats[id];
            }
            return { ...s, formats: nextFormats };
        }, true);
    }, [readOnly, selectedCell, selectionEnd, updateActiveSheet, updateStickyTextColor, commitPendingEdits]);
    const activeFormat = formats[selectedCell] || {};
    const handleInsertFunction = (0, react_1.useCallback)((fnName) => {
        setShowFormulasHelp(false);
        if (readOnly)
            return;
        commitPendingEdits();
        if (selectionEnd && selectionEnd !== selectedCell && selectionBounds) {
            const rangeStr = formatSelectionLabel(selectedCell, selectionEnd);
            const targetRow = Math.min(currentRows, selectionBounds.maxRow + 1);
            const targetCol = (0, formulaEngine_1.colIndexToLetter)(selectionBounds.minCol);
            const targetCell = `${targetCol}${targetRow}`;
            const formula = `=${fnName}(${rangeStr})`;
            if (targetRow > selectionBounds.maxRow) {
                setCellValueDirect(targetCell, formula, true);
                selectCellTarget(targetCell, false, true);
                return;
            }
        }
        const prefix = fnName === 'TODAY' ? '=TODAY()' : `=${fnName}(`;
        if (fnName === 'TODAY') {
            setCellValueDirect(selectedCell, prefix, true);
        }
        else {
            inlineTextRef.current = prefix;
            setInlineText(prefix);
            editingCellRef.current = selectedCell;
            setEditingCell(selectedCell);
        }
    }, [
        readOnly,
        commitPendingEdits,
        selectionEnd,
        selectionBounds,
        currentRows,
        selectedCell,
        setCellValueDirect,
        selectCellTarget,
    ]);
    // --- Compact Tools: AutoSum, Duplicates, Table, Wrap, Merge, Sparkline, Find ---
    const handleAutoSum = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        commitPendingEdits();
        const bounds = selectionBounds ||
            (() => {
                const p = (0, formulaEngine_1.parseCellId)(selectedCell);
                return p
                    ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }
                    : null;
            })();
        if (!bounds)
            return;
        const isMulti = bounds.maxCol > bounds.minCol || bounds.maxRow > bounds.minRow;
        if (isMulti) {
            const rangeStr = formatSelectionLabel(selectedCell, selectionEnd);
            let targetCell = null;
            if (bounds.minCol === bounds.maxCol && bounds.maxRow < currentRows) {
                targetCell = `${(0, formulaEngine_1.colIndexToLetter)(bounds.minCol)}${bounds.maxRow + 1}`;
            }
            else if (bounds.minRow === bounds.maxRow && bounds.maxCol < currentCols - 1) {
                targetCell = `${(0, formulaEngine_1.colIndexToLetter)(bounds.maxCol + 1)}${bounds.minRow}`;
            }
            else if (bounds.maxRow < currentRows) {
                targetCell = `${(0, formulaEngine_1.colIndexToLetter)(bounds.minCol)}${bounds.maxRow + 1}`;
            }
            else if (bounds.maxCol < currentCols - 1) {
                targetCell = `${(0, formulaEngine_1.colIndexToLetter)(bounds.maxCol + 1)}${bounds.minRow}`;
            }
            if (!targetCell)
                return;
            setCellValueDirect(targetCell, `=SUM(${rangeStr})`, true);
            selectCellTarget(targetCell, false, true);
            return;
        }
        // Single cell: sum contiguous numbers above, else to the left.
        const p = (0, formulaEngine_1.parseCellId)(selectedCell);
        if (!p)
            return;
        const isNumCell = (c, r) => {
            const v = computedValues[`${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`] ?? data[`${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`] ?? '';
            return v !== '' && (0, formulaEngine_1.parseSpreadsheetNumber)(String(v)) !== null;
        };
        let startRow = p.row;
        while (startRow - 1 >= 1 && isNumCell(p.colIndex, startRow - 1))
            startRow--;
        let formula = null;
        if (startRow < p.row) {
            formula = `=SUM(${p.col}${startRow}:${p.col}${p.row - 1})`;
        }
        else {
            let startCol = p.colIndex;
            while (startCol - 1 >= 0 && isNumCell(startCol - 1, p.row))
                startCol--;
            if (startCol < p.colIndex) {
                formula = `=SUM(${(0, formulaEngine_1.colIndexToLetter)(startCol)}${p.row}:${(0, formulaEngine_1.colIndexToLetter)(p.colIndex - 1)}${p.row})`;
            }
        }
        if (!formula)
            return;
        if (!data[selectedCell]) {
            setCellValueDirect(selectedCell, formula, true);
            selectCellTarget(selectedCell, false, false);
        }
        else if (p.row < currentRows) {
            const below = `${p.col}${p.row + 1}`;
            setCellValueDirect(below, formula, true);
            selectCellTarget(below, false, true);
        }
        else if (p.colIndex < currentCols - 1) {
            const right = `${(0, formulaEngine_1.colIndexToLetter)(p.colIndex + 1)}${p.row}`;
            setCellValueDirect(right, formula, true);
            selectCellTarget(right, false, true);
        }
    }, [
        readOnly, commitPendingEdits, selectionBounds, selectionEnd, selectedCell,
        currentRows, currentCols, computedValues, data, setCellValueDirect, selectCellTarget,
    ]);
    const handleRemoveDuplicates = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        commitPendingEdits();
        let bounds = selectionBounds;
        if (!bounds || (bounds.minCol === bounds.maxCol && bounds.minRow === bounds.maxRow)) {
            const p = (0, formulaEngine_1.parseCellId)(selectedCell);
            if (!p)
                return;
            bounds =
                findCurrentRegionBounds(data, { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }, currentCols, currentRows) || bounds;
        }
        if (!bounds)
            return;
        const seen = new Set();
        const uniqueRows = [];
        for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
            const rowVals = [];
            for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
                const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                rowVals.push(data[id] ?? '');
            }
            const key = rowVals.join('\u0001');
            if (!seen.has(key)) {
                seen.add(key);
                uniqueRows.push(rowVals);
            }
        }
        updateActiveSheet((s) => {
            const nextData = { ...s.data };
            for (let i = 0; i <= bounds.maxRow - bounds.minRow; i++) {
                const r = bounds.minRow + i;
                for (let j = 0; j <= bounds.maxCol - bounds.minCol; j++) {
                    const id = `${(0, formulaEngine_1.colIndexToLetter)(bounds.minCol + j)}${r}`;
                    const v = uniqueRows[i]?.[j] ?? '';
                    if (v === '')
                        delete nextData[id];
                    else
                        nextData[id] = v;
                }
            }
            return { ...s, data: nextData };
        }, true);
    }, [readOnly, commitPendingEdits, selectionBounds, selectedCell, data, currentCols, currentRows, updateActiveSheet]);
    const handleFormatAsTable = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        commitPendingEdits();
        let bounds = selectionBounds;
        if (!bounds || (bounds.minCol === bounds.maxCol && bounds.minRow === bounds.maxRow)) {
            const p = (0, formulaEngine_1.parseCellId)(selectedCell);
            if (!p)
                return;
            bounds =
                findCurrentRegionBounds(data, { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }, currentCols, currentRows) || bounds;
        }
        if (!bounds)
            return;
        const b = bounds;
        updateActiveSheet((s) => {
            const nextFormats = { ...s.formats };
            for (let r = b.minRow; r <= b.maxRow; r++) {
                for (let c = b.minCol; c <= b.maxCol; c++) {
                    const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                    const isHeader = r === b.minRow;
                    const isAlt = !isHeader && (r - b.minRow) % 2 === 1;
                    nextFormats[id] = {
                        ...(nextFormats[id] || {}),
                        bold: isHeader ? true : nextFormats[id]?.bold,
                        bgColor: isHeader ? resolvedAccent : isAlt ? palette.selectedRangeBg : nextFormats[id]?.bgColor,
                        textColor: isHeader ? '#ffffff' : nextFormats[id]?.textColor,
                        border: 'all',
                        borderColor: '#94a3b8',
                    };
                }
            }
            return { ...s, formats: nextFormats };
        }, true);
    }, [readOnly, commitPendingEdits, selectionBounds, selectedCell, data, currentCols, currentRows, updateActiveSheet, resolvedAccent, palette]);
    const handleToggleWrap = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        const keepEditing = Boolean(editingCellRef.current || isFormulaBarFocusedRef.current);
        if (keepEditing)
            commitPendingEdits(true);
        const turningOn = !formats[selectedCell]?.wrapText;
        const ids = getSelectedCellIds(selectedCell, selectionEnd);
        updateActiveSheet((s) => {
            const nextFormats = { ...s.formats };
            const nextRowHeights = s.rowHeights ? { ...s.rowHeights } : undefined;
            const rowHeightNeeds = new Map();
            for (const id of ids) {
                const prev = nextFormats[id] || {};
                const nextFmt = { ...prev };
                if (turningOn)
                    nextFmt.wrapText = true;
                else
                    delete nextFmt.wrapText;
                nextFormats[id] = nextFmt;
                if (turningOn) {
                    const parsed = (0, formulaEngine_1.parseCellId)(id);
                    if (!parsed)
                        continue;
                    const text = String(computedValues[id] ?? s.data[id] ?? '');
                    if (!text)
                        continue;
                    const colW = s.colWidths?.[parsed.colIndex] ?? cellWidth;
                    const fontPx = (prev.fontSize ?? 12) * 1.3;
                    const charsPerLine = Math.max(4, Math.floor(colW / Math.max(4, fontPx * 0.62)));
                    const lines = Math.max(1, Math.ceil(text.length / charsPerLine));
                    if (lines > 1) {
                        const needed = Math.min(200, Math.max(s.rowHeights?.[parsed.row] ?? cellHeight, lines * (fontPx + 8)));
                        rowHeightNeeds.set(parsed.row, Math.max(rowHeightNeeds.get(parsed.row) || 0, needed));
                    }
                }
            }
            let mergedHeights = nextRowHeights;
            if (rowHeightNeeds.size > 0) {
                mergedHeights = { ...(s.rowHeights || {}) };
                rowHeightNeeds.forEach((h, r) => {
                    mergedHeights[r] = h;
                });
            }
            return { ...s, formats: nextFormats, rowHeights: mergedHeights };
        }, true);
    }, [readOnly, formats, selectedCell, selectionEnd, computedValues, cellWidth, cellHeight, updateActiveSheet, commitPendingEdits]);
    const handleToggleMerge = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        const bounds = selectionBounds;
        if (!bounds)
            return;
        const tl = `${(0, formulaEngine_1.colIndexToLetter)(bounds.minCol)}${bounds.minRow}`;
        const br = `${(0, formulaEngine_1.colIndexToLetter)(bounds.maxCol)}${bounds.maxRow}`;
        updateActiveSheet((s) => {
            const existing = s.mergedCells || [];
            const anchorIdx = existing.findIndex((m) => m.start === tl);
            if (anchorIdx >= 0) {
                return { ...s, mergedCells: existing.filter((_, i) => i !== anchorIdx) };
            }
            const filtered = existing.filter((m) => {
                const mb = parseRangeLabel(`${m.start}:${m.end}`);
                if (!mb)
                    return true;
                const overlaps = !(mb.maxCol < bounds.minCol || mb.minCol > bounds.maxCol ||
                    mb.maxRow < bounds.minRow || mb.minRow > bounds.maxRow);
                return !overlaps;
            });
            const nextData = { ...s.data };
            const nextFormats = { ...s.formats };
            for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
                for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
                    const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                    if (id !== tl) {
                        delete nextData[id];
                        delete nextFormats[id];
                    }
                }
            }
            return { ...s, mergedCells: [...filtered, { start: tl, end: br }], data: nextData, formats: nextFormats };
        }, true);
    }, [readOnly, selectionBounds, updateActiveSheet]);
    const handleSparkline = (0, react_1.useCallback)(() => {
        if (readOnly)
            return;
        let rangeLabel = null;
        const bounds = selectionBounds;
        if (bounds && (bounds.maxCol > bounds.minCol || bounds.maxRow > bounds.minRow)) {
            rangeLabel = formatSelectionLabel(selectedCell, selectionEnd);
        }
        else {
            const p = (0, formulaEngine_1.parseCellId)(selectedCell);
            if (!p)
                return;
            let startCol = p.colIndex;
            while (startCol - 1 >= 0 &&
                ((data[`${(0, formulaEngine_1.colIndexToLetter)(startCol - 1)}${p.row}`] || '') !== '' ||
                    (computedValues[`${(0, formulaEngine_1.colIndexToLetter)(startCol - 1)}${p.row}`] || '') !== ''))
                startCol--;
            if (startCol < p.colIndex) {
                rangeLabel = `${(0, formulaEngine_1.colIndexToLetter)(startCol)}${p.row}:${(0, formulaEngine_1.colIndexToLetter)(p.colIndex - 1)}${p.row}`;
            }
            else {
                let startRow = p.row;
                while (startRow - 1 >= 1 &&
                    ((data[`${p.col}${startRow - 1}`] || '') !== '' ||
                        (computedValues[`${p.col}${startRow - 1}`] || '') !== ''))
                    startRow--;
                if (startRow < p.row) {
                    rangeLabel = `${p.col}${startRow}:${p.col}${p.row - 1}`;
                }
            }
        }
        if (!rangeLabel)
            return;
        const anchor = selectedCell;
        updateActiveSheet((s) => ({
            ...s,
            formats: {
                ...s.formats,
                [anchor]: { ...(s.formats[anchor] || {}), sparkline: rangeLabel, sparklineType: 'column' },
            },
        }), true);
    }, [readOnly, selectionBounds, selectionEnd, selectedCell, data, computedValues, updateActiveSheet]);
    const findMatches = (0, react_1.useCallback)((query) => {
        const q = query.trim().toLowerCase();
        if (!q)
            return [];
        const hits = [];
        for (const [id, v] of Object.entries(data)) {
            const hay = `${v ?? ''} ${computedValues[id] ?? ''}`.toLowerCase();
            if (hay.includes(q))
                hits.push(id);
        }
        hits.sort((a, b) => {
            const pa = (0, formulaEngine_1.parseCellId)(a);
            const pb = (0, formulaEngine_1.parseCellId)(b);
            if (!pa || !pb)
                return 0;
            return pa.row !== pb.row ? pa.row - pb.row : pa.colIndex - pb.colIndex;
        });
        return hits;
    }, [data, computedValues]);
    const handleFindNext = (0, react_1.useCallback)(() => {
        const hits = findMatches(findText);
        if (hits.length === 0)
            return;
        const cur = (0, formulaEngine_1.parseCellId)(selectedCell);
        let nextId = hits[0];
        if (cur) {
            const after = hits.find((id) => {
                const p = (0, formulaEngine_1.parseCellId)(id);
                return p && (p.row > cur.row || (p.row === cur.row && p.colIndex > cur.colIndex));
            });
            if (after)
                nextId = after;
        }
        selectCellTarget(nextId, false, true);
    }, [findMatches, findText, selectedCell, selectCellTarget]);
    const handleReplace = (0, react_1.useCallback)((all) => {
        if (readOnly)
            return;
        const q = findText.trim();
        if (!q)
            return;
        // Find is case-insensitive (see findMatches), so replace must be too.
        const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const re = new RegExp(escaped, 'gi');
        if (all) {
            const hits = findMatches(q);
            if (hits.length === 0)
                return;
            updateActiveSheet((s) => {
                const nextData = { ...s.data };
                for (const id of hits) {
                    if (isCellLockedOnSheet(s, id))
                        continue;
                    const v = nextData[id];
                    if (typeof v === 'string')
                        nextData[id] = v.replace(re, () => replaceText);
                }
                return { ...s, data: nextData };
            }, true);
            return;
        }
        const curVal = data[selectedCell] || '';
        if (new RegExp(escaped, 'i').test(curVal)) {
            setCellValueDirect(selectedCell, curVal.replace(re, () => replaceText), true);
        }
        else {
            handleFindNext();
        }
    }, [readOnly, findText, replaceText, findMatches, updateActiveSheet, data, selectedCell, setCellValueDirect, handleFindNext]);
    const openNoteModal = (0, react_1.useCallback)((e) => {
        const fmt = formats[selectedCell];
        setNoteText(fmt?.comment || '');
        setLinkText(fmt?.hyperlink || '');
        openTool('note', e);
    }, [formats, selectedCell, openTool]);
    const openNamedModal = (0, react_1.useCallback)((e) => {
        setNamedName('');
        const label = formatSelectionLabel(selectedCell, selectionEnd);
        setNamedRefText(`${(0, formulaEngine_1.formatSheetPrefix)(activeSheet.name)}${label}`);
        openTool('named', e);
    }, [selectedCell, selectionEnd, activeSheet.name, openTool]);
    const openValidationModal = (0, react_1.useCallback)((e) => {
        const existing = activeSheet.dataValidations?.[selectedCell];
        if (existing) {
            setValType(existing.type);
            setValOptions((existing.options || []).join(', '));
            setValMin(typeof existing.min === 'number' ? String(existing.min) : '');
            setValMax(typeof existing.max === 'number' ? String(existing.max) : '');
        }
        else {
            setValType('list');
            setValOptions('');
            setValMin('');
            setValMax('');
        }
        openTool('validation', e);
    }, [activeSheet.dataValidations, selectedCell, openTool]);
    // --- Sheet Tab Management ---
    const handleAddSheet = (0, react_1.useCallback)((customName) => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        setActivePopover('none');
        const prev = sheetsRef.current;
        let index = prev.length + 1;
        let candidate = (customName || `Sheet${index}`).trim() || `Sheet${index}`;
        while (prev.some((s) => s.name.toLowerCase() === candidate.toLowerCase())) {
            index++;
            candidate = `Sheet${index}`;
        }
        const newSheet = {
            id: `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            name: candidate,
            data: {},
            formats: {},
            rowCount: rows,
            colCount: defaultColCount,
            selectedCell: 'A1',
        };
        commitSheetsSync([...prev, newSheet], newSheet.id);
        emitLocalOperation({ type: 'add_sheet', sheet: newSheet });
    }, [commitPendingEdits, commitSheetsSync, emitLocalOperation, rows, defaultColCount]);
    const handleSwitchSheet = (0, react_1.useCallback)((sheetId) => {
        // A tab long-press opens the sheet menu; the release press that follows
        // (RN Web fires onPress after onLongPress) must not switch/close it.
        if (react_native_1.Platform.OS === 'web' && Date.now() - sheetLongPressAtRef.current < 800)
            return;
        if (sheetId === activeSheetIdRef.current)
            return;
        const activeFormula = editingCellRef.current
            ? inlineTextRef.current
            : (formulaDraftRef.current ?? '');
        const isPointingFormula = activeFormula.startsWith('=') &&
            (Boolean(formulaPointRef.current) || /[=(,;:+\-*/^&<>]\s*$/.test(activeFormula));
        if (isPointingFormula && !formulaPointRef.current) {
            const curActive = sheetsRef.current.find((s) => s.id === activeSheetIdRef.current) || sheetsRef.current[0];
            formulaPointRef.current = {
                originSheetId: curActive.id,
                originSheetName: curActive.name,
                targetCellId: editingCellRef.current || curActive.selectedCell || 'A1',
                baseFormula: activeFormula,
                viaFormulaBar: !editingCellRef.current,
                lastInsertedLen: 0,
            };
        }
        else if (!isPointingFormula) {
            commitPendingEdits();
        }
        setActivePopover('none');
        activeSheetIdRef.current = sheetId;
        setActiveSheetId(sheetId);
    }, [commitPendingEdits]);
    const handleDuplicateSheet = (0, react_1.useCallback)((sheetId) => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        setActivePopover('none');
        const prev = sheetsRef.current;
        const src = prev.find((s) => s.id === sheetId);
        if (!src)
            return;
        let copyName = `Copy of ${src.name}`;
        let i = 2;
        while (prev.some((s) => s.name.toLowerCase() === copyName.toLowerCase())) {
            copyName = `Copy of ${src.name} (${i++})`;
        }
        const newSheet = {
            id: `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            name: copyName,
            data: { ...src.data },
            formats: { ...src.formats },
            rowCount: src.rowCount ?? rows,
            colCount: src.colCount ?? defaultColCount,
            colWidths: src.colWidths ? { ...src.colWidths } : undefined,
            rowHeights: src.rowHeights ? { ...src.rowHeights } : undefined,
            selectedCell: src.selectedCell || 'A1',
        };
        commitSheetsSync([...prev, newSheet], newSheet.id);
        emitLocalOperation({ type: 'add_sheet', sheet: newSheet });
    }, [commitPendingEdits, commitSheetsSync, emitLocalOperation, rows, defaultColCount]);
    const handleDeleteSheet = (0, react_1.useCallback)((sheetId) => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        setActivePopover('none');
        const prev = sheetsRef.current;
        if (prev.length <= 1)
            return;
        const idx = prev.findIndex((s) => s.id === sheetId);
        const filtered = prev.filter((s) => s.id !== sheetId);
        let nextActiveId = activeSheetIdRef.current;
        if (activeSheetIdRef.current === sheetId) {
            const fallback = filtered[Math.max(0, idx - 1)] || filtered[0];
            nextActiveId = fallback.id;
        }
        commitSheetsSync(filtered, nextActiveId);
        emitLocalOperation({ type: 'delete_sheet', sheetId });
    }, [commitPendingEdits, commitSheetsSync, emitLocalOperation]);
    const handleMoveSheet = (0, react_1.useCallback)((sheetId, delta) => {
        if (readOnlyRef.current)
            return;
        setActivePopover('none');
        setShowSheetColorPicker(false);
        const prev = sheetsRef.current;
        const idx = prev.findIndex((s) => s.id === sheetId);
        if (idx === -1)
            return;
        const nextIdx = idx + delta;
        if (nextIdx < 0 || nextIdx >= prev.length)
            return;
        const next = [...prev];
        const [item] = next.splice(idx, 1);
        next.splice(nextIdx, 0, item);
        commitSheetsSync(next);
        emitLocalOperation({ type: 'reorder_sheets', sheetIds: next.map((s) => s.id) });
    }, [commitSheetsSync, emitLocalOperation]);
    const handleSetSheetColor = (0, react_1.useCallback)((sheetId, color) => {
        if (readOnlyRef.current)
            return;
        const prev = sheetsRef.current;
        const next = prev.map((s) => (s.id === sheetId ? { ...s, tabColor: color } : s));
        commitSheetsSync(next);
        emitLocalOperation({ type: 'set_sheet_meta', sheetId, tabColor: color ?? null });
        setShowSheetColorPicker(false);
        setActivePopover('none');
    }, [commitSheetsSync, emitLocalOperation]);
    const handleCommitRename = (0, react_1.useCallback)(() => {
        if (!renamingSheetId || readOnlyRef.current) {
            setRenamingSheetId(null);
            return;
        }
        const trimmed = renameText.trim();
        const prev = sheetsRef.current;
        const target = prev.find((s) => s.id === renamingSheetId);
        if (trimmed && target && trimmed !== target.name) {
            const collision = prev.some((s) => s.id !== renamingSheetId && s.name.toLowerCase() === trimmed.toLowerCase());
            if (!collision) {
                const oldName = target.name;
                const next = prev.map((s) => {
                    const nextData = {};
                    let dataChanged = false;
                    for (const [k, raw] of Object.entries(s.data)) {
                        if (typeof raw === 'string' && raw.startsWith('=')) {
                            const updated = (0, gridOperations_1.renameSheetInFormula)(raw, oldName, trimmed);
                            if (updated !== raw)
                                dataChanged = true;
                            nextData[k] = updated;
                        }
                        else {
                            nextData[k] = raw;
                        }
                    }
                    if (s.id === renamingSheetId) {
                        return { ...s, name: trimmed, data: dataChanged ? nextData : s.data };
                    }
                    return dataChanged ? { ...s, data: nextData } : s;
                });
                commitSheetsSync(next);
                emitLocalOperation({ type: 'set_sheet_meta', sheetId: renamingSheetId, name: trimmed });
            }
        }
        setRenamingSheetId(null);
    }, [renamingSheetId, renameText, commitSheetsSync, emitLocalOperation]);
    const handleClearSheetById = (0, react_1.useCallback)((sheetId) => {
        if (readOnlyRef.current)
            return;
        commitPendingEdits();
        updateSheetById(sheetId, (s) => ({ ...s, data: {}, formats: {} }), true);
    }, [commitPendingEdits, updateSheetById]);
    // --- Name Box Navigation ---
    const handleNameBoxSubmit = (0, react_1.useCallback)((rawInput) => {
        setIsNameBoxFocused(false);
        commitPendingEdits();
        const val = rawInput.trim().toUpperCase();
        if (val.includes(':')) {
            const [a, b] = val.split(':');
            const pa = (0, formulaEngine_1.parseCellId)(a);
            const pb = (0, formulaEngine_1.parseCellId)(b);
            if (pa &&
                pb &&
                pa.row <= currentRows &&
                pb.row <= currentRows &&
                pa.colIndex < currentCols &&
                pb.colIndex < currentCols) {
                updateActiveSheet((s) => ({
                    ...s,
                    selectedCell: pa.cellId,
                    selectionEnd: pb.cellId,
                }));
                scrollToCellIfNeeded(pa.cellId);
                focusGridContainer();
                return;
            }
        }
        const parsed = (0, formulaEngine_1.parseCellId)(val);
        if (parsed &&
            parsed.row >= 1 &&
            parsed.row <= currentRows &&
            parsed.colIndex < currentCols) {
            selectCellTarget(parsed.cellId, false, true);
            focusGridContainer();
        }
    }, [
        commitPendingEdits,
        currentRows,
        currentCols,
        updateActiveSheet,
        scrollToCellIfNeeded,
        focusGridContainer,
        selectCellTarget,
    ]);
    // --- Web Keyboard Navigation ---
    const handleWebKeyDown = (0, react_1.useCallback)((e) => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        if (isComposingRef.current || e?.isComposing || e?.keyCode === 229)
            return;
        if (editingCell && formulaPointRef.current) {
            if (e.key === 'Enter' || e.key === 'Tab') {
                e.preventDefault();
                e.stopPropagation?.();
                commitPendingEdits();
                const originCell = (0, formulaEngine_1.parseCellId)(selectedCell);
                if (originCell) {
                    const nextR = e.key === 'Enter' ? (e.shiftKey ? Math.max(1, originCell.row - 1) : Math.min(currentRows, originCell.row + 1)) : originCell.row;
                    const nextC = e.key === 'Tab' ? (e.shiftKey ? Math.max(0, originCell.colIndex - 1) : Math.min(currentCols - 1, originCell.colIndex + 1)) : originCell.colIndex;
                    selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextC)}${nextR}`, false, true);
                }
                return;
            }
            if (e.key === 'Escape') {
                e.preventDefault();
                e.stopPropagation?.();
                formulaPointRef.current = null;
                editingCellRef.current = null;
                setEditingCell(null);
                inlineTextRef.current = '';
                setInlineText('');
                return;
            }
        }
        if (editingCell ||
            isFormulaBarFocused ||
            isNameBoxFocused ||
            renamingSheetId ||
            activePopover !== 'none' ||
            contextMenu !== null) {
            return;
        }
        const key = e.key;
        const ctrl = e.ctrlKey || e.metaKey;
        const shift = e.shiftKey;
        if (ctrl && key.toLowerCase() === 'z') {
            e.preventDefault();
            if (shift)
                handleRedo();
            else
                handleUndo();
            return;
        }
        if (ctrl && key.toLowerCase() === 'y') {
            e.preventDefault();
            handleRedo();
            return;
        }
        if (ctrl && key.toLowerCase() === 'b') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, bold: !f.bold }));
            return;
        }
        if (ctrl && key.toLowerCase() === 'i') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, italic: !f.italic }));
            return;
        }
        if (ctrl && key.toLowerCase() === 'a') {
            e.preventDefault();
            e.stopPropagation?.();
            const lastColLetter = (0, formulaEngine_1.colIndexToLetter)(Math.max(0, currentCols - 1));
            const fullSheetEnd = `${lastColLetter}${currentRows}`;
            const curBounds = selectionBounds ||
                (() => {
                    const p = (0, formulaEngine_1.parseCellId)(selectedCell);
                    return p
                        ? { minCol: p.colIndex, maxCol: p.colIndex, minRow: p.row, maxRow: p.row }
                        : { minCol: 0, maxCol: 0, minRow: 1, maxRow: 1 };
                })();
            const region = findCurrentRegionBounds(data, curBounds, currentCols, currentRows);
            const alreadyMatchesRegion = region !== null &&
                curBounds.minCol === region.minCol &&
                curBounds.maxCol === region.maxCol &&
                curBounds.minRow === region.minRow &&
                curBounds.maxRow === region.maxRow;
            if (region && !alreadyMatchesRegion) {
                const startId = `${(0, formulaEngine_1.colIndexToLetter)(region.minCol)}${region.minRow}`;
                const endId = `${(0, formulaEngine_1.colIndexToLetter)(region.maxCol)}${region.maxRow}`;
                updateActiveSheet((s) => ({
                    ...s,
                    selectedCell: startId,
                    selectionEnd: startId === endId ? undefined : endId,
                }));
            }
            else {
                updateActiveSheet((s) => ({
                    ...s,
                    selectedCell: 'A1',
                    selectionEnd: fullSheetEnd === 'A1' ? undefined : fullSheetEnd,
                }));
            }
            return;
        }
        if (ctrl && !shift && (key.toLowerCase() === 'f' || key.toLowerCase() === 'h')) {
            e.preventDefault();
            e.stopPropagation?.();
            openTool('find', undefined);
            return;
        }
        if (ctrl && key.toLowerCase() === 'c') {
            e.preventDefault();
            handleCopyOrCutSelection(false);
            return;
        }
        if (ctrl && key.toLowerCase() === 'x') {
            e.preventDefault();
            handleCopyOrCutSelection(true);
            return;
        }
        if (ctrl && key.toLowerCase() === 'v') {
            e.preventDefault();
            handlePasteSelection(shift);
            return;
        }
        if (ctrl && key === '\\') {
            e.preventDefault();
            clearFormattingOnSelection();
            return;
        }
        if (e.altKey && shift && key === '5') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, strikethrough: !f.strikethrough }));
            return;
        }
        if (ctrl && shift && key.toLowerCase() === 'l') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, align: 'left' }));
            return;
        }
        if (ctrl && shift && key.toLowerCase() === 'e') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, align: 'center' }));
            return;
        }
        if (ctrl && shift && key.toLowerCase() === 'r') {
            e.preventDefault();
            applyFormatToSelection((f) => ({ ...f, align: 'right' }));
            return;
        }
        if (ctrl && shift && key.toLowerCase() === 'd') {
            e.preventDefault();
            handleToggleTheme();
            return;
        }
        if (ctrl && shift && key.toLowerCase() === 'h') {
            e.preventDefault();
            if (showToolbar && showToolbarToggle) {
                handleToggleToolbarHidden();
            }
            return;
        }
        if (key === 'Escape') {
            setContextMenu(null);
            setActivePopover('none');
            return;
        }
        const anchor = (0, formulaEngine_1.parseCellId)(selectionEnd || selectedCell) || (0, formulaEngine_1.parseCellId)(selectedCell);
        if (!anchor)
            return;
        let nextCol = anchor.colIndex;
        let nextRow = anchor.row;
        const jumpEdge = (dCol, dRow) => {
            const isFilled = (c, r) => Boolean(data[`${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`]);
            let c = anchor.colIndex;
            let r = anchor.row;
            const stepCol = c + dCol;
            const stepRow = r + dRow;
            if (stepCol < 0 || stepCol >= currentCols || stepRow < 1 || stepRow > currentRows) {
                return { c, r };
            }
            const inBlock = isFilled(c, r) && isFilled(stepCol, stepRow);
            c = stepCol;
            r = stepRow;
            while (true) {
                const nc = c + dCol;
                const nr = r + dRow;
                if (nc < 0 || nc >= currentCols || nr < 1 || nr > currentRows)
                    break;
                if (inBlock) {
                    if (!isFilled(nc, nr))
                        break;
                }
                else if (isFilled(c, r)) {
                    break;
                }
                c = nc;
                r = nr;
            }
            return { c, r };
        };
        if (key === 'ArrowUp') {
            e.preventDefault();
            if (ctrl)
                nextRow = jumpEdge(0, -1).r;
            else
                nextRow = Math.max(1, anchor.row - 1);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'ArrowDown') {
            e.preventDefault();
            if (ctrl)
                nextRow = jumpEdge(0, 1).r;
            else
                nextRow = Math.min(currentRows, anchor.row + 1);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'Enter') {
            e.preventDefault();
            nextRow = shift
                ? Math.max(1, anchor.row - 1)
                : Math.min(currentRows, anchor.row + 1);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, false, true);
            return;
        }
        if (key === 'ArrowLeft') {
            e.preventDefault();
            if (ctrl)
                nextCol = jumpEdge(-1, 0).c;
            else
                nextCol = Math.max(0, anchor.colIndex - 1);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'ArrowRight' || key === 'Tab') {
            e.preventDefault();
            if (key === 'ArrowRight' && ctrl) {
                nextCol = jumpEdge(1, 0).c;
            }
            else {
                nextCol =
                    key === 'Tab' && shift
                        ? Math.max(0, anchor.colIndex - 1)
                        : Math.min(currentCols - 1, anchor.colIndex + 1);
            }
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, key !== 'Tab' && shift, true);
            return;
        }
        if (key === 'PageDown') {
            e.preventDefault();
            const step = Math.max(5, Math.floor(gridSize.height / scaledCellHeight) - 1);
            nextRow = Math.min(currentRows, anchor.row + step);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'PageUp') {
            e.preventDefault();
            const step = Math.max(5, Math.floor(gridSize.height / scaledCellHeight) - 1);
            nextRow = Math.max(1, anchor.row - step);
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'Home') {
            e.preventDefault();
            nextCol = 0;
            if (ctrl)
                nextRow = 1;
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'End') {
            e.preventDefault();
            if (ctrl) {
                nextRow = currentRows;
                nextCol = currentCols - 1;
            }
            else {
                nextCol = currentCols - 1;
            }
            selectCellTarget(`${(0, formulaEngine_1.colIndexToLetter)(nextCol)}${nextRow}`, shift, true);
            return;
        }
        if (key === 'F2') {
            if (readOnly)
                return;
            e.preventDefault();
            const val = data[selectedCell] || '';
            inlineTextRef.current = val;
            setInlineText(val);
            editingCellRef.current = selectedCell;
            setEditingCell(selectedCell);
            return;
        }
        if (key === 'Backspace' || key === 'Delete') {
            if (readOnly)
                return;
            e.preventDefault();
            const ids = getSelectedCellIds(selectedCell, selectionEnd);
            updateActiveSheet((s) => {
                const nextData = { ...s.data };
                for (const id of ids) {
                    if (!isCellLockedOnSheet(s, id))
                        delete nextData[id];
                }
                return { ...s, data: nextData };
            }, true);
            return;
        }
        if (!ctrl && !e.altKey && key.length === 1 && !readOnly) {
            e.preventDefault();
            inlineTextRef.current = key;
            setInlineText(key);
            editingCellRef.current = selectedCell;
            setEditingCell(selectedCell);
        }
    }, [
        editingCell,
        isFormulaBarFocused,
        isNameBoxFocused,
        renamingSheetId,
        activePopover,
        contextMenu,
        gridSize.height,
        scaledCellHeight,
        handleRedo,
        handleUndo,
        applyFormatToSelection,
        handleCopyOrCutSelection,
        handlePasteSelection,
        clearFormattingOnSelection,
        handleToggleTheme,
        handleToggleToolbarHidden,
        showToolbar,
        showToolbarToggle,
        selectionBounds,
        selectionEnd,
        selectedCell,
        currentRows,
        currentCols,
        selectCellTarget,
        readOnly,
        data,
        updateActiveSheet,
    ]);
    handleWebKeyDownRef.current = handleWebKeyDown;
    // Mobile web: stop the browser from hijacking touch drags on the grid as
    // overscroll/pull-to-refresh/history navigation (a long drag-select on a
    // phone browser would otherwise navigate away from the page on release).
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const doc = globalThis.document;
        if (!doc?.head)
            return;
        const styleEl = doc.createElement('style');
        styleEl.id = 'rn-bahi-overscroll-fix';
        styleEl.textContent = 'html,body{overscroll-behavior:none!important}';
        doc.head.appendChild(styleEl);
        return () => {
            try {
                styleEl.remove();
            }
            catch {
                // ignore
            }
        };
    }, []);
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const g = globalThis;
        const onWindowGridKeyDown = (e) => {
            const doc = g.document;
            const activeEl = doc?.activeElement;
            const tag = activeEl?.tagName?.toUpperCase?.();
            if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || activeEl?.isContentEditable) {
                return;
            }
            const containerNode = containerRef.current;
            const isWithinInstance = instanceFocusedRef.current ||
                (containerNode &&
                    (containerNode === activeEl || containerNode.contains?.(activeEl)));
            if (!isWithinInstance) {
                return;
            }
            handleWebKeyDownRef.current(e);
        };
        g.addEventListener?.('keydown', onWindowGridKeyDown);
        return () => {
            g.removeEventListener?.('keydown', onWindowGridKeyDown);
        };
    }, []);
    // --- Derived Values & Stats ---
    const totalColsWidth = colOffsets[currentCols] ?? currentCols * scaledCellWidth;
    const totalRowsHeight = rowOffsets[currentRows] ?? currentRows * scaledCellHeight;
    const headerLeftSpacer = colOffsets[colWindow.start] ?? 0;
    const slicedHeaderCols = (0, react_1.useMemo)(() => colLetters.slice(colWindow.start, colWindow.end + 1), [colLetters, colWindow.start, colWindow.end]);
    const visibleRowIndices = (0, react_1.useMemo)(() => displayedRowNums.slice(rowWindow.start, rowWindow.end + 1), [displayedRowNums, rowWindow.start, rowWindow.end]);
    const rowHeaderTopSpacer = displayedOffsets[rowWindow.start] ?? 0;
    const rowHeaderBottomSpacer = Math.max(0, displayedTotalHeight - (displayedOffsets[rowWindow.end + 1] ?? displayedTotalHeight));
    const displayedFormulaBarValue = editingCell === selectedCell
        ? inlineText
        : formulaDraft !== null
            ? formulaDraft
            : data[selectedCell] || '';
    const liveFormulaPreview = (0, react_1.useMemo)(() => {
        if (!enableFormulas || !displayedFormulaBarValue.startsWith('='))
            return null;
        if (formulaDraft !== null || editingCell === selectedCell) {
            return (0, formulaEngine_1.evaluateFormula)(displayedFormulaBarValue, data, {
                sheetsByName,
                currentSheetName: activeSheet.name,
                namedRanges,
            });
        }
        return computedValues[selectedCell] ?? displayedFormulaBarValue;
    }, [
        enableFormulas,
        displayedFormulaBarValue,
        formulaDraft,
        editingCell,
        selectedCell,
        data,
        sheetsByName,
        activeSheet.name,
        computedValues,
    ]);
    const mergedInfoByCell = (0, react_1.useMemo)(() => {
        const merged = activeSheet.mergedCells;
        if (!merged || merged.length === 0)
            return EMPTY_MERGED_INFO_MAP;
        const map = new Map();
        for (const m of merged) {
            const b = parseRangeLabel(`${m.start}:${m.end}`);
            if (!b)
                continue;
            let spanW = 0;
            for (let c = b.minCol; c <= b.maxCol; c++)
                spanW += scaledColWidths[c] ?? 108;
            let spanH = 0;
            for (let r = b.minRow; r <= b.maxRow; r++) {
                spanH += scaledRowHeights[r - 1] ?? scaledCellHeight;
            }
            const anchorId = `${(0, formulaEngine_1.colIndexToLetter)(b.minCol)}${b.minRow}`;
            for (let c = b.minCol; c <= b.maxCol; c++) {
                for (let r = b.minRow; r <= b.maxRow; r++) {
                    const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                    map.set(id, {
                        covered: id !== anchorId,
                        anchor: id === anchorId,
                        spanW,
                        spanH,
                    });
                }
            }
        }
        return map;
    }, [activeSheet.mergedCells, scaledColWidths, scaledRowHeights, scaledCellHeight]);
    const conditionalBounds = (0, react_1.useMemo)(() => {
        const rules = activeSheet.conditionalFormats;
        if (!rules || rules.length === 0)
            return EMPTY_CONDITIONAL_BOUNDS;
        return rules.map((rule) => ({
            rule,
            bounds: parseRangeLabel(rule.range),
        }));
    }, [activeSheet.conditionalFormats]);
    const rangeStats = (0, react_1.useMemo)(() => {
        if (!selectionEnd || selectionEnd === selectedCell)
            return null;
        const pa = (0, formulaEngine_1.parseCellId)(selectedCell);
        const pb = (0, formulaEngine_1.parseCellId)(selectionEnd);
        if (!pa || !pb)
            return null;
        const b = {
            minCol: Math.min(pa.colIndex, pb.colIndex),
            maxCol: Math.max(pa.colIndex, pb.colIndex),
            minRow: Math.min(pa.row, pb.row),
            maxRow: Math.max(pa.row, pb.row),
        };
        const area = (b.maxCol - b.minCol + 1) * (b.maxRow - b.minRow + 1);
        if (area <= 1 || area > 5000)
            return null;
        let sum = 0;
        let numCount = 0;
        const accumVal = (raw) => {
            if (!raw)
                return;
            const trimmed = String(raw).trim();
            if (!trimmed ||
                !(/^[+-]?[$₹€£¥]?[\d,.]+%?$/.test(trimmed) ||
                    /^\([$₹€£¥]?[\d,.]+%?\)$/.test(trimmed))) {
                return;
            }
            const n = Number(trimmed.replace(/[($₹€£¥,%\s)]/g, ''));
            if (!isNaN(n) && isFinite(n)) {
                const neg = trimmed.startsWith('(') && trimmed.endsWith(')');
                sum += neg ? -n : n;
                numCount++;
            }
        };
        const dataKeys = Object.keys(data);
        const compKeys = Object.keys(computedValues);
        if (dataKeys.length + compKeys.length < area * 0.5) {
            const visited = compKeys.length > 0 ? new Set() : null;
            for (let i = 0; i < compKeys.length; i++) {
                const id = compKeys[i];
                if (isCellInBounds(id, b)) {
                    visited?.add(id);
                    accumVal(computedValues[id] ?? data[id]);
                }
            }
            for (let i = 0; i < dataKeys.length; i++) {
                const id = dataKeys[i];
                if (visited?.has(id))
                    continue;
                if (isCellInBounds(id, b)) {
                    accumVal(computedValues[id] ?? data[id]);
                }
            }
        }
        else {
            for (let r = b.minRow; r <= b.maxRow; r++) {
                for (let c = b.minCol; c <= b.maxCol; c++) {
                    const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                    accumVal(computedValues[id] ?? data[id]);
                }
            }
        }
        if (numCount === 0)
            return null;
        const avg = sum / numCount;
        return {
            sum: parseFloat(sum.toPrecision(10)),
            avg: parseFloat(avg.toPrecision(6)),
        };
    }, [selectionEnd, selectedCell, computedValues, data]);
    const canUndo = (undoMap[activeSheetId]?.length || 0) > 0;
    const canRedo = (redoMap[activeSheetId]?.length || 0) > 0;
    // Render row item for FlatList
    const renderGridRow = (0, react_1.useCallback)(({ item: rowNum }) => {
        const suppressStaticSel = isDragOverlayActive;
        const selectedCol = !suppressStaticSel && selectedParsed && selectedParsed.row === rowNum
            ? selectedParsed.colIndex
            : -1;
        const isMultiRange = !suppressStaticSel &&
            selectionBounds !== null &&
            (selectionBounds.maxCol > selectionBounds.minCol ||
                selectionBounds.maxRow > selectionBounds.minRow);
        const rangeCornerCol = !suppressStaticSel && selectionBounds && selectionBounds.maxRow === rowNum
            ? selectionBounds.maxCol
            : -1;
        const inDrop = dropPreviewBounds !== null &&
            rowNum >= dropPreviewBounds.minRow &&
            rowNum <= dropPreviewBounds.maxRow;
        const inAutofill = !suppressStaticSel &&
            autofillPreviewBounds !== null &&
            rowNum >= autofillPreviewBounds.minRow &&
            rowNum <= autofillPreviewBounds.maxRow;
        const editingCol = editingParsed && editingParsed.row === rowNum ? editingParsed.colIndex : -1;
        const rowEditingText = editingCol !== -1 ? inlineText : '';
        const inRange = !suppressStaticSel &&
            selectionBounds !== null &&
            rowNum >= selectionBounds.minRow &&
            rowNum <= selectionBounds.maxRow;
        let rangeRowEdgeMask = 0;
        if (inRange && selectionBounds) {
            if (rowNum === selectionBounds.minRow)
                rangeRowEdgeMask |= EDGE_TOP;
            if (rowNum === selectionBounds.maxRow)
                rangeRowEdgeMask |= EDGE_BOTTOM;
        }
        return ((0, jsx_runtime_1.jsx)(GridRow, { rowNum: rowNum, visibleColStart: colWindow.start, visibleColEnd: colWindow.end, colLetters: colLetters, colWidths: scaledColWidths, showFormulas: showFormulas, conditionalBounds: conditionalBounds, mergedInfoByCell: mergedInfoByCell, isCompact: isCompact, leftSpacerWidth: headerLeftSpacer, cellHeight: scaledRowHeights[rowNum - 1] ?? scaledCellHeight, data: data, computedValues: computedValues, formats: formats, selectedCol: selectedCol, isMultiRange: isMultiRange, rangeCornerCol: rangeCornerCol, editingCol: editingCol, editingText: rowEditingText, stickyTextColor: editingCol !== -1 ? stickyTextColor : null, inlineInputRef: editingCol !== -1 ? inlineInputRef : undefined, rangeMinCol: inRange && selectionBounds ? selectionBounds.minCol : -1, rangeMaxCol: inRange && selectionBounds ? selectionBounds.maxCol : -1, rangeRowEdgeMask: rangeRowEdgeMask, readOnly: readOnly, collaboratorsByCell: collaboratorsByCell, dropMinCol: inDrop && dropPreviewBounds ? dropPreviewBounds.minCol : -1, dropMaxCol: inDrop && dropPreviewBounds ? dropPreviewBounds.maxCol : -1, autofillMinCol: inAutofill && autofillPreviewBounds ? autofillPreviewBounds.minCol : -1, autofillMaxCol: inAutofill && autofillPreviewBounds ? autofillPreviewBounds.maxCol : -1, zoomScale: zoomScale, palette: palette, onPressCell: handlePressCell, onCellMouseDown: handleCellMouseDown, onCellMouseEnter: handleCellMouseEnter, onStartFillHandle: handleStartFillHandle, onCellTouchHoldStart: handleCellTouchHoldStart, onOpenCellContextMenu: handleOpenCellContextMenu, onChangeInline: handleChangeInline, onInlineKeyAction: handleInlineKeyAction, onBlurInline: handleBlurInline }));
    }, [
        isDragOverlayActive,
        colWindow.start,
        colWindow.end,
        colLetters,
        scaledColWidths,
        headerLeftSpacer,
        scaledRowHeights,
        scaledCellHeight,
        data,
        computedValues,
        formats,
        selectedParsed,
        editingParsed,
        inlineText,
        stickyTextColor,
        selectionBounds,
        readOnly,
        collaboratorsByCell,
        dropPreviewBounds,
        autofillPreviewBounds,
        zoomScale,
        palette,
        handlePressCell,
        handleCellMouseDown,
        handleCellMouseEnter,
        handleStartFillHandle,
        handleCellTouchHoldStart,
        handleOpenCellContextMenu,
        handleChangeInline,
        handleInlineKeyAction,
        handleBlurInline,
        showFormulas,
        conditionalBounds,
        mergedInfoByCell,
        isCompact,
    ]);
    const getRowLayout = (0, react_1.useCallback)((_, index) => {
        const rn = displayedRowNums[index];
        return {
            length: (rn ? scaledRowHeights[rn - 1] : undefined) ?? scaledCellHeight,
            offset: displayedOffsets[index] ?? index * scaledCellHeight,
            index,
        };
    }, [scaledRowHeights, displayedRowNums, displayedOffsets, scaledCellHeight]);
    const extraTools = [
        {
            label: 'AutoSum (SUM of selection)',
            group: 'data',
            onPress: handleAutoSum,
            disabled: readOnly,
            node: (0, jsx_runtime_1.jsx)(icons_1.SigmaIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Show formulas instead of results',
            group: 'tools',
            shortcut: 'fx',
            active: showFormulas,
            onPress: () => setShowFormulas((v) => !v),
            node: ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                    styles.toolTextTiny,
                    { color: showFormulas ? palette.toolbarActiveText : palette.toolbarIcon },
                ], children: "fx" })),
        },
        {
            label: 'Remove duplicates',
            group: 'data',
            disabled: readOnly,
            onPress: handleRemoveDuplicates,
            node: (0, jsx_runtime_1.jsx)(icons_1.RemoveDuplicatesIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Format as table',
            group: 'insert',
            disabled: readOnly,
            onPress: handleFormatAsTable,
            node: (0, jsx_runtime_1.jsx)(icons_1.TableIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Date format',
            group: 'format',
            active: formats[selectedCell]?.numberFormat === 'date',
            disabled: readOnly,
            onPress: () => applyFormatToSelection((f) => ({
                ...f,
                numberFormat: f.numberFormat === 'date' ? 'general' : 'date',
            })),
            node: ((0, jsx_runtime_1.jsx)(icons_1.CalendarIcon, { color: formats[selectedCell]?.numberFormat === 'date'
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon, size: 18 })),
        },
        {
            label: 'Find & replace',
            group: 'tools',
            shortcut: 'Ctrl+F',
            onPress: (e) => openTool('find', e),
            node: (0, jsx_runtime_1.jsx)(icons_1.SearchIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'AutoFilter',
            group: 'data',
            active: Boolean(activeSheet.filterState?.text),
            onPress: (e) => {
                setFilterModalText(activeSheet.filterState?.text || '');
                openTool('filter', e);
            },
            node: ((0, jsx_runtime_1.jsx)(icons_1.FilterIcon, { color: activeSheet.filterState?.text ? palette.toolbarActiveText : palette.toolbarIcon })),
        },
        {
            label: 'Freeze panes (top rows)',
            group: 'data',
            active: freezeCount > 0,
            onPress: (e) => openTool('freeze', e),
            node: (0, jsx_runtime_1.jsx)(icons_1.FreezeIcon, { color: freezeCount > 0 ? palette.toolbarActiveText : palette.toolbarIcon }),
        },
        {
            label: 'Wrap text',
            group: 'format',
            active: Boolean(formats[selectedCell]?.wrapText),
            disabled: readOnly,
            onPress: handleToggleWrap,
            node: ((0, jsx_runtime_1.jsx)(icons_1.WrapIcon, { color: formats[selectedCell]?.wrapText ? palette.toolbarActiveText : palette.toolbarIcon })),
        },
        {
            label: 'Merge cells',
            group: 'format',
            active: (activeSheet.mergedCells || []).some((m) => m.start === selectedCell),
            disabled: readOnly,
            onPress: handleToggleMerge,
            node: ((0, jsx_runtime_1.jsx)(icons_1.MergeIcon, { color: (activeSheet.mergedCells || []).some((m) => m.start === selectedCell)
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon })),
        },
        {
            label: 'Conditional formatting',
            group: 'format',
            active: (activeSheet.conditionalFormats || []).length > 0,
            disabled: readOnly,
            onPress: (e) => openTool('conditional', e),
            node: ((0, jsx_runtime_1.jsx)(icons_1.ConditionalIcon, { color: (activeSheet.conditionalFormats || []).length > 0
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon, size: 18 })),
        },
        {
            label: 'Data validation / dropdown',
            group: 'insert',
            active: Boolean(activeSheet.dataValidations?.[selectedCell]),
            disabled: readOnly,
            onPress: openValidationModal,
            node: ((0, jsx_runtime_1.jsx)(icons_1.CheckboxIcon, { checked: Boolean(activeSheet.dataValidations?.[selectedCell]), color: activeSheet.dataValidations?.[selectedCell]
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon, size: 18 })),
        },
        {
            label: 'Comment, note & link',
            group: 'insert',
            active: Boolean(formats[selectedCell]?.comment || formats[selectedCell]?.hyperlink),
            onPress: openNoteModal,
            node: ((0, jsx_runtime_1.jsx)(icons_1.CommentIcon, { color: formats[selectedCell]?.comment || formats[selectedCell]?.hyperlink
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon, size: 18 })),
        },
        {
            label: 'Named ranges (defined names)',
            group: 'data',
            onPress: openNamedModal,
            node: (0, jsx_runtime_1.jsx)(icons_1.AtSignIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Chart from selection',
            group: 'insert',
            onPress: (e) => {
                setChartSelectionLabel(formatSelectionLabel(selectedCell, selectionEnd));
                setChartType('bar');
                openTool('chart', e);
            },
            node: (0, jsx_runtime_1.jsx)(icons_1.BarChartIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Sparkline (from selection)',
            group: 'insert',
            disabled: readOnly,
            onPress: handleSparkline,
            node: (0, jsx_runtime_1.jsx)(icons_1.SparklineIcon, { color: palette.toolbarIcon, size: 18 }),
        },
        {
            label: 'Format painter (tap cell, then tap target)',
            group: 'format',
            active: Boolean(painterFormat),
            disabled: readOnly,
            onPress: () => {
                if (painterFormatRef.current) {
                    painterFormatRef.current = null;
                    setPainterFormat(null);
                }
                else {
                    const copied = formats[selectedCell] ? { ...formats[selectedCell] } : {};
                    painterFormatRef.current = copied;
                    setPainterFormat(copied);
                }
            },
            node: ((0, jsx_runtime_1.jsx)(icons_1.PaintBrushIcon, { color: painterFormat ? palette.toolbarActiveText : palette.toolbarIcon, size: 18 })),
        },
        {
            label: 'Font',
            group: 'format',
            active: Boolean(formats[selectedCell]?.fontFamily),
            disabled: readOnly,
            onPress: (e) => openTool('font', e),
            node: ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                    styles.toolText,
                    {
                        fontFamily: 'serif',
                        color: formats[selectedCell]?.fontFamily
                            ? palette.toolbarActiveText
                            : palette.toolbarIcon,
                    },
                ], children: "A" })),
        },
        {
            label: 'Protect sheet / lock cells',
            group: 'tools',
            active: Boolean(activeSheet.sheetProtection?.locked),
            disabled: readOnly,
            onPress: (e) => openTool('protect', e),
            node: ((0, jsx_runtime_1.jsx)(icons_1.LockIcon, { color: activeSheet.sheetProtection?.locked
                    ? palette.toolbarActiveText
                    : palette.toolbarIcon, size: 18 })),
        },
    ];
    const toolbarGroups = [
        {
            key: 'formatMenu',
            label: 'Format',
            tools: [
                {
                    label: 'Clear formatting',
                    group: 'format',
                    shortcut: 'Ctrl+\\',
                    disabled: readOnly,
                    onPress: () => clearFormattingOnSelection(),
                    node: (0, jsx_runtime_1.jsx)(icons_1.EraserIcon, { color: palette.toolbarIcon, size: 18 }),
                },
                ...extraTools.filter((t) => t.group === 'format'),
            ],
        },
        {
            key: 'insertMenu',
            label: 'Insert',
            tools: extraTools.filter((t) => t.group === 'insert'),
        },
        {
            key: 'dataMenu',
            label: 'Data',
            tools: [
                {
                    label: 'Add 10 rows',
                    group: 'data',
                    disabled: readOnly,
                    onPress: () => handleAddRows(10),
                    node: (0, jsx_runtime_1.jsx)(icons_1.AddRowIcon, { color: palette.toolbarIcon, size: 18 }),
                },
                {
                    label: 'Add 1 column',
                    group: 'data',
                    disabled: readOnly,
                    onPress: () => handleAddColumns(1),
                    node: (0, jsx_runtime_1.jsx)(icons_1.AddColumnIcon, { color: palette.toolbarIcon, size: 18 }),
                },
                ...extraTools.filter((t) => t.group === 'data'),
            ],
        },
        {
            key: 'utilsMenu',
            label: 'Tools',
            tools: extraTools.filter((t) => t.group === 'tools'),
        },
    ];
    // Rect of the open group button, so a menu item's tool dropdown (Find, Chart, …)
    // anchors under the group button in the toolbar, not under the menu row.
    const groupAnchorRectRef = (0, react_1.useRef)(null);
    const runToolbarMenuTool = (0, react_1.useCallback)((tool) => {
        if (tool.disabled)
            return;
        setActivePopover('none');
        const rect = groupAnchorRectRef.current;
        const evt = rect
            ? {
                currentTarget: {
                    getBoundingClientRect: () => ({
                        left: rect.left,
                        bottom: rect.bottom,
                        right: rect.left + 90,
                        top: rect.bottom - 34,
                        width: 90,
                        height: 34,
                        x: rect.left,
                        y: rect.bottom - 34,
                    }),
                },
            }
            : undefined;
        tool.onPress(evt);
        restoreEditFocusIfPending();
    }, [restoreEditFocusIfPending]);
    // --- Horizontal scrollers (toolbar / chips): wheel + mouse-drag sliding on web ---
    const toolbarScrollRef = (0, react_1.useRef)(null);
    const toolbarScrollXRef = (0, react_1.useRef)(0);
    const toolbarDragRef = (0, react_1.useRef)({ down: false, startX: 0, startScroll: 0, moved: false });
    const suppressToolbarClickRef = (0, react_1.useRef)(false);
    const chipsScrollRef = (0, react_1.useRef)(null);
    const chipsScrollXRef = (0, react_1.useRef)(0);
    const scrollHorizontalByWheel = (0, react_1.useCallback)((e, scrollRef, offsetRef) => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const dx = e?.deltaX || 0;
        const dy = e?.deltaY || 0;
        const d = Math.abs(dx) > Math.abs(dy) ? dx : dy;
        if (!d)
            return;
        e.preventDefault?.();
        scrollRef.current?.scrollTo?.({ x: Math.max(0, offsetRef.current + d), animated: false });
    }, []);
    const toolbarNativeAttachedRef = (0, react_1.useRef)(false);
    const handleToolbarWheel = (0, react_1.useCallback)((e) => {
        if (toolbarNativeAttachedRef.current)
            return;
        scrollHorizontalByWheel(e, toolbarScrollRef, toolbarScrollXRef);
    }, [scrollHorizontalByWheel]);
    const handleChipsWheel = (0, react_1.useCallback)((e) => scrollHorizontalByWheel(e, chipsScrollRef, chipsScrollXRef), [scrollHorizontalByWheel]);
    const handleToolbarMouseDown = (e) => {
        if (toolbarNativeAttachedRef.current)
            return;
        if (react_native_1.Platform.OS !== 'web' || e?.button !== 0)
            return;
        toolbarDragRef.current = {
            down: true,
            startX: e.clientX || 0,
            startScroll: toolbarScrollXRef.current,
            moved: false,
        };
    };
    const handleToolbarMouseMove = (e) => {
        if (toolbarNativeAttachedRef.current)
            return;
        const drag = toolbarDragRef.current;
        if (!drag.down)
            return;
        const dx = (e.clientX || 0) - drag.startX;
        if (Math.abs(dx) > 4)
            drag.moved = true;
        if (drag.moved) {
            handleShowTooltip(null);
            toolbarScrollRef.current?.scrollTo?.({
                x: Math.max(0, drag.startScroll - dx),
                animated: false,
            });
        }
    };
    const handleToolbarMouseUp = () => {
        const drag = toolbarDragRef.current;
        if (drag.down && drag.moved)
            suppressToolbarClickRef.current = true;
        drag.down = false;
    };
    const handleToolbarClickCapture = (e) => {
        if (suppressToolbarClickRef.current) {
            suppressToolbarClickRef.current = false;
            e.preventDefault?.();
            e.stopPropagation?.();
        }
    };
    // Native DOM wheel + drag-to-scroll for the toolbar on web.
    // (RN Web's ScrollView does not reliably forward onWheel/mouse props,
    //  so attach directly to the underlying scroll element when available.)
    (0, react_1.useEffect)(() => {
        if (react_native_1.Platform.OS !== 'web')
            return;
        const comp = toolbarScrollRef.current;
        const node = comp?.getNativeScrollRef?.() || comp;
        let el = node && node.nodeType === 1 ? node : node?.current && node.current.nodeType === 1 ? node.current : null;
        // getNativeScrollRef may return the content container (not scrollable);
        // walk up a couple of levels to the actual scroller. Never escape to
        // <body>/<html> — that would hijack wheel scrolling for the whole page.
        for (let i = 0; i < 3 && el; i++) {
            const cs = globalThis.getComputedStyle?.(el);
            if ((cs?.overflowX === 'auto' || cs?.overflowX === 'scroll') && el.scrollWidth > el.clientWidth + 1)
                break;
            el = el.parentElement;
        }
        const docEl = globalThis.document?.documentElement;
        const bodyEl = globalThis.document?.body;
        if (!el?.addEventListener || el === docEl || el === bodyEl)
            return;
        const elCs = globalThis.getComputedStyle?.(el);
        if (!((elCs?.overflowX === 'auto' || elCs?.overflowX === 'scroll') && el.scrollWidth > el.clientWidth + 1))
            return;
        toolbarNativeAttachedRef.current = true;
        const onWheelNative = (e) => {
            const d = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
            if (!d)
                return;
            e.preventDefault();
            el.scrollLeft += d;
            toolbarScrollXRef.current = el.scrollLeft;
        };
        let dragging = false;
        let dragStartX = 0;
        let dragStartScroll = 0;
        let dragMoved = false;
        const onMouseDownNative = (e) => {
            if (e.button !== 0)
                return;
            dragging = true;
            dragMoved = false;
            dragStartX = e.clientX;
            dragStartScroll = el.scrollLeft;
        };
        const onMouseMoveNative = (e) => {
            if (!dragging)
                return;
            const dx = e.clientX - dragStartX;
            if (Math.abs(dx) > 4)
                dragMoved = true;
            if (dragMoved) {
                handleShowTooltip(null);
                el.scrollLeft = Math.max(0, dragStartScroll - dx);
                toolbarScrollXRef.current = el.scrollLeft;
            }
        };
        const onMouseUpNative = () => {
            if (dragging && dragMoved)
                suppressToolbarClickRef.current = true;
            dragging = false;
        };
        const onClickCaptureNative = (e) => {
            if (suppressToolbarClickRef.current) {
                suppressToolbarClickRef.current = false;
                e.preventDefault();
                e.stopPropagation();
            }
        };
        // Touch drag-to-scroll for the toolbar (compat mouse events do not fire
        // mousemove during a touch drag, so mouse handlers alone never scroll
        // the toolbar on phones — basics/tools stay unreachable by swipe).
        let touchDragging = false;
        let touchStartX = 0;
        let touchStartScroll = 0;
        const onTouchStartNative = (e) => {
            const t = e.touches?.[0];
            if (!t)
                return;
            touchDragging = true;
            dragMoved = false;
            touchStartX = t.clientX;
            touchStartScroll = el.scrollLeft;
        };
        const onTouchMoveNative = (e) => {
            if (!touchDragging)
                return;
            const t = e.touches?.[0];
            if (!t)
                return;
            const dx = t.clientX - touchStartX;
            if (Math.abs(dx) > 6)
                dragMoved = true;
            if (dragMoved) {
                e.preventDefault();
                handleShowTooltip(null);
                el.scrollLeft = Math.max(0, touchStartScroll - dx);
                toolbarScrollXRef.current = el.scrollLeft;
            }
        };
        const onTouchEndNative = () => {
            if (touchDragging && dragMoved)
                suppressToolbarClickRef.current = true;
            touchDragging = false;
        };
        el.addEventListener('wheel', onWheelNative, { passive: false });
        el.addEventListener('mousedown', onMouseDownNative);
        globalThis.addEventListener?.('mousemove', onMouseMoveNative);
        globalThis.addEventListener?.('mouseup', onMouseUpNative);
        el.addEventListener('click', onClickCaptureNative, { capture: true });
        el.addEventListener('touchstart', onTouchStartNative, { passive: true });
        el.addEventListener('touchmove', onTouchMoveNative, { passive: false });
        el.addEventListener('touchend', onTouchEndNative);
        el.addEventListener('touchcancel', onTouchEndNative);
        return () => {
            toolbarNativeAttachedRef.current = false;
            el.removeEventListener('wheel', onWheelNative);
            el.removeEventListener('mousedown', onMouseDownNative);
            globalThis.removeEventListener?.('mousemove', onMouseMoveNative);
            globalThis.removeEventListener?.('mouseup', onMouseUpNative);
            el.removeEventListener('click', onClickCaptureNative, { capture: true });
            el.removeEventListener('touchstart', onTouchStartNative);
            el.removeEventListener('touchmove', onTouchMoveNative);
            el.removeEventListener('touchend', onTouchEndNative);
            el.removeEventListener('touchcancel', onTouchEndNative);
        };
    }, [handleShowTooltip]);
    const webWrapperProps = react_native_1.Platform.OS === 'web'
        ? {
            tabIndex: 0,
            onFocus: () => {
                instanceFocusedRef.current = true;
            },
            onBlur: (e) => {
                const related = e?.relatedTarget;
                const node = containerRef.current;
                if (!node || !related || !node.contains?.(related)) {
                    instanceFocusedRef.current = false;
                }
            },
            onMouseDown: () => {
                instanceFocusedRef.current = true;
            },
        }
        : {};
    return ((0, jsx_runtime_1.jsx)(react_native_1.KeyboardAvoidingView, { behavior: react_native_1.Platform.OS === 'ios' ? 'padding' : undefined, style: [
            styles.container,
            { backgroundColor: palette.bg },
            style,
        ], children: (0, jsx_runtime_1.jsxs)(react_native_1.View, { ref: containerRef, collapsable: false, onLayout: react_native_1.Platform.OS !== 'web' ? measureContainerBottom : undefined, style: [
                { flex: 1 },
                react_native_1.Platform.OS === 'web' && { outlineStyle: 'none' },
            ], ...webWrapperProps, children: [showToolbar && !(toolbarHidden && showToolbarToggle) && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                        styles.toolbarBar,
                        isCompact && { paddingHorizontal: 6, gap: 4 },
                        {
                            backgroundColor: palette.toolbarBg,
                            borderBottomColor: 'transparent',
                        },
                    ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { ref: toolbarScrollRef, horizontal: true, keyboardShouldPersistTaps: "always", showsHorizontalScrollIndicator: false, scrollEventThrottle: 16, onScroll: (e) => {
                                toolbarScrollXRef.current = e.nativeEvent.contentOffset.x;
                            }, contentContainerStyle: [
                                styles.toolbarScrollContent,
                                isCompact && { gap: 3, paddingRight: 8 },
                            ], style: [
                                { flex: 1, overflow: 'hidden' },
                                react_native_1.Platform.OS === 'web' ? { cursor: 'grab' } : undefined,
                            ], ...(react_native_1.Platform.OS === 'web'
                                ? {
                                    onWheel: handleToolbarWheel,
                                    onMouseDown: handleToolbarMouseDown,
                                    onMouseMove: handleToolbarMouseMove,
                                    onMouseUp: handleToolbarMouseUp,
                                    onClickCapture: handleToolbarClickCapture,
                                }
                                : {}), children: [(0, jsx_runtime_1.jsx)(ToolButton, { label: "Undo", shortcut: "Ctrl+Z", onPress: handleUndo, disabled: !canUndo, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                        !canUndo && styles.toolDisabled,
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.UndoIcon, { color: palette.toolbarIcon, size: 18 }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Redo", shortcut: "Ctrl+Y", onPress: handleRedo, disabled: !canRedo, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                        !canRedo && styles.toolDisabled,
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.RedoIcon, { color: palette.toolbarIcon, size: 18 }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Formulas guide", onPress: () => {
                                        if (showFormulasHelp) {
                                            setFormulaSearch('');
                                            setFormulaCategory('All');
                                        }
                                        setShowFormulasHelp((v) => !v);
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: showFormulasHelp
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: showFormulasHelp ? resolvedAccent : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.SigmaIcon, { color: showFormulasHelp ? palette.toolbarActiveText : resolvedAccent, size: 18 }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Bold", shortcut: "Ctrl+B", onPress: () => applyFormatToSelection((f) => ({ ...f, bold: !f.bold })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.bold
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.bold
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            { fontWeight: '800' },
                                            {
                                                color: activeFormat.bold
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "B" }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Italic", shortcut: "Ctrl+I", onPress: () => applyFormatToSelection((f) => ({ ...f, italic: !f.italic })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.italic
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.italic
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            {
                                                fontStyle: 'italic',
                                                fontFamily: react_native_1.Platform.OS === 'ios' ? 'Georgia' : 'serif',
                                                color: activeFormat.italic
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "I" }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Strikethrough", shortcut: "Alt+Shift+5", onPress: () => applyFormatToSelection((f) => ({ ...f, strikethrough: !f.strikethrough })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.strikethrough
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.strikethrough
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            {
                                                textDecorationLine: 'line-through',
                                                color: activeFormat.strikethrough
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "S" }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Underline", shortcut: "Ctrl+U", onPress: () => applyFormatToSelection((f) => ({ ...f, underline: !f.underline })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.underline
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.underline
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            {
                                                textDecorationLine: 'underline',
                                                color: activeFormat.underline
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "U" }) }), ['left', 'center', 'right'].map((alignVal) => {
                                    const isActive = activeFormat.align === alignVal;
                                    const alignLabel = alignVal === 'left'
                                        ? 'Align left'
                                        : alignVal === 'center'
                                            ? 'Align center'
                                            : 'Align right';
                                    const alignShortcut = alignVal === 'left'
                                        ? 'Ctrl+Shift+L'
                                        : alignVal === 'center'
                                            ? 'Ctrl+Shift+E'
                                            : 'Ctrl+Shift+R';
                                    return ((0, jsx_runtime_1.jsx)(ToolButton, { label: alignLabel, shortcut: alignShortcut, onPress: () => applyFormatToSelection((f) => ({
                                            ...f,
                                            align: f.align === alignVal ? undefined : alignVal,
                                        })), onShowTooltip: handleShowTooltip, style: [
                                            styles.toolBtn,
                                            {
                                                backgroundColor: isActive
                                                    ? palette.toolbarActiveBg
                                                    : 'transparent',
                                                borderColor: isActive ? resolvedAccent : 'transparent',
                                            },
                                        ], children: (0, jsx_runtime_1.jsx)(icons_1.AlignIcon, { type: alignVal, color: isActive ? palette.toolbarActiveText : palette.toolbarIcon }) }, alignVal));
                                }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Format as currency", onPress: () => applyFormatToSelection((f) => ({
                                        ...f,
                                        numberFormat: f.numberFormat === 'currency' ? 'general' : 'currency',
                                        currencySymbol: f.numberFormat === 'currency' ? undefined : '₹',
                                    })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.numberFormat === 'currency'
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.numberFormat === 'currency'
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            {
                                                color: activeFormat.numberFormat === 'currency'
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "$" }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Format as percent", onPress: () => applyFormatToSelection((f) => ({
                                        ...f,
                                        numberFormat: f.numberFormat === 'percent' ? 'general' : 'percent',
                                    })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activeFormat.numberFormat === 'percent'
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activeFormat.numberFormat === 'percent'
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                            styles.toolText,
                                            {
                                                color: activeFormat.numberFormat === 'percent'
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon,
                                            },
                                        ], children: "%" }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Decrease decimal places", onPress: () => applyFormatToSelection((f) => ({
                                        ...f,
                                        decimals: Math.max(0, (f.decimals ?? 2) - 1),
                                        numberFormat: f.numberFormat || 'number',
                                    })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.DecimalDecreaseIcon, { color: palette.toolbarIcon, size: 18 }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Increase decimal places", onPress: () => applyFormatToSelection((f) => ({
                                        ...f,
                                        decimals: Math.min(6, (f.decimals ?? 1) + 1),
                                        numberFormat: f.numberFormat || 'number',
                                    })), onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.DecimalIncreaseIcon, { color: palette.toolbarIcon, size: 18 }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                        styles.fontSizeGroup,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: [(0, jsx_runtime_1.jsx)(ToolButton, { label: "Decrease font size", onPress: () => applyFormatToSelection((f) => ({
                                                ...f,
                                                fontSize: Math.max(7, (f.fontSize ?? 12) - 1),
                                            })), onShowTooltip: handleShowTooltip, style: styles.fontSizeStepBtn, children: (0, jsx_runtime_1.jsx)(icons_1.MinusIcon, { color: palette.toolbarIcon, size: 14 }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.fontSizeValBox, { borderColor: palette.toolbarDivider }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.fontSizeNum, { color: palette.toolbarIcon }], children: activeFormat.fontSize ?? 12 }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Increase font size", onPress: () => applyFormatToSelection((f) => ({
                                                ...f,
                                                fontSize: Math.min(24, (f.fontSize ?? 12) + 1),
                                            })), onShowTooltip: handleShowTooltip, style: styles.fontSizeStepBtn, children: (0, jsx_runtime_1.jsx)(icons_1.PlusIcon, { color: palette.toolbarIcon, size: 14 }) })] }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Text color", onPress: (e) => {
                                        capturePopoverAnchor(e, 'below');
                                        if (activePopover !== 'textColor')
                                            beginFormatModalPreserveEdit();
                                        setActivePopover(activePopover === 'textColor' ? 'none' : 'textColor');
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.colorBtnInner, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.toolText, { color: palette.toolbarIcon }], children: "A" }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                    styles.colorUnderline,
                                                    {
                                                        backgroundColor: activeFormat.textColor || stickyTextColor || palette.cellText,
                                                    },
                                                ] })] }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Fill color", onPress: (e) => {
                                        capturePopoverAnchor(e, 'below');
                                        if (activePopover !== 'fillColor')
                                            beginFormatModalPreserveEdit();
                                        setActivePopover(activePopover === 'fillColor' ? 'none' : 'fillColor');
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.colorBtnInner, children: [(0, jsx_runtime_1.jsx)(icons_1.FillIcon, { color: palette.toolbarIcon, size: 16 }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                    styles.colorUnderline,
                                                    { backgroundColor: activeFormat.bgColor || resolvedAccent },
                                                ] })] }) }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Cell borders", onPress: (e) => {
                                        capturePopoverAnchor(e, 'below');
                                        if (activePopover !== 'borders')
                                            beginFormatModalPreserveEdit();
                                        setActivePopover(activePopover === 'borders' ? 'none' : 'borders');
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activePopover === 'borders' ||
                                                Boolean(activeFormat.borderTop ||
                                                    activeFormat.borderBottom ||
                                                    activeFormat.borderLeft ||
                                                    activeFormat.borderRight ||
                                                    (activeFormat.border && activeFormat.border !== 'none'))
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activePopover === 'borders' ||
                                                Boolean(activeFormat.borderTop ||
                                                    activeFormat.borderBottom ||
                                                    activeFormat.borderLeft ||
                                                    activeFormat.borderRight ||
                                                    (activeFormat.border && activeFormat.border !== 'none'))
                                                ? resolvedAccent
                                                : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(BorderDiagramIcon, { type: "all", color: activePopover === 'borders' ||
                                            Boolean(activeFormat.borderTop ||
                                                activeFormat.borderBottom ||
                                                activeFormat.borderLeft ||
                                                activeFormat.borderRight ||
                                                (activeFormat.border && activeFormat.border !== 'none'))
                                            ? palette.toolbarActiveText
                                            : palette.toolbarIcon, faintColor: palette.toolbarDivider }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), toolbarGroups.map((group) => {
                                    const isMenuOpen = activePopover === group.key;
                                    const hasActiveTool = group.tools.some((t) => t.active);
                                    return ((0, jsx_runtime_1.jsxs)(ToolButton, { label: group.label, onPress: (e) => {
                                            if (react_native_1.Platform.OS === 'web') {
                                                const rect = e?.currentTarget?.getBoundingClientRect?.();
                                                groupAnchorRectRef.current = rect
                                                    ? { left: rect.left, bottom: rect.bottom }
                                                    : null;
                                            }
                                            capturePopoverAnchor(e, 'below');
                                            if (!isMenuOpen)
                                                beginFormatModalPreserveEdit();
                                            setActivePopover(isMenuOpen ? 'none' : group.key);
                                        }, onShowTooltip: handleShowTooltip, style: [
                                            styles.toolGroupBtn,
                                            {
                                                backgroundColor: isMenuOpen
                                                    ? palette.toolbarActiveBg
                                                    : 'transparent',
                                                borderColor: 'transparent',
                                            },
                                        ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                    styles.toolGroupLabel,
                                                    {
                                                        color: isMenuOpen
                                                            ? palette.toolbarActiveText
                                                            : palette.toolbarIcon,
                                                    },
                                                ], children: group.label }), hasActiveTool && !isMenuOpen ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                    styles.toolGroupActiveDot,
                                                    { backgroundColor: resolvedAccent },
                                                ] })) : null, (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: isMenuOpen ? palette.toolbarActiveText : palette.toolbarIcon, size: 12 })] }, group.key));
                                }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Zoom", onPress: (e) => {
                                        capturePopoverAnchor(e, 'below');
                                        setActivePopover(activePopover === 'zoom' ? 'none' : 'zoom');
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        { backgroundColor: 'transparent', borderColor: 'transparent' },
                                    ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [styles.toolTextTiny, { color: palette.toolbarIcon }], children: [zoom, "%"] }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.toolDivider, { backgroundColor: palette.toolbarDivider }] }), !readOnly &&
                                    (react_native_1.Platform.OS === 'web' ? ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                            styles.toolBtn,
                                            {
                                                position: 'relative',
                                                overflow: 'hidden',
                                                backgroundColor: activePopover === 'importModal'
                                                    ? palette.toolbarActiveBg
                                                    : 'transparent',
                                                borderColor: activePopover === 'importModal' ? resolvedAccent : 'transparent',
                                            },
                                        ], ...{
                                            onMouseEnter: (e) => handleShowTooltip({ label: 'Import file (Excel, CSV, TSV, TXT, HTML, JSON, XML)', x: 0, y: 0 }, e?.currentTarget),
                                            onMouseLeave: () => handleShowTooltip(null),
                                        }, children: [react_1.default.createElement('input', {
                                                type: 'file',
                                                accept: '.xlsx,.xlsm,.xlsb,.xls,.ods,.csv,.tsv,.txt,.json,.xml,.html,.htm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv,text/tab-separated-values,text/plain,text/html,application/json,text/xml',
                                                title: 'Import file from your computer',
                                                onClick: () => {
                                                    handleShowTooltip(null);
                                                    commitPendingEdits();
                                                },
                                                onChange: (evt) => {
                                                    const picked = evt?.target?.files?.[0];
                                                    if (picked) {
                                                        handleWebFileSelected(picked);
                                                    }
                                                    try {
                                                        evt.target.value = '';
                                                    }
                                                    catch {
                                                        // ignore
                                                    }
                                                },
                                                style: {
                                                    position: 'absolute',
                                                    top: 0,
                                                    left: 0,
                                                    width: '100%',
                                                    height: '100%',
                                                    opacity: 0,
                                                    cursor: 'pointer',
                                                    zIndex: 2,
                                                },
                                            }), (0, jsx_runtime_1.jsx)(icons_1.UploadIcon, { color: activePopover === 'importModal'
                                                    ? palette.toolbarActiveText
                                                    : palette.toolbarIcon, size: 18 })] })) : ((0, jsx_runtime_1.jsx)(ToolButton, { label: "Import file (Excel, CSV, TSV, TXT, HTML, JSON, XML)", onPress: handleMobilePickImportFile, onShowTooltip: handleShowTooltip, style: [
                                            styles.toolBtn,
                                            {
                                                backgroundColor: activePopover === 'importModal'
                                                    ? palette.toolbarActiveBg
                                                    : 'transparent',
                                                borderColor: activePopover === 'importModal' ? resolvedAccent : 'transparent',
                                            },
                                        ], children: (0, jsx_runtime_1.jsx)(icons_1.UploadIcon, { color: activePopover === 'importModal'
                                                ? palette.toolbarActiveText
                                                : palette.toolbarIcon, size: 18 }) }))), (0, jsx_runtime_1.jsx)(ToolButton, { label: "Export (Excel, PDF, CSV, TSV, XML, JSON)", onPress: (e) => {
                                        capturePopoverAnchor(e, 'below');
                                        setActivePopover(activePopover === 'exportMenu' ? 'none' : 'exportMenu');
                                    }, onShowTooltip: handleShowTooltip, style: [
                                        styles.toolBtn,
                                        {
                                            backgroundColor: activePopover === 'exportMenu'
                                                ? palette.toolbarActiveBg
                                                : 'transparent',
                                            borderColor: activePopover === 'exportMenu' ? resolvedAccent : 'transparent',
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(icons_1.DownloadIcon, { color: activePopover === 'exportMenu'
                                            ? palette.toolbarActiveText
                                            : palette.toolbarIcon, size: 18 }) })] }), (showToolbarToggle || showThemeToggle) && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                styles.toolDivider,
                                {
                                    backgroundColor: palette.toolbarDivider,
                                    marginHorizontal: isCompact ? 1 : 3,
                                },
                            ] })), showToolbarToggle && ((0, jsx_runtime_1.jsx)(ToolButton, { label: "Hide toolbar", shortcut: "Ctrl+Shift+H", onPress: handleToggleToolbarHidden, onShowTooltip: handleShowTooltip, style: [
                                styles.toolBtn,
                                { backgroundColor: 'transparent', borderColor: 'transparent' },
                            ], children: (0, jsx_runtime_1.jsx)(icons_1.HideToolbarIcon, { color: palette.toolbarIcon, size: 18 }) })), showThemeToggle && ((0, jsx_runtime_1.jsx)(ToolButton, { label: darkMode ? 'Light mode' : 'Dark mode', shortcut: "Ctrl+Shift+D", onPress: handleToggleTheme, onShowTooltip: handleShowTooltip, style: [
                                styles.themeIconBtn,
                                {
                                    backgroundColor: 'transparent',
                                    borderColor: 'transparent',
                                },
                            ], children: darkMode ? ((0, jsx_runtime_1.jsx)(icons_1.SunIcon, { color: "#f59e0b", size: 18 })) : ((0, jsx_runtime_1.jsx)(icons_1.MoonIcon, { color: "#334155", bg: 'transparent', size: 18 })) }))] })), showToolbar && showToolbarToggle && toolbarHidden && !showFormulaBar && ((0, jsx_runtime_1.jsxs)(ToolButton, { label: "Show toolbar", shortcut: "Ctrl+Shift+H", onPress: handleToggleToolbarHidden, onShowTooltip: handleShowTooltip, style: [
                        styles.toolbarRestorePill,
                        {
                            bottom: (showSheetTabs ? (isCompact ? 92 : 54) : 12) + effectiveBottomInset,
                            backgroundColor: palette.toolbarBtnBg,
                            borderColor: palette.toolbarBorder,
                        },
                    ], children: [(0, jsx_runtime_1.jsx)(icons_1.ShowToolbarIcon, { color: palette.toolbarIcon, size: 16 }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.toolbarRestorePillText, { color: palette.toolbarIcon }], children: "Toolbar" })] })), showFormulasHelp && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                        styles.formulasHelpBanner,
                        {
                            backgroundColor: palette.helpBg,
                            borderBottomColor: palette.helpBorder,
                        },
                    ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.formulasHelpHeader, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.formulasHelpTitle, { color: palette.helpTitle }], children: `Supported Formulas (${filteredFormulaCatalog.length}/${constants_1.FORMULA_CATALOG.length}) — scroll to see all, tap any to insert` }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                        setHoveredFormulaName(null);
                                        setFormulaSearch('');
                                        setFormulaCategory('All');
                                        setShowFormulasHelp(false);
                                    }, style: styles.helpCloseBtn, children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: palette.mutedText, size: 15 }) })] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: formulaSearch, onChangeText: setFormulaSearch, placeholder: "Search formulas\u2026 e.g. SUM, LOOKUP, DATE", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [
                                styles.formulaSearchInput,
                                {
                                    backgroundColor: palette.toolbarBtnBg,
                                    borderColor: palette.helpBorder,
                                    color: palette.cellText,
                                },
                            ] }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: chipsScrollRef, horizontal: true, keyboardShouldPersistTaps: "handled", showsHorizontalScrollIndicator: false, scrollEventThrottle: 16, onScroll: (e) => {
                                chipsScrollXRef.current = e.nativeEvent.contentOffset.x;
                            }, contentContainerStyle: styles.formulaCategoryRow, style: { marginBottom: 8 }, ...(react_native_1.Platform.OS === 'web' ? { onWheel: handleChipsWheel } : {}), children: ['All', ...constants_1.FORMULA_CATEGORIES].map((cat) => {
                                const isActiveCat = formulaCategory === cat;
                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => setFormulaCategory(cat), style: [
                                        styles.formulaCategoryChip,
                                        {
                                            backgroundColor: isActiveCat
                                                ? resolvedAccent
                                                : palette.toolbarBtnBg,
                                            borderColor: isActiveCat ? resolvedAccent : palette.helpBorder,
                                        },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                            color: isActiveCat ? '#ffffff' : palette.cellText,
                                            fontSize: 11.5,
                                            fontWeight: '700',
                                        }, children: cat }) }, cat));
                            }) }), (0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { style: styles.formulasHelpList, contentContainerStyle: styles.formulasHelpScroll, keyboardShouldPersistTaps: "handled", showsVerticalScrollIndicator: true, nestedScrollEnabled: true, ...(react_native_1.Platform.OS === 'web'
                                ? { onMouseLeave: () => setHoveredFormulaName(null) }
                                : {}), children: [filteredFormulaCatalog.length === 0 && ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.formulaHelpEmpty, { color: palette.mutedText }], children: `No formulas match "${formulaSearch.trim()}"` })), filteredFormulaCatalog.map((item) => {
                                    const isHovered = hoveredFormulaName === item.name;
                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                            setHoveredFormulaName(null);
                                            handleInsertFunction(item.name);
                                        }, ...(react_native_1.Platform.OS === 'web'
                                            ? {
                                                onMouseEnter: () => setHoveredFormulaName(item.name),
                                                onMouseLeave: () => setHoveredFormulaName((cur) => (cur === item.name ? null : cur)),
                                            }
                                            : {}), style: [
                                            styles.formulaHelpChip,
                                            {
                                                backgroundColor: isHovered
                                                    ? palette.toolbarActiveBg
                                                    : palette.toolbarBtnBg,
                                                borderColor: isHovered ? resolvedAccent : palette.helpBorder,
                                            },
                                            react_native_1.Platform.OS === 'web' &&
                                                {
                                                    outlineStyle: 'none',
                                                    outlineWidth: 0,
                                                    cursor: 'pointer',
                                                },
                                        ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [
                                                    styles.formulaHelpSig,
                                                    { color: isHovered ? palette.toolbarActiveText : resolvedAccent },
                                                ], children: ["=", item.signature] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                    styles.formulaHelpDesc,
                                                    { color: isHovered ? palette.toolbarActiveText : palette.mutedText },
                                                ], children: item.description })] }, item.name));
                                })] })] })), showFormulaBar && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                        styles.formulaBar,
                        isCompact && { paddingHorizontal: 8 },
                        {
                            backgroundColor: palette.formulaBarBg,
                            borderBottomColor: palette.border,
                        },
                    ], children: [(0, jsx_runtime_1.jsx)(NameBoxField, { ref: nameBoxRef, selectionLabel: formatSelectionLabel(selectedCell, selectionEnd), isFocused: isNameBoxFocused, isCompact: isCompact, palette: palette, onFocusChange: setIsNameBoxFocused, onSubmitAddress: handleNameBoxSubmit }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                styles.fxLabel,
                                { color: palette.mutedText },
                                isCompact && { width: 22, fontSize: 13 },
                            ], children: "fx" }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                styles.formulaInputBox,
                                isCompact && { paddingHorizontal: 6 },
                                {
                                    backgroundColor: 'transparent',
                                    borderBottomColor: isFormulaBarFocused ? resolvedAccent : 'transparent',
                                },
                            ], children: (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { ref: formulaInputRef, value: displayedFormulaBarValue, onChangeText: handleFormulaBarChange, blurOnSubmit: react_native_1.Platform.OS === 'web', ...(react_native_1.Platform.OS === 'web'
                                    ? {
                                        onCompositionStart: () => {
                                            isComposingRef.current = true;
                                        },
                                        onCompositionEnd: () => {
                                            isComposingRef.current = false;
                                        },
                                    }
                                    : {}), onFocus: () => {
                                    if (formulaDraftRef.current === null) {
                                        const raw = data[selectedCell] || '';
                                        formulaDraftRef.current = raw;
                                        setFormulaDraft(raw);
                                    }
                                    isFormulaBarFocusedRef.current = true;
                                    setIsFormulaBarFocused(true);
                                }, onKeyPress: (e) => {
                                    const ne = e?.nativeEvent;
                                    if (isComposingRef.current || ne?.isComposing || ne?.keyCode === 229)
                                        return;
                                    const key = ne?.key;
                                    if (key === 'Enter') {
                                        e?.preventDefault?.();
                                        e?.stopPropagation?.();
                                        formulaEnterHandledRef.current = true;
                                        handleFormulaBarSubmit(Boolean(ne?.shiftKey));
                                    }
                                    else if (key === 'Escape') {
                                        e?.preventDefault?.();
                                        e?.stopPropagation?.();
                                        formulaEnterHandledRef.current = true;
                                        formulaPointRef.current = null;
                                        formulaDraftRef.current = null;
                                        setFormulaDraft(null);
                                        editingCellRef.current = null;
                                        setEditingCell(null);
                                        isFormulaBarFocusedRef.current = false;
                                        setIsFormulaBarFocused(false);
                                        focusGridContainer();
                                    }
                                }, onSubmitEditing: () => {
                                    if (formulaEnterHandledRef.current) {
                                        formulaEnterHandledRef.current = false;
                                        return;
                                    }
                                    handleFormulaBarSubmit(false);
                                }, onBlur: () => {
                                    if (formulaEnterHandledRef.current) {
                                        formulaEnterHandledRef.current = false;
                                    }
                                    else if (!formulaPointRef.current) {
                                        if (react_native_1.Platform.OS !== 'web' &&
                                            (suppressBlurExitRef.current ||
                                                activePopoverRef.current !== 'none' ||
                                                toolModalRef.current !== null ||
                                                contextMenuRef.current !== null)) {
                                            commitPendingEdits(true);
                                            return;
                                        }
                                        commitPendingEdits();
                                    }
                                    isFormulaBarFocusedRef.current = false;
                                    setIsFormulaBarFocused(false);
                                }, editable: !readOnly, placeholder: isCompact
                                    ? 'Enter text or =SUM(A1:A5)'
                                    : 'Enter text, numbers, or formulas (e.g. =SUM(A1:A5))', placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, returnKeyType: "next", style: [
                                    styles.formulaInput,
                                    { color: palette.cellText },
                                    isCompact && react_native_1.Platform.OS === 'web' && { fontSize: 16 },
                                    react_native_1.Platform.OS === 'android' &&
                                        { textAlignVertical: 'center', includeFontPadding: false },
                                    react_native_1.Platform.OS === 'web' && { outlineStyle: 'none' },
                                ] }) }), liveFormulaPreview !== null && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                styles.formulaResultPill,
                                { backgroundColor: palette.toolbarActiveBg },
                            ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { numberOfLines: 1, style: [styles.formulaResultText, { color: palette.toolbarActiveText }], children: ["= ", liveFormulaPreview] }) })), react_native_1.Platform.OS !== 'web' && (editingCell !== null || isFormulaBarFocused) && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                pendingEditRestoreRef.current = null;
                                suppressBlurExitRef.current = false;
                                commitPendingEdits();
                                formulaInputRef.current?.blur?.();
                                isFormulaBarFocusedRef.current = false;
                                setIsFormulaBarFocused(false);
                                react_native_1.Keyboard.dismiss();
                            }, accessibilityLabel: "Done editing", style: [
                                styles.formulaDoneBtn,
                                { backgroundColor: resolvedAccent },
                            ], children: (0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: "#ffffff", size: 15 }) })), showToolbar && showToolbarToggle && toolbarHidden && ((0, jsx_runtime_1.jsxs)(ToolButton, { label: "Show toolbar", shortcut: "Ctrl+Shift+H", onPress: handleToggleToolbarHidden, onShowTooltip: handleShowTooltip, style: [
                                styles.formulaRestoreBtn,
                                {
                                    backgroundColor: palette.toolbarBg,
                                    borderColor: palette.toolbarBorder,
                                },
                            ], children: [(0, jsx_runtime_1.jsx)(icons_1.ShowToolbarIcon, { color: palette.toolbarIcon, size: 15 }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.toolbarRestorePillText, { color: palette.toolbarIcon }], children: "Toolbar" })] }))] })), (() => {
                    const validation = activeSheet.dataValidations?.[selectedCell];
                    if (!validation ||
                        (validation.type !== 'list' && validation.type !== 'checkbox') ||
                        readOnly) {
                        return null;
                    }
                    const chipStyle = {
                        backgroundColor: palette.toolbarBtnBg,
                        borderColor: palette.helpBorder,
                    };
                    if (validation.type === 'checkbox') {
                        const isChecked = /^true$/i.test((data[selectedCell] || '').trim());
                        return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                styles.validationBar,
                                { backgroundColor: palette.helpBg, borderBottomColor: palette.helpBorder },
                            ], children: (0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { style: [
                                    styles.formulaCategoryChip,
                                    chipStyle,
                                    { flexDirection: 'row', alignItems: 'center', gap: 6 },
                                ], onPress: () => setCellValueDirect(selectedCell, isChecked ? 'FALSE' : 'TRUE', true), children: [(0, jsx_runtime_1.jsx)(icons_1.CheckboxIcon, { checked: isChecked, color: palette.cellText, size: 15 }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, fontWeight: '700' }, children: isChecked ? 'TRUE' : 'FALSE' })] }) }));
                    }
                    return ((0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { horizontal: true, keyboardShouldPersistTaps: "always", showsHorizontalScrollIndicator: false, style: [
                            styles.validationBar,
                            { backgroundColor: palette.helpBg, borderBottomColor: palette.helpBorder },
                        ], contentContainerStyle: styles.formulaCategoryRow, children: (validation.options || []).map((opt) => ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { style: [styles.formulaCategoryChip, chipStyle], onPress: () => setCellValueDirect(selectedCell, opt, true), children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, fontWeight: '700' }, children: opt }) }, opt))) }));
                })(), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.gridArea, onLayout: (e) => {
                        const { width, height } = e.nativeEvent.layout;
                        const innerW = Math.max(200, width - scaledHeaderWidth);
                        setGridSize((prev) => Math.abs(prev.width - innerW) < 4 && Math.abs(prev.height - height) < 4
                            ? prev
                            : { width: innerW, height });
                    }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [styles.rowHeaderCol, { width: scaledHeaderWidth }], children: [(0, jsx_runtime_1.jsx)(react_native_1.Pressable, { onPress: () => {
                                        commitPendingEdits();
                                        const lastCol = colLetters[colLetters.length - 1] || 'Z';
                                        updateActiveSheet((s) => ({
                                            ...s,
                                            selectedCell: 'A1',
                                            selectionEnd: `${lastCol}${currentRows}`,
                                        }));
                                        focusGridContainer();
                                    }, style: [
                                        styles.cornerHeader,
                                        {
                                            width: scaledHeaderWidth,
                                            height: scaledCellHeight,
                                            backgroundColor: palette.headerBg,
                                            borderColor: palette.gridBorder,
                                        },
                                        react_native_1.Platform.OS === 'web' && { outlineStyle: 'none', outlineWidth: 0 },
                                    ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.cornerLabel, { color: palette.mutedText }], children: "#" }) }), freezeCount > 0 &&
                                    frozenRowNums.map((rowNum) => ((0, jsx_runtime_1.jsx)(RowHeaderCell, { rowNum: rowNum, width: scaledHeaderWidth, height: scaledRowHeights[rowNum - 1] ?? scaledCellHeight, isActive: !isDragOverlayActive &&
                                            selectionBounds !== null &&
                                            rowNum >= selectionBounds.minRow &&
                                            rowNum <= selectionBounds.maxRow, isPrimaryRow: !isDragOverlayActive && selectedParsed?.row === rowNum, isDropRowTarget: dropRowTarget === rowNum, palette: palette, onPressRow: handlePressRowHeader, onRowMouseDown: handleRowMouseDown, onRowMouseEnter: handleRowMouseEnter, onStartRowResize: handleStartRowResize, onResetRowHeight: (r) => setRowHeightsBase([r], null), onOpenRowMenu: handleOpenRowMenu }, `frozen-header-${rowNum}`))), (0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { ref: rowHeaderScrollRef, scrollEnabled: false, keyboardShouldPersistTaps: "always", showsVerticalScrollIndicator: false, contentContainerStyle: styles.gridVerticalPadding, children: [rowHeaderTopSpacer > 0 && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { height: rowHeaderTopSpacer } }), visibleRowIndices.map((rowNum) => ((0, jsx_runtime_1.jsx)(RowHeaderCell, { rowNum: rowNum, width: scaledHeaderWidth, height: scaledRowHeights[rowNum - 1] ?? scaledCellHeight, isActive: !isDragOverlayActive &&
                                                selectionBounds !== null &&
                                                rowNum >= selectionBounds.minRow &&
                                                rowNum <= selectionBounds.maxRow, isPrimaryRow: !isDragOverlayActive && selectedParsed?.row === rowNum, isDropRowTarget: dropRowTarget === rowNum, palette: palette, onPressRow: handlePressRowHeader, onRowMouseDown: handleRowMouseDown, onRowMouseEnter: handleRowMouseEnter, onStartRowResize: handleStartRowResize, onResetRowHeight: (r) => setRowHeightsBase([r], null), onOpenRowMenu: handleOpenRowMenu }, rowNum))), rowHeaderBottomSpacer > 0 && (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { height: rowHeaderBottomSpacer } })] })] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { ref: gridRightPaneRef, collapsable: false, style: [
                                styles.horizontalScroll,
                                react_native_1.Platform.OS === 'web' && isTouchSelecting && { touchAction: 'none', userSelect: 'none' },
                            ], onTouchMove: handleGridTouchMove, onTouchEnd: handleGridTouchEnd, onTouchCancel: handleGridTouchEnd, children: [(0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: horizontalScrollRef, horizontal: true, keyboardShouldPersistTaps: "always", scrollEnabled: !isTouchSelecting, showsHorizontalScrollIndicator: true, bounces: false, scrollEventThrottle: 16, onScroll: (e) => {
                                        const x = e.nativeEvent.contentOffset.x;
                                        scrollXRef.current = x;
                                        dragOverlayRef.current?.syncScroll(x, scrollYRef.current);
                                        const nextWin = computeVisibleOffsetWindow(colOffsets, x, gridSize.width, currentCols, OVERSCAN_COLS);
                                        if (nextWin.start !== colWindow.start || nextWin.end !== colWindow.end) {
                                            setColWindow(nextWin);
                                        }
                                    }, style: styles.horizontalScroll, children: (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: totalColsWidth, height: gridSize.height }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.row, children: [headerLeftSpacer > 0 && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: headerLeftSpacer, height: scaledCellHeight } })), slicedHeaderCols.map((col, offsetIdx) => {
                                                        const colIdx = colWindow.start + offsetIdx;
                                                        return ((0, jsx_runtime_1.jsx)(ColHeaderCell, { col: col, colIndex: colIdx, width: scaledColWidths[colIdx] ?? scaledCellWidth, height: scaledCellHeight, isActive: !isDragOverlayActive &&
                                                                selectionBounds !== null &&
                                                                colIdx >= selectionBounds.minCol &&
                                                                colIdx <= selectionBounds.maxCol, isPrimaryCol: !isDragOverlayActive && selectedParsed?.colIndex === colIdx, isDropColTarget: dropColTarget === colIdx, palette: palette, onPressCol: handlePressColHeader, onColMouseDown: handleColMouseDown, onColMouseEnter: handleColMouseEnter, onStartColResize: handleStartColResize, onAutoFitCol: (cIdx) => handleAutoFitCols([cIdx]), onOpenColMenu: handleOpenColMenu }, col));
                                                    })] }), freezeCount > 0 &&
                                                frozenRowNums.map((rn) => ((0, jsx_runtime_1.jsx)(react_native_1.View, { children: renderGridRow({ item: rn }) }, `frozen-row-${rn}`))), (0, jsx_runtime_1.jsx)(react_native_1.FlatList, { ref: flatListRef, scrollEnabled: !isTouchSelecting, data: displayedRowNums, keyExtractor: (item) => String(item), renderItem: renderGridRow, getItemLayout: getRowLayout, initialNumToRender: 24, maxToRenderPerBatch: 12, updateCellsBatchingPeriod: 16, windowSize: 5, keyboardShouldPersistTaps: "always", removeClippedSubviews: false, showsVerticalScrollIndicator: true, bounces: false, contentContainerStyle: styles.gridVerticalPadding, onScroll: (e) => {
                                                    const y = e.nativeEvent.contentOffset.y;
                                                    scrollYRef.current = y;
                                                    dragOverlayRef.current?.syncScroll(scrollXRef.current, y);
                                                    rowHeaderScrollRef.current?.scrollTo({
                                                        y,
                                                        animated: false,
                                                    });
                                                    const firstVisible = findOffsetIndex(displayedOffsets, y);
                                                    const lastVisible = findOffsetIndex(displayedOffsets, y + Math.max(40, gridSize.height));
                                                    if (firstVisible < rowWindow.start + 4 || lastVisible > rowWindow.end - 4) {
                                                        const nextWin = computeVisibleOffsetWindow(displayedOffsets, y, gridSize.height, displayedRowNums.length, OVERSCAN_ROWS);
                                                        if (nextWin.start !== rowWindow.start || nextWin.end !== rowWindow.end) {
                                                            setRowWindow(nextWin);
                                                        }
                                                    }
                                                }, scrollEventThrottle: 16, onScrollToIndexFailed: () => { } })] }) }), dropColTarget !== null &&
                                    moveDragRef.current?.kind === 'col' &&
                                    (() => {
                                        const drag = moveDragRef.current;
                                        const edgeColIdx = dropColTarget > drag.startCol
                                            ? Math.min(currentCols, dropColTarget + drag.count)
                                            : dropColTarget;
                                        const leftPos = (colOffsets[edgeColIdx] ?? 0) - scrollXRef.current;
                                        return ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                                                position: 'absolute',
                                                top: 0,
                                                bottom: 0,
                                                left: Math.max(0, leftPos - 1.5),
                                                width: 3.5,
                                                backgroundColor: palette.selectionBorder,
                                                zIndex: 60,
                                            } }));
                                    })(), resizeGuide && resizeGuide.kind === 'col' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                                        position: 'absolute',
                                        top: 0,
                                        bottom: 0,
                                        left: Math.max(0, resizeGuide.pos - 1),
                                        width: 2,
                                        backgroundColor: palette.selectionBorder,
                                        zIndex: 65,
                                    }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                            position: 'absolute',
                                            top: 6,
                                            left: 6,
                                            backgroundColor: '#18181b',
                                            paddingHorizontal: 7,
                                            paddingVertical: 3,
                                            borderRadius: 5,
                                            borderWidth: 1,
                                            borderColor: '#3f3f46',
                                        }, children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: { color: '#fafafa', fontSize: 11, fontWeight: '700' }, children: [resizeGuide.sizePx, " px"] }) }) }))] }), dropRowTarget !== null &&
                            moveDragRef.current?.kind === 'row' &&
                            (() => {
                                const drag = moveDragRef.current;
                                const edgeRowIdx = dropRowTarget > drag.startRow
                                    ? Math.min(currentRows, dropRowTarget - 1 + drag.count)
                                    : dropRowTarget - 1;
                                const topPos = (rowOffsets[edgeRowIdx] ?? 0) - scrollYRef.current + scaledCellHeight;
                                return ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                                        position: 'absolute',
                                        left: 0,
                                        right: 0,
                                        top: Math.max(scaledCellHeight, topPos - 1.5),
                                        height: 3.5,
                                        backgroundColor: palette.selectionBorder,
                                        zIndex: 60,
                                    } }));
                            })(), resizeGuide && resizeGuide.kind === 'row' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: {
                                position: 'absolute',
                                left: 0,
                                right: 0,
                                top: Math.max(scaledCellHeight, resizeGuide.pos - 1),
                                height: 2,
                                backgroundColor: palette.selectionBorder,
                                zIndex: 65,
                            }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                    position: 'absolute',
                                    left: scaledHeaderWidth + 8,
                                    top: 4,
                                    backgroundColor: '#18181b',
                                    paddingHorizontal: 7,
                                    paddingVertical: 3,
                                    borderRadius: 5,
                                    borderWidth: 1,
                                    borderColor: '#3f3f46',
                                }, children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: { color: '#fafafa', fontSize: 11, fontWeight: '700' }, children: [resizeGuide.sizePx, " px"] }) }) })), (0, jsx_runtime_1.jsx)(DragSelectionOverlay, { ref: dragOverlayRef, colOffsets: colOffsets, rowOffsets: rowOffsets, displayedRowNums: displayedRowNums, displayedOffsets: displayedOffsets, freezeCount: freezeCount, frozenTotalHeight: frozenTotalHeight, headerWidth: scaledHeaderWidth, colHeaderHeight: scaledCellHeight, gridWidth: gridSize.width, gridHeight: gridSize.height, palette: palette, accentColor: resolvedAccent }), isTouchSelecting && !isDragOverlayActive && ((0, jsx_runtime_1.jsx)(react_native_1.View, { pointerEvents: "none", style: [
                                styles.touchSelectingPill,
                                { backgroundColor: palette.toolbarActiveBg, borderColor: resolvedAccent },
                            ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [styles.touchSelectingPillText, { color: palette.toolbarActiveText }], children: ["Selecting ", formatSelectionLabel(selectedCell, selectionEnd)] }) }))] }), showSheetTabs && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                        isCompact ? styles.sheetBarCompactWrap : styles.sheetBar,
                        !isCompact && effectiveBottomInset > 0 && {
                            height: 46 + effectiveBottomInset,
                            paddingBottom: effectiveBottomInset,
                        },
                        {
                            backgroundColor: palette.sheetBarBg,
                            borderTopColor: palette.border,
                        },
                    ], children: isCompact ? ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                    styles.sheetCompactTopRow,
                                    { borderBottomColor: palette.border },
                                ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetCompactStatsRow, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.adderLabel, { color: palette.mutedText }], children: readOnly ? `Read-only · ${currentRows}×${currentCols}` : `${currentRows}×${currentCols}` }), rangeStats && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                    styles.rangeStatsPill,
                                                    { backgroundColor: palette.toolbarActiveBg },
                                                ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { numberOfLines: 1, style: [styles.rangeStatsText, { color: palette.toolbarActiveText }], children: ["Sum: ", rangeStats.sum, " \u00B7 Avg: ", rangeStats.avg] }) }))] }), !readOnly && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.rowColAdder, children: [(0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: rowsToAddText, onChangeText: (t) => setRowsToAddText(t.replace(/[^0-9]/g, '')), keyboardType: "number-pad", style: [
                                                    styles.adderInput,
                                                    {
                                                        color: palette.cellText,
                                                        backgroundColor: palette.inputBg,
                                                        borderColor: palette.toolbarDivider,
                                                    },
                                                ] }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddRows(parseInt(rowsToAddText, 10) || 10), style: [
                                                    styles.adderBtnCompact,
                                                    {
                                                        backgroundColor: palette.toolbarBtnBg,
                                                        borderColor: palette.toolbarBorder,
                                                    },
                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.adderBtnText, { color: palette.cellText }], children: "+ Rows" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddColumns(1), style: [
                                                    styles.adderBtnCompact,
                                                    {
                                                        backgroundColor: palette.toolbarBtnBg,
                                                        borderColor: palette.toolbarBorder,
                                                    },
                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.adderBtnText, { color: palette.cellText }], children: "+ Col" }) })] }))] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                    styles.sheetCompactTabRow,
                                    {
                                        paddingBottom: Math.max(react_native_1.Platform.OS === 'web' ? 10 : 12, effectiveBottomInset + (react_native_1.Platform.OS === 'android' && effectiveBottomInset > 0 ? 6 : 0)),
                                    },
                                ], children: [!readOnly && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddSheet(), style: [
                                            styles.sheetIconBtnCompact,
                                            {
                                                backgroundColor: palette.toolbarBtnBg,
                                                borderColor: palette.toolbarBorder,
                                            },
                                        ], accessibilityLabel: "Add sheet", children: (0, jsx_runtime_1.jsx)(icons_1.PlusIcon, { color: palette.sheetTabActiveText, size: 16 }) })), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                            setPopoverAnchor(null);
                                            setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList');
                                        }, style: [
                                            styles.sheetIconBtnCompact,
                                            {
                                                backgroundColor: palette.toolbarBtnBg,
                                                borderColor: palette.toolbarBorder,
                                            },
                                        ], accessibilityLabel: "All sheets", children: (0, jsx_runtime_1.jsx)(icons_1.ListIcon, { color: palette.sheetTabActiveText, size: 16 }) }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { horizontal: true, keyboardShouldPersistTaps: "handled", showsHorizontalScrollIndicator: false, contentContainerStyle: styles.sheetTabsScroll, children: sheets.map((sheet) => {
                                            const isActive = sheet.id === activeSheet.id;
                                            const tabDotColor = sheet.tabColor || (isActive ? palette.emeraldAccent : palette.mutedText);
                                            return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                                    if (isActive) {
                                                        setMenuSheetId(sheet.id);
                                                        setPopoverAnchor(null);
                                                        setShowSheetColorPicker(false);
                                                        setActivePopover(activePopover === 'sheetMenu' ? 'none' : 'sheetMenu');
                                                        return;
                                                    }
                                                    handleSwitchSheet(sheet.id);
                                                }, onLongPress: () => {
                                                    sheetLongPressAtRef.current = Date.now();
                                                    setMenuSheetId(sheet.id);
                                                    setPopoverAnchor(null);
                                                    setShowSheetColorPicker(false);
                                                    setActivePopover('sheetMenu');
                                                }, activeOpacity: 0.75, style: [
                                                    styles.sheetTabCompact,
                                                    {
                                                        backgroundColor: isActive
                                                            ? palette.sheetTabActiveBg
                                                            : palette.sheetTabInactiveBg,
                                                        borderColor: isActive ? palette.border : 'transparent',
                                                    },
                                                    sheet.tabColor && {
                                                        borderBottomColor: sheet.tabColor,
                                                        borderBottomWidth: 3,
                                                    },
                                                ], ...(react_native_1.Platform.OS === 'web'
                                                    ? {
                                                        onMouseDown: (e) => {
                                                            if (e?.button === 2) {
                                                                e?.preventDefault?.();
                                                                const rect = e?.currentTarget?.getBoundingClientRect?.();
                                                                setPopoverAnchor(rect
                                                                    ? { x: rect.left, y: rect.top - 4, placement: 'above' }
                                                                    : { x: e?.clientX ?? 120, y: e?.clientY ?? 640, placement: 'above' });
                                                                setMenuSheetId(sheet.id);
                                                                setShowSheetColorPicker(false);
                                                                setActivePopover('sheetMenu');
                                                            }
                                                        },
                                                    }
                                                    : {}), children: [(0, jsx_runtime_1.jsx)(icons_1.TableIcon, { color: tabDotColor, size: 13 }), collaboratorsBySheet[sheet.id] &&
                                                        collaboratorsBySheet[sheet.id].length > 0 && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                                            width: 7,
                                                            height: 7,
                                                            borderRadius: 4,
                                                            backgroundColor: collaboratorsBySheet[sheet.id][0].user.color || '#ec4899',
                                                            marginRight: 4,
                                                        } })), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                            styles.sheetTabText,
                                                            {
                                                                color: isActive ? palette.sheetTabActiveText : palette.sheetTabText,
                                                                fontWeight: isActive ? '700' : '500',
                                                            },
                                                        ], children: sheet.name }), isActive && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                            setMenuSheetId(sheet.id);
                                                            setPopoverAnchor(null);
                                                            setShowSheetColorPicker(false);
                                                            setActivePopover(activePopover === 'sheetMenu' ? 'none' : 'sheetMenu');
                                                        }, hitSlop: { top: 10, bottom: 10, left: 10, right: 10 }, children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.sheetTabActiveText, size: 11 }) }))] }, sheet.id));
                                        }) })] })] })) : ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetBarLeft, children: [!readOnly && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddSheet(), style: [
                                            styles.sheetIconBtn,
                                            {
                                                backgroundColor: palette.toolbarBtnBg,
                                                borderColor: palette.toolbarBorder,
                                            },
                                        ], accessibilityLabel: "Add sheet", children: (0, jsx_runtime_1.jsx)(icons_1.PlusIcon, { color: palette.sheetTabActiveText, size: 16 }) })), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: (e) => {
                                            capturePopoverAnchor(e, 'above');
                                            setActivePopover(activePopover === 'sheetList' ? 'none' : 'sheetList');
                                        }, style: [
                                            styles.sheetIconBtn,
                                            {
                                                backgroundColor: palette.toolbarBtnBg,
                                                borderColor: palette.toolbarBorder,
                                            },
                                        ], accessibilityLabel: "All sheets", children: (0, jsx_runtime_1.jsx)(icons_1.ListIcon, { color: palette.sheetTabActiveText, size: 16 }) }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { horizontal: true, keyboardShouldPersistTaps: "handled", showsHorizontalScrollIndicator: false, contentContainerStyle: styles.sheetTabsScroll, children: sheets.map((sheet) => {
                                            const isActive = sheet.id === activeSheet.id;
                                            const tabDotColor = sheet.tabColor || (isActive ? palette.emeraldAccent : palette.mutedText);
                                            const openSheetMenuFromEvent = (e) => {
                                                const rect = e?.currentTarget?.getBoundingClientRect?.();
                                                setPopoverAnchor(rect
                                                    ? { x: rect.left, y: rect.top - 4, placement: 'above' }
                                                    : { x: e?.clientX ?? 120, y: e?.clientY ?? 640, placement: 'above' });
                                                setMenuSheetId(sheet.id);
                                                setShowSheetColorPicker(false);
                                                setActivePopover('sheetMenu');
                                            };
                                            // NOTE: TouchableOpacity drops onContextMenu on web (its press
                                            // responder overrides it), so right-click is handled via onMouseDown.
                                            const webTabProps = react_native_1.Platform.OS === 'web'
                                                ? {
                                                    onContextMenu: (e) => {
                                                        e?.preventDefault?.();
                                                        e?.stopPropagation?.();
                                                        openSheetMenuFromEvent(e);
                                                    },
                                                    onMouseDown: (e) => {
                                                        if (e?.button === 2) {
                                                            e?.preventDefault?.();
                                                            openSheetMenuFromEvent(e);
                                                        }
                                                    },
                                                }
                                                : {};
                                            return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => handleSwitchSheet(sheet.id), onLongPress: () => {
                                                    sheetLongPressAtRef.current = Date.now();
                                                    setMenuSheetId(sheet.id);
                                                    setPopoverAnchor(null);
                                                    setShowSheetColorPicker(false);
                                                    setActivePopover('sheetMenu');
                                                }, activeOpacity: 0.75, style: [
                                                    styles.sheetTab,
                                                    {
                                                        backgroundColor: isActive
                                                            ? palette.sheetTabActiveBg
                                                            : palette.sheetTabInactiveBg,
                                                        borderColor: isActive ? palette.border : 'transparent',
                                                    },
                                                    sheet.tabColor && {
                                                        borderBottomColor: sheet.tabColor,
                                                        borderBottomWidth: 3,
                                                    },
                                                ], ...webTabProps, children: [(0, jsx_runtime_1.jsx)(icons_1.TableIcon, { color: tabDotColor, size: 13 }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                            styles.sheetTabText,
                                                            {
                                                                color: isActive ? palette.sheetTabActiveText : palette.sheetTabText,
                                                                fontWeight: isActive ? '700' : '500',
                                                            },
                                                        ], children: sheet.name }), isActive && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: (e) => {
                                                            e?.stopPropagation?.();
                                                            capturePopoverAnchor(e, 'above', -70);
                                                            setMenuSheetId(sheet.id);
                                                            setShowSheetColorPicker(false);
                                                            setActivePopover(activePopover === 'sheetMenu' ? 'none' : 'sheetMenu');
                                                        }, hitSlop: { top: 8, bottom: 8, left: 6, right: 6 }, children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.sheetTabActiveText, size: 11 }) }))] }, sheet.id));
                                        }) })] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetBarRight, children: [rangeStats && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                            styles.rangeStatsPill,
                                            { backgroundColor: palette.toolbarActiveBg },
                                        ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [styles.rangeStatsText, { color: palette.toolbarActiveText }], children: ["Sum: ", rangeStats.sum, " \u00B7 Avg: ", rangeStats.avg] }) })), !readOnly ? ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.rowColAdder, children: [(0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [styles.adderLabel, { color: palette.mutedText }], children: [currentRows, "\u00D7", currentCols] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: rowsToAddText, onChangeText: (t) => setRowsToAddText(t.replace(/[^0-9]/g, '')), keyboardType: "number-pad", style: [
                                                    styles.adderInput,
                                                    {
                                                        color: palette.cellText,
                                                        backgroundColor: palette.inputBg,
                                                        borderColor: palette.toolbarDivider,
                                                    },
                                                    react_native_1.Platform.OS === 'web' && { outlineStyle: 'none' },
                                                ] }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddRows(parseInt(rowsToAddText, 10) || 10), style: [
                                                    styles.adderBtn,
                                                    {
                                                        backgroundColor: palette.toolbarBtnBg,
                                                        borderColor: palette.toolbarBorder,
                                                    },
                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.adderBtnText, { color: palette.cellText }], children: "+ Rows" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleAddColumns(1), style: [
                                                    styles.adderBtn,
                                                    {
                                                        backgroundColor: palette.toolbarBtnBg,
                                                        borderColor: palette.toolbarBorder,
                                                    },
                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.adderBtnText, { color: palette.cellText }], children: "+ Col" }) })] })) : ((0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [styles.adderLabel, { color: palette.mutedText }], children: ["Read-only \u00B7 ", currentRows, "\u00D7", currentCols] }))] })] })) })), activePopover !== 'none' &&
                    !activePopover.startsWith('tool') &&
                    (() => {
                        const closePopover = () => {
                            // Ignore the compatibility click that follows a tab long-press
                            // release on mobile web (it lands on this backdrop and would dismiss instantly).
                            if (react_native_1.Platform.OS === 'web' &&
                                (Date.now() - sheetLongPressAtRef.current < 800 ||
                                    (menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800)))
                                return;
                            setShowSheetColorPicker(false);
                            setImportOpenMenu('none');
                            setStagedImportFile(null);
                            setActivePopover('none');
                            restoreEditFocusIfPending();
                            focusGridContainer();
                        };
                        const isBottomDocked = activePopover === 'sheetMenu' || activePopover === 'sheetList';
                        const isWebAnchored = react_native_1.Platform.OS === 'web' &&
                            popoverAnchor !== null &&
                            activePopover !== 'csvModal' &&
                            activePopover !== 'importModal' &&
                            activePopover !== 'colStats' &&
                            activePopover !== 'resizeModal';
                        const winW = react_native_1.Platform.OS === 'web' ? globalThis.window?.innerWidth || 1000 : windowWidth;
                        const winH = react_native_1.Platform.OS === 'web' ? globalThis.window?.innerHeight || 720 : windowHeight;
                        const isGroupMenu = activePopover === 'formatMenu' ||
                            activePopover === 'insertMenu' ||
                            activePopover === 'dataMenu' ||
                            activePopover === 'utilsMenu';
                        const estCardW = activePopover === 'borders'
                            ? 304
                            : activePopover === 'textColor' || activePopover === 'fillColor'
                                ? 284
                                : activePopover === 'exportMenu'
                                    ? 258
                                    : isGroupMenu
                                        ? 282
                                        : activePopover === 'sheetList'
                                            ? 236
                                            : activePopover === 'sheetMenu'
                                                ? 216
                                                : 184;
                        const estCardH = activePopover === 'borders' || activePopover === 'textColor' || activePopover === 'fillColor'
                            ? 300
                            : activePopover === 'exportMenu'
                                ? 360
                                : isGroupMenu
                                    ? 340
                                    : 260;
                        const webFixedCardStyle = isWebAnchored && popoverAnchor
                            ? popoverAnchor.placement === 'above'
                                ? {
                                    position: 'fixed',
                                    left: Math.max(8, Math.min(winW - estCardW - 8, popoverAnchor.x)),
                                    bottom: Math.max(48, winH - popoverAnchor.y),
                                }
                                : {
                                    position: 'fixed',
                                    left: Math.max(8, Math.min(winW - estCardW - 8, popoverAnchor.x)),
                                    top: Math.max(8, Math.min(winH - estCardH - 12, popoverAnchor.y)),
                                }
                            : null;
                        return ((0, jsx_runtime_1.jsx)(react_native_1.Modal, { transparent: true, animationType: "fade", visible: true, onRequestClose: closePopover, children: (0, jsx_runtime_1.jsx)(react_native_1.KeyboardAvoidingView, { behavior: react_native_1.Platform.OS === 'ios' ? 'padding' : undefined, style: { flex: 1 }, children: (0, jsx_runtime_1.jsx)(react_native_1.Pressable, { style: [
                                        isWebAnchored ? styles.contextBackdrop : styles.modalBackdrop,
                                        !isWebAnchored &&
                                            isBottomDocked && {
                                            justifyContent: 'flex-end',
                                            paddingBottom: (isCompact ? 104 : 68) + effectiveBottomInset,
                                        },
                                    ], onPress: closePopover, children: activePopover === 'sheetMenu' && menuSheetId ? ((() => {
                                        const targetSheet = sheets.find((s) => s.id === menuSheetId);
                                        const targetIdx = sheets.findIndex((s) => s.id === menuSheetId);
                                        const canDelete = sheets.length > 1;
                                        const canMoveLeft = targetIdx > 0;
                                        const canMoveRight = targetIdx !== -1 && targetIdx < sheets.length - 1;
                                        const actions = [];
                                        let navIdx = 0;
                                        const nextNavIdx = (action) => {
                                            if (!action)
                                                return -1;
                                            const idx = navIdx++;
                                            actions.push(action);
                                            return idx;
                                        };
                                        const deleteIdx = nextNavIdx(canDelete
                                            ? () => {
                                                handleDeleteSheet(menuSheetId);
                                                focusGridContainer();
                                            }
                                            : undefined);
                                        const dupIdx = nextNavIdx(() => {
                                            handleDuplicateSheet(menuSheetId);
                                            focusGridContainer();
                                        });
                                        const renameIdx = nextNavIdx(() => {
                                            setActivePopover('none');
                                            if (targetSheet) {
                                                setRenameText(targetSheet.name);
                                                setRenamingSheetId(targetSheet.id);
                                            }
                                        });
                                        const clearIdx = nextNavIdx(() => {
                                            setActivePopover('none');
                                            setSheets((prev) => prev.map((s) => s.id === menuSheetId ? { ...s, data: {}, formats: {} } : s));
                                            focusGridContainer();
                                        });
                                        const colorToggleIdx = nextNavIdx(() => setShowSheetColorPicker((v) => !v));
                                        const swatchStartIdx = showSheetColorPicker ? navIdx : -1;
                                        if (showSheetColorPicker) {
                                            for (const hex of SHEET_TAB_COLORS) {
                                                nextNavIdx(() => {
                                                    handleSetSheetColor(menuSheetId, hex);
                                                    focusGridContainer();
                                                });
                                            }
                                        }
                                        const colorResetIdx = showSheetColorPicker
                                            ? nextNavIdx(() => {
                                                handleSetSheetColor(menuSheetId, undefined);
                                                focusGridContainer();
                                            })
                                            : -1;
                                        const moveRightIdx = nextNavIdx(canMoveRight
                                            ? () => {
                                                handleMoveSheet(menuSheetId, 1);
                                                focusGridContainer();
                                            }
                                            : undefined);
                                        const moveLeftIdx = nextNavIdx(canMoveLeft
                                            ? () => {
                                                handleMoveSheet(menuSheetId, -1);
                                                focusGridContainer();
                                            }
                                            : undefined);
                                        menuControllerRef.current = { cols: 1, actions, close: closePopover };
                                        return ((0, jsx_runtime_1.jsx)(react_native_1.Pressable, { onPress: (e) => e.stopPropagation(), style: [
                                                styles.sheetMenuCard,
                                                {
                                                    backgroundColor: palette.popoverBg,
                                                    borderColor: palette.border,
                                                },
                                                webFixedCardStyle,
                                                react_native_1.Platform.OS === 'web' &&
                                                    { outlineStyle: 'none', outlineWidth: 0 },
                                            ], children: (0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: Math.min(340, winH - 96) }, onLayout: (e) => {
                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                }, onScroll: (e) => {
                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { disabled: !canDelete, onPress: () => canDelete && handleDeleteSheet(menuSheetId), onLayout: (e) => {
                                                            if (deleteIdx >= 0) {
                                                                menuItemPosRef.current[deleteIdx] = {
                                                                    y: e.nativeEvent.layout.y,
                                                                    h: e.nativeEvent.layout.height,
                                                                };
                                                            }
                                                        }, ...(react_native_1.Platform.OS === 'web' && canDelete
                                                            ? { onMouseEnter: () => setMenuFocusIdx(deleteIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            !canDelete && styles.toolDisabled,
                                                            deleteIdx >= 0 &&
                                                                menuFocusIdx === deleteIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                styles.sheetMenuText,
                                                                { color: canDelete ? '#ef4444' : palette.mutedText },
                                                            ], children: "Delete" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleDuplicateSheet(menuSheetId), onLayout: (e) => {
                                                            menuItemPosRef.current[dupIdx] = {
                                                                y: e.nativeEvent.layout.y,
                                                                h: e.nativeEvent.layout.height,
                                                            };
                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                            ? { onMouseEnter: () => setMenuFocusIdx(dupIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            menuFocusIdx === dupIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.sheetMenuText, { color: palette.cellText }], children: "Duplicate" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                            setActivePopover('none');
                                                            if (targetSheet) {
                                                                setRenameText(targetSheet.name);
                                                                setRenamingSheetId(targetSheet.id);
                                                            }
                                                        }, onLayout: (e) => {
                                                            menuItemPosRef.current[renameIdx] = {
                                                                y: e.nativeEvent.layout.y,
                                                                h: e.nativeEvent.layout.height,
                                                            };
                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                            ? { onMouseEnter: () => setMenuFocusIdx(renameIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            menuFocusIdx === renameIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.sheetMenuText, { color: palette.cellText }], children: "Rename" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { disabled: readOnly, onPress: () => {
                                                            setActivePopover('none');
                                                            if (!readOnly && menuSheetId) {
                                                                handleClearSheetById(menuSheetId);
                                                            }
                                                        }, onLayout: (e) => {
                                                            menuItemPosRef.current[clearIdx] = {
                                                                y: e.nativeEvent.layout.y,
                                                                h: e.nativeEvent.layout.height,
                                                            };
                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                            ? { onMouseEnter: () => setMenuFocusIdx(clearIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            menuFocusIdx === clearIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.sheetMenuText, { color: palette.cellText }], children: "Clear sheet" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => setShowSheetColorPicker((v) => !v), onLayout: (e) => {
                                                            menuItemPosRef.current[colorToggleIdx] = {
                                                                y: e.nativeEvent.layout.y,
                                                                h: e.nativeEvent.layout.height,
                                                            };
                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                            ? { onMouseEnter: () => setMenuFocusIdx(colorToggleIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            menuFocusIdx === colorToggleIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetMenuRowSpread, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetMenuColorLabel, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.sheetMenuText, { color: palette.cellText }], children: "Change color" }), targetSheet?.tabColor ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                                styles.sheetColorPreviewDot,
                                                                                { backgroundColor: targetSheet.tabColor },
                                                                            ] })) : null] }), showSheetColorPicker ? ((0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.mutedText, size: 12 })) : ((0, jsx_runtime_1.jsx)(icons_1.ChevronRightIcon, { color: palette.mutedText, size: 12 }))] }) }), showSheetColorPicker && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { onLayout: (e) => {
                                                            menuSubGridYRef.current = e.nativeEvent.layout.y;
                                                        }, style: [
                                                            styles.sheetColorSubGrid,
                                                            {
                                                                borderTopColor: palette.border,
                                                                borderBottomColor: palette.border,
                                                            },
                                                        ], children: [SHEET_TAB_COLORS.map((hex, sIdx) => {
                                                                const idx = swatchStartIdx + sIdx;
                                                                const isFocused = menuFocusIdx === idx;
                                                                const isSelected = targetSheet?.tabColor === hex;
                                                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleSetSheetColor(menuSheetId, hex), onLayout: (e) => {
                                                                        menuItemPosRef.current[idx] = {
                                                                            y: menuSubGridYRef.current + e.nativeEvent.layout.y,
                                                                            h: e.nativeEvent.layout.height,
                                                                        };
                                                                    }, ...(react_native_1.Platform.OS === 'web'
                                                                        ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                        : {}), style: [
                                                                        styles.colorSwatch,
                                                                        {
                                                                            backgroundColor: hex,
                                                                            borderColor: isFocused
                                                                                ? resolvedAccent
                                                                                : isSelected
                                                                                    ? palette.cellText
                                                                                    : palette.border,
                                                                            borderWidth: isFocused || isSelected ? 2 : 0.5,
                                                                        },
                                                                    ] }, hex));
                                                            }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleSetSheetColor(menuSheetId, undefined), ...(react_native_1.Platform.OS === 'web'
                                                                    ? {
                                                                        onMouseEnter: () => setMenuFocusIdx(colorResetIdx),
                                                                    }
                                                                    : {}), style: [
                                                                    styles.sheetColorResetBtn,
                                                                    {
                                                                        borderColor: menuFocusIdx === colorResetIdx
                                                                            ? resolvedAccent
                                                                            : palette.border,
                                                                        backgroundColor: menuFocusIdx === colorResetIdx
                                                                            ? palette.toolbarActiveBg
                                                                            : palette.toolbarBtnBg,
                                                                    },
                                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                        color: menuFocusIdx === colorResetIdx
                                                                            ? palette.toolbarActiveText
                                                                            : palette.mutedText,
                                                                        fontSize: 11,
                                                                        fontWeight: '600',
                                                                    }, children: "Reset" }) })] })), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.contextDivider, { backgroundColor: palette.border }] }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { disabled: !canMoveRight, onPress: () => canMoveRight && handleMoveSheet(menuSheetId, 1), onLayout: (e) => {
                                                            if (moveRightIdx >= 0) {
                                                                menuItemPosRef.current[moveRightIdx] = {
                                                                    y: e.nativeEvent.layout.y,
                                                                    h: e.nativeEvent.layout.height,
                                                                };
                                                            }
                                                        }, ...(react_native_1.Platform.OS === 'web' && canMoveRight
                                                            ? { onMouseEnter: () => setMenuFocusIdx(moveRightIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            !canMoveRight && styles.toolDisabled,
                                                            moveRightIdx >= 0 &&
                                                                menuFocusIdx === moveRightIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                styles.sheetMenuText,
                                                                { color: canMoveRight ? palette.cellText : palette.mutedText },
                                                            ], children: "Move right" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { disabled: !canMoveLeft, onPress: () => canMoveLeft && handleMoveSheet(menuSheetId, -1), onLayout: (e) => {
                                                            if (moveLeftIdx >= 0) {
                                                                menuItemPosRef.current[moveLeftIdx] = {
                                                                    y: e.nativeEvent.layout.y,
                                                                    h: e.nativeEvent.layout.height,
                                                                };
                                                            }
                                                        }, ...(react_native_1.Platform.OS === 'web' && canMoveLeft
                                                            ? { onMouseEnter: () => setMenuFocusIdx(moveLeftIdx) }
                                                            : {}), style: [
                                                            styles.sheetMenuItem,
                                                            !canMoveLeft && styles.toolDisabled,
                                                            moveLeftIdx >= 0 &&
                                                                menuFocusIdx === moveLeftIdx && {
                                                                backgroundColor: palette.toolbarActiveBg,
                                                            },
                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                styles.sheetMenuText,
                                                                { color: canMoveLeft ? palette.cellText : palette.mutedText },
                                                            ], children: "Move left" }) })] }) }));
                                    })()) : ((0, jsx_runtime_1.jsxs)(react_native_1.Pressable, { style: [
                                            styles.popoverCard,
                                            {
                                                backgroundColor: palette.popoverBg,
                                                borderColor: palette.border,
                                            },
                                            activePopover === 'importModal' && styles.importDialogCard,
                                            webFixedCardStyle,
                                            react_native_1.Platform.OS === 'web' &&
                                                { outlineStyle: 'none', outlineWidth: 0 },
                                        ], onPress: (e) => {
                                            e.stopPropagation();
                                            if (activePopover === 'importModal' && importOpenMenu !== 'none') {
                                                setImportOpenMenu('none');
                                            }
                                        }, children: [activePopover === 'zoom' &&
                                                (() => {
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: constants_1.ZOOM_LEVELS.map((lvl) => () => {
                                                            setZoom(lvl);
                                                            setActivePopover('none');
                                                            focusGridContainer();
                                                        }),
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: 156 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: "Zoom Level" }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: 240 }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: constants_1.ZOOM_LEVELS.map((lvl, idx) => {
                                                                    const isActive = zoom === lvl;
                                                                    const isFocused = menuFocusIdx === idx;
                                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                            setZoom(lvl);
                                                                            setActivePopover('none');
                                                                            focusGridContainer();
                                                                        }, onLayout: (e) => {
                                                                            menuItemPosRef.current[idx] = {
                                                                                y: e.nativeEvent.layout.y,
                                                                                h: e.nativeEvent.layout.height,
                                                                            };
                                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                                            ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                            : {}), style: [
                                                                            styles.popoverRow,
                                                                            (isFocused || isActive) && {
                                                                                backgroundColor: isFocused
                                                                                    ? palette.toolbarActiveBg
                                                                                    : palette.toolbarBg,
                                                                            },
                                                                        ], children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 16, alignItems: 'center' }, children: isActive ? ((0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: isFocused
                                                                                        ? palette.toolbarActiveText
                                                                                        : resolvedAccent, size: 13 })) : null }), (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [
                                                                                    styles.popoverRowText,
                                                                                    {
                                                                                        color: isFocused
                                                                                            ? palette.toolbarActiveText
                                                                                            : isActive
                                                                                                ? resolvedAccent
                                                                                                : palette.cellText,
                                                                                        fontWeight: isActive || isFocused ? '700' : '500',
                                                                                    },
                                                                                ], children: [lvl, "%"] })] }, lvl));
                                                                }) })] }));
                                                })(), (activePopover === 'textColor' || activePopover === 'fillColor') &&
                                                (() => {
                                                    const propKey = activePopover === 'textColor' ? 'textColor' : 'bgColor';
                                                    const curColor = propKey === 'textColor'
                                                        ? activeFormat.textColor || stickyTextColor
                                                        : activeFormat.bgColor;
                                                    const selectColorSwatch = (hex) => {
                                                        if (activePopover === 'textColor') {
                                                            const defBg = darkMode ? '#18181b' : '#ffffff';
                                                            updateStickyTextColor(hex.toLowerCase() === defBg.toLowerCase() ? null : hex);
                                                        }
                                                        applyFormatToSelection((f) => ({ ...f, [propKey]: hex }));
                                                        setActivePopover('none');
                                                        restoreEditFocusIfPending();
                                                        focusGridContainer();
                                                    };
                                                    const resetAction = () => {
                                                        if (activePopover === 'textColor') {
                                                            updateStickyTextColor(null);
                                                        }
                                                        applyFormatToSelection((f) => ({ ...f, [propKey]: undefined }));
                                                        setActivePopover('none');
                                                        restoreEditFocusIfPending();
                                                        focusGridContainer();
                                                    };
                                                    menuControllerRef.current = {
                                                        cols: 8,
                                                        actions: [
                                                            ...constants_1.PALETTE_COLORS.map((hex) => () => selectColorSwatch(hex)),
                                                            resetAction,
                                                        ],
                                                        close: closePopover,
                                                    };
                                                    const resetIdx = constants_1.PALETTE_COLORS.length;
                                                    const colorBoxW = isCompact ? Math.min(284, winW - 44) : 256;
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: colorBoxW }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.popoverHeaderRow, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: activePopover === 'textColor' ? 'Text Color' : 'Fill Color' }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: resetAction, ...(react_native_1.Platform.OS === 'web'
                                                                            ? { onMouseEnter: () => setMenuFocusIdx(resetIdx) }
                                                                            : {}), style: menuFocusIdx === resetIdx
                                                                            ? {
                                                                                backgroundColor: palette.toolbarActiveBg,
                                                                                paddingHorizontal: 6,
                                                                                paddingVertical: 2,
                                                                                borderRadius: 4,
                                                                            }
                                                                            : undefined, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                                color: resolvedAccent,
                                                                                fontSize: 12,
                                                                                fontWeight: '600',
                                                                            }, children: "Reset" }) })] }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: 240 }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.paletteGrid, isCompact && { gap: 7 }], children: constants_1.PALETTE_COLORS.map((hex, idx) => {
                                                                        const isFocused = menuFocusIdx === idx;
                                                                        const isActiveSwatch = Boolean(curColor && curColor.toLowerCase() === hex.toLowerCase());
                                                                        return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => selectColorSwatch(hex), onLayout: (e) => {
                                                                                menuItemPosRef.current[idx] = {
                                                                                    y: e.nativeEvent.layout.y,
                                                                                    h: e.nativeEvent.layout.height,
                                                                                };
                                                                            }, ...(react_native_1.Platform.OS === 'web'
                                                                                ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                                : {}), style: [
                                                                                styles.colorSwatch,
                                                                                isCompact && { width: 28, height: 28, borderRadius: 6 },
                                                                                {
                                                                                    backgroundColor: hex,
                                                                                    borderColor: isFocused || isActiveSwatch
                                                                                        ? resolvedAccent
                                                                                        : palette.border,
                                                                                    borderWidth: isFocused || isActiveSwatch ? 2.5 : 0.5,
                                                                                },
                                                                            ] }, hex));
                                                                    }) }) })] }));
                                                })(), activePopover === 'sheetList' &&
                                                (() => {
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: sheets.map((s) => () => {
                                                            handleSwitchSheet(s.id);
                                                            focusGridContainer();
                                                        }),
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: 214 }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [
                                                                    styles.popoverTitle,
                                                                    { color: palette.cellText, marginBottom: 6 },
                                                                ], children: ["Sheets (", sheets.length, ")"] }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: Math.min(280, winH - 110) }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: sheets.map((s, idx) => {
                                                                    const isCurrent = s.id === activeSheet.id;
                                                                    const isFocused = menuFocusIdx === idx;
                                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                            handleSwitchSheet(s.id);
                                                                            focusGridContainer();
                                                                        }, onLayout: (e) => {
                                                                            menuItemPosRef.current[idx] = {
                                                                                y: e.nativeEvent.layout.y,
                                                                                h: e.nativeEvent.layout.height,
                                                                            };
                                                                        }, ...(react_native_1.Platform.OS === 'web'
                                                                            ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                            : {}), style: [
                                                                            styles.popoverRow,
                                                                            styles.sheetListRow,
                                                                            (isFocused || isCurrent) && {
                                                                                backgroundColor: isFocused
                                                                                    ? palette.toolbarActiveBg
                                                                                    : palette.toolbarBg,
                                                                            },
                                                                        ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.sheetListLeft, children: [(0, jsx_runtime_1.jsx)(icons_1.TableIcon, { color: s.tabColor ||
                                                                                            (isCurrent ? palette.emeraldAccent : palette.mutedText), size: 13 }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [
                                                                                            styles.popoverRowText,
                                                                                            {
                                                                                                color: isFocused
                                                                                                    ? palette.toolbarActiveText
                                                                                                    : isCurrent
                                                                                                        ? resolvedAccent
                                                                                                        : palette.cellText,
                                                                                                fontWeight: isCurrent || isFocused ? '700' : '500',
                                                                                            },
                                                                                        ], children: s.name })] }), isCurrent && ((0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: isFocused ? palette.toolbarActiveText : resolvedAccent, size: 13 }))] }, s.id));
                                                                }) })] }));
                                                })(), activePopover === 'borders' &&
                                                (() => {
                                                    const swatchOffset = BORDER_PRESETS.length;
                                                    const clearAction = () => {
                                                        applyBorderToSelection('none');
                                                        setActivePopover('none');
                                                        restoreEditFocusIfPending();
                                                        focusGridContainer();
                                                    };
                                                    menuControllerRef.current = {
                                                        cols: 5,
                                                        actions: [
                                                            ...BORDER_PRESETS.map((p) => () => {
                                                                applyBorderToSelection(p.type);
                                                                setActivePopover('none');
                                                                restoreEditFocusIfPending();
                                                                focusGridContainer();
                                                            }),
                                                            ...BORDER_SWATCHES.map((hex) => () => {
                                                                setSelectedBorderColor(hex);
                                                            }),
                                                            clearAction,
                                                        ],
                                                        close: closePopover,
                                                    };
                                                    const clearBtnIdx = swatchOffset + BORDER_SWATCHES.length;
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: Math.min(276, winW - 56) }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.popoverHeaderRow, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                            styles.popoverTitle,
                                                                            { color: palette.cellText, marginBottom: 0 },
                                                                        ], children: "Cell Borders" }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: clearAction, ...(react_native_1.Platform.OS === 'web'
                                                                            ? { onMouseEnter: () => setMenuFocusIdx(clearBtnIdx) }
                                                                            : {}), style: menuFocusIdx === clearBtnIdx
                                                                            ? {
                                                                                backgroundColor: palette.toolbarActiveBg,
                                                                                paddingHorizontal: 6,
                                                                                paddingVertical: 2,
                                                                                borderRadius: 4,
                                                                            }
                                                                            : undefined, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                                color: resolvedAccent,
                                                                                fontSize: 12,
                                                                                fontWeight: '600',
                                                                            }, children: "Clear" }) })] }), (0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: 280 }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: styles.bordersGrid, children: BORDER_PRESETS.map((preset, idx) => {
                                                                            const isSelectedPreset = activeFormat.border === preset.type;
                                                                            const isFocused = menuFocusIdx === idx;
                                                                            return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                                    applyBorderToSelection(preset.type);
                                                                                    setActivePopover('none');
                                                                                    restoreEditFocusIfPending();
                                                                                    focusGridContainer();
                                                                                }, onLayout: (e) => {
                                                                                    menuItemPosRef.current[idx] = {
                                                                                        y: e.nativeEvent.layout.y,
                                                                                        h: e.nativeEvent.layout.height,
                                                                                    };
                                                                                }, ...(react_native_1.Platform.OS === 'web'
                                                                                    ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                                    : {}), style: [
                                                                                    styles.borderPresetBtn,
                                                                                    {
                                                                                        backgroundColor: isFocused || isSelectedPreset
                                                                                            ? palette.toolbarActiveBg
                                                                                            : palette.toolbarBtnBg,
                                                                                        borderColor: isFocused || isSelectedPreset
                                                                                            ? resolvedAccent
                                                                                            : palette.toolbarBorder,
                                                                                    },
                                                                                ], children: [(0, jsx_runtime_1.jsx)(BorderDiagramIcon, { type: preset.type, color: isFocused || isSelectedPreset
                                                                                            ? palette.toolbarActiveText
                                                                                            : selectedBorderColor || palette.cellText, faintColor: palette.toolbarDivider }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [
                                                                                            styles.borderPresetLabel,
                                                                                            {
                                                                                                color: isFocused || isSelectedPreset
                                                                                                    ? palette.toolbarActiveText
                                                                                                    : palette.mutedText,
                                                                                            },
                                                                                        ], children: preset.label })] }, preset.type));
                                                                        }) }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                            styles.contextDivider,
                                                                            { backgroundColor: palette.border, marginVertical: 10 },
                                                                        ] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.popoverHeaderRow, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                                    color: palette.mutedText,
                                                                                    fontSize: 11.5,
                                                                                    fontWeight: '600',
                                                                                }, children: "Border color" }), selectedBorderColor && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => setSelectedBorderColor(null), children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                                        color: resolvedAccent,
                                                                                        fontSize: 11.5,
                                                                                        fontWeight: '600',
                                                                                    }, children: "Default" }) }))] }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: styles.paletteGrid, onLayout: (e) => {
                                                                            menuSubGridYRef.current = e.nativeEvent.layout.y;
                                                                        }, children: BORDER_SWATCHES.map((hex, sIdx) => {
                                                                            const idx = swatchOffset + sIdx;
                                                                            const isFocused = menuFocusIdx === idx;
                                                                            const activeSwatch = (selectedBorderColor || palette.cellText) === hex;
                                                                            return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => setSelectedBorderColor(hex), onLayout: (e) => {
                                                                                    menuItemPosRef.current[idx] = {
                                                                                        y: menuSubGridYRef.current + e.nativeEvent.layout.y,
                                                                                        h: e.nativeEvent.layout.height,
                                                                                    };
                                                                                }, ...(react_native_1.Platform.OS === 'web'
                                                                                    ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                                    : {}), style: [
                                                                                    styles.colorSwatch,
                                                                                    {
                                                                                        backgroundColor: hex,
                                                                                        borderColor: isFocused || activeSwatch
                                                                                            ? resolvedAccent
                                                                                            : palette.border,
                                                                                        borderWidth: isFocused ? 2.5 : activeSwatch ? 2 : 0.5,
                                                                                    },
                                                                                ] }, hex));
                                                                        }) })] })] }));
                                                })(), (activePopover === 'formatMenu' ||
                                                activePopover === 'insertMenu' ||
                                                activePopover === 'dataMenu' ||
                                                activePopover === 'utilsMenu') &&
                                                (() => {
                                                    const group = toolbarGroups.find((g) => g.key === activePopover);
                                                    if (!group)
                                                        return null;
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: group.tools.map((tool) => () => runToolbarMenuTool(tool)),
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: Math.min(250, winW - 56) }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: group.label }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: Math.min(320, winH - 120) }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, ...(react_native_1.Platform.OS === 'web'
                                                                    ? { onMouseLeave: () => setMenuFocusIdx(-1) }
                                                                    : {}), children: group.tools.map((tool, idx) => {
                                                                    const isFocused = menuFocusIdx === idx;
                                                                    return ((0, jsx_runtime_1.jsx)(react_native_1.View, { onLayout: (e) => {
                                                                            menuItemPosRef.current[idx] = {
                                                                                y: e.nativeEvent.layout.y,
                                                                                h: e.nativeEvent.layout.height,
                                                                            };
                                                                        }, children: (0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { disabled: tool.disabled, onPress: () => runToolbarMenuTool(tool), ...(react_native_1.Platform.OS === 'web'
                                                                                ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                                : {}), style: [
                                                                                styles.contextMenuItem,
                                                                                isCompact && { minHeight: 44 },
                                                                                isFocused && {
                                                                                    backgroundColor: palette.toolbarActiveBg,
                                                                                },
                                                                                tool.disabled && { opacity: 0.45 },
                                                                            ], activeOpacity: 0.65, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.contextMenuLeft, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 22, alignItems: 'center' }, children: tool.node }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                                styles.contextMenuLabel,
                                                                                                {
                                                                                                    color: tool.disabled
                                                                                                        ? palette.mutedText
                                                                                                        : isFocused
                                                                                                            ? palette.toolbarActiveText
                                                                                                            : palette.cellText,
                                                                                                },
                                                                                            ], children: tool.label })] }), tool.active ? ((0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: isFocused
                                                                                        ? palette.toolbarActiveText
                                                                                        : resolvedAccent, size: 14 })) : react_native_1.Platform.OS === 'web' && tool.shortcut ? ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                        styles.contextMenuShortcut,
                                                                                        {
                                                                                            color: isFocused
                                                                                                ? palette.toolbarActiveText
                                                                                                : palette.mutedText,
                                                                                        },
                                                                                    ], children: tool.shortcut })) : null] }) }, tool.label));
                                                                }) })] }));
                                                })(), activePopover === 'exportMenu' &&
                                                (() => {
                                                    const options = [
                                                        {
                                                            key: 'xlsx',
                                                            title: 'Excel Workbook (.xlsx)',
                                                            sub: 'SheetJS · All sheets & formulas',
                                                            onRun: () => handleExportFormat('xlsx', false),
                                                        },
                                                        {
                                                            key: 'pdf',
                                                            title: 'PDF Document (.pdf)',
                                                            sub: 'Printable multi-page ledger table',
                                                            onRun: () => handleExportFormat('pdf', false),
                                                        },
                                                        {
                                                            key: 'csv',
                                                            title: 'CSV (.csv)',
                                                            sub: 'RFC 4180 · Excel / Google Sheets',
                                                            onRun: () => handleExportFormat('csv', false),
                                                        },
                                                        {
                                                            key: 'csv-formulas',
                                                            title: 'CSV with Formulas (.csv)',
                                                            sub: 'Preserves =SUM(...) formulas',
                                                            onRun: () => handleExportFormat('csv-formulas', false),
                                                        },
                                                        {
                                                            key: 'tsv',
                                                            title: 'TSV (.tsv)',
                                                            sub: 'Tab-separated clipboard & database',
                                                            onRun: () => handleExportFormat('tsv', false),
                                                        },
                                                        {
                                                            key: 'excel-xml',
                                                            title: 'Excel XML (.xls)',
                                                            sub: 'SpreadsheetML with cell styles',
                                                            onRun: () => handleExportFormat('excel-xml', false),
                                                        },
                                                        {
                                                            key: 'json',
                                                            title: 'JSON Workbook (.json)',
                                                            sub: 'Lossless full multi-sheet state',
                                                            onRun: () => handleExportFormat('json', false),
                                                        },
                                                        {
                                                            key: 'preview-csv',
                                                            title: 'Preview / Copy CSV',
                                                            sub: 'Inspect or copy CSV text',
                                                            dividerBefore: true,
                                                            onRun: () => handleExportFormat('csv', true),
                                                        },
                                                        {
                                                            key: 'preview-json',
                                                            title: 'Preview / Copy JSON',
                                                            sub: 'Inspect or copy workbook JSON',
                                                            onRun: () => handleExportFormat('json', true),
                                                        },
                                                    ];
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: options.map((o) => o.onRun),
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: Math.min(244, winW - 56) }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: "Export Data" }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", style: { maxHeight: Math.min(340, winH - 110) }, onLayout: (e) => {
                                                                    menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                                                }, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, ...(react_native_1.Platform.OS === 'web'
                                                                    ? { onMouseLeave: () => setMenuFocusIdx(-1) }
                                                                    : {}), children: options.map((opt, idx) => {
                                                                    const isFocused = menuFocusIdx === idx;
                                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { onLayout: (e) => {
                                                                            menuItemPosRef.current[idx] = {
                                                                                y: e.nativeEvent.layout.y,
                                                                                h: e.nativeEvent.layout.height,
                                                                            };
                                                                        }, children: [opt.dividerBefore && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                                    styles.exportDivider,
                                                                                    { backgroundColor: palette.border },
                                                                                ] })), (0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: opt.onRun, ...(react_native_1.Platform.OS === 'web'
                                                                                    ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                                                                    : {}), style: [
                                                                                    styles.exportOptionRow,
                                                                                    isFocused && {
                                                                                        backgroundColor: palette.toolbarActiveBg,
                                                                                    },
                                                                                    react_native_1.Platform.OS === 'web' &&
                                                                                        { outlineStyle: 'none', outlineWidth: 0 },
                                                                                ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                            styles.exportOptionTitle,
                                                                                            {
                                                                                                color: isFocused
                                                                                                    ? palette.toolbarActiveText
                                                                                                    : palette.cellText,
                                                                                            },
                                                                                        ], children: opt.title }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                            styles.exportOptionSub,
                                                                                            { color: palette.mutedText },
                                                                                        ], children: opt.sub })] })] }, opt.key));
                                                                }) })] }));
                                                })(), activePopover === 'importModal' &&
                                                (() => {
                                                    const modalW = Math.min(440, winW - 64);
                                                    const isNativeMobile = react_native_1.Platform.OS !== 'web';
                                                    const isDelimited = stagedImportFile?.isDelimited ?? false;
                                                    const isWorkbookOrRich = stagedImportFile !== null &&
                                                        !isDelimited &&
                                                        stagedImportFile.detectedFormat !== 'aoa';
                                                    const locationOptions = [
                                                        {
                                                            key: 'create-new',
                                                            label: 'Create new spreadsheet',
                                                            desc: 'Start fresh and clear undo history.',
                                                        },
                                                        {
                                                            key: 'new-sheet',
                                                            label: 'Insert new sheet(s)',
                                                            desc: 'Add imported data as new tab(s) here.',
                                                        },
                                                        {
                                                            key: 'replace-workbook',
                                                            label: 'Replace spreadsheet',
                                                            desc: 'Overwrite all existing tabs with this file.',
                                                        },
                                                        {
                                                            key: 'replace-sheet',
                                                            label: 'Replace current sheet',
                                                            desc: 'Clear active tab and load starting at A1.',
                                                            disabled: isWorkbookOrRich,
                                                        },
                                                        {
                                                            key: 'append-sheet',
                                                            label: 'Append to current sheet',
                                                            desc: 'Add imported rows below existing rows.',
                                                            disabled: isWorkbookOrRich,
                                                        },
                                                        {
                                                            key: 'at-selection',
                                                            label: 'Replace data at selected cell',
                                                            desc: `Insert cells starting at ${selectedCell}.`,
                                                            disabled: isWorkbookOrRich,
                                                        },
                                                    ];
                                                    const separatorOptions = [
                                                        {
                                                            key: 'auto',
                                                            label: 'Detect automatically',
                                                            desc: 'Detects comma, tab, semicolon, or pipe.',
                                                        },
                                                        {
                                                            key: 'tab',
                                                            label: 'Tab',
                                                            desc: 'Splits columns at tab characters (\\t).',
                                                        },
                                                        {
                                                            key: 'comma',
                                                            label: 'Comma',
                                                            desc: 'Standard comma-separated values (,).',
                                                        },
                                                        {
                                                            key: 'semicolon',
                                                            label: 'Semicolon',
                                                            desc: 'European semicolon-separated values (;).',
                                                        },
                                                        {
                                                            key: 'custom',
                                                            label: 'Custom',
                                                            desc: 'Use your own separator character.',
                                                        },
                                                    ];
                                                    const selectedLocObj = locationOptions.find((o) => o.key === importTargetMode) ||
                                                        locationOptions[2];
                                                    const selectedSepObj = separatorOptions.find((o) => o.key === importSeparatorMode) ||
                                                        separatorOptions[0];
                                                    const locationNavIndexByKey = {};
                                                    const locationActions = [];
                                                    locationOptions.forEach((opt) => {
                                                        if (!opt.disabled) {
                                                            locationNavIndexByKey[opt.key] = locationActions.length;
                                                            locationActions.push(() => {
                                                                setImportTargetMode(opt.key);
                                                                setImportOpenMenu('none');
                                                            });
                                                        }
                                                    });
                                                    const separatorActions = separatorOptions.map((opt) => () => {
                                                        setImportSeparatorMode(opt.key);
                                                        setImportOpenMenu('none');
                                                    });
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: importOpenMenu === 'location'
                                                            ? locationActions
                                                            : importOpenMenu === 'separator'
                                                                ? separatorActions
                                                                : [],
                                                        close: importOpenMenu !== 'none'
                                                            ? () => setImportOpenMenu('none')
                                                            : closePopover,
                                                    };
                                                    const formatShortDesc = !stagedImportFile
                                                        ? 'Select a file from your device to configure import options.'
                                                        : isDelimited
                                                            ? `Text table (${stagedImportFile.rowCount} rows × ${stagedImportFile.colCount} cols) — Choose where to place data and how columns are separated.`
                                                            : stagedImportFile.detectedFormat === 'html'
                                                                ? `HTML table (${stagedImportFile.sheetCount} table${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Imports structured web tables cleanly into sheets.`
                                                                : stagedImportFile.detectedFormat === 'json' ||
                                                                    stagedImportFile.detectedFormat === 'aoa'
                                                                    ? `JSON data (${stagedImportFile.sheetCount} sheet${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Restores sheets, records, and cell formats.`
                                                                    : `Workbook (${stagedImportFile.sheetCount} sheet${stagedImportFile.sheetCount === 1 ? '' : 's'}, ${stagedImportFile.cellCount} cells) — Imports multi-sheet tabs, formulas, and formats.`;
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { nestedScrollEnabled: true, keyboardShouldPersistTaps: "handled", showsVerticalScrollIndicator: isNativeMobile, style: isNativeMobile
                                                            ? { width: modalW, maxHeight: Math.min(540, winH - 96) }
                                                            : { width: modalW, overflow: 'visible' }, contentContainerStyle: { overflow: 'visible' }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.gsModalHeader, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsModalTitle, { color: palette.cellText }], children: "Import file" }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: closePopover, hitSlop: { top: 10, bottom: 10, left: 10, right: 10 }, children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: palette.mutedText, size: 17 }) })] }), stagedImportFile ? ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { marginBottom: 14 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsFieldLabel, { color: palette.mutedText }], children: "File" }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [styles.gsFileName, { color: palette.cellText }], children: stagedImportFile.name }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsShortDesc, { color: palette.mutedText }], children: formatShortDesc })] })) : null, stagedImportFile && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                    styles.gsDropdownRow,
                                                                    {
                                                                        flexDirection: isCompact ? 'column' : 'row',
                                                                        zIndex: importOpenMenu !== 'none' ? 80 : 5,
                                                                    },
                                                                ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                            isCompact ? { width: '100%' } : { flex: 1 },
                                                                            {
                                                                                position: 'relative',
                                                                                zIndex: importOpenMenu === 'location' ? 90 : 10,
                                                                            },
                                                                        ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsFieldLabel, { color: palette.mutedText }], children: "Import location" }), (0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { activeOpacity: 0.8, onPress: (e) => {
                                                                                    e?.stopPropagation?.();
                                                                                    setImportOpenMenu((prev) => prev === 'location' ? 'none' : 'location');
                                                                                }, ...(react_native_1.Platform.OS === 'web'
                                                                                    ? {
                                                                                        onKeyDown: (ev) => {
                                                                                            if (ev.key === 'ArrowDown' ||
                                                                                                ev.key === 'Enter' ||
                                                                                                ev.key === ' ') {
                                                                                                ev.preventDefault();
                                                                                                ev.stopPropagation();
                                                                                                setImportOpenMenu('location');
                                                                                                if (ev.key === 'ArrowDown') {
                                                                                                    requestAnimationFrame(() => setMenuFocusIdx(0));
                                                                                                }
                                                                                            }
                                                                                        },
                                                                                    }
                                                                                    : {}), style: [
                                                                                    styles.gsSelectTrigger,
                                                                                    {
                                                                                        backgroundColor: palette.inputBg,
                                                                                        borderColor: importOpenMenu === 'location'
                                                                                            ? resolvedAccent
                                                                                            : palette.border,
                                                                                    },
                                                                                    react_native_1.Platform.OS === 'web' &&
                                                                                        { outlineStyle: 'none', outlineWidth: 0 },
                                                                                ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [styles.gsSelectTriggerText, { color: palette.cellText }], children: selectedLocObj.label }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { marginLeft: 6 }, children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.mutedText, size: 12 }) })] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsHelperMini, { color: palette.mutedText }], children: selectedLocObj.desc }), importOpenMenu === 'location' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                                    styles.gsDropdownMenu,
                                                                                    isNativeMobile && {
                                                                                        position: 'relative',
                                                                                        top: 0,
                                                                                        marginTop: 6,
                                                                                        width: '100%',
                                                                                        elevation: 4,
                                                                                    },
                                                                                    {
                                                                                        backgroundColor: palette.popoverBg,
                                                                                        borderColor: palette.border,
                                                                                        minWidth: isNativeMobile ? undefined : Math.min(270, modalW),
                                                                                    },
                                                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, nestedScrollEnabled: true, keyboardShouldPersistTaps: "handled", style: { maxHeight: 240 }, onLayout: (e) => {
                                                                                        menuScrollViewportHRef.current =
                                                                                            e.nativeEvent.layout.height;
                                                                                    }, onScroll: (e) => {
                                                                                        menuScrollOffsetRef.current =
                                                                                            e.nativeEvent.contentOffset.y;
                                                                                    }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, ...(react_native_1.Platform.OS === 'web'
                                                                                        ? { onMouseLeave: () => setMenuFocusIdx(-1) }
                                                                                        : {}), children: locationOptions.map((opt) => {
                                                                                        const active = importTargetMode === opt.key;
                                                                                        const navIdx = locationNavIndexByKey[opt.key];
                                                                                        const isFocused = navIdx !== undefined && menuFocusIdx === navIdx;
                                                                                        return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { disabled: opt.disabled, onPress: (e) => {
                                                                                                e?.stopPropagation?.();
                                                                                                setImportTargetMode(opt.key);
                                                                                                setImportOpenMenu('none');
                                                                                            }, onLayout: (e) => {
                                                                                                if (navIdx !== undefined) {
                                                                                                    menuItemPosRef.current[navIdx] = {
                                                                                                        y: e.nativeEvent.layout.y,
                                                                                                        h: e.nativeEvent.layout.height,
                                                                                                    };
                                                                                                }
                                                                                            }, ...(react_native_1.Platform.OS === 'web' && navIdx !== undefined
                                                                                                ? {
                                                                                                    onMouseEnter: () => setMenuFocusIdx(navIdx),
                                                                                                }
                                                                                                : {}), style: [
                                                                                                styles.gsDropdownItem,
                                                                                                isFocused && {
                                                                                                    backgroundColor: palette.toolbarActiveBg,
                                                                                                },
                                                                                                opt.disabled && { opacity: 0.42 },
                                                                                                react_native_1.Platform.OS === 'web' &&
                                                                                                    {
                                                                                                        outlineStyle: 'none',
                                                                                                        outlineWidth: 0,
                                                                                                    },
                                                                                            ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: {
                                                                                                        flexDirection: 'row',
                                                                                                        alignItems: 'center',
                                                                                                        justifyContent: 'space-between',
                                                                                                    }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                                                styles.gsDropdownItemTitle,
                                                                                                                {
                                                                                                                    color: isFocused
                                                                                                                        ? palette.toolbarActiveText
                                                                                                                        : palette.cellText,
                                                                                                                    fontWeight: active ? '700' : '600',
                                                                                                                },
                                                                                                            ], children: opt.label }), active && !opt.disabled ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: { marginLeft: 8 }, children: (0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: isFocused
                                                                                                                    ? palette.toolbarActiveText
                                                                                                                    : resolvedAccent, size: 13 }) })) : null] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                                        styles.gsDropdownItemDesc,
                                                                                                        { color: palette.mutedText },
                                                                                                    ], children: opt.disabled
                                                                                                        ? 'Available for single-sheet CSV, TSV, or TXT files.'
                                                                                                        : opt.desc })] }, opt.key));
                                                                                    }) }) }))] }), isDelimited && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                            isCompact ? { width: '100%' } : { flex: 1 },
                                                                            {
                                                                                position: 'relative',
                                                                                zIndex: importOpenMenu === 'separator' ? 90 : 10,
                                                                            },
                                                                        ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsFieldLabel, { color: palette.mutedText }], children: "Separator type" }), (0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { activeOpacity: 0.8, onPress: (e) => {
                                                                                    e?.stopPropagation?.();
                                                                                    setImportOpenMenu((prev) => prev === 'separator' ? 'none' : 'separator');
                                                                                }, ...(react_native_1.Platform.OS === 'web'
                                                                                    ? {
                                                                                        onKeyDown: (ev) => {
                                                                                            if (ev.key === 'ArrowDown' ||
                                                                                                ev.key === 'Enter' ||
                                                                                                ev.key === ' ') {
                                                                                                ev.preventDefault();
                                                                                                ev.stopPropagation();
                                                                                                setImportOpenMenu('separator');
                                                                                                if (ev.key === 'ArrowDown') {
                                                                                                    requestAnimationFrame(() => setMenuFocusIdx(0));
                                                                                                }
                                                                                            }
                                                                                        },
                                                                                    }
                                                                                    : {}), style: [
                                                                                    styles.gsSelectTrigger,
                                                                                    {
                                                                                        backgroundColor: palette.inputBg,
                                                                                        borderColor: importOpenMenu === 'separator'
                                                                                            ? resolvedAccent
                                                                                            : palette.border,
                                                                                    },
                                                                                    react_native_1.Platform.OS === 'web' &&
                                                                                        { outlineStyle: 'none', outlineWidth: 0 },
                                                                                ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { numberOfLines: 1, style: [
                                                                                            styles.gsSelectTriggerText,
                                                                                            { color: palette.cellText },
                                                                                        ], children: selectedSepObj.label }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { marginLeft: 6 }, children: (0, jsx_runtime_1.jsx)(icons_1.ChevronDownIcon, { color: palette.mutedText, size: 12 }) })] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsHelperMini, { color: palette.mutedText }], children: selectedSepObj.desc }), importOpenMenu === 'separator' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                                    styles.gsDropdownMenu,
                                                                                    isNativeMobile && {
                                                                                        position: 'relative',
                                                                                        top: 0,
                                                                                        marginTop: 6,
                                                                                        width: '100%',
                                                                                        elevation: 4,
                                                                                    },
                                                                                    {
                                                                                        backgroundColor: palette.popoverBg,
                                                                                        borderColor: palette.border,
                                                                                        minWidth: isNativeMobile ? undefined : Math.min(230, modalW),
                                                                                    },
                                                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, nestedScrollEnabled: true, keyboardShouldPersistTaps: "handled", style: { maxHeight: 240 }, onLayout: (e) => {
                                                                                        menuScrollViewportHRef.current =
                                                                                            e.nativeEvent.layout.height;
                                                                                    }, onScroll: (e) => {
                                                                                        menuScrollOffsetRef.current =
                                                                                            e.nativeEvent.contentOffset.y;
                                                                                    }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, ...(react_native_1.Platform.OS === 'web'
                                                                                        ? { onMouseLeave: () => setMenuFocusIdx(-1) }
                                                                                        : {}), children: separatorOptions.map((opt, idx) => {
                                                                                        const active = importSeparatorMode === opt.key;
                                                                                        const isFocused = menuFocusIdx === idx;
                                                                                        return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: (e) => {
                                                                                                e?.stopPropagation?.();
                                                                                                setImportSeparatorMode(opt.key);
                                                                                                setImportOpenMenu('none');
                                                                                            }, onLayout: (e) => {
                                                                                                menuItemPosRef.current[idx] = {
                                                                                                    y: e.nativeEvent.layout.y,
                                                                                                    h: e.nativeEvent.layout.height,
                                                                                                };
                                                                                            }, ...(react_native_1.Platform.OS === 'web'
                                                                                                ? {
                                                                                                    onMouseEnter: () => setMenuFocusIdx(idx),
                                                                                                }
                                                                                                : {}), style: [
                                                                                                styles.gsDropdownItem,
                                                                                                isFocused && {
                                                                                                    backgroundColor: palette.toolbarActiveBg,
                                                                                                },
                                                                                                react_native_1.Platform.OS === 'web' &&
                                                                                                    {
                                                                                                        outlineStyle: 'none',
                                                                                                        outlineWidth: 0,
                                                                                                    },
                                                                                            ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: {
                                                                                                        flexDirection: 'row',
                                                                                                        alignItems: 'center',
                                                                                                        justifyContent: 'space-between',
                                                                                                    }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                                                styles.gsDropdownItemTitle,
                                                                                                                {
                                                                                                                    color: isFocused
                                                                                                                        ? palette.toolbarActiveText
                                                                                                                        : palette.cellText,
                                                                                                                    fontWeight: active ? '700' : '600',
                                                                                                                },
                                                                                                            ], children: opt.label }), active ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: { marginLeft: 8 }, children: (0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: isFocused
                                                                                                                    ? palette.toolbarActiveText
                                                                                                                    : resolvedAccent, size: 13 }) })) : null] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                                                        styles.gsDropdownItemDesc,
                                                                                                        { color: palette.mutedText },
                                                                                                    ], children: opt.desc })] }, opt.key));
                                                                                    }) }) }))] }))] })), stagedImportFile && isDelimited && importSeparatorMode === 'custom' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { marginBottom: 12, zIndex: 1 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsFieldLabel, { color: palette.mutedText }], children: "Custom separator character" }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: importCustomSeparator, onChangeText: setImportCustomSeparator, placeholder: "e.g. | or ~", placeholderTextColor: palette.mutedText, maxLength: 4, style: [
                                                                            styles.renameInput, isCompact && { fontSize: 16 },
                                                                            {
                                                                                marginBottom: 0,
                                                                                width: 140,
                                                                                backgroundColor: palette.inputBg,
                                                                                borderColor: palette.border,
                                                                                color: palette.cellText,
                                                                            },
                                                                        ] })] })), stagedImportFile && isDelimited && ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { activeOpacity: 0.75, onPress: () => setImportConvertText((v) => !v), style: [styles.gsCheckboxRow, { zIndex: 1 }], children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: [
                                                                            styles.gsCheckboxBox,
                                                                            {
                                                                                backgroundColor: importConvertText
                                                                                    ? '#15803d'
                                                                                    : 'transparent',
                                                                                borderColor: importConvertText
                                                                                    ? '#15803d'
                                                                                    : palette.border,
                                                                            },
                                                                        ], children: importConvertText ? ((0, jsx_runtime_1.jsx)(icons_1.CheckIcon, { color: "#ffffff", size: 12 })) : null }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flex: 1 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsCheckboxLabel, { color: palette.cellText }], children: "Convert text to numbers, dates, and formulas" }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsHelperMini, { color: palette.mutedText, marginTop: 2 }], children: "Parses numeric values, currencies, percents, and =formulas automatically." })] })] })), importError ? ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                    color: palette.errorText,
                                                                    fontSize: 12,
                                                                    fontWeight: '600',
                                                                    marginTop: 6,
                                                                }, children: importError })) : null, (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [styles.gsModalFooter, { zIndex: 1 }], children: [stagedImportFile ? ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: handleConfirmStagedImport, style: [
                                                                            styles.gsImportPrimaryBtn,
                                                                            { backgroundColor: darkMode ? '#16a34a' : '#137333' },
                                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: styles.gsImportPrimaryText, children: "Import data" }) })) : importError && react_native_1.Platform.OS !== 'web' && onPickImportFile ? ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: handleMobilePickImportFile, style: [
                                                                            styles.gsImportPrimaryBtn,
                                                                            { backgroundColor: darkMode ? '#16a34a' : '#137333' },
                                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: styles.gsImportPrimaryText, children: "Choose file" }) })) : null, (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: closePopover, style: [
                                                                            styles.gsCancelBtn,
                                                                            {
                                                                                borderColor: palette.border,
                                                                                backgroundColor: palette.inputBg,
                                                                            },
                                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: darkMode ? '#4ade80' : '#137333', fontWeight: '600', fontSize: 13 }, children: "Cancel" }) })] })] }));
                                                })(), activePopover === 'csvModal' &&
                                                (() => {
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: [],
                                                        close: closePopover,
                                                    };
                                                    const modalW = Math.min(360, winW - 32);
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: modalW, maxHeight: 400 }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.popoverHeaderRow, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText, marginBottom: 0 }], children: exportPreviewMeta.title }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: closePopover, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: resolvedAccent, fontWeight: '700' }, children: "Close" }) })] }), (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { ref: menuScrollRef, onScroll: (e) => {
                                                                    menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                                                }, scrollEventThrottle: 16, style: [
                                                                    styles.csvPreviewBox,
                                                                    { backgroundColor: palette.inputBg, borderColor: palette.border },
                                                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { selectable: true, style: { color: palette.cellText, fontSize: 12 }, children: csvExportText || '(Empty sheet)' }) }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.previewActionRow, children: [react_native_1.Platform.OS === 'web' && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: async () => {
                                                                            try {
                                                                                const nav = globalThis.navigator;
                                                                                if (nav?.clipboard?.writeText) {
                                                                                    await nav.clipboard.writeText(csvExportText);
                                                                                    setExportCopyFeedback(true);
                                                                                    setTimeout(() => setExportCopyFeedback(false), 1800);
                                                                                }
                                                                            }
                                                                            catch {
                                                                                // ignore clipboard denial
                                                                            }
                                                                        }, style: [
                                                                            styles.previewActionBtn,
                                                                            {
                                                                                backgroundColor: palette.inputBg,
                                                                                borderColor: palette.border,
                                                                            },
                                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, fontWeight: '600' }, children: exportCopyFeedback ? 'Copied!' : 'Copy Text' }) })), react_native_1.Platform.OS === 'web' && ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => triggerWebDownload(csvExportText, exportPreviewMeta.filename, exportPreviewMeta.mime), style: [
                                                                            styles.previewActionBtn,
                                                                            {
                                                                                backgroundColor: resolvedAccent,
                                                                                borderColor: resolvedAccent,
                                                                            },
                                                                        ], children: (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: { color: '#ffffff', fontSize: 12, fontWeight: '700' }, children: ["Download ", exportPreviewMeta.filename] }) }))] })] }));
                                                })(), activePopover === 'resizeModal' &&
                                                resizeModalState &&
                                                (() => {
                                                    const applyResize = () => {
                                                        const n = parseInt(resizeModalState.valueText, 10);
                                                        if (!isNaN(n) && n > 0) {
                                                            if (resizeModalState.kind === 'col') {
                                                                setColWidthsBase(resizeModalState.indices, n);
                                                            }
                                                            else {
                                                                setRowHeightsBase(resizeModalState.indices, n);
                                                            }
                                                        }
                                                        setActivePopover('none');
                                                        setResizeModalState(null);
                                                        focusGridContainer();
                                                    };
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: [],
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: Math.min(280, winW - 56) }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: resizeModalState.title }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.gsFieldLabel, { color: palette.mutedText }], children: resizeModalState.kind === 'col'
                                                                    ? 'Column width in pixels (44 – 640)'
                                                                    : 'Row height in pixels (24 – 320)' }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { autoFocus: true, keyboardType: "number-pad", value: resizeModalState.valueText, onChangeText: (t) => setResizeModalState((prev) => prev ? { ...prev, valueText: t.replace(/[^0-9]/g, '') } : prev), onSubmitEditing: applyResize, style: [
                                                                    styles.renameInput, isCompact && { fontSize: 16 },
                                                                    {
                                                                        backgroundColor: palette.inputBg,
                                                                        borderColor: resolvedAccent,
                                                                        color: palette.cellText,
                                                                    },
                                                                ] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: {
                                                                    flexDirection: 'row',
                                                                    justifyContent: 'space-between',
                                                                    alignItems: 'center',
                                                                    gap: 6,
                                                                }, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                            if (resizeModalState.kind === 'col') {
                                                                                handleAutoFitCols(resizeModalState.indices);
                                                                            }
                                                                            else {
                                                                                setRowHeightsBase(resizeModalState.indices, null);
                                                                            }
                                                                            setActivePopover('none');
                                                                            setResizeModalState(null);
                                                                            focusGridContainer();
                                                                        }, style: [
                                                                            styles.previewActionBtn,
                                                                            {
                                                                                borderColor: palette.border,
                                                                                backgroundColor: palette.toolbarBtnBg,
                                                                            },
                                                                        ], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, fontWeight: '600' }, children: resizeModalState.kind === 'col' ? 'Fit to data' : 'Reset' }) }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', gap: 6 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: closePopover, style: styles.renameCancelBtn, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontWeight: '600' }, children: "Cancel" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: applyResize, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '700' }, children: "OK" }) })] })] })] }));
                                                })(), activePopover === 'colStats' &&
                                                colStats &&
                                                (() => {
                                                    menuControllerRef.current = {
                                                        cols: 1,
                                                        actions: [],
                                                        close: closePopover,
                                                    };
                                                    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: Math.min(264, winW - 56) }, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.popoverHeaderRow, children: [(0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: [
                                                                            styles.popoverTitle,
                                                                            { color: palette.cellText, marginBottom: 0 },
                                                                        ], children: ["Column ", colStats.colLabel, " Stats"] }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: closePopover, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: resolvedAccent, fontWeight: '700' }, children: "Close" }) })] }), [
                                                                ['Total rows', String(colStats.totalRows)],
                                                                ['Non-empty cells', String(colStats.nonEmptyCount)],
                                                                ['Numeric values', String(colStats.numericCount)],
                                                                ['Sum', colStats.numericCount > 0 ? String(colStats.sum) : '—'],
                                                                [
                                                                    'Average',
                                                                    colStats.average !== null ? String(colStats.average) : '—',
                                                                ],
                                                                ['Min', colStats.min !== null ? String(colStats.min) : '—'],
                                                                ['Max', colStats.max !== null ? String(colStats.max) : '—'],
                                                            ].map(([k, v]) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [styles.statRow, { borderBottomColor: palette.border }], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12.5 }, children: k }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                            color: palette.cellText,
                                                                            fontSize: 12.5,
                                                                            fontWeight: '700',
                                                                        }, children: v })] }, k)))] }));
                                                })()] })) }) }) }));
                    })(), contextMenu && ((0, jsx_runtime_1.jsx)(react_native_1.Modal, { transparent: true, animationType: "fade", visible: true, onRequestClose: () => {
                        if (react_native_1.Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800)
                            return;
                        setContextMenu(null);
                    }, children: (0, jsx_runtime_1.jsx)(react_native_1.Pressable, { style: [
                            styles.contextBackdrop,
                            react_native_1.Platform.OS !== 'web' && styles.modalBackdrop,
                        ], onPress: () => {
                            // Compatibility click right after a long-press release lands on
                            // this backdrop; don't let it dismiss the just-opened menu on web.
                            if (react_native_1.Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800)
                                return;
                            setContextMenu(null);
                            focusGridContainer();
                        }, children: (() => {
                            const b = selectionBounds || {
                                minCol: contextMenu.targetCol,
                                maxCol: contextMenu.targetCol,
                                minRow: contextMenu.targetRow,
                                maxRow: contextMenu.targetRow,
                            };
                            const selRows = b.maxRow - b.minRow + 1;
                            const selCols = b.maxCol - b.minCol + 1;
                            const rowRangeStr = selRows === 1 ? `row ${b.minRow}` : `rows ${b.minRow} - ${b.maxRow}`;
                            const colStartL = (0, formulaEngine_1.colIndexToLetter)(b.minCol);
                            const colEndL = (0, formulaEngine_1.colIndexToLetter)(b.maxCol);
                            const colRangeStr = selCols === 1 ? `column ${colStartL}` : `columns ${colStartL} - ${colEndL}`;
                            const menuItems = [
                                {
                                    type: 'item',
                                    icon: 'cut',
                                    label: 'Cut',
                                    shortcut: 'Ctrl+X',
                                    onSelect: () => handleCopyOrCutSelection(true),
                                },
                                {
                                    type: 'item',
                                    icon: 'copy',
                                    label: 'Copy',
                                    shortcut: 'Ctrl+C',
                                    onSelect: () => handleCopyOrCutSelection(false),
                                },
                                {
                                    type: 'item',
                                    icon: 'paste',
                                    label: 'Paste',
                                    shortcut: 'Ctrl+V',
                                    onSelect: () => handlePasteSelection(false),
                                },
                                {
                                    type: 'item',
                                    icon: 'pasteValues',
                                    label: 'Paste values only',
                                    shortcut: 'Ctrl+Shift+V',
                                    onSelect: () => handlePasteSelection(true),
                                },
                            ];
                            if (contextMenu.kind === 'col') {
                                menuItems.push({ type: 'divider' }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                                    onSelect: () => handleInsertColsAt(b.minCol, selCols),
                                }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                                    onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                                }, ...(b.minCol > 0
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveLeft',
                                            label: `Move ${colRangeStr} left`,
                                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol - 1),
                                        },
                                    ]
                                    : []), ...(b.maxCol < currentCols - 1
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveRight',
                                            label: `Move ${colRangeStr} right`,
                                            onSelect: () => commitColBlockMove(b.minCol, selCols, b.minCol + 1),
                                        },
                                    ]
                                    : []), {
                                    type: 'item',
                                    icon: 'delete',
                                    label: `Delete ${colRangeStr}`,
                                    danger: true,
                                    onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                                }, {
                                    type: 'item',
                                    icon: 'clear',
                                    label: `Clear ${colRangeStr}`,
                                    onSelect: handleClearSelectedCells,
                                }, { type: 'divider' }, {
                                    type: 'item',
                                    icon: 'sortAsc',
                                    label: 'Sort sheet A to Z',
                                    onSelect: () => handleSortColumn(contextMenu.targetCol, 'asc'),
                                }, {
                                    type: 'item',
                                    icon: 'sortDesc',
                                    label: 'Sort sheet Z to A',
                                    onSelect: () => handleSortColumn(contextMenu.targetCol, 'desc'),
                                }, { type: 'divider' }, {
                                    type: 'item',
                                    icon: 'resizeHorizontal',
                                    label: `Resize ${colRangeStr}...`,
                                    onSelect: () => {
                                        const colsList = [];
                                        for (let c = b.minCol; c <= b.maxCol; c++)
                                            colsList.push(c);
                                        const curBaseW = activeSheet.colWidths?.[b.minCol] ?? cellWidth;
                                        setResizeModalState({
                                            kind: 'col',
                                            indices: colsList,
                                            title: `Resize ${colRangeStr}`,
                                            defaultPx: cellWidth,
                                            valueText: String(curBaseW),
                                        });
                                        setActivePopover('resizeModal');
                                    },
                                }, {
                                    type: 'item',
                                    icon: 'autoFit',
                                    label: `Auto-fit ${colRangeStr}`,
                                    onSelect: () => {
                                        const colsList = [];
                                        for (let c = b.minCol; c <= b.maxCol; c++)
                                            colsList.push(c);
                                        handleAutoFitCols(colsList);
                                    },
                                }, {
                                    type: 'item',
                                    icon: 'stats',
                                    label: 'Column stats',
                                    onSelect: () => handleShowColStats(contextMenu.targetCol),
                                });
                            }
                            else if (contextMenu.kind === 'row') {
                                menuItems.push({ type: 'divider' }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                                    onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                                }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                                    onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                                }, ...(b.minRow > 1
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveUp',
                                            label: `Move ${rowRangeStr} up`,
                                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow - 1),
                                        },
                                    ]
                                    : []), ...(b.maxRow < currentRows
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveDown',
                                            label: `Move ${rowRangeStr} down`,
                                            onSelect: () => commitRowBlockMove(b.minRow, selRows, b.minRow + 1),
                                        },
                                    ]
                                    : []), {
                                    type: 'item',
                                    icon: 'delete',
                                    label: `Delete ${rowRangeStr}`,
                                    danger: true,
                                    onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                                }, {
                                    type: 'item',
                                    icon: 'resizeVertical',
                                    label: `Resize ${rowRangeStr}...`,
                                    onSelect: () => {
                                        const rowsList = [];
                                        for (let r = b.minRow; r <= b.maxRow; r++)
                                            rowsList.push(r);
                                        const curBaseH = activeSheet.rowHeights?.[b.minRow] ?? cellHeight;
                                        setResizeModalState({
                                            kind: 'row',
                                            indices: rowsList,
                                            title: `Resize ${rowRangeStr}`,
                                            defaultPx: cellHeight,
                                            valueText: String(curBaseH),
                                        });
                                        setActivePopover('resizeModal');
                                    },
                                }, {
                                    type: 'item',
                                    icon: 'clear',
                                    label: `Clear ${rowRangeStr}`,
                                    onSelect: handleClearSelectedCells,
                                });
                            }
                            else {
                                menuItems.push({ type: 'divider' }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} above`,
                                    onSelect: () => handleInsertRowsAt(b.minRow, selRows),
                                }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selRows} row${selRows > 1 ? 's' : ''} below`,
                                    onSelect: () => handleInsertRowsAt(b.maxRow + 1, selRows),
                                }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} left`,
                                    onSelect: () => handleInsertColsAt(b.minCol, selCols),
                                }, {
                                    type: 'item',
                                    icon: 'insert',
                                    label: `Insert ${selCols} column${selCols > 1 ? 's' : ''} right`,
                                    onSelect: () => handleInsertColsAt(b.maxCol + 1, selCols),
                                }, { type: 'divider' }, ...(b.minRow > 1
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveUp',
                                            label: 'Move cells up',
                                            onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow - 1),
                                        },
                                    ]
                                    : []), {
                                    type: 'item',
                                    icon: 'moveDown',
                                    label: 'Move cells down',
                                    onSelect: () => commitCellRangeMove(b, b.minCol, b.minRow + 1),
                                }, ...(b.minCol > 0
                                    ? [
                                        {
                                            type: 'item',
                                            icon: 'moveLeft',
                                            label: 'Move cells left',
                                            onSelect: () => commitCellRangeMove(b, b.minCol - 1, b.minRow),
                                        },
                                    ]
                                    : []), {
                                    type: 'item',
                                    icon: 'moveRight',
                                    label: 'Move cells right',
                                    onSelect: () => commitCellRangeMove(b, b.minCol + 1, b.minRow),
                                }, { type: 'divider' }, {
                                    type: 'item',
                                    icon: 'delete',
                                    label: `Delete ${rowRangeStr}`,
                                    danger: true,
                                    onSelect: () => handleDeleteRowsRange(b.minRow, selRows),
                                }, {
                                    type: 'item',
                                    icon: 'delete',
                                    label: `Delete ${colRangeStr}`,
                                    danger: true,
                                    onSelect: () => handleDeleteColsRange(b.minCol, selCols),
                                }, {
                                    type: 'item',
                                    icon: 'clear',
                                    label: selRows * selCols > 1 ? 'Clear cells' : 'Clear cell',
                                    shortcut: 'Del',
                                    onSelect: handleClearSelectedCells,
                                }, {
                                    type: 'item',
                                    icon: 'clearFormatting',
                                    label: 'Clear formatting',
                                    shortcut: 'Ctrl+\\',
                                    onSelect: clearFormattingOnSelection,
                                });
                            }
                            const ctxActions = [];
                            const itemNavIndexByRawIdx = {};
                            menuItems.forEach((entry, rawIdx) => {
                                if (entry.type === 'item') {
                                    itemNavIndexByRawIdx[rawIdx] = ctxActions.length;
                                    ctxActions.push(() => {
                                        setContextMenu(null);
                                        entry.onSelect();
                                        focusGridContainer();
                                    });
                                }
                            });
                            menuControllerRef.current = {
                                cols: 1,
                                actions: ctxActions,
                                close: () => {
                                    setContextMenu(null);
                                    focusGridContainer();
                                },
                            };
                            const winW = react_native_1.Platform.OS === 'web' ? (globalThis.window?.innerWidth || 1000) : windowWidth;
                            const winH = react_native_1.Platform.OS === 'web' ? (globalThis.window?.innerHeight || 720) : windowHeight;
                            // Smart placement: estimate the true menu height, then shift the menu
                            // UP whenever it would overflow the bottom of the screen (never off-screen).
                            const estHeight = Math.min(winH - 16, menuItems.reduce((sum, entry) => sum + (entry.type === 'divider' ? 9 : isCompact ? 44 : 34), 12));
                            const cardW = react_native_1.Platform.OS === 'web' ? 262 : Math.min(300, winW - 32);
                            const posX = Math.max(8, Math.min(winW - cardW - 8, contextMenu.x));
                            let posY = Math.max(8, contextMenu.y);
                            if (posY + estHeight > winH - 8) {
                                posY = Math.max(8, winH - 8 - estHeight);
                            }
                            const cardMaxH = Math.max(200, Math.min(estHeight, winH - 8 - posY));
                            return ((0, jsx_runtime_1.jsx)(react_native_1.Pressable, { onPress: (e) => e.stopPropagation(), style: [
                                    styles.contextMenuCard,
                                    {
                                        backgroundColor: palette.popoverBg,
                                        borderColor: palette.border,
                                    },
                                    react_native_1.Platform.OS !== 'web' && {
                                        width: cardW,
                                        maxHeight: cardMaxH,
                                    },
                                    react_native_1.Platform.OS === 'web' &&
                                        {
                                            position: 'fixed',
                                            left: posX,
                                            top: posY,
                                            maxHeight: cardMaxH,
                                            outlineStyle: 'none',
                                            outlineWidth: 0,
                                        },
                                ], children: (0, jsx_runtime_1.jsx)(react_native_1.ScrollView, { nestedScrollEnabled: true, keyboardShouldPersistTaps: "handled", style: { maxHeight: Math.max(160, cardMaxH - 12) }, ref: menuScrollRef, onLayout: (e) => {
                                        menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                    }, onScroll: (e) => {
                                        menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                    }, scrollEventThrottle: 16, showsVerticalScrollIndicator: true, children: menuItems.map((entry, idx) => {
                                        if (entry.type === 'divider') {
                                            return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: [styles.contextDivider, { backgroundColor: palette.border }] }, `div-${idx}`));
                                        }
                                        const navIdx = itemNavIndexByRawIdx[idx];
                                        const isFocused = navIdx !== undefined && menuFocusIdx === navIdx;
                                        return ((0, jsx_runtime_1.jsxs)(react_native_1.TouchableOpacity, { onPress: () => {
                                                // Ignore the compatibility click that follows a
                                                // long-press release on mobile web (menu opened during the hold).
                                                if (react_native_1.Platform.OS === 'web' && menuOpenedViaTouchRef.current && Date.now() - menuOpenedAtRef.current < 800)
                                                    return;
                                                setContextMenu(null);
                                                entry.onSelect();
                                                focusGridContainer();
                                            }, onLayout: (e) => {
                                                if (navIdx !== undefined) {
                                                    menuItemPosRef.current[navIdx] = {
                                                        y: e.nativeEvent.layout.y,
                                                        h: e.nativeEvent.layout.height,
                                                    };
                                                }
                                            }, ...(react_native_1.Platform.OS === 'web' && navIdx !== undefined
                                                ? { onMouseEnter: () => setMenuFocusIdx(navIdx) }
                                                : {}), style: [
                                                styles.contextMenuItem,
                                                isCompact && { minHeight: 44 },
                                                isFocused && { backgroundColor: palette.toolbarActiveBg },
                                            ], activeOpacity: 0.65, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.contextMenuLeft, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: styles.contextMenuIcon, children: (0, jsx_runtime_1.jsx)(icons_1.BahiMenuIcon, { name: entry.icon, size: 16, color: entry.danger
                                                                    ? '#ef4444'
                                                                    : isFocused
                                                                        ? palette.toolbarActiveText
                                                                        : palette.mutedText }) }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                                styles.contextMenuLabel,
                                                                {
                                                                    color: entry.danger
                                                                        ? '#ef4444'
                                                                        : isFocused
                                                                            ? palette.toolbarActiveText
                                                                            : palette.cellText,
                                                                },
                                                            ], children: entry.label })] }), react_native_1.Platform.OS === 'web' && entry.shortcut ? ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [
                                                        styles.contextMenuShortcut,
                                                        {
                                                            color: isFocused
                                                                ? palette.toolbarActiveText
                                                                : palette.mutedText,
                                                        },
                                                    ], children: entry.shortcut })) : null] }, `item-${idx}`));
                                    }) }) }));
                        })() }) })), react_native_1.Platform.OS === 'web' &&
                    tooltip &&
                    (() => {
                        const g = globalThis;
                        const winW = g.window?.innerWidth || 1200;
                        const w = tooltipWidth ?? tooltip.estW ?? 140;
                        const left = Math.max(8, Math.min(winW - w - 8, tooltip.x - w / 2));
                        return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { pointerEvents: "none", onLayout: (e) => {
                                const measured = e.nativeEvent.layout.width;
                                if (measured > 0 && Math.abs((tooltipWidth ?? 0) - measured) > 0.5) {
                                    setTooltipWidth(measured);
                                }
                            }, style: [
                                styles.tooltipBox,
                                {
                                    position: 'fixed',
                                    left,
                                    top: tooltip.y,
                                    backgroundColor: darkMode ? '#27272a' : '#18181b',
                                    borderColor: darkMode ? '#3f3f46' : '#27272a',
                                },
                            ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: styles.tooltipText, children: tooltip.label }), tooltip.shortcut ? ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: styles.tooltipShortcutBadge, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: styles.tooltipShortcutText, children: tooltip.shortcut }) })) : null] }));
                    })(), toolModal !== null &&
                    (() => {
                        // Register keyboard actions (ArrowUp/ArrowDown cycle, Enter activates)
                        // in the same visual order as the controls below.
                        const navActions = [];
                        const reg = (fn) => {
                            const i = navActions.length;
                            navActions.push(fn);
                            return i;
                        };
                        const navProps = (idx) => ({
                            onLayout: (e) => {
                                if (idx >= 0)
                                    menuItemPosRef.current[idx] = {
                                        y: e.nativeEvent.layout.y,
                                        h: e.nativeEvent.layout.height,
                                    };
                            },
                            ...(react_native_1.Platform.OS === 'web' && idx >= 0
                                ? { onMouseEnter: () => setMenuFocusIdx(idx) }
                                : {}),
                        });
                        let idxFindNext = -1, idxReplace = -1, idxReplaceAll = -1;
                        let idxFilterClear = -1, idxFilterApply = -1;
                        let idxCondApply = -1, idxValRemove = -1, idxValApply = -1;
                        let idxNoteOpen = -1, idxNoteSave = -1, idxNamedSave = -1;
                        let idxProtectToggle = -1, idxProtectAllow = -1;
                        let freezeBase = -1, condOpBase = -1, condColorBase = -1, condDelBase = -1;
                        let valTypeBase = -1, namedDelBase = -1, chartBase = -1, protectDelBase = -1, fontBase = -1;
                        const applyFilterAction = () => {
                            updateActiveSheet((s) => ({
                                ...s,
                                filterState: filterModalText.trim()
                                    ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                                    : null,
                            }), true);
                            closeTool();
                        };
                        const applyConditionalAction = () => {
                            if (condOperator !== 'duplicate' && !condValue.trim()) {
                                setToolError('Enter a value first.');
                                return;
                            }
                            const numericOps = ['gt', 'lt', 'gte', 'lte', 'between'];
                            const parsedVal = numericOps.includes(condOperator)
                                ? (0, formulaEngine_1.parseSpreadsheetNumber)(condValue)
                                : null;
                            const parsedVal2 = condOperator === 'between' ? (0, formulaEngine_1.parseSpreadsheetNumber)(condValue2) : null;
                            if (numericOps.includes(condOperator) && parsedVal === null) {
                                setToolError('Enter a valid number.');
                                return;
                            }
                            if (condOperator === 'between' && parsedVal2 === null) {
                                setToolError('Enter the second number.');
                                return;
                            }
                            setToolError('');
                            updateActiveSheet((s) => ({
                                ...s,
                                conditionalFormats: [
                                    ...(s.conditionalFormats || []),
                                    {
                                        id: `cf-${Date.now()}`,
                                        range: formatSelectionLabel(selectedCell, selectionEnd),
                                        operator: condOperator,
                                        value: parsedVal ?? condValue,
                                        value2: parsedVal2 ?? (condValue2 || undefined),
                                        bgColor: condColor,
                                        textColor: '#111827',
                                    },
                                ],
                            }), true);
                            closeTool();
                        };
                        const applyValidationAction = () => {
                            if (valType === 'list' && !valOptions.trim()) {
                                setToolError('Enter list options, separated by commas.');
                                return;
                            }
                            setToolError('');
                            const rule = {
                                type: valType,
                                options: valType === 'list'
                                    ? valOptions.split(',').map((o) => o.trim()).filter(Boolean)
                                    : undefined,
                                min: valMin.trim() ? (0, formulaEngine_1.parseSpreadsheetNumber)(valMin) ?? undefined : undefined,
                                max: valMax.trim() ? (0, formulaEngine_1.parseSpreadsheetNumber)(valMax) ?? undefined : undefined,
                            };
                            const ids = getSelectedCellIds(selectedCell, selectionEnd);
                            updateActiveSheet((s) => {
                                const next = { ...(s.dataValidations || {}) };
                                for (const id of ids)
                                    next[id] = rule;
                                return { ...s, dataValidations: next };
                            }, true);
                            closeTool();
                        };
                        const saveNoteAction = () => {
                            const rawLink = linkText.trim();
                            const normalizedLink = !rawLink
                                ? undefined
                                : /^https?:\/\//i.test(rawLink) || rawLink.startsWith('mailto:')
                                    ? rawLink
                                    : `https://${rawLink}`;
                            updateActiveSheet((s) => ({
                                ...s,
                                formats: {
                                    ...s.formats,
                                    [selectedCell]: {
                                        ...(s.formats[selectedCell] || {}),
                                        comment: noteText.trim() || undefined,
                                        hyperlink: normalizedLink,
                                    },
                                },
                            }), true);
                            closeTool();
                        };
                        const saveNamedAction = () => {
                            const nm = namedName.trim();
                            const rf = namedRefText.trim();
                            if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(nm) || (0, formulaEngine_1.parseCellId)(nm)) {
                                setToolError('Enter a valid name (letters, numbers, underscore; not like A1).');
                                return;
                            }
                            if (!rf || !parseRangeLabel(rf)) {
                                setToolError('Enter a valid cell or range reference (e.g. Sheet1!$A$1:$A$10).');
                                return;
                            }
                            setToolError('');
                            const next = { ...namedRangesRef.current, [nm]: rf };
                            namedRangesRef.current = next;
                            setNamedRanges(next);
                            pendingSaveRef.current = true;
                            closeTool();
                        };
                        if (toolModal === 'find') {
                            idxFindNext = reg(() => handleFindNext());
                            idxReplace = reg(() => handleReplace(false));
                            idxReplaceAll = reg(() => handleReplace(true));
                        }
                        else if (toolModal === 'filter') {
                            if (activeSheet.filterState?.text) {
                                idxFilterClear = reg(() => {
                                    updateActiveSheet((s) => ({ ...s, filterState: null }), true);
                                    closeTool();
                                });
                            }
                            idxFilterApply = reg(applyFilterAction);
                        }
                        else if (toolModal === 'freeze') {
                            freezeBase = navActions.length;
                            [0, 1, 2, 3].forEach((n) => reg(() => {
                                updateActiveSheet((s) => ({ ...s, freezeRows: n === 0 ? undefined : n }), true);
                                closeTool();
                            }));
                        }
                        else if (toolModal === 'conditional') {
                            condOpBase = navActions.length;
                            ['gt', 'lt', 'gte', 'lte', 'eq', 'between', 'contains', 'duplicate'].forEach((op) => reg(() => setCondOperator(op)));
                            condColorBase = navActions.length;
                            ['#dcfce7', '#fee2e2', '#dbeafe', '#fef9c3', '#f3e8ff', '#e5e7eb'].forEach((c) => reg(() => setCondColor(c)));
                            condDelBase = navActions.length;
                            (activeSheet.conditionalFormats || []).forEach((rule) => reg(() => updateActiveSheet((s) => ({
                                ...s,
                                conditionalFormats: (s.conditionalFormats || []).filter((r) => r.id !== rule.id),
                            }), true)));
                            idxCondApply = reg(applyConditionalAction);
                        }
                        else if (toolModal === 'validation') {
                            valTypeBase = navActions.length;
                            ['list', 'number', 'date', 'checkbox', 'textLength'].forEach((t) => reg(() => setValType(t)));
                            if (activeSheet.dataValidations?.[selectedCell]) {
                                idxValRemove = reg(() => {
                                    updateActiveSheet((s) => {
                                        const next = { ...(s.dataValidations || {}) };
                                        delete next[selectedCell];
                                        return { ...s, dataValidations: next };
                                    }, true);
                                    closeTool();
                                });
                            }
                            idxValApply = reg(applyValidationAction);
                        }
                        else if (toolModal === 'note') {
                            if (linkText.trim()) {
                                idxNoteOpen = reg(() => {
                                    const raw = linkText.trim();
                                    const url = /^https?:\/\//i.test(raw) || raw.startsWith('mailto:') ? raw : `https://${raw}`;
                                    react_native_1.Linking.openURL(url).catch(() => setToolError('Could not open this link.'));
                                });
                            }
                            idxNoteSave = reg(saveNoteAction);
                        }
                        else if (toolModal === 'named') {
                            namedDelBase = navActions.length;
                            Object.keys(namedRanges).forEach((name) => reg(() => {
                                const next = { ...namedRangesRef.current };
                                delete next[name];
                                namedRangesRef.current = next;
                                setNamedRanges(next);
                                pendingSaveRef.current = true;
                            }));
                            idxNamedSave = reg(saveNamedAction);
                        }
                        else if (toolModal === 'chart') {
                            chartBase = navActions.length;
                            reg(() => setChartType('bar'));
                            reg(() => setChartType('line'));
                        }
                        else if (toolModal === 'protect') {
                            idxProtectToggle = reg(() => {
                                updateActiveSheet((s) => ({
                                    ...s,
                                    sheetProtection: {
                                        locked: !(s.sheetProtection?.locked || false),
                                        allowedRanges: s.sheetProtection?.allowedRanges || [],
                                    },
                                }), true);
                                closeTool();
                            });
                            protectDelBase = navActions.length;
                            (activeSheet.sheetProtection?.allowedRanges || []).forEach((range) => reg(() => updateActiveSheet((s) => ({
                                ...s,
                                sheetProtection: {
                                    locked: s.sheetProtection?.locked || false,
                                    allowedRanges: (s.sheetProtection?.allowedRanges || []).filter((r) => r !== range),
                                },
                            }), true)));
                            idxProtectAllow = reg(() => {
                                const range = formatSelectionLabel(selectedCell, selectionEnd);
                                updateActiveSheet((s) => {
                                    const existing = s.sheetProtection?.allowedRanges || [];
                                    return {
                                        ...s,
                                        sheetProtection: {
                                            locked: s.sheetProtection?.locked || false,
                                            allowedRanges: existing.includes(range) ? existing : [...existing, range],
                                        },
                                    };
                                }, true);
                            });
                        }
                        else if (toolModal === 'font') {
                            fontBase = navActions.length;
                            [undefined, 'serif', 'sans-serif', 'monospace', 'Georgia'].forEach((v) => reg(() => {
                                applyFormatToSelection((f) => ({ ...f, fontFamily: v }));
                                closeTool();
                            }));
                        }
                        menuControllerRef.current = { cols: 1, actions: navActions, close: closeTool };
                        const cardW = Math.min(380, windowWidth - 16);
                        const winW2 = react_native_1.Platform.OS === 'web'
                            ? globalThis.window?.innerWidth || windowWidth
                            : windowWidth;
                        const winH2 = react_native_1.Platform.OS === 'web'
                            ? globalThis.window?.innerHeight || windowHeight
                            : windowHeight;
                        const estH = toolModal === 'conditional'
                            ? 480
                            : toolModal === 'chart'
                                ? 360
                                : toolModal === 'validation'
                                    ? 400
                                    : 340;
                        const anchorX = popoverAnchor?.x ?? 8;
                        const anchorY = popoverAnchor?.y ?? 56;
                        const maxModalH = react_native_1.Platform.OS !== 'web' && keyboardHeight > 0
                            ? Math.max(200, winH2 - keyboardHeight - 72)
                            : Math.min(500, winH2 - 24);
                        const cardLeft = react_native_1.Platform.OS === 'web'
                            ? Math.max(8, Math.min(Math.max(8, winW2 - cardW - 8), anchorX))
                            : Math.max(8, Math.round((winW2 - cardW) / 2));
                        const cardTop = Math.max(8, Math.min(Math.max(8, winH2 - Math.min(estH, maxModalH) - (react_native_1.Platform.OS !== 'web' ? keyboardHeight : 0) - 12), anchorY));
                        return ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Pressable, { style: react_native_1.Platform.OS === 'web'
                                        ? { position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, zIndex: 9998 }
                                        : { position: 'absolute', top: 0, left: 0, right: 0, bottom: 0, zIndex: 9998 }, onPress: closeTool }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                        styles.popoverCard,
                                        react_native_1.Platform.OS === 'web'
                                            ? {
                                                position: 'fixed',
                                                left: cardLeft,
                                                top: cardTop,
                                                width: cardW,
                                                zIndex: 9999,
                                                maxHeight: maxModalH,
                                            }
                                            : {
                                                position: 'absolute',
                                                left: cardLeft,
                                                top: cardTop,
                                                width: cardW,
                                                zIndex: 9999,
                                                maxHeight: maxModalH,
                                            },
                                        { backgroundColor: palette.popoverBg, borderColor: palette.border },
                                    ], children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.formulasHelpHeader, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText, flex: 1 }], children: toolModal === 'find'
                                                        ? 'Find & Replace'
                                                        : toolModal === 'filter'
                                                            ? 'AutoFilter'
                                                            : toolModal === 'freeze'
                                                                ? 'Freeze Panes'
                                                                : toolModal === 'conditional'
                                                                    ? 'Conditional Formatting'
                                                                    : toolModal === 'validation'
                                                                        ? 'Data Validation'
                                                                        : toolModal === 'note'
                                                                            ? 'Comment & Link'
                                                                            : toolModal === 'named'
                                                                                ? 'Named Ranges'
                                                                                : toolModal === 'chart'
                                                                                    ? 'Chart'
                                                                                    : toolModal === 'protect'
                                                                                        ? 'Protect Sheet'
                                                                                        : 'Font' }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                        closeTool();
                                                        setToolError('');
                                                    }, style: styles.helpCloseBtn, children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: palette.mutedText, size: 15 }) })] }), toolError ? ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ef4444', fontSize: 12, marginBottom: 8 }, children: toolError })) : null, react_native_1.Platform.OS === 'web' && ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 10.5, marginBottom: 8 }, children: "Up/Down navigate \u00B7 Enter select \u00B7 Esc close" })), (0, jsx_runtime_1.jsxs)(react_native_1.ScrollView, { ref: menuScrollRef, keyboardShouldPersistTaps: "handled", showsVerticalScrollIndicator: true, style: { flexShrink: 1 }, onLayout: (e) => {
                                                menuScrollViewportHRef.current = e.nativeEvent.layout.height;
                                            }, onScroll: (e) => {
                                                menuScrollOffsetRef.current = e.nativeEvent.contentOffset.y;
                                            }, scrollEventThrottle: 16, children: [toolModal === 'find' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: findText, onChangeText: setFindText, placeholder: "Find\u2026", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: replaceText, onChangeText: setReplaceText, placeholder: "Replace with\u2026", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 10 }, children: findText.trim() ? `${findMatches(findText).length} match(es) in this sheet` : 'Type to search this sheet' }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: handleFindNext, ...navProps(idxFindNext), style: [styles.renameCancelBtn, menuFocusIdx === idxFindNext && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontWeight: '600' }, children: "Find next" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleReplace(false), ...navProps(idxReplace), style: [styles.renameCancelBtn, menuFocusIdx === idxReplace && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontWeight: '600' }, children: "Replace" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => handleReplace(true), ...navProps(idxReplaceAll), style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxReplaceAll && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Replace all" }) })] })] })), toolModal === 'filter' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: `Show rows where column ${selectedParsed ? colLetters[selectedParsed.colIndex] : '?'} contains:` }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: filterModalText, onChangeText: setFilterModalText, placeholder: "Text to match\u2026", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, onSubmitEditing: () => {
                                                                updateActiveSheet((s) => ({
                                                                    ...s,
                                                                    filterState: filterModalText.trim()
                                                                        ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                                                                        : null,
                                                                }), true);
                                                                closeTool();
                                                            }, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [activeSheet.filterState?.text ? ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                        updateActiveSheet((s) => ({ ...s, filterState: null }), true);
                                                                        closeTool();
                                                                    }, ...navProps(idxFilterClear), style: [styles.renameCancelBtn, menuFocusIdx === idxFilterClear && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ef4444', fontWeight: '600' }, children: "Clear filter" }) })) : ((0, jsx_runtime_1.jsx)(react_native_1.View, {})), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                        updateActiveSheet((s) => ({
                                                                            ...s,
                                                                            filterState: filterModalText.trim()
                                                                                ? { colIndex: selectedParsed?.colIndex ?? 0, text: filterModalText.trim() }
                                                                                : null,
                                                                        }), true);
                                                                        closeTool();
                                                                    }, ...navProps(idxFilterApply), style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxFilterApply && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Apply" }) })] })] })), toolModal === 'freeze' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 10 }, children: "Frozen rows stay visible while you scroll down." }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { flexDirection: 'row', flexWrap: 'wrap', gap: 8 }, children: [
                                                                { n: 0, label: 'None' },
                                                                { n: 1, label: 'Top row' },
                                                                { n: 2, label: 'Top 2 rows' },
                                                                { n: 3, label: 'Top 3 rows' },
                                                            ].map(({ n, label }, chipIdx) => {
                                                                const isActive = freezeCount === n;
                                                                const navIdx = freezeBase + chipIdx;
                                                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), style: [
                                                                        styles.formulaCategoryChip,
                                                                        {
                                                                            backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                                                            borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                                                        },
                                                                        menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                                                    ], onPress: () => {
                                                                        updateActiveSheet((s) => ({ ...s, freezeRows: n === 0 ? undefined : n }), true);
                                                                        closeTool();
                                                                    }, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }, children: label }) }, label));
                                                            }) })] })), toolModal === 'conditional' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: `Applies to selection: ${formatSelectionLabel(selectedCell, selectionEnd)}` }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { flexDirection: 'row', flexWrap: 'wrap', gap: 8, marginBottom: 8 }, children: [
                                                                ['gt', '>'],
                                                                ['lt', '<'],
                                                                ['gte', '≥'],
                                                                ['lte', '≤'],
                                                                ['eq', '='],
                                                                ['between', 'Between'],
                                                                ['contains', 'Contains'],
                                                                ['duplicate', 'Duplicate'],
                                                            ].map(([op, label], chipIdx) => {
                                                                const isActive = condOperator === op;
                                                                const navIdx = condOpBase + chipIdx;
                                                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), style: [
                                                                        styles.formulaCategoryChip,
                                                                        {
                                                                            backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                                                            borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                                                        },
                                                                        menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                                                    ], onPress: () => setCondOperator(op), children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }, children: label }) }, op));
                                                            }) }), condOperator !== 'duplicate' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', gap: 8 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: condValue, onChangeText: setCondValue, placeholder: condOperator === 'contains' ? 'Text…' : 'Value…', placeholderTextColor: palette.mutedText, keyboardType: condOperator === 'contains' ? undefined : 'numeric', autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), condOperator === 'between' && ((0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: condValue2, onChangeText: setCondValue2, placeholder: "\u2026and\u2026", placeholderTextColor: palette.mutedText, keyboardType: "numeric", autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }))] })), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { flexDirection: 'row', gap: 8, marginBottom: 10 }, children: ['#dcfce7', '#fee2e2', '#dbeafe', '#fef9c3', '#f3e8ff', '#e5e7eb'].map((c, colorIdx) => {
                                                                const navIdx = condColorBase + colorIdx;
                                                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), onPress: () => setCondColor(c), style: [
                                                                        {
                                                                            width: 28,
                                                                            height: 28,
                                                                            borderRadius: 14,
                                                                            backgroundColor: c,
                                                                            borderWidth: condColor === c ? 2.5 : 1,
                                                                            borderColor: condColor === c ? resolvedAccent : palette.helpBorder,
                                                                        },
                                                                        menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 3 },
                                                                    ] }, c));
                                                            }) }), (activeSheet.conditionalFormats || []).map((rule, ruleIdx) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                styles.toolRuleRow,
                                                                { borderColor: palette.helpBorder },
                                                                menuFocusIdx === condDelBase + ruleIdx && { backgroundColor: palette.toolbarActiveBg },
                                                            ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, flex: 1 }, children: `${rule.range} ${rule.operator} ${String(rule.value ?? '')}` }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(condDelBase + ruleIdx), onPress: () => updateActiveSheet((s) => ({
                                                                        ...s,
                                                                        conditionalFormats: (s.conditionalFormats || []).filter((r) => r.id !== rule.id),
                                                                    }), true), children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: "#ef4444", size: 14 }) })] }, rule.id))), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => closeTool(), style: styles.renameCancelBtn, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontWeight: '600' }, children: "Cancel" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxCondApply), onPress: () => {
                                                                        if (condOperator !== 'duplicate' && !condValue.trim()) {
                                                                            setToolError('Enter a value first.');
                                                                            return;
                                                                        }
                                                                        const numericOps = ['gt', 'lt', 'gte', 'lte', 'between'];
                                                                        const parsedVal = numericOps.includes(condOperator)
                                                                            ? (0, formulaEngine_1.parseSpreadsheetNumber)(condValue)
                                                                            : null;
                                                                        const parsedVal2 = condOperator === 'between' ? (0, formulaEngine_1.parseSpreadsheetNumber)(condValue2) : null;
                                                                        if (numericOps.includes(condOperator) && parsedVal === null) {
                                                                            setToolError('Enter a valid number.');
                                                                            return;
                                                                        }
                                                                        if (condOperator === 'between' && parsedVal2 === null) {
                                                                            setToolError('Enter the second number.');
                                                                            return;
                                                                        }
                                                                        setToolError('');
                                                                        updateActiveSheet((s) => ({
                                                                            ...s,
                                                                            conditionalFormats: [
                                                                                ...(s.conditionalFormats || []),
                                                                                {
                                                                                    id: `cf-${Date.now()}`,
                                                                                    range: formatSelectionLabel(selectedCell, selectionEnd),
                                                                                    operator: condOperator,
                                                                                    value: parsedVal ?? condValue,
                                                                                    value2: parsedVal2 ?? (condValue2 || undefined),
                                                                                    bgColor: condColor,
                                                                                    textColor: '#111827',
                                                                                },
                                                                            ],
                                                                        }), true);
                                                                        closeTool();
                                                                    }, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxCondApply && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Apply rule" }) })] })] })), toolModal === 'validation' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: `For: ${formatSelectionLabel(selectedCell, selectionEnd)} — invalid typing is rejected.` }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { flexDirection: 'row', flexWrap: 'wrap', gap: 8, marginBottom: 8 }, children: [
                                                                ['list', 'List'],
                                                                ['number', 'Number'],
                                                                ['date', 'Date'],
                                                                ['checkbox', 'Checkbox'],
                                                                ['textLength', 'Text length'],
                                                            ].map(([t, label], chipIdx) => {
                                                                const isActive = valType === t;
                                                                const navIdx = valTypeBase + chipIdx;
                                                                return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), style: [
                                                                        styles.formulaCategoryChip,
                                                                        {
                                                                            backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                                                            borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                                                        },
                                                                        menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                                                    ], onPress: () => setValType(t), children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }, children: label }) }, t));
                                                            }) }), valType === 'list' && ((0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: valOptions, onChangeText: setValOptions, placeholder: "Paid, Pending, Failed", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] })), (valType === 'number' || valType === 'textLength') && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', gap: 8 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: valMin, onChangeText: setValMin, placeholder: valType === 'number' ? 'Min…' : 'Min chars…', placeholderTextColor: palette.mutedText, keyboardType: "numeric", autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: valMax, onChangeText: setValMax, placeholder: valType === 'number' ? 'Max…' : 'Max chars…', placeholderTextColor: palette.mutedText, keyboardType: "numeric", autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { flex: 1, color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] })] })), valType === 'date' && ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: "Accepts dates like 2026-12-14 or 12/14/2026." })), valType === 'checkbox' && ((0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: "A TRUE/FALSE checkbox bar appears above the grid when this cell is selected." })), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [activeSheet.dataValidations?.[selectedCell] ? ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxValRemove), onPress: () => {
                                                                        updateActiveSheet((s) => {
                                                                            const next = { ...(s.dataValidations || {}) };
                                                                            delete next[selectedCell];
                                                                            return { ...s, dataValidations: next };
                                                                        }, true);
                                                                        closeTool();
                                                                    }, style: [styles.renameCancelBtn, menuFocusIdx === idxValRemove && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ef4444', fontWeight: '600' }, children: "Remove" }) })) : ((0, jsx_runtime_1.jsx)(react_native_1.View, {})), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxValApply), onPress: () => {
                                                                        if (valType === 'list' && !valOptions.trim()) {
                                                                            setToolError('Enter list options, separated by commas.');
                                                                            return;
                                                                        }
                                                                        setToolError('');
                                                                        const rule = {
                                                                            type: valType,
                                                                            options: valType === 'list'
                                                                                ? valOptions.split(',').map((o) => o.trim()).filter(Boolean)
                                                                                : undefined,
                                                                            min: valMin.trim() ? (0, formulaEngine_1.parseSpreadsheetNumber)(valMin) ?? undefined : undefined,
                                                                            max: valMax.trim() ? (0, formulaEngine_1.parseSpreadsheetNumber)(valMax) ?? undefined : undefined,
                                                                        };
                                                                        const ids = getSelectedCellIds(selectedCell, selectionEnd);
                                                                        updateActiveSheet((s) => {
                                                                            const next = { ...(s.dataValidations || {}) };
                                                                            for (const id of ids)
                                                                                next[id] = rule;
                                                                            return { ...s, dataValidations: next };
                                                                        }, true);
                                                                        closeTool();
                                                                    }, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxValApply && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Apply" }) })] })] })), toolModal === 'note' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: `For cell: ${selectedCell}` }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: noteText, onChangeText: setNoteText, placeholder: "Comment / note\u2026", placeholderTextColor: palette.mutedText, multiline: true, style: [styles.renameInput, isCompact && { fontSize: 16 }, { minHeight: 64, textAlignVertical: 'top', color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: linkText, onChangeText: setLinkText, placeholder: "https://\u2026 (optional link)", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, keyboardType: "url", style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [linkText.trim() ? ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => {
                                                                        const raw = linkText.trim();
                                                                        const url = /^https?:\/\//i.test(raw) || raw.startsWith('mailto:') ? raw : `https://${raw}`;
                                                                        react_native_1.Linking.openURL(url).catch(() => setToolError('Could not open this link.'));
                                                                    }, ...navProps(idxNoteOpen), style: [styles.renameCancelBtn, menuFocusIdx === idxNoteOpen && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: resolvedAccent, fontWeight: '600' }, children: "Open link" }) })) : ((0, jsx_runtime_1.jsx)(react_native_1.View, {})), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxNoteSave), onPress: () => {
                                                                        const rawLink = linkText.trim();
                                                                        const normalizedLink = !rawLink
                                                                            ? undefined
                                                                            : /^https?:\/\//i.test(rawLink) || rawLink.startsWith('mailto:')
                                                                                ? rawLink
                                                                                : `https://${rawLink}`;
                                                                        updateActiveSheet((s) => ({
                                                                            ...s,
                                                                            formats: {
                                                                                ...s.formats,
                                                                                [selectedCell]: {
                                                                                    ...(s.formats[selectedCell] || {}),
                                                                                    comment: noteText.trim() || undefined,
                                                                                    hyperlink: normalizedLink,
                                                                                },
                                                                            },
                                                                        }), true);
                                                                        closeTool();
                                                                    }, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxNoteSave && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Save" }) })] })] })), toolModal === 'named' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 8 }, children: "Use it in formulas like =SUM(Sales)" }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: namedName, onChangeText: setNamedName, placeholder: "Name e.g. Sales", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { value: namedRefText, onChangeText: setNamedRefText, placeholder: "Sheet1!$A$1:$A$10", placeholderTextColor: palette.mutedText, autoCapitalize: "none", autoCorrect: false, style: [styles.renameInput, isCompact && { fontSize: 16 }, { color: palette.cellText, borderColor: palette.helpBorder, backgroundColor: palette.inputBg, marginBottom: 8 }] }), Object.entries(namedRanges).map(([name, ref], nameIdx) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                styles.toolRuleRow,
                                                                { borderColor: palette.helpBorder },
                                                                menuFocusIdx === namedDelBase + nameIdx && { backgroundColor: palette.toolbarActiveBg },
                                                            ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, flex: 1 }, children: `${name} = ${ref}` }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(namedDelBase + nameIdx), onPress: () => {
                                                                        const next = { ...namedRangesRef.current };
                                                                        delete next[name];
                                                                        namedRangesRef.current = next;
                                                                        setNamedRanges(next);
                                                                        pendingSaveRef.current = true;
                                                                    }, children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: "#ef4444", size: 14 }) })] }, name))), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => closeTool(), style: styles.renameCancelBtn, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontWeight: '600' }, children: "Cancel" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxNamedSave), onPress: () => {
                                                                        const nm = namedName.trim();
                                                                        const rf = namedRefText.trim();
                                                                        if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(nm) || (0, formulaEngine_1.parseCellId)(nm)) {
                                                                            setToolError('Enter a valid name (letters, numbers, underscore; not like A1).');
                                                                            return;
                                                                        }
                                                                        if (!rf || !parseRangeLabel(rf)) {
                                                                            setToolError('Enter a valid cell or range reference (e.g. Sheet1!$A$1:$A$10).');
                                                                            return;
                                                                        }
                                                                        setToolError('');
                                                                        const next = { ...namedRangesRef.current, [nm]: rf };
                                                                        namedRangesRef.current = next;
                                                                        setNamedRanges(next);
                                                                        pendingSaveRef.current = true;
                                                                        closeTool();
                                                                    }, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }, menuFocusIdx === idxNamedSave && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Save name" }) })] })] })), toolModal === 'chart' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', gap: 8, alignItems: 'center', marginBottom: 10 }, children: [['bar', 'line'].map((t, chartIdx) => {
                                                                    const isActive = chartType === t;
                                                                    const navIdx = chartBase + chartIdx;
                                                                    return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), style: [
                                                                            styles.formulaCategoryChip,
                                                                            {
                                                                                backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                                                                borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                                                            },
                                                                            menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                                                        ], onPress: () => setChartType(t), children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: isActive ? '#ffffff' : palette.cellText, fontSize: 12, fontWeight: '700' }, children: t === 'bar' ? 'Bar' : 'Line' }) }, t));
                                                                }), (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, flex: 1 }, children: chartSelectionLabel })] }), (() => {
                                                            const b = selectionBounds;
                                                            if (!b)
                                                                return (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12 }, children: "Select cells first." });
                                                            const vals = [];
                                                            for (let r = b.minRow; r <= b.maxRow; r++) {
                                                                for (let c = b.minCol; c <= b.maxCol; c++) {
                                                                    const id = `${(0, formulaEngine_1.colIndexToLetter)(c)}${r}`;
                                                                    const n = (0, formulaEngine_1.parseSpreadsheetNumber)(computedValues[id] ?? data[id] ?? '');
                                                                    if (n !== null)
                                                                        vals.push({ id, value: n });
                                                                }
                                                            }
                                                            if (vals.length === 0) {
                                                                return (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12 }, children: "Select numbers first, then open Chart." });
                                                            }
                                                            const maxAbs = Math.max(...vals.map((v) => Math.abs(v.value)), 1);
                                                            return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                                                            height: 180,
                                                                            flexDirection: 'row',
                                                                            alignItems: 'flex-end',
                                                                            gap: 4,
                                                                            borderBottomWidth: 1,
                                                                            borderBottomColor: palette.helpBorder,
                                                                            paddingHorizontal: 4,
                                                                        }, children: vals.map((v, idx) => {
                                                                            const pct = Math.max(4, Math.round((Math.abs(v.value) / maxAbs) * 100));
                                                                            return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flex: 1, alignItems: 'center', justifyContent: 'flex-end', height: '100%' }, children: [chartType === 'line' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                                                                            position: 'absolute',
                                                                                            bottom: `${pct}%`,
                                                                                            width: 8,
                                                                                            height: 8,
                                                                                            borderRadius: 4,
                                                                                            backgroundColor: resolvedAccent,
                                                                                        } })), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                                                                                            width: '100%',
                                                                                            height: `${pct}%`,
                                                                                            backgroundColor: resolvedAccent,
                                                                                            opacity: chartType === 'line' ? 0.25 : 0.85,
                                                                                            borderTopLeftRadius: 3,
                                                                                            borderTopRightRadius: 3,
                                                                                        } })] }, `${v.id}-${idx}`));
                                                                        }) }), (0, jsx_runtime_1.jsxs)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 11, marginTop: 6 }, children: [vals.slice(0, 8).map((v) => `${v.id}: ${v.value}`).join('  ·  '), vals.length > 8 ? `  ·  +${vals.length - 8} more` : ''] })] }));
                                                        })()] })), toolModal === 'protect' && ((0, jsx_runtime_1.jsxs)(react_native_1.View, { children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontSize: 12, marginBottom: 10 }, children: activeSheet.sheetProtection?.locked
                                                                ? 'Sheet is locked in this editor: typing in locked cells is blocked. Allowed ranges stay editable.'
                                                                : 'Sheet is unlocked. Lock it, then allow only some ranges to stay editable.' }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxProtectToggle), onPress: () => updateActiveSheet((s) => ({
                                                                ...s,
                                                                sheetProtection: {
                                                                    locked: !(s.sheetProtection?.locked || false),
                                                                    allowedRanges: s.sheetProtection?.allowedRanges || [],
                                                                },
                                                            }), true), style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent, alignSelf: 'flex-start', marginBottom: 10 }, menuFocusIdx === idxProtectToggle && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: activeSheet.sheetProtection?.locked ? 'Unlock sheet' : 'Lock sheet' }) }), (activeSheet.sheetProtection?.allowedRanges || []).map((range, protIdx) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: [
                                                                styles.toolRuleRow,
                                                                { borderColor: palette.helpBorder },
                                                                menuFocusIdx === protectDelBase + protIdx && { backgroundColor: palette.toolbarActiveBg },
                                                            ], children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontSize: 12, flex: 1 }, children: range }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(protectDelBase + protIdx), onPress: () => updateActiveSheet((s) => ({
                                                                        ...s,
                                                                        sheetProtection: {
                                                                            locked: s.sheetProtection?.locked || false,
                                                                            allowedRanges: (s.sheetProtection?.allowedRanges || []).filter((r) => r !== range),
                                                                        },
                                                                    }), true), children: (0, jsx_runtime_1.jsx)(icons_1.CloseIcon, { color: "#ef4444", size: 14 }) })] }, range))), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(idxProtectAllow), onPress: () => {
                                                                const range = formatSelectionLabel(selectedCell, selectionEnd);
                                                                updateActiveSheet((s) => {
                                                                    const existing = s.sheetProtection?.allowedRanges || [];
                                                                    return {
                                                                        ...s,
                                                                        sheetProtection: {
                                                                            locked: s.sheetProtection?.locked || false,
                                                                            allowedRanges: existing.includes(range) ? existing : [...existing, range],
                                                                        },
                                                                    };
                                                                }, true);
                                                            }, style: [styles.renameCancelBtn, { alignSelf: 'flex-start' }, menuFocusIdx === idxProtectAllow && { backgroundColor: palette.toolbarActiveBg }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.cellText, fontWeight: '600' }, children: `Allow editing: ${formatSelectionLabel(selectedCell, selectionEnd)}` }) })] })), toolModal === 'font' && ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: { flexDirection: 'row', flexWrap: 'wrap', gap: 8 }, children: [
                                                        ['Default', undefined],
                                                        ['Serif', 'serif'],
                                                        ['Sans', 'sans-serif'],
                                                        ['Mono', 'monospace'],
                                                        ['Georgia', 'Georgia'],
                                                    ].map(([label, value], fontIdx) => {
                                                        const isActive = (formats[selectedCell]?.fontFamily || undefined) === value;
                                                        const navIdx = fontBase + fontIdx;
                                                        return ((0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { ...navProps(navIdx), style: [
                                                                styles.formulaCategoryChip,
                                                                {
                                                                    backgroundColor: isActive ? resolvedAccent : palette.toolbarBtnBg,
                                                                    borderColor: isActive ? resolvedAccent : palette.helpBorder,
                                                                },
                                                                menuFocusIdx === navIdx && { borderColor: resolvedAccent, borderWidth: 2 },
                                                            ], onPress: () => {
                                                                applyFormatToSelection((f) => ({ ...f, fontFamily: value }));
                                                                closeTool();
                                                            }, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: {
                                                                    color: isActive ? '#ffffff' : palette.cellText,
                                                                    fontSize: 13,
                                                                    fontWeight: '700',
                                                                    fontFamily: value,
                                                                }, children: label }) }, label));
                                                    }) }))] })] })] }));
                    })(), renamingSheetId && ((0, jsx_runtime_1.jsx)(react_native_1.Modal, { transparent: true, animationType: "fade", visible: true, onRequestClose: () => setRenamingSheetId(null), children: (0, jsx_runtime_1.jsx)(react_native_1.KeyboardAvoidingView, { behavior: react_native_1.Platform.OS === 'ios' ? 'padding' : undefined, style: { flex: 1 }, children: (0, jsx_runtime_1.jsx)(react_native_1.Pressable, { style: styles.modalBackdrop, onPress: () => setRenamingSheetId(null), children: (0, jsx_runtime_1.jsxs)(react_native_1.Pressable, { style: [
                                    styles.popoverCard,
                                    {
                                        width: Math.min(280, windowWidth - 48),
                                        backgroundColor: palette.popoverBg,
                                        borderColor: palette.border,
                                    },
                                ], onPress: (e) => e.stopPropagation(), children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: [styles.popoverTitle, { color: palette.cellText }], children: "Rename Sheet" }), (0, jsx_runtime_1.jsx)(react_native_1.TextInput, { autoFocus: true, value: renameText, onChangeText: setRenameText, onSubmitEditing: handleCommitRename, style: [
                                            styles.renameInput, isCompact && { fontSize: 16 },
                                            {
                                                color: palette.cellText,
                                                borderColor: resolvedAccent,
                                                backgroundColor: palette.inputBg,
                                            },
                                        ] }), (0, jsx_runtime_1.jsxs)(react_native_1.View, { style: styles.renameActions, children: [(0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: () => setRenamingSheetId(null), style: styles.renameCancelBtn, children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: palette.mutedText, fontWeight: '600' }, children: "Cancel" }) }), (0, jsx_runtime_1.jsx)(react_native_1.TouchableOpacity, { onPress: handleCommitRename, style: [styles.renameSaveBtn, { backgroundColor: resolvedAccent }], children: (0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color: '#ffffff', fontWeight: '600' }, children: "Save" }) })] })] }) }) }) }))] }) }));
});
exports.BahiSpreadsheet.displayName = 'BahiSpreadsheet';
const styles = react_native_1.StyleSheet.create({
    container: {
        flex: 1,
    },
    toolbarBar: {
        flexDirection: 'row',
        alignItems: 'center',
        borderBottomWidth: 1,
        paddingHorizontal: 10,
        paddingVertical: 7,
        gap: 8,
    },
    toolbarScrollContent: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 5,
        paddingRight: 6,
    },
    toolBtn: {
        minWidth: 34,
        height: 34,
        borderRadius: 7,
        borderWidth: 0,
        backgroundColor: 'transparent',
        alignItems: 'center',
        justifyContent: 'center',
        paddingHorizontal: 6,
    },
    toolGroupBtn: {
        height: 34,
        borderRadius: 7,
        borderWidth: 0,
        backgroundColor: 'transparent',
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'center',
        gap: 5,
        paddingHorizontal: 10,
    },
    toolGroupLabel: {
        fontSize: 13,
        fontWeight: '600',
    },
    toolGroupActiveDot: {
        width: 5,
        height: 5,
        borderRadius: 2.5,
    },
    toolWideBtn: {
        height: 34,
        borderRadius: 7,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
        paddingHorizontal: 10,
    },
    toolDisabled: {
        opacity: 0.38,
    },
    toolSymbol: {
        fontSize: 17,
        fontWeight: '600',
    },
    toolText: {
        fontSize: 15,
        fontWeight: '700',
    },
    toolTextSmall: {
        fontSize: 13,
        fontWeight: '700',
    },
    toolTextTiny: {
        fontSize: 12,
        fontWeight: '700',
    },
    toolLabel: {
        fontSize: 12.5,
        fontWeight: '600',
    },
    toolDivider: {
        width: 1,
        height: 22,
        marginHorizontal: 4,
    },
    alignIconWrap: {
        width: 15,
        height: 12,
        justifyContent: 'space-between',
    },
    alignLineLong: {
        width: 15,
        height: 2,
        borderRadius: 1,
    },
    alignLineShort: {
        width: 10,
        height: 2,
        borderRadius: 1,
    },
    fontSizeGroup: {
        flexDirection: 'row',
        alignItems: 'center',
        height: 34,
        borderRadius: 7,
        borderWidth: 0,
        backgroundColor: 'transparent',
        paddingHorizontal: 3,
        gap: 2,
    },
    fontSizeStepBtn: {
        width: 24,
        height: 28,
        alignItems: 'center',
        justifyContent: 'center',
    },
    fontSizeValBox: {
        minWidth: 28,
        height: 24,
        alignItems: 'center',
        justifyContent: 'center',
        paddingHorizontal: 4,
    },
    fontSizeNum: {
        fontSize: 12.5,
        fontWeight: '700',
    },
    colorBtnInner: {
        alignItems: 'center',
        justifyContent: 'center',
    },
    colorUnderline: {
        width: 15,
        height: 3,
        borderRadius: 1,
        marginTop: 1,
    },
    themeIconBtn: {
        width: 36,
        height: 36,
        borderRadius: 18,
        borderWidth: 0,
        backgroundColor: 'transparent',
        alignItems: 'center',
        justifyContent: 'center',
    },
    themeIconGlyph: {
        fontSize: 17,
        fontWeight: '700',
    },
    toolbarRestorePill: {
        position: 'absolute',
        right: 12,
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        height: 34,
        paddingHorizontal: 12,
        borderRadius: 17,
        borderWidth: 1,
        zIndex: 60,
        elevation: 6,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 2 },
        shadowOpacity: 0.18,
        shadowRadius: 6,
    },
    toolbarRestorePillText: {
        fontSize: 12,
        fontWeight: '700',
    },
    formulasHelpBanner: {
        borderBottomWidth: 1,
        paddingHorizontal: 12,
        paddingVertical: 8,
    },
    formulasHelpHeader: {
        flexDirection: 'row',
        justifyContent: 'space-between',
        alignItems: 'center',
        marginBottom: 6,
    },
    formulasHelpTitle: {
        fontSize: 12.5,
        fontWeight: '700',
        flex: 1,
        marginRight: 8,
    },
    helpCloseBtn: {
        padding: 4,
    },
    formulasHelpList: {
        maxHeight: 260,
    },
    formulasHelpScroll: {
        flexDirection: 'row',
        flexWrap: 'wrap',
        gap: 8,
        paddingBottom: 4,
        paddingRight: 6,
    },
    formulaSearchInput: {
        borderWidth: 1,
        borderRadius: 7,
        paddingHorizontal: 10,
        paddingVertical: 6,
        fontSize: 13,
        marginBottom: 8,
    },
    formulaHelpEmpty: {
        fontSize: 12.5,
        paddingVertical: 12,
        alignSelf: 'stretch',
        textAlign: 'center',
    },
    formulaHelpChip: {
        borderWidth: 1,
        borderRadius: 7,
        paddingHorizontal: 10,
        paddingVertical: 6,
        flexBasis: 200,
        flexGrow: 1,
        maxWidth: 300,
    },
    formulaHelpSig: {
        fontSize: 12,
        fontWeight: '700',
    },
    formulaHelpDesc: {
        fontSize: 11,
        marginTop: 2,
    },
    formulaCategoryRow: {
        flexDirection: 'row',
        gap: 6,
        paddingRight: 8,
        alignItems: 'center',
    },
    formulaCategoryChip: {
        borderWidth: 1,
        borderRadius: 14,
        paddingHorizontal: 10,
        paddingVertical: 5,
    },
    validationBar: {
        borderBottomWidth: 1,
        paddingHorizontal: 10,
        paddingVertical: 6,
        maxHeight: 44,
    },
    toolRuleRow: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 8,
        borderWidth: 1,
        borderRadius: 7,
        paddingHorizontal: 10,
        paddingVertical: 7,
        marginBottom: 6,
    },
    formulaBar: {
        height: 40,
        flexDirection: 'row',
        alignItems: 'center',
        borderBottomWidth: 1,
        paddingHorizontal: 14,
        gap: 0,
    },
    nameBoxContainer: {
        width: 76,
        height: 24,
        borderWidth: 0,
        borderRightWidth: 1,
        borderRightColor: 'transparent',
        alignItems: 'center',
        justifyContent: 'center',
        paddingHorizontal: 2,
        marginRight: 2,
    },
    nameBoxInput: {
        width: '100%',
        fontSize: 13,
        fontWeight: '600',
        textAlign: 'center',
        padding: 0,
    },
    fxLabel: {
        width: 30,
        textAlign: 'center',
        fontSize: 14,
        fontStyle: 'italic',
        fontWeight: '700',
        fontFamily: react_native_1.Platform.OS === 'ios' ? 'Georgia' : 'serif',
    },
    formulaInputBox: {
        flex: 1,
        height: 36,
        borderWidth: 0,
        borderBottomWidth: 1,
        borderBottomColor: 'transparent',
        justifyContent: 'center',
        paddingHorizontal: 8,
    },
    formulaInput: {
        width: '100%',
        fontSize: 13.5,
        padding: 0,
    },
    formulaResultPill: {
        marginLeft: 8,
        paddingHorizontal: 10,
        paddingVertical: 4,
        borderRadius: 12,
        maxWidth: 170,
    },
    formulaResultText: {
        fontSize: 12,
        fontWeight: '700',
    },
    formulaDoneBtn: {
        marginLeft: 6,
        width: 28,
        height: 28,
        borderRadius: 6,
        alignItems: 'center',
        justifyContent: 'center',
    },
    formulaRestoreBtn: {
        marginLeft: 6,
        height: 28,
        paddingHorizontal: 8,
        borderRadius: 6,
        borderWidth: 1,
        flexDirection: 'row',
        alignItems: 'center',
        gap: 4,
    },
    gridArea: {
        flex: 1,
        flexDirection: 'row',
        overflow: 'hidden',
    },
    rowHeaderCol: {
        zIndex: 2,
    },
    cornerHeader: {
        borderRightWidth: 1,
        borderBottomWidth: 1,
        borderStyle: 'solid',
        alignItems: 'center',
        justifyContent: 'center',
    },
    cornerLabel: {
        fontSize: 11,
        fontWeight: '700',
    },
    rowHeaderCell: {
        borderRightWidth: 1,
        borderBottomWidth: 1,
        borderStyle: 'solid',
        alignItems: 'center',
        justifyContent: 'center',
        position: 'relative',
        ...(react_native_1.Platform.OS === 'web' && { userSelect: 'none' }),
    },
    rowCaretBtn: {
        position: 'absolute',
        right: 2,
        width: 14,
        height: 14,
        borderRadius: 7,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    rowCaretGlyph: {
        fontSize: 8.5,
        fontWeight: '700',
        lineHeight: 10,
    },
    horizontalScroll: {
        flex: 1,
    },
    touchSelectingPill: {
        position: 'absolute',
        top: 8,
        right: 12,
        paddingHorizontal: 10,
        paddingVertical: 5,
        borderRadius: 14,
        borderWidth: 1,
        zIndex: 50,
        elevation: 6,
    },
    touchSelectingPillText: {
        fontSize: 11.5,
        fontWeight: '700',
    },
    colHeaderCell: {
        borderRightWidth: 1,
        borderBottomWidth: 1,
        borderStyle: 'solid',
        alignItems: 'center',
        justifyContent: 'center',
        position: 'relative',
        ...(react_native_1.Platform.OS === 'web' && { userSelect: 'none' }),
    },
    colCaretBtn: {
        position: 'absolute',
        right: 4,
        width: 18,
        height: 18,
        borderRadius: 9,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    colCaretGlyph: {
        fontSize: 10,
        fontWeight: '700',
        lineHeight: 12,
    },
    headerText: {
        fontSize: 12.5,
        fontWeight: '600',
    },
    headerTextBold: {
        fontWeight: '800',
    },
    gridVerticalPadding: {
        paddingBottom: 28,
    },
    row: {
        flexDirection: 'row',
    },
    cell: {
        borderRightWidth: 1,
        borderBottomWidth: 1,
        borderStyle: 'solid',
        justifyContent: 'center',
        paddingHorizontal: 7,
        position: 'relative',
    },
    cellText: {
        width: '100%',
    },
    inlineInput: {
        width: '100%',
        height: '100%',
        padding: 0,
        margin: 0,
    },
    fillHandle: {
        position: 'absolute',
        right: -4,
        bottom: -4,
        width: 9,
        height: 9,
        borderRadius: 4.5,
        borderWidth: 1.5,
        zIndex: 30,
    },
    sheetBar: {
        height: 46,
        borderTopWidth: 1,
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        paddingHorizontal: 10,
        gap: 8,
    },
    sheetBarCompactWrap: {
        borderTopWidth: 1,
    },
    sheetCompactTopRow: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        paddingHorizontal: 10,
        paddingVertical: 6,
        borderBottomWidth: 1,
        gap: 8,
    },
    sheetCompactStatsRow: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        flex: 1,
        minWidth: 0,
    },
    sheetCompactTabRow: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        paddingHorizontal: 10,
        paddingTop: 8,
        paddingBottom: react_native_1.Platform.OS === 'android' ? 24 : react_native_1.Platform.OS === 'ios' ? 14 : 10,
    },
    sheetIconBtnCompact: {
        width: 36,
        height: 36,
        borderRadius: 8,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    sheetTabCompact: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        paddingHorizontal: 14,
        paddingVertical: 8,
        borderRadius: 8,
        borderWidth: 1,
    },
    adderBtnCompact: {
        height: 30,
        paddingHorizontal: 11,
        borderRadius: 7,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    sheetBarLeft: {
        flex: 1,
        flexDirection: 'row',
        alignItems: 'center',
        gap: 5,
    },
    sheetIconBtn: {
        width: 30,
        height: 30,
        borderRadius: 6,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    sheetIconText: {
        fontSize: 17,
        fontWeight: '600',
    },
    sheetTabsScroll: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        paddingHorizontal: 2,
    },
    sheetTab: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        paddingHorizontal: 12,
        paddingVertical: 6,
        borderRadius: 7,
        borderWidth: 1,
    },
    sheetTabDot: {
        fontSize: 12,
    },
    sheetTabText: {
        fontSize: 13,
    },
    sheetTabCaret: {
        fontSize: 11,
    },
    sheetBarRight: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 8,
    },
    rangeStatsPill: {
        paddingHorizontal: 10,
        paddingVertical: 5,
        borderRadius: 12,
    },
    rangeStatsText: {
        fontSize: 11.5,
        fontWeight: '700',
    },
    rowColAdder: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 5,
    },
    adderLabel: {
        fontSize: 11.5,
        fontWeight: '600',
        marginRight: 2,
    },
    adderInput: {
        width: 44,
        height: 28,
        borderRadius: 6,
        borderWidth: 1,
        textAlign: 'center',
        fontSize: 12,
        fontWeight: '600',
        padding: 0,
    },
    adderBtn: {
        height: 28,
        paddingHorizontal: 9,
        borderRadius: 6,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
    },
    adderBtnText: {
        fontSize: 12,
        fontWeight: '600',
    },
    modalBackdrop: {
        flex: 1,
        backgroundColor: 'rgba(0,0,0,0.32)',
        justifyContent: 'center',
        alignItems: 'center',
        padding: 20,
    },
    popoverCard: {
        borderRadius: 10,
        borderWidth: 1,
        padding: 14,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 6 },
        shadowOpacity: 0.2,
        shadowRadius: 14,
        elevation: 10,
    },
    popoverHeaderRow: {
        flexDirection: 'row',
        justifyContent: 'space-between',
        alignItems: 'center',
        marginBottom: 8,
    },
    popoverTitle: {
        fontSize: 13.5,
        fontWeight: '700',
        marginBottom: 8,
    },
    popoverRow: {
        paddingHorizontal: 10,
        paddingVertical: 9,
        borderRadius: 6,
    },
    sheetListRow: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        gap: 8,
    },
    sheetListLeft: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 8,
        flex: 1,
        minWidth: 0,
    },
    popoverRowText: {
        fontSize: 13,
        fontWeight: '500',
    },
    bordersGrid: {
        flexDirection: 'row',
        flexWrap: 'wrap',
        gap: 6,
    },
    borderPresetBtn: {
        width: 45,
        height: 44,
        borderRadius: 7,
        borderWidth: 1,
        alignItems: 'center',
        justifyContent: 'center',
        gap: 2,
    },
    borderPresetLabel: {
        fontSize: 9.5,
        fontWeight: '600',
    },
    borderDiagWrap: {
        width: 18,
        height: 18,
        position: 'relative',
    },
    borderDiagBase: {
        position: 'absolute',
        inset: 0,
        borderWidth: 1,
        borderStyle: 'solid',
        opacity: 0.45,
    },
    borderDiagGuideH: {
        position: 'absolute',
        left: 0,
        right: 0,
        top: 8,
        height: 1,
        opacity: 0.45,
    },
    borderDiagGuideV: {
        position: 'absolute',
        top: 0,
        bottom: 0,
        left: 8,
        width: 1,
        opacity: 0.45,
    },
    borderDiagTop: {
        position: 'absolute',
        left: 0,
        right: 0,
        top: 0,
        height: 2,
    },
    borderDiagBottom: {
        position: 'absolute',
        left: 0,
        right: 0,
        bottom: 0,
        height: 2,
    },
    borderDiagLeft: {
        position: 'absolute',
        top: 0,
        bottom: 0,
        left: 0,
        width: 2,
    },
    borderDiagRight: {
        position: 'absolute',
        top: 0,
        bottom: 0,
        right: 0,
        width: 2,
    },
    borderDiagInnerH: {
        position: 'absolute',
        left: 0,
        right: 0,
        top: 8,
        height: 2,
    },
    borderDiagInnerV: {
        position: 'absolute',
        top: 0,
        bottom: 0,
        left: 8,
        width: 2,
    },
    borderDiagSlash: {
        position: 'absolute',
        left: -1,
        right: -1,
        top: 8,
        height: 2,
        transform: [{ rotate: '-45deg' }],
    },
    sheetMenuCard: {
        width: 212,
        borderRadius: 8,
        borderWidth: 1,
        paddingVertical: 6,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 6 },
        shadowOpacity: 0.18,
        shadowRadius: 14,
        elevation: 12,
    },
    sheetMenuItem: {
        paddingHorizontal: 14,
        paddingVertical: 9,
    },
    sheetMenuRowSpread: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
    },
    sheetMenuColorLabel: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 8,
    },
    sheetColorPreviewDot: {
        width: 10,
        height: 10,
        borderRadius: 5,
    },
    sheetMenuText: {
        fontSize: 13.5,
        fontWeight: '500',
    },
    sheetColorSubGrid: {
        flexDirection: 'row',
        flexWrap: 'wrap',
        gap: 6,
        paddingHorizontal: 12,
        paddingVertical: 8,
        borderTopWidth: 1,
        borderBottomWidth: 1,
        alignItems: 'center',
    },
    sheetColorResetBtn: {
        paddingHorizontal: 8,
        paddingVertical: 4,
        borderRadius: 5,
        borderWidth: 1,
    },
    paletteGrid: {
        flexDirection: 'row',
        flexWrap: 'wrap',
        gap: 6,
    },
    colorSwatch: {
        width: 24,
        height: 24,
        borderRadius: 5,
        borderWidth: 0.5,
    },
    csvPreviewBox: {
        borderWidth: 1,
        borderRadius: 6,
        padding: 10,
        maxHeight: 240,
    },
    exportOptionRow: {
        paddingHorizontal: 10,
        paddingVertical: 8,
        borderRadius: 6,
    },
    exportOptionTitle: {
        fontSize: 12.5,
        fontWeight: '600',
    },
    exportOptionSub: {
        fontSize: 11,
        marginTop: 1,
    },
    exportDivider: {
        height: 1,
        marginVertical: 5,
    },
    importDialogCard: {
        overflow: 'visible',
        padding: 20,
        borderRadius: 12,
    },
    gsModalHeader: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        marginBottom: 14,
    },
    gsModalTitle: {
        fontSize: 19,
        fontWeight: '600',
    },
    gsFieldLabel: {
        fontSize: 12,
        fontWeight: '600',
        marginBottom: 5,
    },
    gsFileName: {
        fontSize: 14.5,
        fontWeight: '700',
    },
    gsShortDesc: {
        fontSize: 11.5,
        lineHeight: 16,
        marginTop: 4,
    },
    gsDropdownRow: {
        gap: 14,
        marginBottom: 14,
        overflow: 'visible',
    },
    gsSelectTrigger: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        borderWidth: 1,
        borderRadius: 6,
        paddingHorizontal: 11,
        paddingVertical: 9,
    },
    gsSelectTriggerText: {
        fontSize: 13,
        fontWeight: '500',
        flex: 1,
    },
    gsHelperMini: {
        fontSize: 10.5,
        lineHeight: 14,
        marginTop: 4,
    },
    gsDropdownMenu: {
        position: 'absolute',
        top: 60,
        left: 0,
        borderWidth: 1,
        borderRadius: 8,
        paddingVertical: 4,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 8 },
        shadowOpacity: 0.22,
        shadowRadius: 16,
        elevation: 20,
        zIndex: 9999,
    },
    gsDropdownItem: {
        paddingHorizontal: 10,
        paddingVertical: 8,
        marginHorizontal: 4,
        borderRadius: 6,
    },
    gsDropdownItemTitle: {
        fontSize: 13,
    },
    gsDropdownItemDesc: {
        fontSize: 10.5,
        marginTop: 2,
    },
    gsCheckboxRow: {
        flexDirection: 'row',
        alignItems: 'flex-start',
        gap: 10,
        marginBottom: 14,
    },
    gsCheckboxBox: {
        width: 18,
        height: 18,
        borderRadius: 4,
        borderWidth: 1.5,
        alignItems: 'center',
        justifyContent: 'center',
        marginTop: 1,
    },
    gsCheckboxLabel: {
        fontSize: 13,
        fontWeight: '500',
    },
    gsModalFooter: {
        flexDirection: 'row',
        justifyContent: 'flex-end',
        alignItems: 'center',
        gap: 10,
        marginTop: 8,
    },
    gsImportPrimaryBtn: {
        paddingHorizontal: 18,
        paddingVertical: 9,
        borderRadius: 6,
    },
    gsImportPrimaryText: {
        color: '#ffffff',
        fontSize: 13.5,
        fontWeight: '600',
    },
    gsCancelBtn: {
        paddingHorizontal: 16,
        paddingVertical: 8.5,
        borderRadius: 6,
        borderWidth: 1,
    },
    previewActionRow: {
        flexDirection: 'row',
        justifyContent: 'flex-end',
        gap: 8,
        marginTop: 10,
    },
    previewActionBtn: {
        paddingHorizontal: 11,
        paddingVertical: 6,
        borderRadius: 6,
        borderWidth: 1,
    },
    renameInput: {
        borderWidth: 1.5,
        borderRadius: 6,
        paddingHorizontal: 10,
        paddingVertical: 7,
        fontSize: 13.5,
        marginBottom: 12,
    },
    renameActions: {
        flexDirection: 'row',
        justifyContent: 'flex-end',
        gap: 8,
    },
    renameCancelBtn: {
        paddingHorizontal: 12,
        paddingVertical: 6,
    },
    renameSaveBtn: {
        paddingHorizontal: 14,
        paddingVertical: 6,
        borderRadius: 6,
    },
    statRow: {
        flexDirection: 'row',
        justifyContent: 'space-between',
        alignItems: 'center',
        paddingVertical: 7,
        borderBottomWidth: 0.5,
    },
    contextBackdrop: {
        flex: 1,
    },
    contextMenuCard: {
        width: 262,
        borderRadius: 9,
        borderWidth: 1,
        paddingVertical: 6,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 8 },
        shadowOpacity: 0.22,
        shadowRadius: 16,
        elevation: 12,
        maxHeight: 480,
    },
    contextMenuItem: {
        flexDirection: 'row',
        alignItems: 'center',
        justifyContent: 'space-between',
        paddingHorizontal: 12,
        paddingVertical: 8,
    },
    contextMenuLeft: {
        flexDirection: 'row',
        alignItems: 'center',
        gap: 10,
        flex: 1,
    },
    contextMenuIcon: {
        width: 18,
        alignItems: 'center',
        justifyContent: 'center',
    },
    contextMenuLabel: {
        fontSize: 13,
        fontWeight: '500',
    },
    contextMenuShortcut: {
        fontSize: 11,
        fontWeight: '600',
        marginLeft: 10,
    },
    contextDivider: {
        height: 1,
        marginVertical: 4,
    },
    tooltipBox: {
        position: 'absolute',
        flexDirection: 'row',
        alignItems: 'center',
        gap: 6,
        paddingHorizontal: 9,
        paddingVertical: 5,
        borderRadius: 6,
        borderWidth: 1,
        zIndex: 9999,
        shadowColor: '#000',
        shadowOffset: { width: 0, height: 3 },
        shadowOpacity: 0.24,
        shadowRadius: 8,
    },
    tooltipText: {
        color: '#fafafa',
        fontSize: 11.5,
        fontWeight: '600',
    },
    tooltipShortcutBadge: {
        backgroundColor: 'rgba(255,255,255,0.16)',
        borderRadius: 4,
        paddingHorizontal: 5,
        paddingVertical: 1,
    },
    tooltipShortcutText: {
        color: '#e4e4e7',
        fontSize: 10.5,
        fontWeight: '700',
    },
});
