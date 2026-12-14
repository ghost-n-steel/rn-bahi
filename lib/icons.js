"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.ResizeVerticalIcon = exports.ResizeHorizontalIcon = exports.SortDescIcon = exports.SortAscIcon = exports.TrashIcon = exports.ClipboardValuesIcon = exports.ClipboardIcon = exports.CopyIcon = exports.ScissorsIcon = exports.ShowToolbarIcon = exports.HideToolbarIcon = exports.AddColumnIcon = exports.AddRowIcon = exports.FillIcon = exports.DecimalIncreaseIcon = exports.DecimalDecreaseIcon = exports.MoonIcon = exports.SunIcon = exports.PencilIcon = exports.ListIcon = exports.CheckIcon = exports.ChevronRightIcon = exports.ChevronDownIcon = exports.CloseIcon = exports.MinusIcon = exports.PlusIcon = exports.DownloadIcon = exports.UploadIcon = exports.ArrowIcon = exports.EraserIcon = exports.LockIcon = exports.PaintBrushIcon = exports.SparklineIcon = exports.BarChartIcon = exports.AtSignIcon = exports.CommentIcon = exports.CheckboxIcon = exports.ConditionalIcon = exports.SearchIcon = exports.CalendarIcon = exports.TableIcon = exports.RemoveDuplicatesIcon = exports.SigmaIcon = exports.RedoIcon = exports.UndoIcon = exports.WrapIcon = exports.MergeIcon = exports.FilterIcon = exports.FreezeIcon = exports.AlignIcon = void 0;
exports.BahiMenuIcon = exports.StatsIcon = exports.AutoFitIcon = void 0;
const jsx_runtime_1 = require("react/jsx-runtime");
const react_1 = require("react");
const react_native_1 = require("react-native");
/** A rounded stroke segment, positioned by its center on the 20x20 grid. */
function Seg({ size, cx, cy, len, thick = 1.8, color, rotate = 0 }) {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
            position: 'absolute',
            left: (cx - len / 2) * k,
            top: (cy - thick / 2) * k,
            width: len * k,
            height: Math.max(1, thick * k),
            borderRadius: (thick / 2) * k,
            backgroundColor: color,
            transform: rotate ? [{ rotate: `${rotate}deg` }] : undefined,
        } }));
}
function Rect({ size, x, y, w, h, color, filled, borderWidth = 1.8, radius = 2 }) {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
            position: 'absolute',
            left: x * k,
            top: y * k,
            width: w * k,
            height: h * k,
            borderRadius: radius * k,
            backgroundColor: filled ? color : undefined,
            borderWidth: filled ? 0 : Math.max(1, borderWidth * k),
            borderColor: filled ? undefined : color,
        } }));
}
function Circ({ size, cx, cy, d, color, filled, borderWidth = 1.8 }) {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
            position: 'absolute',
            left: (cx - d / 2) * k,
            top: (cy - d / 2) * k,
            width: d * k,
            height: d * k,
            borderRadius: (d / 2) * k,
            backgroundColor: filled ? color : undefined,
            borderWidth: filled ? 0 : Math.max(1, borderWidth * k),
            borderColor: filled ? undefined : color,
        } }));
}
function Wrap({ size, children }) {
    return (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: size, height: size }, children: children });
}
// --- Alignment (moved from BahiSpreadsheet, rendering unchanged) ---
exports.AlignIcon = (0, react_1.memo)(({ type, color }) => {
    const alignItems = type === 'left' ? 'flex-start' : type === 'center' ? 'center' : 'flex-end';
    return ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { width: 15, height: 12, justifyContent: 'space-between', alignItems }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 15, height: 2, borderRadius: 1, backgroundColor: color } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 10, height: 2, borderRadius: 1, backgroundColor: color } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 15, height: 2, borderRadius: 1, backgroundColor: color } })] }));
});
exports.AlignIcon.displayName = 'AlignIcon';
exports.FreezeIcon = (0, react_1.memo)(({ color }) => ((0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
        width: 15,
        height: 13,
        borderWidth: 1.5,
        borderColor: color,
        borderRadius: 2,
        overflow: 'hidden',
    }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { height: 4, backgroundColor: color } }) })));
exports.FreezeIcon.displayName = 'FreezeIcon';
exports.FilterIcon = (0, react_1.memo)(({ color }) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { alignItems: 'center', gap: 2 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 10, height: 2.5, backgroundColor: color, borderRadius: 1 } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 5, height: 2.5, backgroundColor: color, borderRadius: 1 } })] })));
exports.FilterIcon.displayName = 'FilterIcon';
exports.MergeIcon = (0, react_1.memo)(({ color }) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', gap: 2 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 7, height: 12, borderWidth: 1.5, borderColor: color, borderRadius: 2 } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 7, height: 12, borderWidth: 1.5, borderColor: color, borderRadius: 2 } })] })));
exports.MergeIcon.displayName = 'MergeIcon';
exports.WrapIcon = (0, react_1.memo)(({ color }) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { gap: 2.5 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 11, height: 2.5, backgroundColor: color, borderRadius: 1 } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: { width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 } })] })));
exports.WrapIcon.displayName = 'WrapIcon';
// --- History / formulas ---
exports.UndoIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 8, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 12, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.5, cy: 10, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 16, cy: 12.5, len: 5, thick: 2, color: color, rotate: 90 })] })));
exports.RedoIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 8, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 12, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9.5, cy: 10, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 4, cy: 12.5, len: 5, thick: 2, color: color, rotate: 90 })] })));
exports.SigmaIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.5, cy: 5, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.8, cy: 7.5, len: 10, thick: 2, color: color, rotate: 30 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.8, cy: 12.5, len: 10, thick: 2, color: color, rotate: -30 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.5, cy: 15, len: 11, thick: 2, color: color })] })));
exports.RemoveDuplicatesIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 8, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 13, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10.5, len: 13, thick: 2, color: color, rotate: -38 })] })));
// --- Grid / data tools ---
exports.TableIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 3, y: 5, w: 14, h: 11, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.7, cy: 10.5, len: 11, thick: 1.4, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12.3, cy: 10.5, len: 11, thick: 1.4, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10.5, len: 14, thick: 1.4, color: color })] })));
exports.CalendarIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 4, y: 5.5, w: 12, h: 11, color: color, radius: 2.5 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 4.5, len: 3, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 4.5, len: 3, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 9.5, len: 12, thick: 1.4, color: color }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 7.2, cy: 12.5, d: 1.9, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10.4, cy: 12.5, d: 1.9, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 13.6, cy: 12.5, d: 1.9, color: color, filled: true })] })));
exports.SearchIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 9.5, cy: 9.5, d: 9.5, color: color, borderWidth: 2 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.2, cy: 15.2, len: 5, thick: 2.1, color: color, rotate: 45 })] })));
exports.ConditionalIcon = (0, react_1.memo)(({ color, size = 18 }) => {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                    position: 'absolute',
                    left: 10 * k,
                    top: 4 * k,
                    width: 6 * k,
                    height: 12 * k,
                    borderTopRightRadius: 6 * k,
                    borderBottomRightRadius: 6 * k,
                    backgroundColor: color,
                } }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 12, color: color, borderWidth: 1.9 })] }));
});
exports.CheckboxIcon = (0, react_1.memo)(({ color, size = 18, checked }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 4.5, y: 4.5, w: 11, h: 11, color: color, radius: 2.5 }), checked ? ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.8, cy: 11.2, len: 3.6, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.8, cy: 9.4, len: 7.6, thick: 2, color: color, rotate: -48 })] })) : null] })));
exports.CommentIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 3.5, y: 4.5, w: 13, h: 9.5, color: color, radius: 3 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6.6, cy: 15, len: 4, thick: 1.8, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9.4, cy: 15, len: 3.4, thick: 1.8, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 8.2, len: 7, thick: 1.6, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.8, cy: 11.2, len: 4.6, thick: 1.6, color: color })] })));
exports.AtSignIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 11, color: color, borderWidth: 1.9 }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 2, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14.8, cy: 11.5, len: 6, thick: 1.9, color: color, rotate: 90 })] })));
exports.BarChartIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 4, y: 11, w: 3, h: 5, color: color, filled: true, radius: 1 }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 8.5, y: 7, w: 3, h: 9, color: color, filled: true, radius: 1 }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 13, y: 4, w: 3, h: 12, color: color, filled: true, radius: 1 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 17, len: 14, thick: 1.6, color: color })] })));
exports.SparklineIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 5.8, cy: 12.5, len: 6.6, thick: 2, color: color, rotate: -48 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9.5, cy: 11.3, len: 4.4, thick: 2, color: color, rotate: 29 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.8, cy: 8.8, len: 9.3, thick: 2, color: color, rotate: -54 })] })));
exports.PaintBrushIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.2, cy: 6.8, len: 7.6, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9.3, cy: 10.7, len: 3.6, thick: 3.1, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6.4, cy: 13.6, len: 4, thick: 4, color: color, rotate: 45 })] })));
exports.LockIcon = (0, react_1.memo)(({ color, size = 18 }) => {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                    position: 'absolute',
                    left: 7 * k,
                    top: 3.5 * k,
                    width: 6 * k,
                    height: 6.5 * k,
                    borderWidth: Math.max(1, 1.8 * k),
                    borderBottomWidth: 0,
                    borderColor: color,
                    borderTopLeftRadius: 3 * k,
                    borderTopRightRadius: 3 * k,
                } }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 4.5, y: 9.5, w: 11, h: 7.5, color: color, radius: 2 }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 12.6, d: 2.2, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 14.8, len: 2.6, thick: 1.8, color: color, rotate: 90 })] }));
});
exports.EraserIcon = (0, react_1.memo)(({ color, size = 18 }) => {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsxs)(react_native_1.View, { style: {
                    position: 'absolute',
                    left: 2 * k,
                    top: 4 * k,
                    width: 16 * k,
                    height: 11 * k,
                    transform: [{ rotate: '-18deg' }],
                }, children: [(0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                            position: 'absolute',
                            left: 1 * k,
                            top: 2 * k,
                            width: 14 * k,
                            height: 7 * k,
                            borderWidth: Math.max(1, 1.8 * k),
                            borderColor: color,
                            borderRadius: 2 * k,
                        } }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                            position: 'absolute',
                            left: 1 * k,
                            top: 5 * k,
                            width: 14 * k,
                            height: Math.max(1, 1.6 * k),
                            backgroundColor: color,
                        } })] }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 17.2, len: 12, thick: 1.8, color: color })] }));
});
exports.ArrowIcon = (0, react_1.memo)(({ color, size = 18, direction }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [direction === 'right' && ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9, cy: 10, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.5, cy: 7, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.5, cy: 13, len: 5.7, thick: 2, color: color, rotate: -45 })] })), direction === 'left' && ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11, cy: 10, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6.5, cy: 7, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6.5, cy: 13, len: 5.7, thick: 2, color: color, rotate: 45 })] })), direction === 'down' && ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 9, len: 11, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 13.5, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 13.5, len: 5.7, thick: 2, color: color, rotate: -45 })] })), direction === 'up' && ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 11, len: 11, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 6.5, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 6.5, len: 5.7, thick: 2, color: color, rotate: 45 })] }))] })));
exports.UploadIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8, cy: 6, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12, cy: 6, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 16.8, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 4.2, cy: 14.6, len: 4.4, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.8, cy: 14.6, len: 4.4, thick: 2, color: color, rotate: 90 })] })));
exports.DownloadIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 8.5, len: 9, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8, cy: 14, len: 5.7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12, cy: 14, len: 5.7, thick: 2, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 16.8, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 4.2, cy: 14.6, len: 4.4, thick: 2, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.8, cy: 14.6, len: 4.4, thick: 2, color: color, rotate: 90 })] })));
exports.PlusIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color, rotate: 90 })] })));
exports.MinusIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsx)(Wrap, { size: size, children: (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color }) })));
exports.CloseIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 11, thick: 2, color: color, rotate: -45 })] })));
exports.ChevronDownIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.5, cy: 10, len: 7, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12.5, cy: 10, len: 7, thick: 2, color: color, rotate: -45 })] })));
exports.ChevronRightIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.2, cy: 7.7, len: 6.4, thick: 2, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.2, cy: 12.3, len: 6.4, thick: 2, color: color, rotate: -45 })] })));
exports.CheckIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.8, cy: 11.2, len: 3.6, thick: 2.1, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.8, cy: 9.4, len: 7.6, thick: 2.1, color: color, rotate: -48 })] })));
exports.ListIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 6.5, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 12, thick: 2, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 13.5, len: 12, thick: 2, color: color })] })));
exports.PencilIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12.8, cy: 7.2, len: 7.6, thick: 2.8, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.2, cy: 11.8, len: 3.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 6, cy: 14.2, d: 1.7, color: color, filled: true })] })));
// --- Theme ---
exports.SunIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 4.6, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 16.8, cy: 10, len: 3, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14.8, cy: 14.8, len: 3, thick: 1.8, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 16.8, len: 3, thick: 1.8, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 5.2, cy: 14.8, len: 3, thick: 1.8, color: color, rotate: 135 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 3.2, cy: 10, len: 3, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 5.2, cy: 5.2, len: 3, thick: 1.8, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 3.2, len: 3, thick: 1.8, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14.8, cy: 5.2, len: 3, thick: 1.8, color: color, rotate: 45 })] })));
exports.MoonIcon = (0, react_1.memo)(({ color, size = 18, bg = '#ffffff' }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 12.5, color: color, filled: true }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 13.4, cy: 7.4, d: 10.5, color: bg, filled: true })] })));
// --- Decimals / fill / add row-col ---
exports.DecimalDecreaseIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', alignItems: 'center', gap: 1 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color, fontSize: 11, fontWeight: '700' }, children: ".0" }), (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size * 0.62, direction: "left" })] })));
exports.DecimalIncreaseIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(react_native_1.View, { style: { flexDirection: 'row', alignItems: 'center', gap: 1 }, children: [(0, jsx_runtime_1.jsx)(react_native_1.Text, { style: { color, fontSize: 11, fontWeight: '700' }, children: ".00" }), (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size * 0.62, direction: "right" })] })));
exports.FillIcon = (0, react_1.memo)(({ color, size = 18 }) => {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsx)(Wrap, { size: size, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                position: 'absolute',
                left: 5 * k,
                top: 4.5 * k,
                width: 10.5 * k,
                height: 10.5 * k,
                borderWidth: Math.max(1, 1.8 * k),
                borderColor: color,
                borderRadius: 2 * k,
                overflow: 'hidden',
            }, children: (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                    position: 'absolute',
                    left: 3 * k,
                    top: -3.5 * k,
                    width: 9 * k,
                    height: 9 * k,
                    backgroundColor: color,
                    transform: [{ rotate: '38deg' }],
                } }) }) }));
});
exports.AddRowIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.5, cy: 5, len: 11, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.5, cy: 9.5, len: 11, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.5, cy: 14, len: 11, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.5, cy: 15.5, len: 4.6, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.5, cy: 15.5, len: 4.6, thick: 1.9, color: color, rotate: 90 })] })));
exports.AddColumnIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 5, cy: 8.5, len: 11, thick: 1.8, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9.5, cy: 8.5, len: 11, thick: 1.8, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14, cy: 8.5, len: 11, thick: 1.8, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.5, cy: 15.5, len: 4.6, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 15.5, cy: 15.5, len: 4.6, thick: 1.9, color: color, rotate: 90 })] })));
// --- Toolbar show/hide (panel with top strip) ---
exports.HideToolbarIcon = (0, react_1.memo)(({ color, size = 18 }) => {
    const k = size / 20;
    return ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 3.5, y: 5, w: 13, h: 10.5, color: color, radius: 2 }), (0, jsx_runtime_1.jsx)(react_native_1.View, { style: {
                    position: 'absolute',
                    left: 5 * k,
                    top: 6.5 * k,
                    width: 10 * k,
                    height: 3 * k,
                    borderRadius: 1 * k,
                    backgroundColor: color,
                } }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.4, cy: 12.6, len: 3.8, thick: 1.8, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.6, cy: 12.6, len: 3.8, thick: 1.8, color: color, rotate: 45 })] }));
});
exports.ShowToolbarIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 3.5, y: 5, w: 13, h: 10.5, color: color, radius: 2 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 7.8, len: 9.5, thick: 1.8, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.4, cy: 11.4, len: 3.8, thick: 1.8, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.6, cy: 11.4, len: 3.8, thick: 1.8, color: color, rotate: -45 })] })));
// --- Context-menu icons ---
exports.ScissorsIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 5, cy: 5.5, d: 4.2, color: color, borderWidth: 1.7 }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 5, cy: 14.5, d: 4.2, color: color, borderWidth: 1.7 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.6, cy: 10.4, len: 11.4, thick: 1.8, color: color, rotate: 34 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.6, cy: 9.6, len: 11.4, thick: 1.8, color: color, rotate: -34 }), (0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10.4, cy: 10, d: 1.8, color: color, filled: true })] })));
exports.CopyIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 8, y: 3.5, w: 9, h: 10.5, color: color, radius: 2 }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 3.5, y: 6.5, w: 9, h: 10.5, color: color, radius: 2 })] })));
function ClipboardBase({ color, size = 18 }) {
    return ((0, jsx_runtime_1.jsxs)(jsx_runtime_1.Fragment, { children: [(0, jsx_runtime_1.jsx)(Rect, { size: size, x: 5, y: 4, w: 10, h: 13, color: color, radius: 2 }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 8, y: 2.8, w: 4, h: 2.6, color: color, filled: true, radius: 1 })] }));
}
exports.ClipboardIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(ClipboardBase, { color: color, size: size }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 9, len: 6, thick: 1.6, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 12, len: 6, thick: 1.6, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9, cy: 15, len: 4, thick: 1.6, color: color })] })));
exports.ClipboardValuesIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(ClipboardBase, { color: color, size: size }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 9, cy: 10.5, len: 5, thick: 1.6, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8.6, cy: 13.4, len: 3.2, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 11.4, cy: 12.4, len: 5.4, thick: 1.9, color: color, rotate: -48 })] })));
exports.TrashIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 4, len: 4.5, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 6.4, len: 11, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Rect, { size: size, x: 5.5, y: 7.8, w: 9, h: 9.4, color: color, radius: 1.8 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8, cy: 12.5, len: 5, thick: 1.5, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 12.5, len: 5, thick: 1.5, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12, cy: 12.5, len: 5, thick: 1.5, color: color, rotate: 90 })] })));
exports.SortAscIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 10, len: 11, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 4.4, cy: 13.6, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.6, cy: 13.6, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.6, cy: 7, len: 7, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12.6, cy: 11.6, len: 5, thick: 1.9, color: color })] })));
exports.SortDescIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 10, len: 11, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 4.4, cy: 6.4, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.6, cy: 6.4, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.6, cy: 7, len: 7, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12.6, cy: 11.6, len: 5, thick: 1.9, color: color })] })));
exports.ResizeHorizontalIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 12, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 8, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 12, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14, cy: 8, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14, cy: 12, len: 4.4, thick: 1.9, color: color, rotate: -45 })] })));
exports.ResizeVerticalIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 12, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8, cy: 6, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12, cy: 6, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 8, cy: 14, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 12, cy: 14, len: 4.4, thick: 1.9, color: color, rotate: -45 })] })));
exports.AutoFitIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7, cy: 10, len: 6, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13, cy: 10, len: 6, thick: 1.9, color: color }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 8, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 6, cy: 12, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14, cy: 8, len: 4.4, thick: 1.9, color: color, rotate: 45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 14, cy: 12, len: 4.4, thick: 1.9, color: color, rotate: -45 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10, cy: 10, len: 5, thick: 1.9, color: color, rotate: 90 })] })));
exports.StatsIcon = (0, react_1.memo)(({ color, size = 18 }) => ((0, jsx_runtime_1.jsxs)(Wrap, { size: size, children: [(0, jsx_runtime_1.jsx)(Circ, { size: size, cx: 10, cy: 10, d: 13, color: color, borderWidth: 1.7 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 7.2, cy: 12.4, len: 3.4, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 10.2, cy: 11, len: 6.2, thick: 1.9, color: color, rotate: 90 }), (0, jsx_runtime_1.jsx)(Seg, { size: size, cx: 13.2, cy: 9.6, len: 9, thick: 1.9, color: color, rotate: 90 })] })));
exports.BahiMenuIcon = (0, react_1.memo)(({ name, color, size = 16 }) => {
    switch (name) {
        case 'cut':
            return (0, jsx_runtime_1.jsx)(exports.ScissorsIcon, { color: color, size: size });
        case 'copy':
            return (0, jsx_runtime_1.jsx)(exports.CopyIcon, { color: color, size: size });
        case 'paste':
            return (0, jsx_runtime_1.jsx)(exports.ClipboardIcon, { color: color, size: size });
        case 'pasteValues':
            return (0, jsx_runtime_1.jsx)(exports.ClipboardValuesIcon, { color: color, size: size });
        case 'insert':
            return (0, jsx_runtime_1.jsx)(exports.PlusIcon, { color: color, size: size });
        case 'moveLeft':
            return (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size, direction: "left" });
        case 'moveRight':
            return (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size, direction: "right" });
        case 'moveUp':
            return (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size, direction: "up" });
        case 'moveDown':
            return (0, jsx_runtime_1.jsx)(exports.ArrowIcon, { color: color, size: size, direction: "down" });
        case 'delete':
            return (0, jsx_runtime_1.jsx)(exports.TrashIcon, { color: color, size: size });
        case 'clear':
            return (0, jsx_runtime_1.jsx)(exports.CloseIcon, { color: color, size: size });
        case 'sortAsc':
            return (0, jsx_runtime_1.jsx)(exports.SortAscIcon, { color: color, size: size });
        case 'sortDesc':
            return (0, jsx_runtime_1.jsx)(exports.SortDescIcon, { color: color, size: size });
        case 'resizeHorizontal':
            return (0, jsx_runtime_1.jsx)(exports.ResizeHorizontalIcon, { color: color, size: size });
        case 'resizeVertical':
            return (0, jsx_runtime_1.jsx)(exports.ResizeVerticalIcon, { color: color, size: size });
        case 'autoFit':
            return (0, jsx_runtime_1.jsx)(exports.AutoFitIcon, { color: color, size: size });
        case 'stats':
            return (0, jsx_runtime_1.jsx)(exports.StatsIcon, { color: color, size: size });
        case 'clearFormatting':
            return (0, jsx_runtime_1.jsx)(exports.EraserIcon, { color: color, size: size });
        default:
            return (0, jsx_runtime_1.jsx)(exports.PlusIcon, { color: color, size: size });
    }
});
exports.BahiMenuIcon.displayName = 'BahiMenuIcon';
