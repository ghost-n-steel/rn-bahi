import React from 'react';
import type { TextAlign } from './types';
/**
 * Professional vector-style icon set for rn-bahi.
 *
 * Every icon is drawn from `View` primitives on a 20x20 grid (stroke ~1.8,
 * rounded caps) so it renders identically on iOS, Android, and Web with no
 * emoji font and no extra dependency. Pass `color` to theme the whole glyph
 * and `size` to scale it (default 18, matching the toolbar buttons).
 */
export interface BahiIconProps {
    color: string;
    size?: number;
}
export declare const AlignIcon: React.MemoExoticComponent<({ type, color }: {
    type: TextAlign;
    color: string;
}) => React.JSX.Element>;
export declare const FreezeIcon: React.MemoExoticComponent<({ color }: {
    color: string;
}) => React.JSX.Element>;
export declare const FilterIcon: React.MemoExoticComponent<({ color }: {
    color: string;
}) => React.JSX.Element>;
export declare const MergeIcon: React.MemoExoticComponent<({ color }: {
    color: string;
}) => React.JSX.Element>;
export declare const WrapIcon: React.MemoExoticComponent<({ color }: {
    color: string;
}) => React.JSX.Element>;
export declare const UndoIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const RedoIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SigmaIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const RemoveDuplicatesIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const TableIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const CalendarIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SearchIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ConditionalIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const CheckboxIcon: React.MemoExoticComponent<({ color, size, checked }: BahiIconProps & {
    checked?: boolean;
}) => React.JSX.Element>;
export declare const CommentIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const AtSignIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const BarChartIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SparklineIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const PaintBrushIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const LockIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const EraserIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export type ArrowDirection = 'up' | 'down' | 'left' | 'right';
export declare const ArrowIcon: React.MemoExoticComponent<({ color, size, direction }: BahiIconProps & {
    direction: ArrowDirection;
}) => React.JSX.Element>;
export declare const UploadIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const DownloadIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const PlusIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const MinusIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const CloseIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ChevronDownIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ChevronRightIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const CheckIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ListIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const PencilIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SunIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const MoonIcon: React.MemoExoticComponent<({ color, size, bg }: BahiIconProps & {
    bg?: string;
}) => React.JSX.Element>;
export declare const DecimalDecreaseIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const DecimalIncreaseIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const FillIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const AddRowIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const AddColumnIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const HideToolbarIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ShowToolbarIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ScissorsIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const CopyIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ClipboardIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ClipboardValuesIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const TrashIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SortAscIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const SortDescIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ResizeHorizontalIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const ResizeVerticalIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const AutoFitIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export declare const StatsIcon: React.MemoExoticComponent<({ color, size }: BahiIconProps) => React.JSX.Element>;
export type BahiMenuIconName = 'cut' | 'copy' | 'paste' | 'pasteValues' | 'insert' | 'moveLeft' | 'moveRight' | 'moveUp' | 'moveDown' | 'delete' | 'clear' | 'sortAsc' | 'sortDesc' | 'resizeHorizontal' | 'resizeVertical' | 'autoFit' | 'stats' | 'clearFormatting';
export declare const BahiMenuIcon: React.MemoExoticComponent<({ name, color, size }: {
    name: BahiMenuIconName;
    color: string;
    size?: number;
}) => React.JSX.Element>;
