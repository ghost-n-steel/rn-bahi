import React, { memo } from 'react';
import { Text, View } from 'react-native';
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

type SegProps = {
  size: number;
  cx: number;
  cy: number;
  len: number;
  thick?: number;
  color: string;
  rotate?: number;
};

/** A rounded stroke segment, positioned by its center on the 20x20 grid. */
function Seg({ size, cx, cy, len, thick = 1.8, color, rotate = 0 }: SegProps) {
  const k = size / 20;
  return (
    <View
      style={{
        position: 'absolute',
        left: (cx - len / 2) * k,
        top: (cy - thick / 2) * k,
        width: len * k,
        height: Math.max(1, thick * k),
        borderRadius: (thick / 2) * k,
        backgroundColor: color,
        transform: rotate ? [{ rotate: `${rotate}deg` }] : undefined,
      }}
    />
  );
}

type RectProps = {
  size: number;
  x: number;
  y: number;
  w: number;
  h: number;
  color: string;
  filled?: boolean;
  borderWidth?: number;
  radius?: number;
};

function Rect({ size, x, y, w, h, color, filled, borderWidth = 1.8, radius = 2 }: RectProps) {
  const k = size / 20;
  return (
    <View
      style={{
        position: 'absolute',
        left: x * k,
        top: y * k,
        width: w * k,
        height: h * k,
        borderRadius: radius * k,
        backgroundColor: filled ? color : undefined,
        borderWidth: filled ? 0 : Math.max(1, borderWidth * k),
        borderColor: filled ? undefined : color,
      }}
    />
  );
}

type CircProps = {
  size: number;
  cx: number;
  cy: number;
  d: number;
  color: string;
  filled?: boolean;
  borderWidth?: number;
};

function Circ({ size, cx, cy, d, color, filled, borderWidth = 1.8 }: CircProps) {
  const k = size / 20;
  return (
    <View
      style={{
        position: 'absolute',
        left: (cx - d / 2) * k,
        top: (cy - d / 2) * k,
        width: d * k,
        height: d * k,
        borderRadius: (d / 2) * k,
        backgroundColor: filled ? color : undefined,
        borderWidth: filled ? 0 : Math.max(1, borderWidth * k),
        borderColor: filled ? undefined : color,
      }}
    />
  );
}

function Wrap({ size, children }: { size: number; children: React.ReactNode }) {
  return <View style={{ width: size, height: size }}>{children}</View>;
}

// --- Alignment (moved from BahiSpreadsheet, rendering unchanged) ---
export const AlignIcon = memo(({ type, color }: { type: TextAlign; color: string }) => {
  const alignItems =
    type === 'left' ? 'flex-start' : type === 'center' ? 'center' : 'flex-end';
  return (
    <View style={{ width: 15, height: 12, justifyContent: 'space-between', alignItems }}>
      <View style={{ width: 15, height: 2, borderRadius: 1, backgroundColor: color }} />
      <View style={{ width: 10, height: 2, borderRadius: 1, backgroundColor: color }} />
      <View style={{ width: 15, height: 2, borderRadius: 1, backgroundColor: color }} />
    </View>
  );
});
AlignIcon.displayName = 'AlignIcon';

export const FreezeIcon = memo(({ color }: { color: string }) => (
  <View
    style={{
      width: 15,
      height: 13,
      borderWidth: 1.5,
      borderColor: color,
      borderRadius: 2,
      overflow: 'hidden',
    }}
  >
    <View style={{ height: 4, backgroundColor: color }} />
  </View>
));
FreezeIcon.displayName = 'FreezeIcon';

export const FilterIcon = memo(({ color }: { color: string }) => (
  <View style={{ alignItems: 'center', gap: 2 }}>
    <View style={{ width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
    <View style={{ width: 10, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
    <View style={{ width: 5, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
  </View>
));
FilterIcon.displayName = 'FilterIcon';

export const MergeIcon = memo(({ color }: { color: string }) => (
  <View style={{ flexDirection: 'row', gap: 2 }}>
    <View style={{ width: 7, height: 12, borderWidth: 1.5, borderColor: color, borderRadius: 2 }} />
    <View style={{ width: 7, height: 12, borderWidth: 1.5, borderColor: color, borderRadius: 2 }} />
  </View>
));
MergeIcon.displayName = 'MergeIcon';

export const WrapIcon = memo(({ color }: { color: string }) => (
  <View style={{ gap: 2.5 }}>
    <View style={{ width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
    <View style={{ width: 11, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
    <View style={{ width: 15, height: 2.5, backgroundColor: color, borderRadius: 1 }} />
  </View>
));
WrapIcon.displayName = 'WrapIcon';

// --- History / formulas ---
export const UndoIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={7} cy={8} len={5.7} thick={2} color={color} rotate={-45} />
    <Seg size={size} cx={7} cy={12} len={5.7} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={10.5} cy={10} len={11} thick={2} color={color} />
    <Seg size={size} cx={16} cy={12.5} len={5} thick={2} color={color} rotate={90} />
  </Wrap>
));

export const RedoIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={13} cy={8} len={5.7} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={13} cy={12} len={5.7} thick={2} color={color} rotate={-45} />
    <Seg size={size} cx={9.5} cy={10} len={11} thick={2} color={color} />
    <Seg size={size} cx={4} cy={12.5} len={5} thick={2} color={color} rotate={90} />
  </Wrap>
));

export const SigmaIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10.5} cy={5} len={11} thick={2} color={color} />
    <Seg size={size} cx={10.8} cy={7.5} len={10} thick={2} color={color} rotate={30} />
    <Seg size={size} cx={10.8} cy={12.5} len={10} thick={2} color={color} rotate={-30} />
    <Seg size={size} cx={10.5} cy={15} len={11} thick={2} color={color} />
  </Wrap>
));

export const RemoveDuplicatesIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={8} len={12} thick={2} color={color} />
    <Seg size={size} cx={10} cy={13} len={12} thick={2} color={color} />
    <Seg size={size} cx={10} cy={10.5} len={13} thick={2} color={color} rotate={-38} />
  </Wrap>
));

// --- Grid / data tools ---
export const TableIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={3} y={5} w={14} h={11} color={color} />
    <Seg size={size} cx={7.7} cy={10.5} len={11} thick={1.4} color={color} rotate={90} />
    <Seg size={size} cx={12.3} cy={10.5} len={11} thick={1.4} color={color} rotate={90} />
    <Seg size={size} cx={10} cy={10.5} len={14} thick={1.4} color={color} />
  </Wrap>
));

export const CalendarIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={4} y={5.5} w={12} h={11} color={color} radius={2.5} />
    <Seg size={size} cx={7} cy={4.5} len={3} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={13} cy={4.5} len={3} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={10} cy={9.5} len={12} thick={1.4} color={color} />
    <Circ size={size} cx={7.2} cy={12.5} d={1.9} color={color} filled />
    <Circ size={size} cx={10.4} cy={12.5} d={1.9} color={color} filled />
    <Circ size={size} cx={13.6} cy={12.5} d={1.9} color={color} filled />
  </Wrap>
));

export const SearchIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Circ size={size} cx={9.5} cy={9.5} d={9.5} color={color} borderWidth={2} />
    <Seg size={size} cx={15.2} cy={15.2} len={5} thick={2.1} color={color} rotate={45} />
  </Wrap>
));

export const ConditionalIcon = memo(({ color, size = 18 }: BahiIconProps) => {
  const k = size / 20;
  return (
    <Wrap size={size}>
      <View
        style={{
          position: 'absolute',
          left: 10 * k,
          top: 4 * k,
          width: 6 * k,
          height: 12 * k,
          borderTopRightRadius: 6 * k,
          borderBottomRightRadius: 6 * k,
          backgroundColor: color,
        }}
      />
      <Circ size={size} cx={10} cy={10} d={12} color={color} borderWidth={1.9} />
    </Wrap>
  );
});

export const CheckboxIcon = memo(
  ({ color, size = 18, checked }: BahiIconProps & { checked?: boolean }) => (
    <Wrap size={size}>
      <Rect size={size} x={4.5} y={4.5} w={11} h={11} color={color} radius={2.5} />
      {checked ? (
        <>
          <Seg size={size} cx={7.8} cy={11.2} len={3.6} thick={2} color={color} rotate={45} />
          <Seg size={size} cx={11.8} cy={9.4} len={7.6} thick={2} color={color} rotate={-48} />
        </>
      ) : null}
    </Wrap>
  )
);

export const CommentIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={3.5} y={4.5} w={13} h={9.5} color={color} radius={3} />
    <Seg size={size} cx={6.6} cy={15} len={4} thick={1.8} color={color} rotate={45} />
    <Seg size={size} cx={9.4} cy={15} len={3.4} thick={1.8} color={color} rotate={-45} />
    <Seg size={size} cx={10} cy={8.2} len={7} thick={1.6} color={color} />
    <Seg size={size} cx={8.8} cy={11.2} len={4.6} thick={1.6} color={color} />
  </Wrap>
));

export const AtSignIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Circ size={size} cx={10} cy={10} d={11} color={color} borderWidth={1.9} />
    <Circ size={size} cx={10} cy={10} d={2} color={color} filled />
    <Seg size={size} cx={14.8} cy={11.5} len={6} thick={1.9} color={color} rotate={90} />
  </Wrap>
));

export const BarChartIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={4} y={11} w={3} h={5} color={color} filled radius={1} />
    <Rect size={size} x={8.5} y={7} w={3} h={9} color={color} filled radius={1} />
    <Rect size={size} x={13} y={4} w={3} h={12} color={color} filled radius={1} />
    <Seg size={size} cx={10} cy={17} len={14} thick={1.6} color={color} />
  </Wrap>
));

export const SparklineIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={5.8} cy={12.5} len={6.6} thick={2} color={color} rotate={-48} />
    <Seg size={size} cx={9.5} cy={11.3} len={4.4} thick={2} color={color} rotate={29} />
    <Seg size={size} cx={13.8} cy={8.8} len={9.3} thick={2} color={color} rotate={-54} />
  </Wrap>
));

export const PaintBrushIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={13.2} cy={6.8} len={7.6} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={9.3} cy={10.7} len={3.6} thick={3.1} color={color} rotate={45} />
    <Seg size={size} cx={6.4} cy={13.6} len={4} thick={4} color={color} rotate={45} />
  </Wrap>
));

export const LockIcon = memo(({ color, size = 18 }: BahiIconProps) => {
  const k = size / 20;
  return (
    <Wrap size={size}>
      <View
        style={{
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
        }}
      />
      <Rect size={size} x={4.5} y={9.5} w={11} h={7.5} color={color} radius={2} />
      <Circ size={size} cx={10} cy={12.6} d={2.2} color={color} filled />
      <Seg size={size} cx={10} cy={14.8} len={2.6} thick={1.8} color={color} rotate={90} />
    </Wrap>
  );
});

export const EraserIcon = memo(({ color, size = 18 }: BahiIconProps) => {
  const k = size / 20;
  return (
    <Wrap size={size}>
      <View
        style={{
          position: 'absolute',
          left: 2 * k,
          top: 4 * k,
          width: 16 * k,
          height: 11 * k,
          transform: [{ rotate: '-18deg' }],
        }}
      >
        <View
          style={{
            position: 'absolute',
            left: 1 * k,
            top: 2 * k,
            width: 14 * k,
            height: 7 * k,
            borderWidth: Math.max(1, 1.8 * k),
            borderColor: color,
            borderRadius: 2 * k,
          }}
        />
        <View
          style={{
            position: 'absolute',
            left: 1 * k,
            top: 5 * k,
            width: 14 * k,
            height: Math.max(1, 1.6 * k),
            backgroundColor: color,
          }}
        />
      </View>
      <Seg size={size} cx={10} cy={17.2} len={12} thick={1.8} color={color} />
    </Wrap>
  );
});

// --- Arrows, basics, import/export ---
export type ArrowDirection = 'up' | 'down' | 'left' | 'right';

export const ArrowIcon = memo(
  ({ color, size = 18, direction }: BahiIconProps & { direction: ArrowDirection }) => (
    <Wrap size={size}>
      {direction === 'right' && (
        <>
          <Seg size={size} cx={9} cy={10} len={11} thick={2} color={color} />
          <Seg size={size} cx={13.5} cy={7} len={5.7} thick={2} color={color} rotate={45} />
          <Seg size={size} cx={13.5} cy={13} len={5.7} thick={2} color={color} rotate={-45} />
        </>
      )}
      {direction === 'left' && (
        <>
          <Seg size={size} cx={11} cy={10} len={11} thick={2} color={color} />
          <Seg size={size} cx={6.5} cy={7} len={5.7} thick={2} color={color} rotate={-45} />
          <Seg size={size} cx={6.5} cy={13} len={5.7} thick={2} color={color} rotate={45} />
        </>
      )}
      {direction === 'down' && (
        <>
          <Seg size={size} cx={10} cy={9} len={11} thick={2} color={color} rotate={90} />
          <Seg size={size} cx={7} cy={13.5} len={5.7} thick={2} color={color} rotate={45} />
          <Seg size={size} cx={13} cy={13.5} len={5.7} thick={2} color={color} rotate={-45} />
        </>
      )}
      {direction === 'up' && (
        <>
          <Seg size={size} cx={10} cy={11} len={11} thick={2} color={color} rotate={90} />
          <Seg size={size} cx={7} cy={6.5} len={5.7} thick={2} color={color} rotate={-45} />
          <Seg size={size} cx={13} cy={6.5} len={5.7} thick={2} color={color} rotate={45} />
        </>
      )}
    </Wrap>
  )
);

export const UploadIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} rotate={90} />
    <Seg size={size} cx={8} cy={6} len={5.7} thick={2} color={color} rotate={-45} />
    <Seg size={size} cx={12} cy={6} len={5.7} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={10} cy={16.8} len={12} thick={2} color={color} />
    <Seg size={size} cx={4.2} cy={14.6} len={4.4} thick={2} color={color} rotate={90} />
    <Seg size={size} cx={15.8} cy={14.6} len={4.4} thick={2} color={color} rotate={90} />
  </Wrap>
));

export const DownloadIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={8.5} len={9} thick={2} color={color} rotate={90} />
    <Seg size={size} cx={8} cy={14} len={5.7} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={12} cy={14} len={5.7} thick={2} color={color} rotate={-45} />
    <Seg size={size} cx={10} cy={16.8} len={12} thick={2} color={color} />
    <Seg size={size} cx={4.2} cy={14.6} len={4.4} thick={2} color={color} rotate={90} />
    <Seg size={size} cx={15.8} cy={14.6} len={4.4} thick={2} color={color} rotate={90} />
  </Wrap>
));

export const PlusIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} />
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} rotate={90} />
  </Wrap>
));

export const MinusIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} />
  </Wrap>
));

export const CloseIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={10} cy={10} len={11} thick={2} color={color} rotate={-45} />
  </Wrap>
));

export const ChevronDownIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={7.5} cy={10} len={7} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={12.5} cy={10} len={7} thick={2} color={color} rotate={-45} />
  </Wrap>
));

export const ChevronRightIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10.2} cy={7.7} len={6.4} thick={2} color={color} rotate={45} />
    <Seg size={size} cx={10.2} cy={12.3} len={6.4} thick={2} color={color} rotate={-45} />
  </Wrap>
));

export const CheckIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={7.8} cy={11.2} len={3.6} thick={2.1} color={color} rotate={45} />
    <Seg size={size} cx={11.8} cy={9.4} len={7.6} thick={2.1} color={color} rotate={-48} />
  </Wrap>
));

export const ListIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={6.5} len={12} thick={2} color={color} />
    <Seg size={size} cx={10} cy={10} len={12} thick={2} color={color} />
    <Seg size={size} cx={10} cy={13.5} len={12} thick={2} color={color} />
  </Wrap>
));

export const PencilIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={12.8} cy={7.2} len={7.6} thick={2.8} color={color} rotate={45} />
    <Seg size={size} cx={8.2} cy={11.8} len={3.4} thick={1.9} color={color} rotate={45} />
    <Circ size={size} cx={6} cy={14.2} d={1.7} color={color} filled />
  </Wrap>
));

// --- Theme ---
export const SunIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Circ size={size} cx={10} cy={10} d={4.6} color={color} filled />
    <Seg size={size} cx={16.8} cy={10} len={3} thick={1.8} color={color} />
    <Seg size={size} cx={14.8} cy={14.8} len={3} thick={1.8} color={color} rotate={45} />
    <Seg size={size} cx={10} cy={16.8} len={3} thick={1.8} color={color} rotate={90} />
    <Seg size={size} cx={5.2} cy={14.8} len={3} thick={1.8} color={color} rotate={135} />
    <Seg size={size} cx={3.2} cy={10} len={3} thick={1.8} color={color} />
    <Seg size={size} cx={5.2} cy={5.2} len={3} thick={1.8} color={color} rotate={-45} />
    <Seg size={size} cx={10} cy={3.2} len={3} thick={1.8} color={color} rotate={90} />
    <Seg size={size} cx={14.8} cy={5.2} len={3} thick={1.8} color={color} rotate={45} />
  </Wrap>
));

export const MoonIcon = memo(
  ({ color, size = 18, bg = '#ffffff' }: BahiIconProps & { bg?: string }) => (
    <Wrap size={size}>
      <Circ size={size} cx={10} cy={10} d={12.5} color={color} filled />
      <Circ size={size} cx={13.4} cy={7.4} d={10.5} color={bg} filled />
    </Wrap>
  )
);

// --- Decimals / fill / add row-col ---
export const DecimalDecreaseIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <View style={{ flexDirection: 'row', alignItems: 'center', gap: 1 }}>
    <Text style={{ color, fontSize: 11, fontWeight: '700' }}>.0</Text>
    <ArrowIcon color={color} size={size * 0.62} direction="left" />
  </View>
));

export const DecimalIncreaseIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <View style={{ flexDirection: 'row', alignItems: 'center', gap: 1 }}>
    <Text style={{ color, fontSize: 11, fontWeight: '700' }}>.00</Text>
    <ArrowIcon color={color} size={size * 0.62} direction="right" />
  </View>
));

export const FillIcon = memo(({ color, size = 18 }: BahiIconProps) => {
  const k = size / 20;
  return (
    <Wrap size={size}>
      <View
        style={{
          position: 'absolute',
          left: 5 * k,
          top: 4.5 * k,
          width: 10.5 * k,
          height: 10.5 * k,
          borderWidth: Math.max(1, 1.8 * k),
          borderColor: color,
          borderRadius: 2 * k,
          overflow: 'hidden',
        }}
      >
        <View
          style={{
            position: 'absolute',
            left: 3 * k,
            top: -3.5 * k,
            width: 9 * k,
            height: 9 * k,
            backgroundColor: color,
            transform: [{ rotate: '38deg' }],
          }}
        />
      </View>
    </Wrap>
  );
});

export const AddRowIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={8.5} cy={5} len={11} thick={1.8} color={color} />
    <Seg size={size} cx={8.5} cy={9.5} len={11} thick={1.8} color={color} />
    <Seg size={size} cx={8.5} cy={14} len={11} thick={1.8} color={color} />
    <Seg size={size} cx={15.5} cy={15.5} len={4.6} thick={1.9} color={color} />
    <Seg size={size} cx={15.5} cy={15.5} len={4.6} thick={1.9} color={color} rotate={90} />
  </Wrap>
));

export const AddColumnIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={5} cy={8.5} len={11} thick={1.8} color={color} rotate={90} />
    <Seg size={size} cx={9.5} cy={8.5} len={11} thick={1.8} color={color} rotate={90} />
    <Seg size={size} cx={14} cy={8.5} len={11} thick={1.8} color={color} rotate={90} />
    <Seg size={size} cx={15.5} cy={15.5} len={4.6} thick={1.9} color={color} />
    <Seg size={size} cx={15.5} cy={15.5} len={4.6} thick={1.9} color={color} rotate={90} />
  </Wrap>
));

// --- Toolbar show/hide (panel with top strip) ---
export const HideToolbarIcon = memo(({ color, size = 18 }: BahiIconProps) => {
  const k = size / 20;
  return (
    <Wrap size={size}>
      <Rect size={size} x={3.5} y={5} w={13} h={10.5} color={color} radius={2} />
      <View
        style={{
          position: 'absolute',
          left: 5 * k,
          top: 6.5 * k,
          width: 10 * k,
          height: 3 * k,
          borderRadius: 1 * k,
          backgroundColor: color,
        }}
      />
      <Seg size={size} cx={8.4} cy={12.6} len={3.8} thick={1.8} color={color} rotate={-45} />
      <Seg size={size} cx={11.6} cy={12.6} len={3.8} thick={1.8} color={color} rotate={45} />
    </Wrap>
  );
});

export const ShowToolbarIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={3.5} y={5} w={13} h={10.5} color={color} radius={2} />
    <Seg size={size} cx={10} cy={7.8} len={9.5} thick={1.8} color={color} />
    <Seg size={size} cx={8.4} cy={11.4} len={3.8} thick={1.8} color={color} rotate={45} />
    <Seg size={size} cx={11.6} cy={11.4} len={3.8} thick={1.8} color={color} rotate={-45} />
  </Wrap>
));

// --- Context-menu icons ---
export const ScissorsIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Circ size={size} cx={5} cy={5.5} d={4.2} color={color} borderWidth={1.7} />
    <Circ size={size} cx={5} cy={14.5} d={4.2} color={color} borderWidth={1.7} />
    <Seg size={size} cx={11.6} cy={10.4} len={11.4} thick={1.8} color={color} rotate={34} />
    <Seg size={size} cx={11.6} cy={9.6} len={11.4} thick={1.8} color={color} rotate={-34} />
    <Circ size={size} cx={10.4} cy={10} d={1.8} color={color} filled />
  </Wrap>
));

export const CopyIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Rect size={size} x={8} y={3.5} w={9} h={10.5} color={color} radius={2} />
    <Rect size={size} x={3.5} y={6.5} w={9} h={10.5} color={color} radius={2} />
  </Wrap>
));

function ClipboardBase({ color, size = 18 }: BahiIconProps) {
  return (
    <>
      <Rect size={size} x={5} y={4} w={10} h={13} color={color} radius={2} />
      <Rect size={size} x={8} y={2.8} w={4} h={2.6} color={color} filled radius={1} />
    </>
  );
}

export const ClipboardIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <ClipboardBase color={color} size={size} />
    <Seg size={size} cx={10} cy={9} len={6} thick={1.6} color={color} />
    <Seg size={size} cx={10} cy={12} len={6} thick={1.6} color={color} />
    <Seg size={size} cx={9} cy={15} len={4} thick={1.6} color={color} />
  </Wrap>
));

export const ClipboardValuesIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <ClipboardBase color={color} size={size} />
    <Seg size={size} cx={9} cy={10.5} len={5} thick={1.6} color={color} />
    <Seg size={size} cx={8.6} cy={13.4} len={3.2} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={11.4} cy={12.4} len={5.4} thick={1.9} color={color} rotate={-48} />
  </Wrap>
));

export const TrashIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={4} len={4.5} thick={1.9} color={color} />
    <Seg size={size} cx={10} cy={6.4} len={11} thick={1.9} color={color} />
    <Rect size={size} x={5.5} y={7.8} w={9} h={9.4} color={color} radius={1.8} />
    <Seg size={size} cx={8} cy={12.5} len={5} thick={1.5} color={color} rotate={90} />
    <Seg size={size} cx={10} cy={12.5} len={5} thick={1.5} color={color} rotate={90} />
    <Seg size={size} cx={12} cy={12.5} len={5} thick={1.5} color={color} rotate={90} />
  </Wrap>
));

export const SortAscIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={6} cy={10} len={11} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={4.4} cy={13.6} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={7.6} cy={13.6} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={13.6} cy={7} len={7} thick={1.9} color={color} />
    <Seg size={size} cx={12.6} cy={11.6} len={5} thick={1.9} color={color} />
  </Wrap>
));

export const SortDescIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={6} cy={10} len={11} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={4.4} cy={6.4} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={7.6} cy={6.4} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={13.6} cy={7} len={7} thick={1.9} color={color} />
    <Seg size={size} cx={12.6} cy={11.6} len={5} thick={1.9} color={color} />
  </Wrap>
));

export const ResizeHorizontalIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={12} thick={1.9} color={color} />
    <Seg size={size} cx={6} cy={8} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={6} cy={12} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={14} cy={8} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={14} cy={12} len={4.4} thick={1.9} color={color} rotate={-45} />
  </Wrap>
));

export const ResizeVerticalIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={10} cy={10} len={12} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={8} cy={6} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={12} cy={6} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={8} cy={14} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={12} cy={14} len={4.4} thick={1.9} color={color} rotate={-45} />
  </Wrap>
));

export const AutoFitIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Seg size={size} cx={7} cy={10} len={6} thick={1.9} color={color} />
    <Seg size={size} cx={13} cy={10} len={6} thick={1.9} color={color} />
    <Seg size={size} cx={6} cy={8} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={6} cy={12} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={14} cy={8} len={4.4} thick={1.9} color={color} rotate={45} />
    <Seg size={size} cx={14} cy={12} len={4.4} thick={1.9} color={color} rotate={-45} />
    <Seg size={size} cx={10} cy={10} len={5} thick={1.9} color={color} rotate={90} />
  </Wrap>
));

export const StatsIcon = memo(({ color, size = 18 }: BahiIconProps) => (
  <Wrap size={size}>
    <Circ size={size} cx={10} cy={10} d={13} color={color} borderWidth={1.7} />
    <Seg size={size} cx={7.2} cy={12.4} len={3.4} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={10.2} cy={11} len={6.2} thick={1.9} color={color} rotate={90} />
    <Seg size={size} cx={13.2} cy={9.6} len={9} thick={1.9} color={color} rotate={90} />
  </Wrap>
));

export type BahiMenuIconName =
  | 'cut'
  | 'copy'
  | 'paste'
  | 'pasteValues'
  | 'insert'
  | 'moveLeft'
  | 'moveRight'
  | 'moveUp'
  | 'moveDown'
  | 'delete'
  | 'clear'
  | 'sortAsc'
  | 'sortDesc'
  | 'resizeHorizontal'
  | 'resizeVertical'
  | 'autoFit'
  | 'stats'
  | 'clearFormatting';

export const BahiMenuIcon = memo(
  ({ name, color, size = 16 }: { name: BahiMenuIconName; color: string; size?: number }) => {
    switch (name) {
      case 'cut':
        return <ScissorsIcon color={color} size={size} />;
      case 'copy':
        return <CopyIcon color={color} size={size} />;
      case 'paste':
        return <ClipboardIcon color={color} size={size} />;
      case 'pasteValues':
        return <ClipboardValuesIcon color={color} size={size} />;
      case 'insert':
        return <PlusIcon color={color} size={size} />;
      case 'moveLeft':
        return <ArrowIcon color={color} size={size} direction="left" />;
      case 'moveRight':
        return <ArrowIcon color={color} size={size} direction="right" />;
      case 'moveUp':
        return <ArrowIcon color={color} size={size} direction="up" />;
      case 'moveDown':
        return <ArrowIcon color={color} size={size} direction="down" />;
      case 'delete':
        return <TrashIcon color={color} size={size} />;
      case 'clear':
        return <CloseIcon color={color} size={size} />;
      case 'sortAsc':
        return <SortAscIcon color={color} size={size} />;
      case 'sortDesc':
        return <SortDescIcon color={color} size={size} />;
      case 'resizeHorizontal':
        return <ResizeHorizontalIcon color={color} size={size} />;
      case 'resizeVertical':
        return <ResizeVerticalIcon color={color} size={size} />;
      case 'autoFit':
        return <AutoFitIcon color={color} size={size} />;
      case 'stats':
        return <StatsIcon color={color} size={size} />;
      case 'clearFormatting':
        return <EraserIcon color={color} size={size} />;
      default:
        return <PlusIcon color={color} size={size} />;
    }
  }
);
BahiMenuIcon.displayName = 'BahiMenuIcon';
