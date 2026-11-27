import React, { useRef, useState } from 'react';
import {
  Image,
  SafeAreaView,
  ScrollView,
  StatusBar,
  StyleSheet,
  Text,
  TouchableOpacity,
  View,
} from 'react-native';
import { BahiSpreadsheet, BahiSpreadsheetRef, CellGrid } from 'rn-bahi';

const ICON_IMAGE = require('./assets/rn-bahi-icon.png');

const SALES_PRESET: CellGrid = {
  A1: 'Item',
  B1: 'Category',
  C1: 'Qty',
  D1: 'Unit Price',
  E1: 'Subtotal',
  A2: 'MacBook Pro 16"',
  B2: 'Hardware',
  C2: '3',
  D2: '2499',
  E2: '=C2*D2',
  A3: '4K Studio Display',
  B3: 'Monitors',
  C3: '2',
  D3: '1599',
  E3: '=C3*D3',
  A4: 'Mechanical Keyboard',
  B4: 'Peripherals',
  C4: '5',
  D4: '180',
  E4: '=C4*D4',
  A5: 'Ergonomic Chair',
  B5: 'Furniture',
  C5: '4',
  D5: '450',
  E5: '=C5*D5',
  A6: 'Coffee Beans (kg)',
  B6: 'Pantry',
  C6: '12',
  D6: '28',
  E6: '=C6*D6',
  A7: 'TOTAL REVENUE',
  B7: '',
  C7: '=SUM(C2:C6)',
  D7: '=AVG(D2:D6)',
  E7: '=SUM(E2:E6)',
  A8: 'MAX SALE',
  E8: '=MAX(E2:E6)',
  A9: 'ITEM COUNT',
  E9: '=COUNT(E2:E6)',
};

const GRADES_PRESET: CellGrid = {
  A1: 'Student',
  B1: 'Homework',
  C1: 'Midterm',
  D1: 'Project',
  E1: 'Final Exam',
  F1: 'Grade (Avg)',
  A2: 'Aarav Sharma',
  B2: '92',
  C2: '88',
  D2: '95',
  E2: '90',
  F2: '=AVG(B2:E2)',
  A3: 'Priya Patel',
  B3: '85',
  C3: '90',
  D3: '88',
  E3: '94',
  F3: '=AVG(B3:E3)',
  A4: 'Rohan Verma',
  B4: '78',
  C4: '82',
  D4: '80',
  E4: '85',
  F4: '=AVG(B4:E4)',
  A5: 'Ananya Iyer',
  B5: '95',
  C5: '98',
  D5: '94',
  E5: '99',
  F5: '=AVG(B5:E5)',
  A6: 'Class Average',
  B6: '=AVG(B2:B5)',
  C6: '=AVG(C2:C5)',
  D6: '=AVG(D2:D5)',
  E6: '=AVG(E2:E5)',
  F6: '=AVG(F2:F5)',
};

export default function App() {
  const [isDark, setIsDark] = useState(false);
  const [activePreset, setActivePreset] = useState<'sales' | 'grades' | 'blank'>('sales');
  const [selectedCellInfo, setSelectedCellInfo] = useState<{
    id: string;
    raw: string;
    comp: string;
  }>({ id: 'A1', raw: 'Item', comp: 'Item' });

  const sheetRef = useRef<BahiSpreadsheetRef>(null);

  const isDarkMode = isDark;
  const bgColor = isDarkMode ? '#09090b' : '#ffffff';
  const headerBg = isDarkMode ? '#18181b' : '#f8fafc';
  const textColor = isDarkMode ? '#f4f4f5' : '#09090b';
  const subtextColor = isDarkMode ? '#a1a1aa' : '#64748b';
  const borderColor = isDarkMode ? '#27272a' : '#e2e8f0';
  const accentColor = isDarkMode ? '#38bdf8' : '#2563eb';

  const loadPreset = (type: 'sales' | 'grades' | 'blank') => {
    setActivePreset(type);
    if (!sheetRef.current) return;
    if (type === 'sales') {
      sheetRef.current.setData(SALES_PRESET);
    } else if (type === 'grades') {
      sheetRef.current.setData(GRADES_PRESET);
    } else {
      sheetRef.current.clear();
    }
  };

  return (
    <SafeAreaView style={[styles.container, { backgroundColor: bgColor }]}>
      <StatusBar barStyle={isDarkMode ? 'light-content' : 'dark-content'} />

      {/* Top App Header */}
      <View style={[styles.header, { backgroundColor: headerBg, borderBottomColor: borderColor }]}>
        <View style={styles.brandRow}>
          <Image source={ICON_IMAGE} style={styles.brandIcon} resizeMode="cover" />
          <View>
            <View style={styles.titleBadgeRow}>
              <Text style={[styles.headerTitle, { color: textColor }]}>rn-bahi</Text>
              <View style={[styles.versionBadge, { backgroundColor: isDarkMode ? '#1e293b' : '#e0e7ff' }]}>
                <Text style={[styles.versionText, { color: accentColor }]}>v1.0.0</Text>
              </View>
            </View>
            <Text style={[styles.headerSubtitle, { color: subtextColor }]}>
              Mobile & Web Spreadsheet Engine
            </Text>
          </View>
        </View>

        <TouchableOpacity
          style={[
            styles.themeBtn,
            {
              borderColor,
              backgroundColor: isDarkMode ? '#27272a' : '#ffffff',
            },
          ]}
          onPress={() => setIsDark(!isDark)}
          activeOpacity={0.7}
          accessibilityLabel="Toggle color theme"
        >
          <View
            style={[
              styles.themeDot,
              { backgroundColor: isDarkMode ? '#38bdf8' : '#09090b' },
            ]}
          />
          <Text style={[styles.themeBtnText, { color: textColor }]}>
            {isDarkMode ? 'Light' : 'Dark'}
          </Text>
        </TouchableOpacity>
      </View>

      {/* Preset Action Bar */}
      <View style={[styles.presetBar, { backgroundColor: headerBg, borderBottomColor: borderColor }]}>
        <ScrollView horizontal showsHorizontalScrollIndicator={false} contentContainerStyle={styles.presetScroll}>
          <Text style={[styles.presetLabel, { color: subtextColor }]}>Presets:</Text>
          <TouchableOpacity
            style={[
              styles.presetChip,
              {
                backgroundColor: activePreset === 'sales' ? accentColor : (isDarkMode ? '#27272a' : '#e2e8f0'),
              },
            ]}
            onPress={() => loadPreset('sales')}
            activeOpacity={0.7}
          >
            <Text
              style={[
                styles.presetChipText,
                { color: activePreset === 'sales' ? '#ffffff' : textColor },
              ]}
            >
              Sales Ledger
            </Text>
          </TouchableOpacity>

          <TouchableOpacity
            style={[
              styles.presetChip,
              {
                backgroundColor: activePreset === 'grades' ? accentColor : (isDarkMode ? '#27272a' : '#e2e8f0'),
              },
            ]}
            onPress={() => loadPreset('grades')}
            activeOpacity={0.7}
          >
            <Text
              style={[
                styles.presetChipText,
                { color: activePreset === 'grades' ? '#ffffff' : textColor },
              ]}
            >
              Student Grades
            </Text>
          </TouchableOpacity>

          <TouchableOpacity
            style={[
              styles.presetChip,
              {
                backgroundColor: activePreset === 'blank' ? accentColor : (isDarkMode ? '#27272a' : '#e2e8f0'),
              },
            ]}
            onPress={() => loadPreset('blank')}
            activeOpacity={0.7}
          >
            <Text
              style={[
                styles.presetChipText,
                { color: activePreset === 'blank' ? '#ffffff' : textColor },
              ]}
            >
              Blank Sheet
            </Text>
          </TouchableOpacity>

          <View style={styles.separator} />

          <TouchableOpacity
            style={[styles.clearChip, { borderColor }]}
            onPress={() => {
              sheetRef.current?.clear();
              setActivePreset('blank');
            }}
            activeOpacity={0.7}
          >
            <Text style={[styles.clearChipText, { color: '#ef4444' }]}>Clear Grid</Text>
          </TouchableOpacity>
        </ScrollView>
      </View>

      {/* Spreadsheet Main Container */}
      <View style={styles.sheetArea}>
        <BahiSpreadsheet
          ref={sheetRef}
          rows={50}
          columns={10}
          initialData={SALES_PRESET}
          accentColor={accentColor}
          isDark={isDarkMode}
          cellWidth={105}
          cellHeight={38}
          headerWidth={44}
          onSelectCell={(id, raw, comp) => {
            setSelectedCellInfo({ id, raw, comp });
          }}
          onChange={(grid) => {
            // Live updates if needed
          }}
        />
      </View>

      {/* Bottom Status Bar */}
      <View style={[styles.statusBar, { backgroundColor: headerBg, borderTopColor: borderColor }]}>
        <Text style={[styles.statusText, { color: subtextColor }]}>
          Selected: <Text style={[styles.statusHighlight, { color: accentColor }]}>{selectedCellInfo.id}</Text>
          {selectedCellInfo.raw.startsWith('=') && (
            <Text style={[styles.statusText, { color: subtextColor }]}>
              {' '}| Value: <Text style={[styles.statusHighlight, { color: '#10b981' }]}>{selectedCellInfo.comp}</Text>
            </Text>
          )}
        </Text>
        <Text style={[styles.statusHint, { color: subtextColor }]}>
          Formulas: =SUM, =AVG, =COUNT, =MAX, =MIN, =A1*B1
        </Text>
      </View>
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
  },
  header: {
    paddingHorizontal: 16,
    paddingVertical: 10,
    borderBottomWidth: 1,
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'space-between',
  },
  brandRow: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 10,
  },
  brandIcon: {
    width: 36,
    height: 36,
    borderRadius: 8,
  },
  titleBadgeRow: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 8,
  },
  headerTitle: {
    fontSize: 18,
    fontWeight: '800',
    letterSpacing: -0.3,
  },
  versionBadge: {
    paddingHorizontal: 6,
    paddingVertical: 2,
    borderRadius: 4,
  },
  versionText: {
    fontSize: 10,
    fontWeight: '700',
  },
  headerSubtitle: {
    fontSize: 11.5,
    fontWeight: '500',
    marginTop: 1,
  },
  themeBtn: {
    flexDirection: 'row',
    alignItems: 'center',
    gap: 6,
    paddingHorizontal: 12,
    paddingVertical: 6,
    borderRadius: 999,
    borderWidth: 1,
  },
  themeDot: {
    width: 8,
    height: 8,
    borderRadius: 4,
  },
  themeBtnText: {
    fontSize: 12.5,
    fontWeight: '700',
  },
  presetBar: {
    paddingVertical: 6,
    borderBottomWidth: 1,
  },
  presetScroll: {
    paddingHorizontal: 16,
    alignItems: 'center',
    gap: 8,
  },
  presetLabel: {
    fontSize: 12,
    fontWeight: '600',
  },
  presetChip: {
    paddingHorizontal: 12,
    paddingVertical: 5,
    borderRadius: 6,
  },
  presetChipText: {
    fontSize: 12,
    fontWeight: '600',
  },
  separator: {
    width: 1,
    height: 16,
    backgroundColor: '#94a3b8',
    opacity: 0.3,
    marginHorizontal: 4,
  },
  clearChip: {
    paddingHorizontal: 10,
    paddingVertical: 4,
    borderRadius: 6,
    borderWidth: 1,
  },
  clearChipText: {
    fontSize: 11.5,
    fontWeight: '700',
  },
  sheetArea: {
    flex: 1,
  },
  statusBar: {
    paddingHorizontal: 16,
    paddingVertical: 6,
    borderTopWidth: 1,
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  statusText: {
    fontSize: 12,
  },
  statusHighlight: {
    fontWeight: '700',
  },
  statusHint: {
    fontSize: 11,
  },
});
