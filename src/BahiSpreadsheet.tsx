import React, { forwardRef, useImperativeHandle, useMemo, useState } from 'react';
import {
  KeyboardAvoidingView,
  Platform,
  ScrollView,
  StyleSheet,
  Text,
  TextInput,
  TouchableOpacity,
  View,
} from 'react-native';
import { evaluateFormula } from './formulaEngine';
import { BahiSpreadsheetProps, BahiSpreadsheetRef, CellGrid } from './types';

export const BahiSpreadsheet = forwardRef<BahiSpreadsheetRef, BahiSpreadsheetProps>(
  (
    {
      rows = 30,
      columns = 8,
      initialData = {},
      onChange,
      onSelectCell,
      enableFormulas = true,
      accentColor = '#2563eb',
      cellWidth = 96,
      cellHeight = 38,
      headerWidth = 42,
      showFormulaBar = true,
      showQuickChips = true,
      style,
      readOnly = false,
      theme = 'light',
      isDark = false,
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const darkMode = isDark || theme === 'dark';

    const colLetters = useMemo(() => {
      if (Array.isArray(columns)) return columns;
      const count = Math.min(columns, 26);
      return Array.from({ length: count }, (_, i) => String.fromCharCode(65 + i));
    }, [columns]);

    const [data, setData] = useState<CellGrid>(initialData);
    const [selectedCell, setSelectedCell] = useState<string>('A1');
    const [inputText, setInputText] = useState<string>(initialData['A1'] || '');

    useImperativeHandle(ref, () => ({
      getCellValue: (cellId: string) => data[cellId] || '',
      getComputedValue: (cellId: string) =>
        enableFormulas ? evaluateFormula(data[cellId] || '', data) : data[cellId] || '',
      setCellValue: (cellId: string, val: string) => {
        setData((prev) => {
          const updated = { ...prev, [cellId]: val };
          if (onChange) onChange(updated);
          return updated;
        });
        if (selectedCell === cellId) setInputText(val);
      },
      getData: () => data,
      setData: (newData: CellGrid) => {
        setData(newData);
        if (onChange) onChange(newData);
        setInputText(newData[selectedCell] || '');
      },
      selectCell: (cellId: string) => {
        setSelectedCell(cellId);
        setInputText(data[cellId] || '');
        if (onSelectCell) {
          const raw = data[cellId] || '';
          const comp = enableFormulas ? evaluateFormula(raw, data) : raw;
          onSelectCell(cellId, raw, comp);
        }
      },
      clear: () => {
        setData({});
        setInputText('');
        if (onChange) onChange({});
      },
    }));

    const handleSelectCell = (cellId: string) => {
      setSelectedCell(cellId);
      const raw = data[cellId] || '';
      setInputText(raw);
      if (onSelectCell) {
        const comp = enableFormulas ? evaluateFormula(raw, data) : raw;
        onSelectCell(cellId, raw, comp);
      }
    };

    const handleCellChange = (text: string) => {
      if (readOnly) return;
      setInputText(text);
      setData((prev) => {
        const updated = { ...prev, [selectedCell]: text };
        if (onChange) onChange(updated);
        return updated;
      });
    };

    const insertQuickFormula = (prefix: string) => {
      if (readOnly) return;
      handleCellChange(prefix);
    };

    const handleCommitAndAdvance = () => {
      const col = selectedCell.charAt(0);
      const row = parseInt(selectedCell.slice(1), 10);
      if (!isNaN(row) && row < rows) {
        handleSelectCell(`${col}${row + 1}`);
      }
    };

    const activeCol = selectedCell.charAt(0);
    const activeRow = parseInt(selectedCell.slice(1), 10);
    const currentRaw = data[selectedCell] || '';
    const currentComputed = enableFormulas ? evaluateFormula(currentRaw, data) : currentRaw;

    // Theme palette
    const colors = useMemo(
      () => ({
        containerBg: darkMode ? '#09090b' : '#ffffff',
        gridBg: darkMode ? '#0f0f12' : '#f8fafc',
        cellBg: darkMode ? '#121215' : '#ffffff',
        cellBorder: darkMode ? '#27272a' : '#e2e8f0',
        colHeaderBg: darkMode ? '#18181b' : '#f8fafc',
        cornerHeaderBg: darkMode ? '#202024' : '#f1f5f9',
        activeHeaderBg: darkMode ? '#1e293b' : '#dbeafe',
        headerText: darkMode ? '#a1a1aa' : '#64748b',
        cellText: darkMode ? '#f4f4f5' : '#0f172a',
        selectedCellBg: darkMode ? '#172554' : '#eff6ff',
        formulaText: darkMode ? '#2dd4bf' : '#0f766e',
        quickBarBg: darkMode ? '#18181b' : '#f8fafc',
        quickBarBorder: darkMode ? '#27272a' : '#f1f5f9',
        chipBg: darkMode ? '#27272a' : '#e2e8f0',
        chipText: darkMode ? '#e4e4e7' : '#334155',
        formulaBarBg: darkMode ? '#121215' : '#ffffff',
        formulaBarBorder: darkMode ? '#27272a' : '#e2e8f0',
        formulaInputBg: darkMode ? '#18181b' : '#f8fafc',
        formulaInputBorder: darkMode ? '#27272a' : '#e2e8f0',
        formulaInputText: darkMode ? '#f4f4f5' : '#0f172a',
        placeholderText: darkMode ? '#71717a' : '#94a3b8',
        badgeBg: darkMode ? '#1e293b' : '#e0e7ff',
        previewBg: darkMode ? '#18181b' : '#fafafa',
        previewBorder: darkMode ? '#27272a' : '#f1f5f9',
        previewText: darkMode ? '#a1a1aa' : '#64748b',
        previewBold: darkMode ? '#34d399' : '#047857',
        clearBtnColor: darkMode ? '#71717a' : '#94a3b8',
      }),
      [darkMode]
    );

    return (
      <KeyboardAvoidingView
        behavior={Platform.OS === 'ios' ? 'padding' : undefined}
        style={[styles.container, { backgroundColor: colors.containerBg }, style]}
      >
        {/* Matrix Grid */}
        <View style={[styles.gridContainer, { backgroundColor: colors.gridBg }]}>
          <ScrollView horizontal showsHorizontalScrollIndicator={true} bounces={false}>
            <ScrollView showsVerticalScrollIndicator={true} bounces={false}>
              {/* Header Columns */}
              <View style={styles.row}>
                <View
                  style={[
                    styles.cell,
                    styles.cornerHeader,
                    {
                      width: headerWidth,
                      height: cellHeight,
                      backgroundColor: colors.cornerHeaderBg,
                      borderColor: colors.cellBorder,
                    },
                  ]}
                >
                  <Text style={[styles.headerText, { color: colors.headerText }]}>#</Text>
                </View>
                {colLetters.map((col) => {
                  const isColActive = activeCol === col;
                  return (
                    <View
                      key={col}
                      style={[
                        styles.cell,
                        styles.colHeader,
                        {
                          width: cellWidth,
                          height: cellHeight,
                          backgroundColor: isColActive ? colors.activeHeaderBg : colors.colHeaderBg,
                          borderColor: colors.cellBorder,
                        },
                      ]}
                    >
                      <Text
                        style={[
                          styles.headerText,
                          { color: colors.headerText },
                          isColActive && { color: accentColor, fontWeight: '800' },
                        ]}
                      >
                        {col}
                      </Text>
                    </View>
                  );
                })}
              </View>

              {/* Data Rows */}
              {Array.from({ length: rows }).map((_, rIdx) => {
                const rowNum = rIdx + 1;
                const isRowActive = activeRow === rowNum;

                return (
                  <View key={rowNum} style={styles.row}>
                    <View
                      style={[
                        styles.cell,
                        styles.rowHeader,
                        {
                          width: headerWidth,
                          height: cellHeight,
                          backgroundColor: isRowActive ? colors.activeHeaderBg : colors.colHeaderBg,
                          borderColor: colors.cellBorder,
                        },
                      ]}
                    >
                      <Text
                        style={[
                          styles.headerText,
                          { color: colors.headerText },
                          isRowActive && { color: accentColor, fontWeight: '800' },
                        ]}
                      >
                        {rowNum}
                      </Text>
                    </View>

                    {colLetters.map((col) => {
                      const cellId = `${col}${rowNum}`;
                      const isSelected = selectedCell === cellId;
                      const rawVal = data[cellId] || '';
                      const displayVal = enableFormulas ? evaluateFormula(rawVal, data) : rawVal;
                      const isFormula = rawVal.startsWith('=');

                      return (
                        <TouchableOpacity
                          key={cellId}
                          activeOpacity={0.7}
                          onPress={() => handleSelectCell(cellId)}
                          style={[
                            styles.cell,
                            styles.dataCell,
                            {
                              width: cellWidth,
                              height: cellHeight,
                              backgroundColor: isSelected ? colors.selectedCellBg : colors.cellBg,
                              borderColor: colors.cellBorder,
                            },
                            isSelected && [
                              styles.selectedCell,
                              { borderColor: accentColor },
                            ],
                          ]}
                        >
                          <Text
                            numberOfLines={1}
                            style={[
                              styles.cellText,
                              { color: colors.cellText },
                              isSelected && { color: accentColor, fontWeight: '700' },
                              isFormula && [styles.formulaCellText, { color: colors.formulaText }],
                            ]}
                          >
                            {displayVal}
                          </Text>
                        </TouchableOpacity>
                      );
                    })}
                  </View>
                );
              })}
            </ScrollView>
          </ScrollView>
        </View>

        {/* Quick Formula Helper Chips */}
        {showQuickChips && !readOnly && (
          <View
            style={[
              styles.quickBar,
              {
                backgroundColor: colors.quickBarBg,
                borderTopColor: colors.quickBarBorder,
              },
            ]}
          >
            <ScrollView
              horizontal
              showsHorizontalScrollIndicator={false}
              contentContainerStyle={styles.quickScroll}
            >
              <TouchableOpacity
                style={[styles.quickChip, { backgroundColor: colors.chipBg }]}
                onPress={() => insertQuickFormula('=SUM(')}
                activeOpacity={0.7}
              >
                <Text style={[styles.quickChipText, { color: colors.chipText }]}>∑ SUM</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.quickChip, { backgroundColor: colors.chipBg }]}
                onPress={() => insertQuickFormula('=AVG(')}
                activeOpacity={0.7}
              >
                <Text style={[styles.quickChipText, { color: colors.chipText }]}>AVG</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.quickChip, { backgroundColor: colors.chipBg }]}
                onPress={() => insertQuickFormula('=COUNT(')}
                activeOpacity={0.7}
              >
                <Text style={[styles.quickChipText, { color: colors.chipText }]}>COUNT</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.quickChip, { backgroundColor: colors.chipBg }]}
                onPress={() => insertQuickFormula('=MAX(')}
                activeOpacity={0.7}
              >
                <Text style={[styles.quickChipText, { color: colors.chipText }]}>MAX</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.quickChip, { backgroundColor: colors.chipBg }]}
                onPress={() => insertQuickFormula('=MIN(')}
                activeOpacity={0.7}
              >
                <Text style={[styles.quickChipText, { color: colors.chipText }]}>MIN</Text>
              </TouchableOpacity>
            </ScrollView>
          </View>
        )}

        {/* Bottom Formula Bar */}
        {showFormulaBar && (
          <View
            style={[
              styles.formulaBar,
              {
                backgroundColor: colors.formulaBarBg,
                borderTopColor: colors.formulaBarBorder,
              },
            ]}
          >
            <View style={[styles.cellBadge, { backgroundColor: colors.badgeBg }]}>
              <Text style={[styles.cellBadgeText, { color: accentColor }]}>{selectedCell}</Text>
            </View>
            <Text style={styles.fxSymbol}>fx</Text>
            <TextInput
              value={inputText}
              onChangeText={handleCellChange}
              onSubmitEditing={handleCommitAndAdvance}
              editable={!readOnly}
              placeholder="Enter text, number, or =SUM(C2:C4)..."
              placeholderTextColor={colors.placeholderText}
              style={[
                styles.formulaInput,
                {
                  backgroundColor: colors.formulaInputBg,
                  borderColor: colors.formulaInputBorder,
                  color: colors.formulaInputText,
                },
                Platform.OS === 'web' && ({ outlineStyle: 'none' } as any),
              ]}
              autoCapitalize="none"
              autoCorrect={false}
              returnKeyType="next"
            />
            {inputText.length > 0 && !readOnly && (
              <TouchableOpacity
                onPress={() => handleCellChange('')}
                style={styles.clearBtn}
                activeOpacity={0.7}
                accessibilityLabel="Clear cell input"
              >
                <Text style={[styles.clearBtnText, { color: colors.clearBtnColor }]}>✕</Text>
              </TouchableOpacity>
            )}
          </View>
        )}

        {/* Live Evaluated Preview */}
        {enableFormulas && currentRaw.startsWith('=') && (
          <View
            style={[
              styles.statusPreview,
              {
                backgroundColor: colors.previewBg,
                borderTopColor: colors.previewBorder,
              },
            ]}
          >
            <Text style={[styles.statusPreviewText, { color: colors.previewText }]}>
              Formula result:{' '}
              <Text style={[styles.statusBold, { color: colors.previewBold }]}>
                {currentComputed}
              </Text>
            </Text>
          </View>
        )}
      </KeyboardAvoidingView>
    );
  }
);

BahiSpreadsheet.displayName = 'BahiSpreadsheet';

const styles = StyleSheet.create({
  container: {
    flex: 1,
  },
  gridContainer: {
    flex: 1,
  },
  row: {
    flexDirection: 'row',
  },
  cell: {
    borderWidth: 0.5,
    justifyContent: 'center',
    paddingHorizontal: 6,
  },
  cornerHeader: {
    alignItems: 'center',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  colHeader: {
    alignItems: 'center',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  rowHeader: {
    alignItems: 'center',
    ...(Platform.OS === 'web' && ({ userSelect: 'none' } as any)),
  },
  headerText: {
    fontSize: 12,
    fontWeight: '700',
  },
  dataCell: {},
  selectedCell: {
    borderWidth: 2,
    zIndex: 10,
  },
  cellText: {
    fontSize: 13,
  },
  formulaCellText: {
    fontWeight: '500',
  },
  quickBar: {
    height: 38,
    borderTopWidth: 1,
  },
  quickScroll: {
    paddingHorizontal: 10,
    alignItems: 'center',
    gap: 6,
  },
  quickChip: {
    paddingHorizontal: 10,
    paddingVertical: 5,
    borderRadius: 6,
  },
  quickChipText: {
    fontSize: 11,
    fontWeight: '700',
  },
  formulaBar: {
    height: 50,
    flexDirection: 'row',
    alignItems: 'center',
    borderTopWidth: 1,
    paddingHorizontal: 10,
    gap: 8,
  },
  cellBadge: {
    paddingHorizontal: 8,
    paddingVertical: 4,
    borderRadius: 6,
  },
  cellBadgeText: {
    fontSize: 12,
    fontWeight: '700',
  },
  fxSymbol: {
    fontSize: 15,
    fontStyle: 'italic',
    fontWeight: '700',
    color: '#94a3b8',
  },
  formulaInput: {
    flex: 1,
    height: 38,
    borderRadius: 8,
    borderWidth: 1,
    paddingHorizontal: 10,
    fontSize: 14,
  },
  clearBtn: {
    padding: 6,
  },
  clearBtnText: {
    fontSize: 14,
    fontWeight: '700',
  },
  statusPreview: {
    paddingHorizontal: 12,
    paddingVertical: 4,
    borderTopWidth: 0.5,
  },
  statusPreviewText: {
    fontSize: 11,
  },
  statusBold: {
    fontWeight: '700',
  },
});
