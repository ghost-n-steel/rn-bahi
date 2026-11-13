import React, { forwardRef, useImperativeHandle, useState } from 'react';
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
    }: BahiSpreadsheetProps,
    ref: React.Ref<BahiSpreadsheetRef>
  ) => {
    const colLetters = React.useMemo(() => {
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

    const activeCol = selectedCell.charAt(0);
    const activeRow = parseInt(selectedCell.slice(1), 10);
    const currentRaw = data[selectedCell] || '';
    const currentComputed = enableFormulas ? evaluateFormula(currentRaw, data) : currentRaw;

    return (
      <KeyboardAvoidingView
        behavior={Platform.OS === 'ios' ? 'padding' : undefined}
        style={[styles.container, style]}
      >
        {/* Matrix Grid */}
        <View style={styles.gridContainer}>
          <ScrollView horizontal showsHorizontalScrollIndicator={true} bounces={false}>
            <ScrollView showsVerticalScrollIndicator={true} bounces={false}>
              {/* Header Columns */}
              <View style={styles.row}>
                <View style={[styles.cell, { width: headerWidth, height: cellHeight }, styles.cornerHeader]}>
                  <Text style={styles.headerText}>#</Text>
                </View>
                {colLetters.map((col) => {
                  const isColActive = activeCol === col;
                  return (
                    <View
                      key={col}
                      style={[
                        styles.cell,
                        { width: cellWidth, height: cellHeight },
                        styles.colHeader,
                        isColActive && { backgroundColor: '#dbeafe' },
                      ]}
                    >
                      <Text
                        style={[
                          styles.headerText,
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
                        { width: headerWidth, height: cellHeight },
                        styles.rowHeader,
                        isRowActive && { backgroundColor: '#dbeafe' },
                      ]}
                    >
                      <Text
                        style={[
                          styles.headerText,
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
                            { width: cellWidth, height: cellHeight },
                            styles.dataCell,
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
                              isSelected && { color: accentColor, fontWeight: '700' },
                              isFormula && styles.formulaCellText,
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
          <View style={styles.quickBar}>
            <ScrollView
              horizontal
              showsHorizontalScrollIndicator={false}
              contentContainerStyle={styles.quickScroll}
            >
              <TouchableOpacity
                style={styles.quickChip}
                onPress={() => insertQuickFormula('=SUM(')}
                activeOpacity={0.7}
              >
                <Text style={styles.quickChipText}>? SUM</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={styles.quickChip}
                onPress={() => insertQuickFormula('=AVG(')}
                activeOpacity={0.7}
              >
                <Text style={styles.quickChipText}>AVG</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={styles.quickChip}
                onPress={() => insertQuickFormula('=COUNT(')}
                activeOpacity={0.7}
              >
                <Text style={styles.quickChipText}>COUNT</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={styles.quickChip}
                onPress={() => insertQuickFormula('=MAX(')}
                activeOpacity={0.7}
              >
                <Text style={styles.quickChipText}>MAX</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={styles.quickChip}
                onPress={() => insertQuickFormula('=MIN(')}
                activeOpacity={0.7}
              >
                <Text style={styles.quickChipText}>MIN</Text>
              </TouchableOpacity>
            </ScrollView>
          </View>
        )}

        {/* Bottom Formula Bar */}
        {showFormulaBar && (
          <View style={styles.formulaBar}>
            <View style={[styles.cellBadge, { backgroundColor: '#e0e7ff' }]}>
              <Text style={[styles.cellBadgeText, { color: accentColor }]}>{selectedCell}</Text>
            </View>
            <Text style={styles.fxSymbol}>fx</Text>
            <TextInput
              value={inputText}
              onChangeText={handleCellChange}
              editable={!readOnly}
              placeholder="Enter text, number, or =SUM(C2:C4)..."
              placeholderTextColor="#94a3b8"
              style={styles.formulaInput}
              autoCapitalize="none"
              autoCorrect={false}
            />
            {inputText.length > 0 && !readOnly && (
              <TouchableOpacity
                onPress={() => handleCellChange('')}
                style={styles.clearBtn}
                activeOpacity={0.7}
              >
                <Text style={styles.clearBtnText}>?</Text>
              </TouchableOpacity>
            )}
          </View>
        )}

        {/* Live Evaluated Preview */}
        {enableFormulas && currentRaw.startsWith('=') && (
          <View style={styles.statusPreview}>
            <Text style={styles.statusPreviewText}>
              Formula result: <Text style={styles.statusBold}>{currentComputed}</Text>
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
    backgroundColor: '#ffffff',
  },
  gridContainer: {
    flex: 1,
    backgroundColor: '#f8fafc',
  },
  row: {
    flexDirection: 'row',
  },
  cell: {
    borderWidth: 0.5,
    borderColor: '#e2e8f0',
    justifyContent: 'center',
    paddingHorizontal: 6,
  },
  cornerHeader: {
    backgroundColor: '#f1f5f9',
    alignItems: 'center',
  },
  colHeader: {
    backgroundColor: '#f8fafc',
    alignItems: 'center',
  },
  rowHeader: {
    backgroundColor: '#f8fafc',
    alignItems: 'center',
  },
  headerText: {
    fontSize: 12,
    fontWeight: '700',
    color: '#64748b',
  },
  dataCell: {
    backgroundColor: '#ffffff',
  },
  selectedCell: {
    backgroundColor: '#eff6ff',
    borderWidth: 2,
    zIndex: 10,
  },
  cellText: {
    fontSize: 13,
    color: '#0f172a',
  },
  formulaCellText: {
    color: '#0f766e',
    fontWeight: '500',
  },
  quickBar: {
    height: 38,
    backgroundColor: '#f8fafc',
    borderTopWidth: 1,
    borderTopColor: '#f1f5f9',
  },
  quickScroll: {
    paddingHorizontal: 10,
    alignItems: 'center',
    gap: 6,
  },
  quickChip: {
    paddingHorizontal: 10,
    paddingVertical: 5,
    backgroundColor: '#e2e8f0',
    borderRadius: 6,
  },
  quickChipText: {
    fontSize: 11,
    fontWeight: '700',
    color: '#334155',
  },
  formulaBar: {
    height: 50,
    flexDirection: 'row',
    alignItems: 'center',
    backgroundColor: '#ffffff',
    borderTopWidth: 1,
    borderTopColor: '#e2e8f0',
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
    backgroundColor: '#f8fafc',
    borderRadius: 8,
    borderWidth: 1,
    borderColor: '#e2e8f0',
    paddingHorizontal: 10,
    fontSize: 14,
    color: '#0f172a',
  },
  clearBtn: {
    padding: 6,
  },
  clearBtnText: {
    fontSize: 14,
    color: '#94a3b8',
    fontWeight: '600',
  },
  statusPreview: {
    paddingHorizontal: 12,
    paddingVertical: 4,
    backgroundColor: '#fafafa',
    borderTopWidth: 0.5,
    borderTopColor: '#f1f5f9',
  },
  statusPreviewText: {
    fontSize: 11,
    color: '#64748b',
  },
  statusBold: {
    fontWeight: '700',
    color: '#047857',
  },
});
