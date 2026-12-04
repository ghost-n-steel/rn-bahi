import React, { useCallback, useState } from 'react';
import { Platform, SafeAreaView, StatusBar, StyleSheet } from 'react-native';
import * as DocumentPicker from 'expo-document-picker';
import { File, Paths } from 'expo-file-system';
import * as Sharing from 'expo-sharing';
import {
  BahiSpreadsheet,
  ExportFilePayload,
  ImportFilePayload,
  ThemeMode,
} from 'rn-bahi';

export default function App() {
  const [theme, setTheme] = useState<ThemeMode>('light');
  const isDark = theme === 'dark';

  const handlePickImportFile = useCallback(async (): Promise<ImportFilePayload | null> => {
    const picked = await DocumentPicker.getDocumentAsync({
      copyToCacheDirectory: true,
      multiple: false,
      type: [
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
        'application/vnd.oasis.opendocument.spreadsheet',
        'text/csv',
        'text/tab-separated-values',
        'text/plain',
        'text/html',
        'application/json',
        'text/xml',
        'application/xml',
        '*/*',
      ],
    });
    if (picked.canceled || !picked.assets?.[0]) {
      return null;
    }
    const asset = picked.assets[0];
    const file = new File(asset.uri);
    const bytes = await file.bytes();
    return {
      name: asset.name || 'workbook',
      data: bytes,
      mimeType: asset.mimeType,
    };
  }, []);

  const handleExportFile = useCallback(async (payload: ExportFilePayload): Promise<boolean> => {
    if (Platform.OS === 'web') return false;
    const canShare = await Sharing.isAvailableAsync();
    if (!canShare) return false;

    const outFile = new File(Paths.cache, payload.filename);
    outFile.create({ overwrite: true, intermediates: true });
    await outFile.write(payload.content);
    await Sharing.shareAsync(outFile.uri, {
      mimeType: payload.mimeType,
      dialogTitle: `Export ${payload.filename}`,
    });
    return true;
  }, []);

  return (
    <SafeAreaView
      style={[
        styles.container,
        { backgroundColor: isDark ? '#09090b' : '#ffffff' },
      ]}
    >
      <StatusBar barStyle={isDark ? 'light-content' : 'dark-content'} />
      <BahiSpreadsheet
        rows={50}
        columns={26}
        onThemeChange={setTheme}
        onPickImportFile={handlePickImportFile}
        onExportFile={handleExportFile}
      />
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    paddingTop: Platform.OS === 'android' ? StatusBar.currentHeight || 0 : 0,
    paddingBottom: Platform.OS === 'android' ? 24 : 0,
  },
});
