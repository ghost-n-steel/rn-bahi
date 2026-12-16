import React, { useCallback, useState } from 'react';
import { Platform, SafeAreaView, StatusBar, StyleSheet } from 'react-native';
import * as DocumentPicker from 'expo-document-picker';
import { File as ExpoFile, Paths } from 'expo-file-system';
import * as Sharing from 'expo-sharing';
import {
  BahiSpreadsheet,
  ExportFilePayload,
  ImportFilePayload,
  ThemeMode,
} from 'rn-bahi';

function isBinarySpreadsheetAsset(name: string, bytes: Uint8Array): boolean {
  if (/\.(xlsx|xlsm|xlsb|xls|ods)$/i.test(name)) {
    return true;
  }
  if (bytes.length >= 4) {
    // ZIP container (OOXML/ODS: PK\x03\x04) or Compound File Binary (legacy XLS: D0 CF 11 E0)
    if (
      (bytes[0] === 0x50 && bytes[1] === 0x4b) ||
      (bytes[0] === 0xd0 && bytes[1] === 0xcf)
    ) {
      return true;
    }
  }
  return false;
}

export default function App() {
  const [theme, setTheme] = useState<ThemeMode>('light');
  const isDark = theme === 'dark';

  const handlePickImportFile = useCallback(async (): Promise<ImportFilePayload | null> => {
    const picked = await DocumentPicker.getDocumentAsync({
      // On Android in Expo Go, copyToCacheDirectory writes to the host app's unscoped cache dir
      // which fails expo-file-system's scoped READ check; reading the SAF content:// URI directly works.
      copyToCacheDirectory: Platform.OS === 'ios',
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
    const name = asset.name || 'workbook';

    if (Platform.OS === 'web') {
      const webFile = (asset as { file?: { arrayBuffer?: () => Promise<ArrayBuffer> } }).file;
      let buffer: ArrayBuffer;
      if (webFile && typeof webFile.arrayBuffer === 'function') {
        buffer = await webFile.arrayBuffer();
      } else {
        const response = await fetch(asset.uri);
        buffer = await response.arrayBuffer();
      }
      const bytes = new Uint8Array(buffer);
      const data: string | Uint8Array =
        !isBinarySpreadsheetAsset(name, bytes) && typeof TextDecoder !== 'undefined'
          ? new TextDecoder('utf-8').decode(bytes)
          : bytes;
      return {
        name,
        data,
        mimeType: asset.mimeType,
      };
    }

    let bytes: Uint8Array;
    try {
      const nativeFile = new ExpoFile(asset.uri);
      bytes = await nativeFile.bytes();
    } catch {
      const response = await fetch(asset.uri);
      bytes = new Uint8Array(await response.arrayBuffer());
    }
    return {
      name,
      data: bytes,
      mimeType: asset.mimeType,
    };
  }, []);

  const handleExportFile = useCallback(async (payload: ExportFilePayload): Promise<boolean> => {
    if (Platform.OS === 'web') return false;
    const canShare = await Sharing.isAvailableAsync();
    if (!canShare) return false;

    const outFile = new ExpoFile(Paths.cache, payload.filename);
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
  },
});
