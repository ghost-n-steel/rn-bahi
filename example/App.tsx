import React, { useState } from 'react';
import { Platform, SafeAreaView, StatusBar, StyleSheet } from 'react-native';
import { BahiSpreadsheet, ThemeMode } from 'rn-bahi';

export default function App() {
  const [theme, setTheme] = useState<ThemeMode>('light');
  const isDark = theme === 'dark';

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
      />
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    paddingTop: Platform.OS === 'android' ? StatusBar.currentHeight || 0 : 0,
    paddingBottom: Platform.OS === 'android' ? 12 : 0,
  },
});
