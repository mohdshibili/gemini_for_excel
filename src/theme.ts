import { useEffect, useLayoutEffect, useState } from 'react';

export type Theme = 'light' | 'dark';
export type ThemePreference = Theme | 'system';
const storageKey = 'gemini-excel-theme';

function storedPreference(): ThemePreference {
  try {
    const value = localStorage.getItem(storageKey);
    if (value === 'light' || value === 'dark') return value;
  } catch { /* Storage may be unavailable in an embedded Office window. */ }
  return 'system';
}

function automaticTheme(excelReady: boolean): Theme {
  if (excelReady) {
    try {
      const theme = Office.context.officeTheme;
      if (typeof theme?.isDarkTheme === 'boolean') return theme.isDarkTheme ? 'dark' : 'light';
      // Older Office versions expose theme colors without isDarkTheme.
      const color = theme?.bodyBackgroundColor;
      if (color && /^#[\da-f]{6}$/i.test(color)) {
        const [red, green, blue] = [1, 3, 5].map((offset) => parseInt(color.slice(offset, offset + 2), 16));
        return (red * .2126 + green * .7152 + blue * .0722) < 128 ? 'dark' : 'light';
      }
    } catch { /* Office theme detection is not supported by every host. */ }
  }
  return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}

function paintTheme(theme: Theme) {
  document.documentElement.dataset.theme = theme;
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', theme === 'dark' ? '#181c1b' : '#f4f6f5');
}

// Set colors before mounting React, including while Office.js is connecting.
export function initializeTheme() {
  const preference = storedPreference();
  paintTheme(preference === 'system' ? automaticTheme(false) : preference);
}

export function useTheme(excelReady: boolean) {
  const [preference, setPreference] = useState<ThemePreference>(storedPreference);
  const [automatic, setAutomatic] = useState<Theme>(() => automaticTheme(excelReady));
  const theme = preference === 'system' ? automatic : preference;

  useLayoutEffect(() => { paintTheme(theme); }, [theme]);
  useEffect(() => {
    const refresh = () => setAutomatic(automaticTheme(excelReady));
    const media = window.matchMedia('(prefers-color-scheme: dark)');
    const syncStorage = (event: StorageEvent) => {
      if (event.key === storageKey || event.key === null) setPreference(storedPreference());
    };
    refresh();
    media.addEventListener('change', refresh);
    // Excel has no cross-platform OfficeThemeChanged event. Re-read on return.
    window.addEventListener('focus', refresh);
    document.addEventListener('visibilitychange', refresh);
    window.addEventListener('storage', syncStorage);
    return () => {
      media.removeEventListener('change', refresh);
      window.removeEventListener('focus', refresh);
      document.removeEventListener('visibilitychange', refresh);
      window.removeEventListener('storage', syncStorage);
    };
  }, [excelReady]);

  function setTheme(value: ThemePreference) {
    setPreference(value);
    setAutomatic(automaticTheme(excelReady));
    try { localStorage.setItem(storageKey, value); } catch { /* Keep this tab's choice. */ }
  }

  return { theme, preference, setTheme };
}
