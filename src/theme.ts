// Shared theme preference helper matching Trop (trop-v2/src/theme.ts).
// Uses the same localStorage key ('trop:theme') and <html data-theme="light|dark"> contract.

import { t } from './i18n';

export const THEME_STORAGE_KEY = 'trop:theme';

export type ThemePreference = 'light' | 'dark';

export function readThemePreference(): ThemePreference | null {
  if (typeof window === 'undefined') return null;
  try {
    const saved = window.localStorage.getItem(THEME_STORAGE_KEY);
    return saved === 'light' || saved === 'dark' ? saved : null;
  } catch {
    return null;
  }
}

export function isDarkThemeActive(): boolean {
  if (typeof document === 'undefined') return false;
  const attr = document.documentElement.getAttribute('data-theme');
  if (attr === 'dark') return true;
  if (attr === 'light') return false;
  if (typeof window !== 'undefined' && typeof window.matchMedia === 'function') {
    return window.matchMedia('(prefers-color-scheme: dark)').matches;
  }
  return false;
}

export function applyThemePreference(theme: ThemePreference): void {
  if (typeof document !== 'undefined') {
    document.documentElement.setAttribute('data-theme', theme);
  }
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, theme);
    } catch {
      // Storage unavailable (private mode / sandbox): DOM attribute still applies for this session.
    }
  }
}

export function toggleThemePreference(): ThemePreference {
  const next: ThemePreference = isDarkThemeActive() ? 'light' : 'dark';
  applyThemePreference(next);
  return next;
}

export function themeToggleLabel(isDark: boolean): string {
  return isDark ? t('Przełącz na jasny wygląd') : t('Przełącz na ciemny wygląd');
}
