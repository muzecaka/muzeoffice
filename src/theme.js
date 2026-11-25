// Appearance: System / Light / Dark, plus "night mode" for document pages (like WPS).
// Night mode only changes how pages look on screen; files, exports and printing are unaffected.

const THEME_KEY = 'muze-theme';
const PAGES_KEY = 'muze-dark-pages';
const media = window.matchMedia?.('(prefers-color-scheme: dark)');

const read = (k, d) => { try { return localStorage.getItem(k) ?? d; } catch { return d; } };
const write = (k, v) => { try { localStorage.setItem(k, v); } catch { /* ignore */ } };

export const getTheme = () => read(THEME_KEY, 'system');
export const getDarkPages = () => read(PAGES_KEY, 'on') === 'on';
export const isDark = () => getTheme() === 'dark' || (getTheme() === 'system' && !!media?.matches);

export function applyTheme() {
  const root = document.documentElement;
  const t = getTheme();
  if (t === 'system') delete root.dataset.theme; else root.dataset.theme = t;
  root.dataset.pages = isDark() && getDarkPages() ? 'dark' : 'light';
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', isDark() ? '#171a23' : '#4f46e5');
  window.dispatchEvent(new CustomEvent('muze:theme'));
}

export function setTheme(t) { write(THEME_KEY, t); applyTheme(); }
export function setDarkPages(on) { write(PAGES_KEY, on ? 'on' : 'off'); applyTheme(); }
export function toggleDarkPages() {
  if (!isDark()) { setTheme('dark'); setDarkPages(true); return; }
  setDarkPages(!getDarkPages());
}

/** Menu entries for the File menu / home appearance menu. */
export function themeMenuItems(icon) {
  const t = getTheme();
  const mark = (on) => (on ? '  ✓' : '');
  return [
    { heading: 'Appearance' },
    { label: `Light${mark(t === 'light')}`, icon: icon('sun', 16), action: () => setTheme('light') },
    { label: `Dark${mark(t === 'dark')}`, icon: icon('moon', 16), action: () => setTheme('dark') },
    { label: `Same as device${mark(t === 'system')}`, icon: icon('monitor', 16), action: () => setTheme('system') },
    { label: `Dark pages in dark mode${mark(getDarkPages())}`, icon: icon('doc', 16), action: () => setDarkPages(!getDarkPages()) },
  ];
}

media?.addEventListener?.('change', applyTheme);
applyTheme();
