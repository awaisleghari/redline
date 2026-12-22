/** The light and dark rooms. public/theme.js applies the remembered one before the first paint; this wires the button. */
export type Theme = 'dark' | 'light';
export const themeNow = (): Theme => (document.documentElement.dataset.theme === 'light' ? 'light' : 'dark');

export function wireTheme(onChange?: (theme: Theme) => void): void {
  const buttons = Array.from(document.querySelectorAll<HTMLButtonElement>('[data-theme-toggle]'));
  const label = (): void => {
    for (const button of buttons) button.setAttribute('aria-label', themeNow() === 'dark' ? 'Switch to a light room' : 'Switch to a dark room');
  };
  for (const button of buttons) {
    button.addEventListener('click', () => {
      const next: Theme = themeNow() === 'dark' ? 'light' : 'dark';
      if (next === 'light') document.documentElement.dataset.theme = 'light';
      else delete document.documentElement.dataset.theme;
      try {
        localStorage.setItem('redline.theme', next);
      } catch {
        // Storage switched off: the choice lasts for this visit.
      }
      label();
      onChange?.(next);
    });
  }
  label();
}
