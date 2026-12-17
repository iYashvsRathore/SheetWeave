import type { ThemeSetting } from '../shared/messages';

/** The palette the window uses: `hc` (a VS Code high-contrast theme) always wins over the override. */
export type EffectiveTheme = 'auto' | 'light' | 'dark' | 'hc';

export function effectiveTheme(setting: ThemeSetting, body: { readonly classList: { contains(name: string): boolean } }): EffectiveTheme {
  if (body.classList.contains('vscode-high-contrast') || body.classList.contains('vscode-high-contrast-light')) {
    return 'hc';
  }
  return setting;
}
