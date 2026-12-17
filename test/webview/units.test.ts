import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { effectiveTheme } from '../../src/webview/theme';
import { columnWidths, ROW_HEIGHT, visibleRange } from '../../src/webview/virtual';
import { reduce } from '../../src/webview/App';
import { scenarioService } from '../unit/host/fixtures';

describe('visibleRange', () => {
  it('returns the lines in view plus overscan, clamped to the data', () => {
    expect(visibleRange(0, 240, 1000)).toEqual({ start: 0, end: 16 });
    expect(visibleRange(ROW_HEIGHT * 100, 240, 1000)).toEqual({ start: 94, end: 116 });
    expect(visibleRange(ROW_HEIGHT * 995, 240, 1000)).toEqual({ start: 989, end: 1000 });
    expect(visibleRange(0, 240, 3)).toEqual({ start: 0, end: 3 });
    expect(visibleRange(-50, 240, 0)).toEqual({ start: 0, end: 0 });
  });

  it('assumes a default viewport before the first measurement', () => {
    const range = visibleRange(0, 0, 10_000);
    expect(range.end).toBeGreaterThan(20);
    expect(range.end).toBeLessThan(60);
  });
});

describe('columnWidths', () => {
  it('sizes columns from the header and the first rows, within limits', () => {
    const widths = columnWidths(['A', 'Name'], [[{ t: 'x' }, { t: 'a very long company name that goes on and on and on and on and on and on and on and on and on' }], null, [{ t: 'yy' }]]);
    expect(widths[0]).toBe(56);
    expect(widths[1]).toBe(280);
  });

  it('only samples the first rows, so a huge sheet costs nothing', () => {
    const rows = Array.from({ length: 100_000 }, () => [{ t: 'x' }]);
    rows[50_000] = [{ t: 'z'.repeat(60) }];
    expect(columnWidths(['A'], rows)[0]).toBe(56);
  });
});

describe('effectiveTheme', () => {
  const body = (...classes: string[]): { classList: { contains(name: string): boolean } } => ({ classList: { contains: (name) => classes.includes(name) } });

  it('returns the setting, except that a high-contrast theme always wins', () => {
    expect(effectiveTheme('auto', body('vscode-dark'))).toBe('auto');
    expect(effectiveTheme('light', body('vscode-dark'))).toBe('light');
    expect(effectiveTheme('dark', body('vscode-light'))).toBe('dark');
    expect(effectiveTheme('light', body('vscode-high-contrast'))).toBe('hc');
    expect(effectiveTheme('dark', body('vscode-high-contrast-light'))).toBe('hc');
  });
});

describe('window state', () => {
  it('applies each host message and dismisses a notice', () => {
    const initial = reduce({ strings: {}, theme: 'auto', snapshot: undefined, notice: undefined, busy: false, failed: undefined }, { type: 'busy', busy: true });
    const snapshot = scenarioService('acceptance-append').snapshot();
    let state = reduce(initial, { type: 'init', strings: { a: 'b' }, theme: 'dark' });
    state = reduce(state, { type: 'snapshot', snapshot });
    state = reduce(state, { type: 'notice', notice: { kind: 'info', text: 'x', undo: false } });
    state = reduce(state, { type: 'failed', text: 'boom' });
    expect(state).toMatchObject({ strings: { a: 'b' }, theme: 'dark', busy: false, failed: 'boom' });
    expect(state.notice?.text).toBe('x');
    state = reduce(state, { type: 'snapshot', snapshot });
    expect(state.failed).toBeUndefined();
    state = reduce(state, { type: 'theme', theme: 'light' });
    expect(state.theme).toBe('light');
    expect(reduce(state, { type: 'dismissNotice' }).notice).toBeUndefined();
  });
});

describe('colour contrast (WCAG AA, at least 4.5:1)', () => {
  const css = readFileSync(path.resolve('src', 'webview', 'styles.css'), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');

  function tokens(selector: string): Record<string, string> {
    const out: Record<string, string> = {};
    for (const block of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
      const selectors = (block[1] ?? '').split(',').map((s) => s.trim());
      if (selectors.includes(selector)) {
        for (const decl of (block[2] ?? '').matchAll(/(--emr-[a-z0-9-]+):\s*([^;]+);/g)) {
          out[decl[1] as string] = (decl[2] as string).trim();
        }
      }
    }
    return out;
  }

  function luminance(hex: string): number {
    const n = parseInt(hex.slice(1), 16);
    const channel = (v: number): number => {
      const s = v / 255;
      return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
    };
    return 0.2126 * channel((n >> 16) & 255) + 0.7152 * channel((n >> 8) & 255) + 0.0722 * channel(n & 255);
  }

  function ratio(a: string, b: string): number {
    const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x) as [number, number];
    return (hi + 0.05) / (lo + 0.05);
  }

  const light = { ...tokens(".emr-root"), ...tokens(".emr-root[data-theme='light']") };
  const dark = { ...tokens(".emr-root"), ...tokens("body.vscode-dark .emr-root[data-theme='auto']"), ...tokens(".emr-root[data-theme='dark']") };
  const hc = { ...tokens(".emr-root"), ...tokens(".emr-root[data-theme='hc']") };
  const hcLight = { ...hc, ...tokens("body.vscode-high-contrast-light .emr-root[data-theme='hc']") };
  // In the auto theme the text colour comes from VS Code; these are the stock Light+ and Dark+ values.
  const palettes: [string, Record<string, string>, string][] = [
    ['light', light, '#3b3b3b'],
    ['dark', dark, '#cccccc'],
    ['high contrast', hc, '#ffffff'],
    ['high contrast light', hcLight, '#000000'],
  ];
  const backgrounds = ['--emr-incoming-row', '--emr-incoming-cell', '--emr-current-row', '--emr-current-cell', '--emr-same-row', '--emr-conflict-bar', '--emr-stripe-a', '--emr-stripe-b', '--emr-fold'];

  it.each(palettes)('keeps body text readable on every diff background in the %s palette', (_name, tokenMap, foreground) => {
    for (const background of backgrounds) {
      const value = tokenMap[background] as string;
      expect(value, background).toMatch(/^#[0-9a-f]{6}$/);
      expect(ratio(foreground, value), `${background} ${value} against ${foreground}`).toBeGreaterThanOrEqual(4.5);
    }
  });

  it.each(palettes)('keeps accent and amber text readable on their backgrounds in the %s palette', (_name, tokenMap) => {
    const pairs: [string, string][] = [
      ['--emr-conflict-accent', '--emr-conflict-bar'],
      ['--emr-conflict-accent', '--emr-stripe-a'],
      ['--emr-conflict-accent', '--emr-stripe-b'],
      ['--emr-incoming-accent', '--emr-incoming-row'],
      ['--emr-current-accent', '--emr-current-row'],
    ];
    for (const [text, background] of pairs) {
      expect(ratio(tokenMap[text] as string, tokenMap[background] as string), `${text} on ${background}`).toBeGreaterThanOrEqual(4.5);
    }
  });

  it('draws the forced light and dark palettes with literal colours, so they do not depend on the VS Code theme', () => {
    for (const mode of ['light', 'dark']) {
      const forced = tokens(`.emr-root[data-theme='${mode}']`);
      for (const key of ['--emr-bg', '--emr-fg', '--emr-border', '--emr-btn-bg', '--emr-btn-fg']) {
        expect(forced[key], `${mode} ${key}`).toMatch(/^#[0-9a-f]{6}$/);
      }
      expect(ratio(forced['--emr-fg'] as string, forced['--emr-bg'] as string)).toBeGreaterThanOrEqual(4.5);
      expect(ratio(forced['--emr-btn-fg'] as string, forced['--emr-btn-bg'] as string)).toBeGreaterThanOrEqual(4.5);
    }
  });

  it('follows the --vscode-* variables in the auto theme', () => {
    const auto = tokens('.emr-root');
    expect(auto['--emr-bg']).toContain('--vscode-editor-background');
    expect(auto['--emr-fg']).toContain('--vscode-foreground');
    expect(auto['--emr-btn-bg']).toContain('--vscode-button-background');
  });
});
