import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { ACTION_IDS, parseWebviewMessage } from '../../../src/shared/messages';
import { format, l10nBundle, makeTranslate, STRINGS } from '../../../src/shared/strings';

describe('string catalog', () => {
  it('keeps l10n/bundle.l10n.json in step with the catalog (run "npm run l10n" after changing a string)', () => {
    const bundle: unknown = JSON.parse(readFileSync(path.resolve('l10n', 'bundle.l10n.json'), 'utf8'));
    expect(bundle).toEqual(l10nBundle());
  });

  it('formats placeholders and leaves an unfilled one visible', () => {
    expect(format('{0} of {1}', [2, 'x'])).toBe('2 of x');
    expect(format('{0} and {1}', ['a'])).toBe('a and {1}');
  });

  it('falls back to English for a string the host did not translate', () => {
    const t = makeTranslate({ 'ui.undo': 'Annuler' });
    expect(t('ui.undo')).toBe('Annuler');
    expect(t('ui.redo')).toBe('Redo');
  });

  it('uses the same placeholders in every string, so a translation cannot be applied to the wrong arguments', () => {
    for (const [key, value] of Object.entries(STRINGS)) {
      const indexes = [...value.matchAll(/\{(\d+)\}/g)].map((m) => Number(m[1]));
      const highest = indexes.length === 0 ? -1 : Math.max(...indexes);
      for (let i = 0; i <= highest; i++) {
        expect(indexes, `${key} skips {${i}}`).toContain(i);
      }
    }
  });
});

describe('webview messages', () => {
  it('accepts every message the window sends', () => {
    const messages: unknown[] = [
      { type: 'ready' },
      { type: 'resolve', id: 'a', action: 'incoming' },
      { type: 'applyScope', scope: 'sheet', action: 'combination-current-first' },
      { type: 'revert', id: 'a' },
      { type: 'reset', scope: 'workbook' },
      { type: 'undo' },
      { type: 'redo' },
      { type: 'navigate', direction: 'next' },
      { type: 'selectSheet', key: 'k' },
      { type: 'selectConflict', id: 'a' },
      { type: 'setShowOnlyChanged', value: false },
      { type: 'toggleFold', id: 'p0' },
      { type: 'openInExcel' },
      { type: 'refresh' },
      { type: 'setTheme', theme: 'dark' },
      { type: 'acceptMerge' },
    ];
    for (const message of messages) {
      expect(parseWebviewMessage(message)).toEqual(message);
    }
    expect(ACTION_IDS).toHaveLength(4);
  });

  it.each([
    ['not an object', 'resolve'],
    ['null', null],
    ['unknown type', { type: 'format-disk' }],
    ['no type', {}],
    ['bad action', { type: 'resolve', id: 'a', action: 'delete-everything' }],
    ['missing id', { type: 'resolve', action: 'incoming' }],
    ['bad scope', { type: 'applyScope', scope: 'planet', action: 'incoming' }],
    ['bad action in applyScope', { type: 'applyScope', scope: 'sheet', action: 3 }],
    ['revert without id', { type: 'revert' }],
    ['bad reset scope', { type: 'reset', scope: 'x' }],
    ['bad direction', { type: 'navigate', direction: 'sideways' }],
    ['sheet without key', { type: 'selectSheet' }],
    ['conflict without id', { type: 'selectConflict' }],
    ['non-boolean filter', { type: 'setShowOnlyChanged', value: 'yes' }],
    ['fold without id', { type: 'toggleFold' }],
    ['bad theme', { type: 'setTheme', theme: 'neon' }],
  ])('rejects a message that is %s', (_name, message) => {
    expect(parseWebviewMessage(message)).toBeUndefined();
  });
});
