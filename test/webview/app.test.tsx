// @vitest-environment jsdom
import { act, cleanup, fireEvent, screen, waitFor, within } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import type { GridLine, Snapshot } from '../../src/shared/messages';
import { scenarioService } from '../unit/host/fixtures';
import { mount, snapshotOf } from './harness';

afterEach(() => {
  cleanup();
  document.body.className = '';
});

const pane = (name: string): HTMLElement => screen.getByRole('region', { name });
const header = (name: string): HTMLElement => pane(name).querySelector('.pane-head') as HTMLElement;

function resolvedEverything(scenario: string, action: 'incoming' | 'current' = 'incoming'): Snapshot {
  const service = scenarioService(scenario);
  return service.applyScope('workbook', action).snapshot;
}

describe('title bar', () => {
  it('shows the file, the refs, the unresolved count and the toolbar, and asks the host for the snapshot when mounted', () => {
    const h = mount(snapshotOf('three-sheets'));
    expect(h.sent('ready')).toHaveLength(1);
    expect(screen.getByRole('heading', { name: 'sales-report.xlsx — Resolve Excel Conflict' })).toBeTruthy();
    expect(screen.getByText('Merging feature/q4 into main')).toBeTruthy();
    expect(screen.getByText('7 unresolved')).toBeTruthy();
    for (const name of ['↑ Previous', '↓ Next', 'Undo', 'Redo', 'Accept Merge', 'More actions']) {
      expect(screen.getByRole('button', { name })).toBeTruthy();
    }
  });

  it('disables Accept Merge, Undo and Redo until they apply, and makes Accept Merge primary when nothing is left', () => {
    const h = mount(snapshotOf('three-sheets'));
    expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Accept Merge' }).disabled).toBe(true);
    expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Undo' }).disabled).toBe(true);
    expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Redo' }).disabled).toBe(true);
    h.send({ type: 'snapshot', snapshot: resolvedEverything('three-sheets') });
    const accept = screen.getByRole<HTMLButtonElement>('button', { name: 'Accept Merge' });
    expect(accept.disabled).toBe(false);
    expect(accept.className).toContain('primary');
    expect(screen.getByText('✓ All resolved')).toBeTruthy();
    expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Undo' }).disabled).toBe(false);
    fireEvent.click(accept);
    expect(h.sent('acceptMerge')).toHaveLength(1);
  });

  it('sends Previous, Next, Undo and Redo', () => {
    const service = scenarioService('three-sheets');
    const [first, second] = service.snapshot().conflicts;
    service.resolve(first?.id ?? '', 'incoming');
    service.resolve(second?.id ?? '', 'incoming');
    const done = service.undo().snapshot;
    const h = mount(done);
    fireEvent.click(screen.getByRole('button', { name: '↑ Previous' }));
    fireEvent.click(screen.getByRole('button', { name: '↓ Next' }));
    fireEvent.click(screen.getByRole('button', { name: 'Undo' }));
    fireEvent.click(screen.getByRole('button', { name: 'Redo' }));
    expect(h.post.mock.calls.slice(1).map((c) => c[0])).toEqual([
      { type: 'navigate', direction: 'previous' },
      { type: 'navigate', direction: 'next' },
      { type: 'undo' },
      { type: 'redo' },
    ]);
  });

  it('shows what is happening while a long operation runs, and blocks Accept Merge', () => {
    const h = mount(resolvedEverything('three-sheets'));
    h.send({ type: 'busy', busy: true });
    expect(screen.getByText('Working…')).toBeTruthy();
    expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Accept Merge' }).disabled).toBe(true);
    h.send({ type: 'busy', busy: false });
    expect(screen.queryByText('Working…')).toBeNull();
  });

  it('shows a failure from the host as an alert', () => {
    const h = mount(snapshotOf('three-sheets'));
    h.send({ type: 'failed', text: 'the worker stopped' });
    expect(screen.getByRole('alert').textContent).toBe('The merge window failed: the worker stopped');
  });
});

describe('sheet bar', () => {
  it('labels each tab with its unresolved count, or a tick when none is left, and selects on click', () => {
    const service = scenarioService('three-sheets');
    const orders = service.snapshot().tabs[0]?.key ?? '';
    service.resolve(service.snapshot().conflicts[0]?.id ?? '', 'incoming');
    service.selectSheet(orders);
    const h = mount(service.snapshot());
    const tabs = screen.getAllByRole('tab');
    expect(tabs.map((t) => t.textContent)).toEqual(['Orders ✓', 'Customers (4)', 'Summary (2)']);
    expect(tabs.map((t) => t.getAttribute('aria-selected'))).toEqual(['true', 'false', 'false']);
    expect(tabs[1]?.getAttribute('aria-label')).toBe('Customers, 4 unresolved');
    expect(tabs[0]?.getAttribute('aria-label')).toBe('Orders, all resolved');
    fireEvent.click(tabs[1] as HTMLElement);
    expect(h.sent('selectSheet')).toEqual([{ type: 'selectSheet', key: service.snapshot().tabs[1]?.key }]);
  });

  it('has "Show only changed rows" on by default and sends the change', () => {
    const h = mount(snapshotOf('three-sheets'));
    const box = screen.getByRole<HTMLInputElement>('checkbox', { name: 'Show only changed rows' });
    expect(box.checked).toBe(true);
    fireEvent.click(box);
    expect(h.sent('setShowOnlyChanged')).toEqual([{ type: 'setShowOnlyChanged', value: false }]);
  });

  it('offers the four actions with the number of hunks they will change, and Reset, in each Apply menu', () => {
    const h = mount(snapshotOf('three-sheets'));
    fireEvent.click(screen.getByRole('button', { name: 'Apply to sheet ▾' }));
    const items = screen.getAllByRole('menuitem').map((i) => i.textContent);
    expect(items).toEqual(['Accept Incoming (1)', 'Accept Current (1)', 'Accept Combination (Incoming First) (1)', 'Accept Combination (Current First) (1)', 'Reset sheet…']);
    fireEvent.click(screen.getByRole('menuitem', { name: 'Accept Combination (Current First) (1)' }));
    expect(h.sent('applyScope')).toEqual([{ type: 'applyScope', scope: 'sheet', action: 'combination-current-first' }]);
    expect(screen.queryByRole('menu')).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: 'Apply to workbook ▾' }));
    expect(screen.getByRole('menuitem', { name: 'Accept Incoming (7)' })).toBeTruthy();
    fireEvent.click(screen.getByRole('menuitem', { name: 'Reset all…' }));
    expect(h.sent('reset')).toEqual([{ type: 'reset', scope: 'workbook' }]);
  });

  it('disables an action that would change nothing', () => {
    mount(resolvedEverything('three-sheets'));
    fireEvent.click(screen.getByRole('button', { name: 'Apply to workbook ▾' }));
    expect(screen.getByRole<HTMLButtonElement>('menuitem', { name: 'Accept Incoming (0)' }).disabled).toBe(true);
    expect(screen.getByRole<HTMLButtonElement>('menuitem', { name: 'Reset all…' }).disabled).toBe(false);
  });
});

describe('more actions menu', () => {
  it('has Open in Excel, Refresh and a Theme group with the current choice checked', () => {
    const h = mount(snapshotOf('three-sheets'));
    const more = screen.getByRole('button', { name: 'More actions' });
    expect(more.getAttribute('aria-haspopup')).toBe('menu');
    expect(more.getAttribute('aria-expanded')).toBe('false');
    fireEvent.click(more);
    expect(more.getAttribute('aria-expanded')).toBe('true');
    expect(screen.getByRole('menuitem', { name: 'Open in Excel…' })).toBeTruthy();
    expect(screen.getByRole('menuitem', { name: 'Refresh' })).toBeTruthy();
    expect(screen.getByText('Theme')).toBeTruthy();
    const radios = screen.getAllByRole('menuitemradio');
    expect(radios.map((r) => [r.textContent.replace('✓', ''), r.getAttribute('aria-checked')])).toEqual([
      ['Auto (VS Code)', 'true'],
      ['Light', 'false'],
      ['Dark', 'false'],
    ]);
    fireEvent.click(screen.getByRole('menuitemradio', { name: /Dark/ }));
    expect(h.sent('setTheme')).toEqual([{ type: 'setTheme', theme: 'dark' }]);
  });

  it('sends Open in Excel and Refresh, and closes with Escape returning focus to the button', () => {
    const h = mount(snapshotOf('three-sheets'));
    const more = screen.getByRole('button', { name: 'More actions' });
    fireEvent.click(more);
    fireEvent.click(screen.getByRole('menuitem', { name: 'Open in Excel…' }));
    fireEvent.click(more);
    fireEvent.click(screen.getByRole('menuitem', { name: 'Refresh' }));
    expect(h.post.mock.calls.slice(1).map((c) => c[0].type)).toEqual(['openInExcel', 'refresh']);
    fireEvent.click(more);
    fireEvent.keyDown(screen.getByRole('menu'), { key: 'Escape' });
    expect(screen.queryByRole('menu')).toBeNull();
    expect(document.activeElement).toBe(more);
  });

  it('moves between items with the arrow keys, opens with ArrowDown, and closes on an outside click', () => {
    mount(snapshotOf('three-sheets'));
    const more = screen.getByRole('button', { name: 'More actions' });
    fireEvent.keyDown(more, { key: 'ArrowDown' });
    const items = screen.getAllByRole('menuitem');
    expect(document.activeElement).toBe(items[0]);
    fireEvent.keyDown(items[0] as HTMLElement, { key: 'ArrowDown' });
    expect(document.activeElement).toBe(items[1]);
    fireEvent.keyDown(items[1] as HTMLElement, { key: 'ArrowUp' });
    expect(document.activeElement).toBe(items[0]);
    fireEvent.mouseDown(document.body);
    expect(screen.queryByRole('menu')).toBeNull();
  });

  it('updates the checked theme when the host reports a change', () => {
    const h = mount(snapshotOf('three-sheets'));
    h.send({ type: 'theme', theme: 'light' });
    fireEvent.click(screen.getByRole('button', { name: 'More actions' }));
    expect(screen.getByRole('menuitemradio', { name: /Light/ }).getAttribute('aria-checked')).toBe('true');
  });
});

describe('panes and conflict bars', () => {
  it('shows each side with its ref and row count, and the selected conflict with the pane actions', () => {
    const h = mount(snapshotOf('acceptance-append'));
    expect(within(header('Incoming')).getByText('feature/q4 · 111 rows')).toBeTruthy();
    expect(within(header('Current')).getByText('main · 121 rows')).toBeTruthy();
    expect(within(header('Incoming')).getByText('Conflict 1/1')).toBeTruthy();
    fireEvent.click(within(header('Incoming')).getByRole('button', { name: 'Accept Incoming for conflict 1/1' }));
    fireEvent.click(within(header('Incoming')).getByRole('button', { name: 'Accept Combination (Incoming First) for conflict 1/1' }));
    fireEvent.click(within(header('Current')).getByRole('button', { name: 'Accept Current for conflict 1/1' }));
    fireEvent.click(within(header('Current')).getByRole('button', { name: 'Accept Combination (Current First) for conflict 1/1' }));
    const conflict = snapshotOf('acceptance-append').conflicts[0]?.id;
    expect(h.sent('resolve')).toEqual([
      { type: 'resolve', id: conflict, action: 'incoming' },
      { type: 'resolve', id: conflict, action: 'combination-incoming-first' },
      { type: 'resolve', id: conflict, action: 'current' },
      { type: 'resolve', id: conflict, action: 'combination-current-first' },
    ]);
  });

  it('puts an amber conflict bar with two actions above each hunk in each pane', () => {
    mount(snapshotOf('acceptance-append'));
    const bar = pane('Incoming').querySelector('.bar') as HTMLElement;
    expect(within(bar).getByText('Conflict 1/1')).toBeTruthy();
    expect(within(bar).getByRole('button', { name: 'Accept Incoming for conflict 1/1' }).textContent).toBe('Accept Incoming');
    expect(within(bar).getByRole('button', { name: 'Accept Combination (Incoming First) for conflict 1/1' })).toBeTruthy();
    const currentBar = pane('Current').querySelector('.bar') as HTMLElement;
    expect(within(currentBar).getByRole('button', { name: 'Accept Combination (Current First) for conflict 1/1' })).toBeTruthy();
  });

  it('shows the choice, a pressed button with a tick and a Revert link after a resolution', () => {
    const service = scenarioService('acceptance-append');
    const id = service.snapshot().conflicts[0]?.id ?? '';
    const h = mount(service.resolve(id, 'incoming').snapshot);
    const incoming = pane('Incoming');
    expect(within(incoming).getAllByText('✓ Resolved: Accept Incoming')).toHaveLength(1);
    expect(within(header('Incoming')).getByRole('button', { name: /Accept Incoming for conflict/ }).getAttribute('aria-pressed')).toBe('true');
    expect(within(header('Incoming')).getByRole('button', { name: /Accept Incoming for conflict/ }).textContent).toBe('✓ Accept Incoming');
    expect(within(header('Current')).getByRole('button', { name: /Accept Current for conflict/ }).getAttribute('aria-pressed')).toBe('false');
    fireEvent.click(within(pane('Current')).getByRole('button', { name: 'Revert conflict 1/1' }));
    expect(h.sent('revert')).toEqual([{ type: 'revert', id }]);
  });

  it('labels an auto-merged conflict as such', () => {
    mount(snapshotOf('three-sheets', true));
    const service = scenarioService('three-sheets', { autoMergeOneSided: true });
    const auto = service.snapshot().conflicts.find((c) => c.status === 'auto-merged');
    const key = auto?.sheetKey ?? '';
    cleanup();
    mount(service.selectSheet(key).snapshot);
    expect(screen.getAllByText(/Auto-merged: Accept /).length).toBeGreaterThan(0);
  });

  it('selects a conflict when its bar is clicked, without resolving it', () => {
    const h = mount(snapshotOf('acceptance-append'));
    fireEvent.click(pane('Incoming').querySelector('.bar') as HTMLElement);
    expect(h.sent('selectConflict')).toHaveLength(1);
    expect(h.sent('resolve')).toHaveLength(0);
  });

  it('numbers rows per side, draws filler rows aria-hidden, and marks changes with text as well as colour', () => {
    mount(snapshotOf('multi-hunk-insert'));
    expect(pane('Incoming').querySelectorAll('.filler').length).toBe(3);
    expect(pane('Current').querySelectorAll('.filler').length).toBe(5);
    for (const filler of pane('Incoming').querySelectorAll('.filler')) {
      expect(filler.getAttribute('aria-hidden')).toBe('true');
    }
    const added = pane('Incoming').querySelector('.st-added .mk') as HTMLElement;
    expect(added.textContent).toBe('+');
    expect(added.getAttribute('aria-label')).toBe('added');
  });

  it('shows "~" on a changed cell of a modified row', () => {
    const service = scenarioService('three-sheets');
    const customers = service.snapshot().tabs[1]?.key ?? '';
    mount(service.selectSheet(customers).snapshot);
    const mark = pane('Incoming').querySelector('.st-modified .mk');
    expect(mark?.textContent).toBe('~');
    expect(mark?.getAttribute('aria-label')).toBe('changed');
  });

  it('shows Excel column letters and a frozen header per pane', () => {
    mount(snapshotOf('acceptance-append'));
    const heads = [...pane('Incoming').querySelectorAll('.colhead')].map((e) => e.textContent);
    expect(heads.slice(0, 3)).toEqual(['A', 'B', 'C']);
  });

  it('folds unchanged runs, expands one on click, and keeps the line aligned in both panes', () => {
    const service = scenarioService('three-sheets');
    const customers = service.snapshot().tabs[1]?.key ?? '';
    const snapshot = service.selectSheet(customers).snapshot;
    const h = mount(snapshot);
    const fold = within(pane('Incoming')).getAllByText(/··· \d+ rows unchanged/)[0] as HTMLElement;
    fireEvent.click(fold.closest('button') as HTMLElement);
    const first = (snapshot.sheet?.lines.find((l) => l.kind === 'fold') as Extract<GridLine, { kind: 'fold' }>).id;
    expect(h.sent('toggleFold')).toEqual([{ type: 'toggleFold', id: first }]);
    expect(within(pane('Incoming')).getAllByText(/··· \d+ rows unchanged/).length).toBe(within(pane('Current')).getAllByText(/··· \d+ rows unchanged/).length);
  });

  it('says so when a sheet does not exist in a version, instead of drawing an empty grid', () => {
    const base = snapshotOf('three-sheets');
    const sheet = base.sheet;
    if (sheet === undefined) {
      throw new Error('fixture has no sheet');
    }
    mount({ ...base, sheet: { ...sheet, incomingRows: undefined, incomingColumns: [] } });
    expect(within(pane('Incoming')).getByText('This sheet does not exist in this version.')).toBeTruthy();
    expect(within(pane('Incoming')).queryByRole('grid')).toBeNull();
    expect(within(pane('Current')).getByRole('grid')).toBeTruthy();
  });
  it('renders only the lines in view for a very large sheet, and renders more after scrolling', () => {
    const base = snapshotOf('three-sheets');
    const sheet = base.sheet;
    if (sheet === undefined) {
      throw new Error('fixture has no sheet');
    }
    const cells = [{ t: 'x' }, { t: 'y' }];
    const lines: GridLine[] = Array.from({ length: 50_000 }, (_, i) => ({ kind: 'row', incoming: { n: i + 1, status: 'unchanged', cells }, current: { n: i + 1, status: 'unchanged', cells } }));
    mount({ ...base, sheet: { ...sheet, lines } });
    const rendered = pane('Incoming').querySelectorAll('.line').length;
    expect(rendered).toBeGreaterThan(10);
    expect(rendered).toBeLessThan(80);
    const scroller = pane('Incoming').querySelector('.scroller') as HTMLElement;
    fireEvent.scroll(scroller, { target: { scrollTop: 24 * 20_000 } });
    const numbers = [...pane('Incoming').querySelectorAll('.line .rn')].map((e) => Number(e.textContent));
    expect(Math.min(...numbers)).toBeGreaterThan(19_900);
    expect(Math.max(...numbers)).toBeLessThan(20_100);
    expect(pane('Incoming').querySelectorAll('.line').length).toBeLessThan(80);
  });

  it('scrolls both panes together vertically', () => {
    const base = snapshotOf('three-sheets');
    const sheet = base.sheet;
    if (sheet === undefined) {
      throw new Error('fixture has no sheet');
    }
    const cells = [{ t: 'x' }];
    const lines: GridLine[] = Array.from({ length: 500 }, (_, i) => ({ kind: 'row', incoming: { n: i + 1, status: 'unchanged', cells }, current: { n: i + 1, status: 'unchanged', cells } }));
    mount({ ...base, sheet: { ...sheet, lines } });
    fireEvent.scroll(pane('Incoming').querySelector('.scroller') as HTMLElement, { target: { scrollTop: 2400 } });
    expect((pane('Current').querySelector('.scroller') as HTMLElement).scrollTop).toBe(2400);
  });
});

describe('structural conflicts', () => {
  it('shows a column conflict with the four actions and sends the chosen one', () => {
    const snapshot = snapshotOf('inserted-column');
    const h = mount(snapshot);
    const strip = screen.getByRole('region', { name: 'Structural conflicts' });
    expect(within(strip).getByText(/^Column conflict ".+": current .+, incoming .+\.$/)).toBeTruthy();
    fireEvent.click(within(strip).getByRole('button', { name: 'Accept Combination (Current First)' }));
    expect(h.sent('resolve')).toEqual([{ type: 'resolve', id: snapshot.conflicts.find((c) => c.scope === 'column')?.id, action: 'combination-current-first' }]);
  });

  it('shows the choice as pressed and offers Revert once resolved', () => {
    const service = scenarioService('inserted-column');
    const id = service.snapshot().conflicts.find((c) => c.scope === 'column')?.id ?? '';
    const h = mount(service.resolve(id, 'incoming').snapshot);
    const strip = screen.getByRole('region', { name: 'Structural conflicts' });
    expect(within(strip).getByRole('button', { name: '✓ Accept Incoming' }).getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(within(strip).getByRole('button', { name: 'Revert' }));
    expect(h.sent('revert')).toEqual([{ type: 'revert', id }]);
  });

  it('shows a sheet conflict the same way', () => {
    mount(snapshotOf('renamed-sheet'));
    expect(within(screen.getByRole('region', { name: 'Structural conflicts' })).getByText(/^Sheet conflict: /)).toBeTruthy();
  });

  it('shows a file conflict (modify/delete) with its four actions and no panes', () => {
    const h = mount(snapshotOf('modify-delete'));
    expect(screen.getByText('File conflict')).toBeTruthy();
    expect(screen.getAllByText(/deleted in the (current|incoming) version/).length).toBeGreaterThan(0);
    expect(screen.queryByRole('region', { name: 'Incoming' })).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'Accept Current' }));
    expect(h.sent('resolve')).toHaveLength(1);
  });

  it('says when a workbook has no conflicts', () => {
    const empty: Snapshot = { ...snapshotOf('three-sheets'), tabs: [], sheet: undefined, fileConflict: undefined, conflicts: [], total: 0, unresolved: 0, activeSheet: undefined };
    mount(empty);
    expect(screen.getByText('This workbook has no conflicts.')).toBeTruthy();
    expect(screen.getByRole<HTMLButtonElement>('button', { name: '↓ Next' }).disabled).toBe(true);
  });
});

describe('result pane', () => {
  it('shows a striped placeholder per unresolved hunk and the number of conflicts remaining', () => {
    mount(snapshotOf('acceptance-append'));
    const result = screen.getByRole('region', { name: 'Result' });
    expect(within(result).getByText('Result')).toBeTruthy();
    expect(within(result).getByText('Preview · sheet Orders')).toBeTruthy();
    expect(within(result).getByText('1 conflicts remaining')).toBeTruthy();
    expect(within(result).getByText('⚠ Conflict 1 of 1 — unresolved. Choose an option in the Incoming or Current pane above.')).toBeTruthy();
  });

  it('shows "No conflicts" and source badges once resolved', () => {
    const service = scenarioService('acceptance-append');
    const snapshot = service.applyScope('workbook', 'combination-incoming-first').snapshot;
    mount(snapshot);
    const result = screen.getByRole('region', { name: 'Result' });
    expect(within(result).getByText('No conflicts')).toBeTruthy();
    expect(within(result).getAllByText('Incoming').length).toBeGreaterThan(0);
    expect(within(result).getAllByText('Current').length).toBeGreaterThan(0);
    expect(within(result).queryByText(/unresolved\./)).toBeNull();
  });

  it('selects the conflict when its placeholder is clicked', () => {
    const h = mount(snapshotOf('acceptance-append'));
    fireEvent.click(screen.getByText(/⚠ Conflict 1 of 1/));
    expect(h.sent('selectConflict')).toHaveLength(1);
  });

  it('can be resized with the keyboard on the splitter', () => {
    mount(snapshotOf('acceptance-append'));
    const splitter = screen.getByRole('separator', { name: 'Resize the result pane' });
    const before = Number(splitter.getAttribute('aria-valuenow'));
    fireEvent.keyDown(splitter, { key: 'ArrowUp' });
    expect(Number(splitter.getAttribute('aria-valuenow'))).toBe(before + 24);
    fireEvent.keyDown(splitter, { key: 'ArrowDown' });
    fireEvent.keyDown(splitter, { key: 'ArrowDown' });
    expect(Number(splitter.getAttribute('aria-valuenow'))).toBe(before - 24);
    fireEvent.keyDown(splitter, { key: 'Enter' });
    expect(splitter.tabIndex).toBe(0);
  });

  it('can be resized by dragging the splitter', () => {
    mount(snapshotOf('acceptance-append'));
    const splitter = screen.getByRole('separator', { name: 'Resize the result pane' });
    const before = Number(splitter.getAttribute('aria-valuenow'));
    fireEvent.pointerDown(splitter, { clientY: 400 });
    fireEvent(window, Object.assign(new Event('pointermove'), { clientY: 350 }));
    expect(Number(splitter.getAttribute('aria-valuenow'))).toBe(before + 50);
    fireEvent(window, new Event('pointerup'));
    fireEvent(window, Object.assign(new Event('pointermove'), { clientY: 100 }));
    expect(Number(splitter.getAttribute('aria-valuenow'))).toBe(before + 50);
  });
});

describe('feedback', () => {
  it('shows a notice with Undo that sends undo, and hides Undo when there is nothing to undo', () => {
    const service = scenarioService('acceptance-append');
    const resolved = service.resolve(service.snapshot().conflicts[0]?.id ?? '', 'incoming').snapshot;
    const h = mount(resolved);
    h.send({ type: 'notice', notice: { kind: 'info', text: 'Conflict 1 of 1: Accept Incoming.', undo: true } });
    expect(screen.getByText('Conflict 1 of 1: Accept Incoming.')).toBeTruthy();
    fireEvent.click(within(document.querySelector('.notice-line') as HTMLElement).getByRole('button', { name: 'Undo' }));
    expect(h.sent('undo')).toHaveLength(1);
    h.send({ type: 'notice', notice: { kind: 'info', text: 'Undone.', undo: false } });
    expect(within(document.querySelector('.notice-line') as HTMLElement).queryByRole('button', { name: 'Undo' })).toBeNull();
    h.send({ type: 'snapshot', snapshot: snapshotOf('acceptance-append') });
    h.send({ type: 'notice', notice: { kind: 'info', text: 'x', undo: true } });
    expect(within(document.querySelector('.notice-line') as HTMLElement).queryByRole('button', { name: 'Undo' })).toBeNull();
  });

  it('announces notices politely to screen readers', () => {
    mount(snapshotOf('acceptance-append'));
    expect(document.querySelector('.notice-line')?.getAttribute('aria-live')).toBe('polite');
  });

  it('moves focus to the next unresolved conflict after a resolution', async () => {
    const service = scenarioService('three-sheets');
    const first = service.snapshot().conflicts[0]?.id ?? '';
    const h = mount(service.snapshot());
    fireEvent.click(within(header('Incoming')).getByRole('button', { name: /Accept Incoming for conflict/ }));
    const next = service.resolve(first, 'incoming').snapshot;
    h.send({ type: 'snapshot', snapshot: next });
    await waitFor(() => {
      expect((document.activeElement as HTMLElement).dataset.conflictFocus).toBe(next.selectedConflictId);
    });
  });

  it('shows host strings (translations) in place of English', () => {
    mount(snapshotOf('three-sheets'), { 'ui.undo': 'Annuler', 'ui.unresolved': '{0} non résolus' });
    expect(screen.getByRole('button', { name: 'Annuler' })).toBeTruthy();
    expect(screen.getByText('7 non résolus')).toBeTruthy();
  });

  it('shows a waiting message until the first snapshot arrives', () => {
    mount();
    expect(screen.getByText('Working…')).toBeTruthy();
  });
});

describe('keyboard', () => {
  it('F7 and Shift+F7 move between conflicts', () => {
    const h = mount(snapshotOf('three-sheets'));
    fireEvent.keyDown(window, { key: 'F7' });
    fireEvent.keyDown(window, { key: 'F7', shiftKey: true });
    expect(h.sent('navigate')).toEqual([
      { type: 'navigate', direction: 'next' },
      { type: 'navigate', direction: 'previous' },
    ]);
  });

  it('Ctrl+Z, Ctrl+Y and Cmd+Z / Cmd+Shift+Z undo and redo, and other keys are left alone', () => {
    const h = mount(snapshotOf('three-sheets'));
    fireEvent.keyDown(window, { key: 'z', ctrlKey: true });
    fireEvent.keyDown(window, { key: 'y', ctrlKey: true });
    fireEvent.keyDown(window, { key: 'z', metaKey: true });
    fireEvent.keyDown(window, { key: 'z', metaKey: true, shiftKey: true });
    fireEvent.keyDown(window, { key: 'z' });
    fireEvent.keyDown(window, { key: 'a', ctrlKey: true });
    expect(h.post.mock.calls.slice(1).map((c) => c[0].type)).toEqual(['undo', 'redo', 'undo', 'redo']);
  });

  it('prevents the browser default for the keys it handles', () => {
    mount(snapshotOf('three-sheets'));
    const event = new KeyboardEvent('keydown', { key: 'F7', cancelable: true });
    act(() => {
      window.dispatchEvent(event);
    });
    expect(event.defaultPrevented).toBe(true);
  });

  it('does nothing before the first snapshot', () => {
    const h = mount();
    fireEvent.keyDown(window, { key: 'F7' });
    expect(h.sent('navigate')).toHaveLength(0);
  });
});

describe('accessibility', () => {
  it('gives every button an accessible name, and every grid its own label', () => {
    mount(snapshotOf('three-sheets'));
    for (const button of screen.getAllByRole('button')) {
      const name = button.getAttribute('aria-label') ?? button.textContent;
      expect(name.trim(), button.outerHTML).not.toBe('');
    }
    expect(screen.getAllByRole('grid').map((g) => g.getAttribute('aria-label'))).toEqual(['Incoming', 'Current', 'Result']);
  });

  it('reaches every control in a sensible Tab order (no positive tabindex, nothing hidden by tabindex -1)', () => {
    mount(snapshotOf('three-sheets'));
    for (const element of document.querySelectorAll('[tabindex]')) {
      expect(Number(element.getAttribute('tabindex'))).toBe(0);
    }
  });

  it('exposes the unresolved count as a status', () => {
    mount(snapshotOf('three-sheets'));
    expect(screen.getAllByRole('status').some((s) => s.textContent === '7 unresolved')).toBe(true);
  });
});

describe('theme', () => {
  const root = (): HTMLElement => document.querySelector('.emr-root') as HTMLElement;

  it('follows VS Code by default', () => {
    mount(snapshotOf('three-sheets'));
    expect(root().dataset.theme).toBe('auto');
  });

  it('applies the override from the setting, and when the host changes it', () => {
    const h = mount(snapshotOf('three-sheets'));
    h.send({ type: 'theme', theme: 'dark' });
    expect(root().dataset.theme).toBe('dark');
    h.send({ type: 'theme', theme: 'light' });
    expect(root().dataset.theme).toBe('light');
  });

  it('lets a VS Code high-contrast theme win over the override, and follows theme changes live', async () => {
    const h = mount(snapshotOf('three-sheets'));
    h.send({ type: 'theme', theme: 'dark' });
    document.body.className = 'vscode-high-contrast';
    await waitFor(() => {
      expect(root().dataset.theme).toBe('hc');
    });
    document.body.className = 'vscode-dark';
    await waitFor(() => {
      expect(root().dataset.theme).toBe('dark');
    });
    document.body.className = 'vscode-high-contrast-light';
    await waitFor(() => {
      expect(root().dataset.theme).toBe('hc');
    });
  });
});
