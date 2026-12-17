/**
 * Typed messages between the extension host and the merge window webview, and the view model the
 * host sends. Everything here is plain JSON so it crosses `postMessage` unchanged. This module must
 * stay free of VS Code and DOM imports.
 */

export type ActionId = 'incoming' | 'current' | 'combination-incoming-first' | 'combination-current-first';

export const ACTION_IDS: readonly ActionId[] = ['incoming', 'current', 'combination-incoming-first', 'combination-current-first'];

export type ThemeSetting = 'auto' | 'light' | 'dark';

export type ConflictStatus = 'unresolved' | 'resolved' | 'auto-merged';

export type ConflictScope = 'file' | 'sheet' | 'column' | 'rows';

export interface ConflictView {
  readonly id: string;
  readonly scope: ConflictScope;
  /** Engine conflict kind, for example `both-modified`. */
  readonly kind: string;
  readonly sheetKey: string | undefined;
  /** Position within its sheet (1-based) and the number of conflicts on the sheet. */
  readonly ordinal: number;
  readonly total: number;
  readonly status: ConflictStatus;
  readonly action: ActionId | undefined;
  /** Short description for structural conflicts (sheet, column, file); empty for row hunks. */
  readonly description: string;
  readonly duplicatedRows: number;
}

export interface TabView {
  readonly key: string;
  readonly name: string;
  readonly unresolved: number;
  readonly conflicts: number;
}

export interface CellView {
  readonly t: string;
  /** `+` for a cell in an added row, `~` for a changed cell. */
  readonly m?: '+' | '~';
  readonly num?: true;
}

export type PaneRowStatus = 'unchanged' | 'added' | 'modified' | 'same';

export interface PaneRow {
  /** Excel row number in this pane's own numbering. */
  readonly n: number;
  readonly status: PaneRowStatus;
  readonly cells: readonly CellView[];
}

export interface PaneColumn {
  readonly letter: string;
  readonly header: string;
}

export type GridLine =
  | { readonly kind: 'fold'; readonly id: string; readonly count: number }
  | { readonly kind: 'bar'; readonly conflictId: string }
  /** `null` is a filler row that keeps the other pane aligned. */
  | { readonly kind: 'row'; readonly incoming: PaneRow | null; readonly current: PaneRow | null };

export type ResultSource = 'base' | 'incoming' | 'current' | 'unchanged';

export type ResultLine =
  | { readonly kind: 'fold'; readonly id: string; readonly count: number }
  | { readonly kind: 'placeholder'; readonly conflictId: string; readonly ordinal: number; readonly total: number }
  | { readonly kind: 'row'; readonly source: ResultSource; readonly n: number; readonly cells: readonly CellView[] };

export interface SheetView {
  readonly key: string;
  readonly name: string;
  /** Present in the pane's version, or `undefined` when the sheet does not exist there. */
  readonly incomingRows: number | undefined;
  readonly currentRows: number | undefined;
  readonly incomingColumns: readonly PaneColumn[];
  readonly currentColumns: readonly PaneColumn[];
  readonly lines: readonly GridLine[];
  readonly resultColumns: readonly PaneColumn[];
  readonly resultLines: readonly ResultLine[];
  /** True when the sheet is not part of the result (deleted by the chosen resolution). */
  readonly resultAbsent: boolean;
}

export type ApplyCounts = Readonly<Record<ActionId, number>>;

export interface Snapshot {
  readonly fileName: string;
  readonly incomingRef: string;
  readonly currentRef: string;
  readonly unresolved: number;
  readonly total: number;
  /** Resolved plus auto-merged conflicts, for the Refresh confirmation. */
  readonly resolutions: number;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly canAccept: boolean;
  readonly tabs: readonly TabView[];
  readonly activeSheet: string | undefined;
  readonly selectedConflictId: string | undefined;
  readonly conflicts: readonly ConflictView[];
  readonly fileConflict: ConflictView | undefined;
  readonly sheet: SheetView | undefined;
  /** Number of unresolved conflicts each Apply action would change, for the sheet and the workbook. */
  readonly sheetApply: ApplyCounts;
  readonly workbookApply: ApplyCounts;
  readonly showOnlyChanged: boolean;
  /** Version that stages a file-level conflict keeps, for display. */
  readonly hasBase: boolean;
}

export type Notice = { readonly kind: 'info' | 'warning' | 'error'; readonly text: string; readonly undo: boolean };

export type HostMessage =
  | { readonly type: 'init'; readonly strings: Readonly<Record<string, string>>; readonly theme: ThemeSetting }
  | { readonly type: 'snapshot'; readonly snapshot: Snapshot }
  | { readonly type: 'notice'; readonly notice: Notice }
  | { readonly type: 'theme'; readonly theme: ThemeSetting }
  | { readonly type: 'busy'; readonly busy: boolean }
  | { readonly type: 'failed'; readonly text: string };

export type MenuScope = 'sheet' | 'workbook';

export type WebviewMessage =
  | { readonly type: 'ready' }
  | { readonly type: 'resolve'; readonly id: string; readonly action: ActionId }
  | { readonly type: 'applyScope'; readonly scope: MenuScope; readonly action: ActionId }
  | { readonly type: 'revert'; readonly id: string }
  | { readonly type: 'reset'; readonly scope: MenuScope }
  | { readonly type: 'undo' }
  | { readonly type: 'redo' }
  | { readonly type: 'navigate'; readonly direction: 'next' | 'previous' }
  | { readonly type: 'selectSheet'; readonly key: string }
  | { readonly type: 'selectConflict'; readonly id: string }
  | { readonly type: 'setShowOnlyChanged'; readonly value: boolean }
  | { readonly type: 'toggleFold'; readonly id: string }
  | { readonly type: 'openInExcel' }
  | { readonly type: 'refresh' }
  | { readonly type: 'setTheme'; readonly theme: ThemeSetting }
  | { readonly type: 'acceptMerge' };

const WEBVIEW_TYPES = new Set<string>([
  'ready',
  'resolve',
  'applyScope',
  'revert',
  'reset',
  'undo',
  'redo',
  'navigate',
  'selectSheet',
  'selectConflict',
  'setShowOnlyChanged',
  'toggleFold',
  'openInExcel',
  'refresh',
  'setTheme',
  'acceptMerge',
]);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

/** Validates a message from the webview. The host never trusts the shape of what it receives. */
export function parseWebviewMessage(value: unknown): WebviewMessage | undefined {
  if (!isRecord(value) || typeof value.type !== 'string' || !WEBVIEW_TYPES.has(value.type)) {
    return undefined;
  }
  const isAction = (v: unknown): v is ActionId => typeof v === 'string' && (ACTION_IDS as readonly string[]).includes(v);
  const isScope = (v: unknown): v is MenuScope => v === 'sheet' || v === 'workbook';
  const isTheme = (v: unknown): v is ThemeSetting => v === 'auto' || v === 'light' || v === 'dark';
  switch (value.type) {
    case 'resolve':
      return typeof value.id === 'string' && isAction(value.action) ? { type: 'resolve', id: value.id, action: value.action } : undefined;
    case 'applyScope':
      return isScope(value.scope) && isAction(value.action) ? { type: 'applyScope', scope: value.scope, action: value.action } : undefined;
    case 'revert':
      return typeof value.id === 'string' ? { type: 'revert', id: value.id } : undefined;
    case 'reset':
      return isScope(value.scope) ? { type: 'reset', scope: value.scope } : undefined;
    case 'navigate':
      return value.direction === 'next' || value.direction === 'previous' ? { type: 'navigate', direction: value.direction } : undefined;
    case 'selectSheet':
      return typeof value.key === 'string' ? { type: 'selectSheet', key: value.key } : undefined;
    case 'selectConflict':
      return typeof value.id === 'string' ? { type: 'selectConflict', id: value.id } : undefined;
    case 'setShowOnlyChanged':
      return typeof value.value === 'boolean' ? { type: 'setShowOnlyChanged', value: value.value } : undefined;
    case 'toggleFold':
      return typeof value.id === 'string' ? { type: 'toggleFold', id: value.id } : undefined;
    case 'setTheme':
      return isTheme(value.theme) ? { type: 'setTheme', theme: value.theme } : undefined;
    default:
      return { type: value.type } as WebviewMessage;
  }
}
