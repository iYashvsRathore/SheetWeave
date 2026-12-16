/** The four resolution actions, and the state of one conflict. */
export type Action = 'incoming' | 'current' | 'combination-incoming-first' | 'combination-current-first';

export const ACTIONS: readonly Action[] = ['incoming', 'current', 'combination-incoming-first', 'combination-current-first'];

export function isCombination(action: Action): action is 'combination-incoming-first' | 'combination-current-first' {
  return action === 'combination-incoming-first' || action === 'combination-current-first';
}

export type ConflictState =
  | { readonly status: 'unresolved' }
  | { readonly status: 'resolved'; readonly action: Action }
  | { readonly status: 'auto-merged'; readonly action: Action };

export const UNRESOLVED: ConflictState = { status: 'unresolved' };

export type ConflictStates = ReadonlyMap<string, ConflictState>;
