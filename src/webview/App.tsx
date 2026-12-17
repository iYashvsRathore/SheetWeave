import { useCallback, useEffect, useMemo, useReducer, useRef, useState, type ReactNode } from 'react';
import type { HostMessage, Notice, Snapshot, ThemeSetting, WebviewMessage } from '../shared/messages';
import { makeTranslate } from '../shared/strings';
import { SheetBar, TitleBar } from './Bars';
import { TranslateContext, useT } from './i18n';
import { Panes } from './Panes';
import { DEFAULT_RESULT_HEIGHT, ResultPane, Splitter } from './ResultPane';
import { Structural } from './Structural';
import { effectiveTheme, type EffectiveTheme } from './theme';
import { ROW_HEIGHT } from './virtual';

export interface HostApi {
  postMessage(message: WebviewMessage): void;
}

interface State {
  readonly strings: Readonly<Record<string, string>>;
  readonly theme: ThemeSetting;
  readonly snapshot: Snapshot | undefined;
  readonly notice: Notice | undefined;
  readonly busy: boolean;
  readonly failed: string | undefined;
}

const INITIAL: State = { strings: {}, theme: 'auto', snapshot: undefined, notice: undefined, busy: false, failed: undefined };

type Action = HostMessage | { readonly type: 'dismissNotice' };

export function reduce(state: State, action: Action): State {
  switch (action.type) {
    case 'init':
      return { ...state, strings: action.strings, theme: action.theme };
    case 'snapshot':
      return { ...state, snapshot: action.snapshot, failed: undefined };
    case 'notice':
      return { ...state, notice: action.notice };
    case 'theme':
      return { ...state, theme: action.theme };
    case 'busy':
      return { ...state, busy: action.busy };
    case 'failed':
      return { ...state, failed: action.text, busy: false };
    case 'dismissNotice':
      return { ...state, notice: undefined };
  }
}

function useBodyTheme(setting: ThemeSetting): EffectiveTheme {
  const [theme, setTheme] = useState<EffectiveTheme>(() => effectiveTheme(setting, document.body));
  useEffect(() => {
    const update = (): void => {
      setTheme(effectiveTheme(setting, document.body));
    };
    update();
    // VS Code changes the body class when the colour theme changes, so the window follows it live.
    const observer = new MutationObserver(update);
    observer.observe(document.body, { attributes: true, attributeFilter: ['class'] });
    return () => {
      observer.disconnect();
    };
  }, [setting]);
  return theme;
}

function Window(props: { readonly state: State; readonly post: (message: WebviewMessage) => void }): ReactNode {
  const t = useT();
  const { state, post } = props;
  const snapshot = state.snapshot as Snapshot;
  const [scrollTop, setScrollTop] = useState(0);
  const [resultHeight, setResultHeight] = useState(DEFAULT_RESULT_HEIGHT);
  const focusNext = useRef(false);

  const send = useCallback(
    (message: WebviewMessage) => {
      if (message.type === 'resolve' || message.type === 'revert' || message.type === 'applyScope') {
        focusNext.current = true;
      }
      post(message);
    },
    [post],
  );

  // Bring the selected conflict into view when it changes (navigation or a resolution).
  const selected = snapshot.selectedConflictId;
  const sheet = snapshot.sheet;
  useEffect(() => {
    const index = sheet?.lines.findIndex((line) => line.kind === 'bar' && line.conflictId === selected) ?? -1;
    if (index >= 0) {
      setScrollTop(Math.max(0, (index - 2) * ROW_HEIGHT));
    }
  }, [selected, sheet?.key]);

  // After a resolution, focus moves to the next unresolved conflict.
  useEffect(() => {
    if (!focusNext.current || selected === undefined) {
      return undefined;
    }
    focusNext.current = false;
    const handle = window.setTimeout(() => {
      [...document.querySelectorAll<HTMLElement>('[data-conflict-focus]')].find((element) => element.dataset.conflictFocus === selected)?.focus();
    }, 0);
    return () => {
      window.clearTimeout(handle);
    };
  }, [snapshot, selected]);

  return (
    <div className="win" aria-busy={state.busy}>
      <TitleBar snapshot={snapshot} theme={state.theme} busy={state.busy} post={send} />
      {state.failed === undefined ? null : (
        <div className="notice error" role="alert">
          {t('ui.failed', state.failed)}
        </div>
      )}
      <SheetBar snapshot={snapshot} post={send} />
      <Structural snapshot={snapshot} post={send} />
      {sheet === undefined ? (
        <p className="empty muted">{snapshot.fileConflict === undefined ? t('ui.empty') : snapshot.fileConflict.description}</p>
      ) : (
        <>
          <Panes snapshot={snapshot} sheet={sheet} post={send} scrollTop={scrollTop} onScrollTop={setScrollTop} />
          <Splitter height={resultHeight} onChange={setResultHeight} max={600} />
          <ResultPane snapshot={snapshot} sheet={sheet} post={send} height={resultHeight} />
        </>
      )}
      <div className="notice-line" role="status" aria-live="polite">
        {state.notice === undefined ? null : (
          <>
            <span className={`notice ${state.notice.kind}`}>{state.notice.text}</span>
            {state.notice.undo && snapshot.canUndo ? (
              <button
                type="button"
                className="link"
                onClick={() => {
                  post({ type: 'undo' });
                }}
              >
                {t('ui.notice.undo')}
              </button>
            ) : null}
          </>
        )}
      </div>
      <div className="legend row">
        <span>
          <i className="sw cur" />
          {t('ui.legend.current')}
        </span>
        <span>
          <i className="sw inc" />
          {t('ui.legend.incoming')}
        </span>
        <span>
          <i className="sw same" />
          {t('ui.legend.same')}
        </span>
        <span>
          <i className="sw conflict" />
          {t('ui.legend.conflict')}
        </span>
        <span className="grow" />
        <span className="muted">{t('ui.keys')}</span>
      </div>
    </div>
  );
}

export function App(props: { readonly host: HostApi }): ReactNode {
  const { host } = props;
  const [state, dispatch] = useReducer(reduce, INITIAL);
  const translate = useMemo(() => makeTranslate(state.strings), [state.strings]);
  const theme = useBodyTheme(state.theme);
  const snapshotRef = useRef<Snapshot | undefined>(undefined);
  snapshotRef.current = state.snapshot;

  const post = useCallback(
    (message: WebviewMessage) => {
      host.postMessage(message);
    },
    [host],
  );

  useEffect(() => {
    const onMessage = (event: MessageEvent<unknown>): void => {
      dispatch(event.data as HostMessage);
    };
    window.addEventListener('message', onMessage);
    post({ type: 'ready' });
    return () => {
      window.removeEventListener('message', onMessage);
    };
  }, [post]);

  useEffect(() => {
    const onKey = (event: KeyboardEvent): void => {
      if (snapshotRef.current === undefined) {
        return;
      }
      const modifier = event.ctrlKey || event.metaKey;
      const key = event.key.toLowerCase();
      if (event.key === 'F7') {
        post({ type: 'navigate', direction: event.shiftKey ? 'previous' : 'next' });
      } else if (modifier && key === 'z' && !event.shiftKey) {
        post({ type: 'undo' });
      } else if (modifier && (key === 'y' || (key === 'z' && event.shiftKey))) {
        post({ type: 'redo' });
      } else {
        return;
      }
      event.preventDefault();
    };
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('keydown', onKey);
    };
  }, [post]);

  return (
    <TranslateContext.Provider value={translate}>
      <div className="emr-root" data-theme={theme}>
        {state.snapshot === undefined ? (
          <p className="empty muted" role="status">
            {translate('ui.busy')}
          </p>
        ) : (
          <Window state={state} post={post} />
        )}
      </div>
    </TranslateContext.Provider>
  );
}
