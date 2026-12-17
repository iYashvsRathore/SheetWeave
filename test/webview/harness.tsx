import { act, render, type RenderResult } from '@testing-library/react';
import { vi, type Mock } from 'vitest';
import { App } from '../../src/webview/App';
import type { HostMessage, Snapshot, WebviewMessage } from '../../src/shared/messages';
import { scenarioService } from '../unit/host/fixtures';

/** Renders the merge window against a fake host and drives it with host messages. */
export interface Harness extends RenderResult {
  readonly post: Mock<(message: WebviewMessage) => void>;
  send(message: HostMessage): void;
  /** Sent messages of one type, in order. */
  sent(type: WebviewMessage['type']): WebviewMessage[];
}

export function mount(snapshot?: Snapshot, strings: Record<string, string> = {}): Harness {
  const post = vi.fn<(message: WebviewMessage) => void>();
  const result = render(<App host={{ postMessage: post }} />);
  const send = (message: HostMessage): void => {
    act(() => {
      window.dispatchEvent(new MessageEvent('message', { data: message }));
    });
  };
  send({ type: 'init', strings, theme: 'auto' });
  if (snapshot !== undefined) {
    send({ type: 'snapshot', snapshot });
  }
  return { ...result, post, send, sent: (type) => post.mock.calls.map((c) => c[0]).filter((m) => m.type === type) };
}

export function snapshotOf(scenario: string, autoMerge = false): Snapshot {
  return scenarioService(scenario, { autoMergeOneSided: autoMerge }).snapshot();
}
