import * as path from 'node:path';
import type { ControllerDeps, ControllerSettings, VersionChoice } from '../../../src/host/controller';
import type { MergeInputs, OpenVersion } from '../../../src/host/mergeService';
import { createLocalClient, type ServiceApi } from '../../../src/host/rpc';
import { ErrorCodes, ExcelMergeError } from '../../../src/shared/errors';
import type { HostMessage, Snapshot } from '../../../src/shared/messages';
import { STRINGS, makeTranslate } from '../../../src/shared/strings';
import { scenarioInputs } from './fixtures';

/** Fake dialogs, files and settings for driving the merge controller in tests. */
export interface Confirm {
  readonly message: string;
  readonly detail: string;
  readonly buttons: readonly string[];
}

export class Fake {
  posts: HostMessage[] = [];
  confirms: Confirm[] = [];
  /** Picks the button to press; `undefined` cancels. */
  answer: (confirm: Confirm) => string | undefined = (c) => c.buttons[0];
  pickAnswer: (choices: readonly VersionChoice[]) => OpenVersion | undefined = (choices) => choices[0]?.version;
  picks: VersionChoice[][] = [];
  settings: ControllerSettings = { confirmHunkActions: true, autoMergeOneSided: false, theme: 'auto' };
  changed = 0;
  infos: string[] = [];
  statuses: string[] = [];
  copies: { fileName: string; size: number }[] = [];
  progressTitles: string[] = [];
  accepted: string[] = [];
  actions: ('write' | 'delete')[] = [];
  verified = 0;
  themes: string[] = [];
  reads = 0;
  clients = 0;
  inputs: MergeInputs;
  target = '';
  makeClient: () => ServiceApi = () => createLocalClient();
  readFails = false;
  /** When set, confirm waits for it, which holds an operation open. */
  gate: Promise<string | undefined> | undefined;

  constructor(id: string) {
    this.inputs = scenarioInputs(id);
  }

  deps(): ControllerDeps {
    return {
      t: makeTranslate({}),
      strings: () => ({ ...STRINGS }),
      createClient: () => {
        this.clients++;
        return this.makeClient();
      },
      readInputs: () => {
        if (this.readFails) {
          return Promise.reject(new ExcelMergeError(ErrorCodes.inputUnreadable, 'Could not read the file.', { filesChanged: false, nextStep: 'Check the file.' }));
        }
        this.reads++;
        return Promise.resolve(this.inputs);
      },
      settings: () => this.settings,
      setTheme: (theme) => {
        this.themes.push(theme);
        return Promise.resolve();
      },
      post: (message) => {
        this.posts.push(message);
      },
      confirm: (message, detail, buttons) => {
        const confirm = { message, detail, buttons };
        this.confirms.push(confirm);
        return this.gate ?? Promise.resolve(this.answer(confirm));
      },
      pickVersion: (_title, choices) => {
        this.picks.push([...choices]);
        return Promise.resolve(this.pickAnswer(choices));
      },
      progress: async (title, run) => {
        this.progressTitles.push(title);
        return run(() => false);
      },
      openCopy: (fileName, bytes) => {
        this.copies.push({ fileName, size: bytes.length });
        return Promise.resolve(path.join('temp', fileName));
      },
      target: () => this.target,
      backupDir: () => path.join(path.dirname(this.target), 'backups'),
      beforeAccept: () => {
        this.verified++;
        return Promise.resolve();
      },
      afterAccept: (target, action) => {
        this.accepted.push(target);
        this.actions.push(action);
        return Promise.resolve();
      },
      info: (message) => {
        this.infos.push(message);
      },
      status: (message) => {
        this.statuses.push(message);
      },
      onResolutionsChanged: () => {
        this.changed++;
      },
    };
  }

  get last(): Snapshot {
    const snapshots = this.posts.filter((m): m is Extract<HostMessage, { type: 'snapshot' }> => m.type === 'snapshot');
    return (snapshots[snapshots.length - 1] as { snapshot: Snapshot }).snapshot;
  }

  notices(): string[] {
    return this.posts.flatMap((m) => (m.type === 'notice' ? [m.notice.text] : []));
  }
}
