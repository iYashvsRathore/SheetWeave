import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { MergeService, type MergeInputs, type MergeOptions } from '../../../src/host/mergeService';
import { createLocalClient } from '../../../src/host/rpc';
import type { Snapshot } from '../../../src/shared/messages';

/** The three versions of a generated fixture scenario as merge window inputs. */
export function scenarioInputs(id: string, extra: Partial<MergeInputs> = {}): MergeInputs {
  const scenario = scenarioById(id);
  const files = buildScenarioFiles(scenario);
  return { fileName: scenario.fileName, incomingRef: 'feature/q4', currentRef: 'main', base: files.base, current: files.current, incoming: files.incoming, ...extra };
}

export function scenarioService(id: string, options: Partial<MergeOptions> = {}, extra: Partial<MergeInputs> = {}): MergeService {
  return new MergeService(scenarioInputs(id, extra), { autoMergeOneSided: false, ...options });
}

export function localClient(): ReturnType<typeof createLocalClient> {
  return createLocalClient();
}

export function conflictIds(snapshot: Snapshot, scope?: string): string[] {
  return snapshot.conflicts.filter((c) => scope === undefined || c.scope === scope).map((c) => c.id);
}
