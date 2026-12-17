/**
 * Office Open XML layer: secure reading of workbooks into the engine model, patch-based writing of
 * merge results, validation, and the atomic save pipeline.
 */
export { detectFileKind, type FileKind } from './detect';
export type { IncomingChange, WriteBlocker, WriteBlockerCode } from './issues';
export { readWorkbook, ARRAY_MEMBER_FORMULA, type ReadOptions, type SourceCell, type SourceSheet, type SourceWorkbook } from './reader';
export { saveWorkbook, sha256, nodeFs, type SaveFs, type SaveOptions, type SaveResult } from './save';
export { validateWorkbook } from './validate';
export { writeMergedWorkbook, type ExpectedSheet, type MergeSources, type WriteMode, type WriteResult, type WriteSummary } from './writer';
export { DEFAULT_ZIP_LIMITS, type ZipLimits } from './zip';
