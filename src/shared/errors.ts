/**
 * Typed errors shared by every layer. This module must stay free of VS Code imports so the
 * engine, OOXML and git layers can throw these errors. Messages are written for the user, must
 * never contain cell values or formulas, and are localised by the host before display.
 */

/** Stable error codes. Codes are part of the support contract: never rename or reuse one. */
export const ErrorCodes = {
  unexpected: 'EMR0000',
  /** The engine was given a combination of versions that git cannot produce (for example no side at all). */
  invalidMergeInput: 'EMR0100',
  /** A resolution referred to a conflict that is not part of the session. */
  unknownConflict: 'EMR0101',
  /** The file is not a zip archive or workbook at all. */
  notAWorkbook: 'EMR0200',
  /** The zip archive is damaged (truncated, bad checksums, inconsistent headers). */
  corruptWorkbook: 'EMR0201',
  /** The workbook is password-protected (encrypted compound file). */
  encryptedWorkbook: 'EMR0202',
  /** Excel 97-2003 `.xls` format. */
  legacyWorkbook: 'EMR0203',
  /** Excel binary `.xlsb` format. */
  binaryWorkbook: 'EMR0204',
  /** The workbook exceeds the size, entry-count or compression-ratio limits. */
  workbookTooLarge: 'EMR0205',
  /** A part declares a DOCTYPE or entity, which is never processed. */
  unsafeXml: 'EMR0206',
  /** A part is not well-formed XML or misses required content. */
  malformedXml: 'EMR0207',
  /** The workbook uses a structure this extension does not support. */
  unsupportedWorkbook: 'EMR0208',
  /** The merge result contains constructs that cannot be written safely. */
  mergeBlocked: 'EMR0300',
  /** The written workbook did not pass validation after reopening it. */
  validationFailed: 'EMR0301',
  /** The workbook is open in Excel (a lock file exists) or another process holds it. */
  fileLocked: 'EMR0400',
  /** The workbook or its folder is read-only, or access was denied. */
  fileReadOnly: 'EMR0401',
  /** The disk is full. */
  diskFull: 'EMR0402',
  /** The workbook changed on disk since the merge session read it. */
  fileChanged: 'EMR0403',
  /** Writing the workbook failed for another file-system reason. */
  saveFailed: 'EMR0404',
  /** The user cancelled the operation. */
  cancelled: 'EMR0405',
  /** The worker thread that reads and compares workbooks failed or stopped. */
  workerFailed: 'EMR0500',
  /** The merge session file is not valid. */
  invalidSession: 'EMR0501',
  /** A workbook version could not be read from disk. */
  inputUnreadable: 'EMR0502',
  /** The merge window could not copy a version for Open in Excel. */
  openCopyFailed: 'EMR0503',
  /** A draft or backup of resolutions could not be read or written. */
  draftFailed: 'EMR0504',
  /** git is not installed or could not be started. */
  gitMissing: 'EMR0600',
  /** The built-in Git extension is disabled or unavailable. */
  gitDisabled: 'EMR0601',
  /** The file is not inside a git repository. */
  notRepository: 'EMR0602',
  /** The file has no merge conflict in the git index. */
  notConflicted: 'EMR0603',
  /** Git LFS could not provide the workbook (not installed, or the object is missing). */
  lfsFailed: 'EMR0604',
  /** A git command failed. */
  gitFailed: 'EMR0605',
  /** The merge was aborted or the index changed since the merge window read it. */
  indexChanged: 'EMR0606',
  /** The file is not an `.xlsx` or `.xlsm` workbook. */
  unsupportedFileType: 'EMR0607',
  /** A backup could not be listed, restored or removed. */
  backupFailed: 'EMR0608',
} as const;

export type ErrorCode = (typeof ErrorCodes)[keyof typeof ErrorCodes];

export interface ExcelMergeErrorOptions {
  /** Whether any user file, the git index or the session was modified before the failure. */
  readonly filesChanged: boolean;
  /** What the user should do next, in one sentence. */
  readonly nextStep: string;
  /** Offer a Retry action in the notification. */
  readonly retryable?: boolean;
  readonly cause?: unknown;
}

export class ExcelMergeError extends Error {
  readonly code: ErrorCode;
  readonly filesChanged: boolean;
  readonly nextStep: string;
  readonly retryable: boolean;

  constructor(code: ErrorCode, message: string, options: ExcelMergeErrorOptions) {
    super(message, options.cause === undefined ? undefined : { cause: options.cause });
    this.name = 'ExcelMergeError';
    this.code = code;
    this.filesChanged = options.filesChanged;
    this.nextStep = options.nextStep;
    this.retryable = options.retryable ?? false;
  }
}

/**
 * Describes an error for the log without its message text. Messages of unknown errors may
 * contain workbook content (for example a parser quoting the offending XML), so only the
 * error type, our own stable code and the stack frames are recorded.
 */
export function describeErrorForLog(error: unknown): string {
  if (error instanceof ExcelMergeError) {
    return `${error.code} ${error.name}: ${error.message}${stackFrames(error)}`;
  }
  if (error instanceof Error) {
    return `${error.name} (message withheld)${stackFrames(error)}`;
  }
  return `Non-error value thrown: ${typeof error}`;
}

function stackFrames(error: Error): string {
  const frames = (error.stack ?? '')
    .split('\n')
    .slice(1)
    .filter((line) => line.trimStart().startsWith('at '));
  return frames.length > 0 ? `\n${frames.join('\n')}` : '';
}
