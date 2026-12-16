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
