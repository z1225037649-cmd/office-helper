export type ErrorCode =
  | 'UNAVAILABLE'
  | 'EMPTY_SELECTION'
  | 'STALE_SELECTION'
  | 'INVALID_PLAN'
  | 'BUSY'
  | 'EXPIRED_TASK'
  | 'HOST_CONNECTION'
  | 'SELECTION_TOO_LARGE';

export class HelperError extends Error {
  constructor(
    public readonly code: ErrorCode,
    message: string,
  ) {
    super(message);
    this.name = 'HelperError';
  }
}

/** A valid formatting request whose target is already in the requested state. */
export class UnchangedFormatError extends HelperError {
  constructor(message: string) {
    super('INVALID_PLAN', message);
  }
}

/** A mismatch after an undo write is stale, but the write cannot be replayed. */
export class UndoReadbackMismatch extends HelperError {
  constructor(message: string) {
    super('STALE_SELECTION', message);
  }
}

export function userMessage(error: unknown): string {
  if (error instanceof HelperError) return error.message;
  return '这一步没有完成。请检查文件是否打开，再试一次。';
}
