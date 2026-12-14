export class ScriptApiError extends Error {
  public readonly code: string;

  constructor(code: string, message: string) {
    super(message);
    this.name = 'ScriptApiError';
    this.code = code;
  }
}

export class ScriptValidationError extends ScriptApiError {
  constructor(message: string) {
    super('SCRIPT_VALIDATION_ERROR', message);
    this.name = 'ScriptValidationError';
  }
}

export class DeletedHandleError extends ScriptApiError {
  public readonly objectId: string;
  public readonly handleKind: string;

  constructor(handleKind: string, objectId: string) {
    super(
      'DELETED_HANDLE_ACCESS',
      `Cannot access ${handleKind} [${objectId}] after it (or its parent slide) has been removed.`,
    );
    this.name = 'DeletedHandleError';
    this.objectId = objectId;
    this.handleKind = handleKind;
  }
}

export class UnsupportedScriptMethodError extends ScriptApiError {
  public readonly symbol: string;
  public readonly alternative: string;

  constructor(symbol: string, alternative: string) {
    super('UNSUPPORTED_SCRIPT_METHOD', `Unsupported: ${symbol}. Fix: ${alternative}`);
    this.name = 'UnsupportedScriptMethodError';
    this.symbol = symbol;
    this.alternative = alternative;
  }
}
