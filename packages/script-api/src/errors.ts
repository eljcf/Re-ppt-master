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

export class TypeMismatchError extends ScriptValidationError {
  public readonly objectId: string;
  public readonly actualKind: string;
  public readonly targetCast: string;

  constructor(objectId: string, actualKind: string, targetCast: string) {
    super(`Element [${objectId}] is ${actualKind}, cannot cast via ${targetCast}().`);
    this.name = 'TypeMismatchError';
    this.objectId = objectId;
    this.actualKind = actualKind;
    this.targetCast = targetCast;
  }
}

export class DeletedHandleError extends ScriptApiError {
  public readonly objectId: string;
  public readonly handleKind: string;

  constructor(handleKind: string, objectId: string) {
    super(
      'DELETED_HANDLE_ACCESS',
      `Element [${objectId}] (${handleKind}) has already been removed and cannot be accessed or modified.`,
    );
    this.name = 'DeletedHandleError';
    this.objectId = objectId;
    this.handleKind = handleKind;
  }
}

/** Alias matching Slide Script spec §1.3 Tombstone Guard */
export const StaleHandleError = DeletedHandleError;
export type StaleHandleError = DeletedHandleError;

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

/** Alias matching Slide Script spec §1.3 */
export const UnsupportedApiError = UnsupportedScriptMethodError;
export type UnsupportedApiError = UnsupportedScriptMethodError;
