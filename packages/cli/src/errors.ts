export class CliError extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly exitCode = 1,
    readonly details?: unknown,
  ) {
    super(message);
  }
}

export function usage(message: string, code = 'USAGE'): never {
  throw new CliError(code, message, 2);
}

export function failure(error: unknown) {
  if (error instanceof CliError) return error;
  if (error instanceof Error && 'code' in error && typeof error.code === 'string') {
    const argumentCodes = ['INVALID_ARGUMENT', 'INVALID_RANGE', 'INVALID_QUERY', 'INVALID_SCALE', 'PAGE_OUT_OF_RANGE'];
    return new CliError(error.code, error.message, argumentCodes.includes(error.code) ? 2 : 1, 'details' in error ? error.details : undefined);
  }
  return new CliError('FAILED', error instanceof Error ? error.message : 'The command failed.');
}
