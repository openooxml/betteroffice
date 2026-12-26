/**
 * Why the engine refused an equation, or null for any other error. It refuses before any mutation.
 * @internal
 */
export function equationRefusal(error: unknown): string | null {
  const message = error instanceof Error ? error.message : error;
  return typeof message === 'string' && message.startsWith('invalid equation: ') ? message : null;
}
