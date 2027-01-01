/** Says in plain words why a file could not be opened. */
export function fileProblem(cause: unknown, kind: "docx" | "xlsx" | "pptx"): string {
  const message = cause instanceof Error ? cause.message : String(cause);
  return /zip|EOCD|container|parse/i.test(message)
    ? `This is not a .${kind} file, or it is damaged.`
    : `This file could not be read. ${message}`;
}
