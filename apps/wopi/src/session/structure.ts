/** A row, column or sheet edit that the shared replica refuses. Positions are zero-based. */
export type StructureOp =
  | { type: "insertRows" | "deleteRows" | "insertCols" | "deleteCols"; sheet: number; at: number; count: number }
  | { type: "addSheet"; index: number; name: string }
  | { type: "removeSheet"; index: number }
  | { type: "renameSheet"; sheet: number; name: string }
  | { type: "moveSheet"; from: number; to: number };

/** Each op goes over the whole workbook while the server waits. */
const MAX_OPS = 100;

function parseOp(value: unknown): StructureOp | null {
  if (typeof value !== "object" || value === null) return null;
  const op = value as Record<string, unknown>;
  const index = (key: string): number => {
    const found = op[key];
    if (!Number.isSafeInteger(found) || (found as number) < 0) throw new Error("invalid index");
    return found as number;
  };
  const name = (): string => {
    if (typeof op.name !== "string" || op.name === "" || op.name.length > 31) throw new Error("invalid name");
    return op.name;
  };
  try {
    switch (op.type) {
      case "insertRows":
      case "deleteRows":
      case "insertCols":
      case "deleteCols":
        return { type: op.type, sheet: index("sheet"), at: index("at"), count: index("count") };
      case "addSheet":
        return { type: op.type, index: index("index"), name: name() };
      case "removeSheet":
        return { type: op.type, index: index("index") };
      case "renameSheet":
        return { type: op.type, sheet: index("sheet"), name: name() };
      case "moveSheet":
        return { type: op.type, from: index("from"), to: index("to") };
      default:
        return null;
    }
  } catch {
    return null;
  }
}

/** Keeps the known fields of each op. Null when one is not a structural edit. */
export function parseStructureOps(value: unknown): StructureOp[] | null {
  if (!Array.isArray(value) || value.length === 0 || value.length > MAX_OPS) return null;
  const ops = value.map(parseOp);
  return ops.includes(null) ? null : (ops as StructureOp[]);
}
