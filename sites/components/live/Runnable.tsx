import { readFile } from "node:fs/promises";
import { join } from "node:path";
import type { SnippetId } from "@/snippets";
import { RunCard } from "./RunCard";

export async function Runnable({ id, title, action }: { id: SnippetId; title: string; action?: string }) {
  const code = await readFile(join(process.cwd(), "snippets", `${id}.ts`), "utf8");
  return <RunCard id={id} code={code.trim()} title={title} action={action} />;
}
