import { readFile, writeFile } from "node:fs/promises";

const path = "contract.docx";

export async function GET() {
  return new Response(new Uint8Array(await readFile(path)));
}

export async function PUT(request: Request) {
  await writeFile(path, new Uint8Array(await request.arrayBuffer()));
  return new Response(null, { status: 204 });
}
