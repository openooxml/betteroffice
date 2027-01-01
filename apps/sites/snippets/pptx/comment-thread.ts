import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";

export default async function askAboutType(editor: PptxAsyncEditorApi) {
  const deck = await editor.handleAsync();
  const { slides } = await deck.snapshot();
  const slide = slides.find((s) => s.shapes.some((item) => item.name === "Cursor"));
  const cursor = slide?.shapes.find((item) => item.name === "Cursor");
  if (!slide || !cursor) return "The type poster is missing its cursor.";

  const text = "Can I edit “Aa”?";
  const comments = await deck.comments();
  const root = comments.find((c) =>
    c.slideId === slide.id && !c.parentId && c.author === "Ida" && c.text === text
  );
  const id = root?.id ?? (await deck.addComment(slide.id, {
    author: "Ida", text, created: new Date().toISOString(),
    xEmu: cursor.x, yEmu: cursor.y,
  })).commentId;
  if (!comments.some((c) => c.parentId === id)) {
    await deck.replyToComment(id, {
      author: "Sol", text: "Yes. Double-click it and type.", created: new Date().toISOString(),
    });
  }
  return (await deck.comments())
    .filter((c) => c.id === id || c.parentId === id)
    .map((c) => `${c.author} · ${c.text}`).join("\n");
}
