import { saveYrsDocx, type YrsSession } from "@betteroffice/docx/yrs";
import { getCommentText } from "@betteroffice/docx/utils/comments";
import { withDocument } from "@/lib/docx-review";

export default async function addComment(session: YrsSession, comment: string) {
  const found = session.findText({
    text: "The Club gives each musician one warm meal and free drinks.",
    within: { kind: "story", story: "body" }, view: "accepted",
  });
  if (!found.ok || !found.matches.length) throw new Error("Could not find the sentence.");
  const { story, start, end } = found.matches[0].range;
  const add = (author: string, text: string) => session.addComment(
    [{ story, start, end }], author, new Date().toISOString(),
    [{ type: "paragraph", content: [{ type: "run", content: [{ type: "text", text }] }] }],
  ).commentId;
  const parentId = add("You", comment);
  session.updateComment(add("Eva", "Noted, the kitchen knows."), { parentId });

  const bytes = new Uint8Array((await saveYrsDocx(session)).bytes);
  const notes = await withDocument(bytes, copy => {
    const comments = copy.listComments();
    const root = comments.find(item => !item.parentId);
    const reply = comments.find(item => item.parentId === root?.id);
    if (!root || !reply) throw new Error("Could not read the thread.");
    return [root, reply].map(({ author, body }) => ({ author, text: getCommentText(Array.isArray(body) ? body : []) }));
  });
  return {
    notes,
    decide: () => withDocument(bytes, async copy => {
      const root = copy.listComments().find(item => !item.parentId);
      if (!root) throw new Error("Could not find the thread.");
      copy.updateComment(root.id, { done: true });
      const saved = await saveYrsDocx(copy);
      return withDocument(new Uint8Array(saved.bytes), reopened => {
        if (!reopened.listComments().some(item => item.done)) throw new Error("Could not resolve the thread.");
      });
    }),
  };
}
