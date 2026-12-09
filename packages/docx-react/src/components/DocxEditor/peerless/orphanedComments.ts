import type { Comment } from '@betteroffice/docx/types/content';

export function withoutOrphanedComments(comments: Comment[], delisted: ReadonlySet<number>): Comment[] {
  if (!delisted.size) return comments;
  const parents = new Map(comments.map(({ id, parentId }) => [id, parentId]));
  const hidden = new Map<number, boolean>();
  const visible = comments.filter(({ id }) => {
    const path: number[] = [];
    let ancestor: number | undefined = id;
    while (ancestor != null && parents.get(ancestor) != null && !hidden.has(ancestor)) {
      path.push(ancestor);
      hidden.set(ancestor, false);
      ancestor = parents.get(ancestor);
    }
    const hide = ancestor != null && (hidden.get(ancestor) ?? delisted.has(ancestor));
    for (const id of path) hidden.set(id, hide);
    return !hide;
  });
  return visible.length === comments.length ? comments : visible;
}
