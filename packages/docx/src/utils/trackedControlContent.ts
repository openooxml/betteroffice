import type { Hyperlink, ParagraphContent, Run } from '../types/document';

export function visitTrackedControlContent(
  node: ParagraphContent,
  visit: (node: ParagraphContent) => void,
  control = false,
  revision = false
): void {
  if (node.type === 'inlineSdt') control = true;
  if (
    node.type === 'insertion' || node.type === 'deletion' ||
    node.type === 'moveFrom' || node.type === 'moveTo'
  ) revision = true;
  if (control && revision) visit(node);
  let children: readonly ParagraphContent[];
  if (
    node.type === 'inlineSdt' || node.type === 'insertion' || node.type === 'deletion' ||
    node.type === 'moveFrom' || node.type === 'moveTo'
  ) children = node.content;
  else if (node.type === 'hyperlink') children = node.structuredChildren ?? node.children;
  else if (node.type === 'simpleField') children = node.structuredResult?.inline ?? node.content;
  else if (node.type === 'complexField') {
    for (const child of node.structuredCode?.inline ?? node.fieldCode) {
      if (child.type === 'run' && !(control && revision)) continue;
      visitTrackedControlContent(child, visit, control, revision);
    }
    children = node.structuredResult?.inline ?? node.fieldResult;
  } else return;
  for (const child of children) {
    if (child.type === 'run' && !(control && revision)) continue;
    visitTrackedControlContent(child, visit, control, revision);
  }
}

/** The children a save writes of a link, as `link_writes` in the Rust writer: of the structured ones, where the plain ones lack something, or of those. */
function writtenLinkChildren(link: Hyperlink, control: boolean, revision: boolean): readonly ParagraphContent[] {
  const structured = link.structuredChildren;
  if (control && revision) return structured ?? link.children;
  const tracked = (child: ParagraphContent): boolean => {
    let found = false;
    visitTrackedControlContent(child, () => { found = true; }, false, revision);
    return found;
  };
  const needed = structured?.some((child) => child.type === 'simpleField' || child.type === 'mathEquation' || tracked(child));
  const children: readonly ParagraphContent[] = needed ? structured! : link.children;
  return children.filter((child) => child.type === 'run' || child.type === 'simpleField' || child.type === 'inlineSdt' && tracked(child));
}

/** Visits the runs a save writes of `node`, in the order of `visit_inline_images` in the Rust writer. */
export function visitWrittenRuns(
  node: ParagraphContent,
  visit: (run: Run) => void,
  control = false,
  revision = false
): void {
  let children: readonly ParagraphContent[];
  switch (node.type) {
    case 'run': return visit(node);
    case 'inlineSdt': control = true; children = node.content; break;
    case 'insertion': case 'deletion': case 'moveFrom': case 'moveTo': revision = true; children = node.content; break;
    case 'simpleField': children = node.content; break;
    case 'hyperlink': children = writtenLinkChildren(node, control, revision); break;
    case 'complexField': {
      const result = node.structuredResult;
      const own = result?.inline && !result.blocks && result.blockCount === undefined;
      children = [...node.fieldCode, ...(own ? result.inline! : node.fieldResult)];
      break;
    }
    default: return;
  }
  for (const child of children) visitWrittenRuns(child, visit, control, revision);
}

export function hasTrackedControlContent(node: ParagraphContent): boolean {
  let found = false;
  visitTrackedControlContent(node, () => { found = true; });
  return found;
}
