/** The target of `event` as seen from the tree of `element`: on the document, all of a shadow root looks like its host. */
export function targetFrom(element: Node | null | undefined, event: Event): EventTarget | null {
  const tree = element?.getRootNode();
  if (!(tree instanceof ShadowRoot)) return event.target;
  return event.composedPath().find((node) => node instanceof Node && node.getRootNode() === tree) ?? event.target;
}

/** Whether `event` happened inside `element`, also when a listener outside the shadow root of `element` asks. */
export function happenedIn(element: Node | null | undefined, event: Event): boolean {
  return !!element && event.composedPath().includes(element);
}
