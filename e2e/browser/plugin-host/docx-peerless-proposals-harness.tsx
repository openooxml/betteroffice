import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';
import { useEffect, useState } from 'react';
import { DocxEditor, defineDocxPlugin, type DocxEditorRef, type DocxPluginContext, type DocxPluginGeometry } from '@betteroffice/docx-react';
import { exportDocxMarkdown } from '@betteroffice/docx';
import type { DocxProposalSnapshot, DocxProposalState } from '@betteroffice/docx/yrs';
import { setGoogleFontsEnabled } from '@betteroffice/docx/utils';
import { pagedDocx } from '../../../packages/docx-react/src/components/DocxEditor/__fixtures__/pagedDocx';
import { ViewerSidebarReads } from '../../../packages/docx-react/src/components/DocxEditor/internals/viewerSidebarReads';
import fontUrl from '../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf?url';
import '../../../packages/docx-react/src/styles/editor.css';

type Context = DocxPluginContext<DocxProposalSnapshot | null>;
const params = new URLSearchParams(location.search);
const arm = params.get('arm') ?? 'worker';
const sidebarCase = params.has('sidebar');
const ready = Promise.withResolvers<DocxEditorRef>();
const deliveries = new Map<string, PromiseWithResolvers<number>>();
function delivery(version: string) {
  let event = deliveries.get(version);
  if (!event) {
    event = Promise.withResolvers<number>();
    deliveries.set(version, event);
  }
  return event;
}
if (sidebarCase && arm === 'hybrid') {
  const { deliver } = ViewerSidebarReads.prototype;
  ViewerSidebarReads.prototype.deliver = function (version, value, to) {
    deliver.call(this, version, value, to && (result => {
      flushSync(() => to(result));
      delivery(version).resolve(result.entries.length);
    }));
  };
}
setGoogleFontsEnabled(false);
const probe = {
  editor: null as DocxEditorRef | null,
  context: null as Context | null,
  events: [] as { generation: string; version: string; previewVersion: number }[],
  errors: [] as string[],
  sidebar: [] as boolean[],
  enableEditing() {},
  async withdrawAfterDelivery() {
    const editor = await ready.promise;
    const result = await this.propose();
    if (!result.ok) throw new Error(result.failure.message);
    const { version, proposals } = result.snapshot;
    const projected = await delivery(version).promise;
    const withdrawn = await editor.withdrawProposals({ expectVersion: version, ids: proposals.map(p => p.id) });
    if (!withdrawn.ok) throw new Error(withdrawn.failure.message);
    const remaining = await delivery(withdrawn.snapshot.version).promise;
    return { projected, remaining, sidebar: this.sidebar, open: editor.commands.getState('commentsSidebar').active };
  },
  async insertRevision() {
    flushSync(() => this.enableEditing());
    const editor = this.editor!;
    const { paragraphs } = await editor.getParagraphIdentities();
    const { paraId } = paragraphs.find(p => p.session?.story === 'body')!.session!;
    const { version } = await editor.readRevisions();
    return editor.applyEdits({ expectVersion: version, steps: [{
      op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId }, at: 'end', text: ' added',
      suggest: { author: 'User', date: '2026-10-01T00:00:00Z' },
    }] });
  },
  history: [] as { id: string; state: DocxProposalState }[][],
  async propose() {
    const editor = this.editor!;
    const identities = await editor.getParagraphIdentities();
    const body = identities.paragraphs.filter(paragraph => paragraph.persisted?.story.kind === 'body');
    const anchors = (sidebarCase ? [body[1]!] : [body[1]!, body[3]!, body[13]!, body[15]!]).map(paragraph => paragraph.persisted!);
    const resolved = await editor.resolveParagraphAnchors(anchors);
    return editor.proposeChanges({ expectVersion: resolved.version, proposals: anchors.map((paragraph, index) => ({
      id: `change-${index}`, paragraph, op: 'replaceText', search: 'Original', replaceWith: `Reviewed ${index + 1}`,
      suggest: { author: 'Reviewer', date: '2026-10-01T00:00:00Z' },
    })) });
  },
  async decide(ids: string[], state: DocxProposalState) {
    const current = await this.editor!.getProposals();
    const result = await this.editor!.setProposalStates({ expectVersion: current.version, expectPreviewVersion: current.previewVersion,
      changes: ids.map(id => ({ id, state })) });
    if (result.ok) this.history.push(current.proposals.filter(proposal => ids.includes(proposal.id)).map(({ id, state }) => ({ id, state })));
    return result;
  },
  async undoDecision() {
    const current = await this.editor!.getProposals();
    return this.editor!.setProposalStates({ expectVersion: current.version, expectPreviewVersion: current.previewVersion,
      changes: this.history.pop()! });
  },
  async next(index: number, focus = false) {
    const snapshot = await this.editor!.getProposals();
    const proposal = snapshot.proposals[index]!;
    let result: Awaited<ReturnType<Context['navigation']['scrollToParagraph']>> | null = null;
    await this.context!.run(async context => {
      result = await context.navigation.scrollToParagraph(proposal.paragraph, { expectVersion: snapshot.version, focus });
    });
    return result;
  },
  async savedText() {
    const bytes = await this.editor!.save();
    if (!bytes) throw new Error('No saved document');
    return (await exportDocxMarkdown(new Uint8Array(bytes), { revisionView: 'accepted', stories: ['body'] })).markdown;
  },
};
export type PeerlessProposalProbe = typeof probe;
(window as unknown as { __peerlessProposalProbe: PeerlessProposalProbe }).__peerlessProposalProbe = probe;

function Overlay({ context, geometry }: { context: Context; geometry: DocxPluginGeometry }) {
  useEffect(() => { probe.context = context; }, [context]);
  useEffect(() => {
    const snapshot = context.state;
    if (sidebarCase && arm === 'worker' && snapshot && snapshot.version === geometry.layout.version) {
      delivery(snapshot.version).resolve(snapshot.proposals.filter(p => p.revisionIds.length > 0).length);
    }
  }, [context.state, geometry.layout.version]);
  return <div data-testid="host-proposals" data-preview={context.state?.previewVersion} data-layout-preview={geometry.layout.previewVersion}>
    {context.state?.proposals.map((proposal, index) => {
      const placed = geometry.getAnchorGeometry({ kind: 'proposal', id: proposal.id });
      const text = geometry.getAnchorGeometry({ kind: 'search', paragraph: proposal.paragraph, text: `Reviewed ${index + 1}` });
      const aligned = placed.ok && text.ok && placed.anchor.pageIndex === text.anchor.pageIndex &&
        Math.abs(placed.anchor.x - text.anchor.x) < 1 && Math.abs(placed.anchor.y - text.anchor.y) < 1;
      return <div key={proposal.id} data-proposal-id={proposal.id} data-state={proposal.state} data-ok={String(placed.ok)}
        data-text-aligned={String(aligned)}
        data-page={placed.ok ? placed.anchor.pageIndex : ''} data-layout-version={geometry.layout.version}
        style={placed.ok ? { position: 'absolute', left: placed.anchor.x, top: placed.anchor.y,
          width: 4, height: Math.max(4, placed.anchor.height), background: 'purple' } : undefined} />;
    })}
  </div>;
}
const plugins = [defineDocxPlugin<DocxProposalSnapshot | null>({ id: 'host-proposals', createState: () => null,
  async onEvent(context, event) {
    if (event.type === 'proposal-change') probe.events.push(event);
    if (event.type !== 'load' && event.type !== 'proposal-change' && event.type !== 'layout-change') return;
    const snapshot = await probe.editor!.getProposals();
    context.setState(snapshot, snapshot.version);
  }, overlay: Overlay,
})];
const fonts = [{ family: 'Liberation Sans', src: fontUrl }];
const attachEditor = (editor: DocxEditorRef | null) => { probe.editor = editor; };
const measurementFontProvider = { resolve: () => async () => (await fetch(fontUrl)).arrayBuffer() };

function Harness() {
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [readOnly, setReadOnly] = useState(sidebarCase);
  probe.enableEditing = () => setReadOnly(false);
  useEffect(() => { void pagedDocx(3, 12).then(setBuffer); }, []);
  return buffer && <DocxEditor ref={attachEditor} documentBuffer={buffer} {...(arm === 'hybrid' ? { legacySyncApi: true } : {}) as Record<never, never>}
    allowHostProposals showHostProposalsInSidebar={!sidebarCase} commentsSidebarOpen={sidebarCase ? undefined : true}
    readOnly={readOnly} plugins={plugins} fonts={fonts}
    pluginSidebarItems={sidebarCase && arm === 'hybrid' ? [{ id: 'note', anchorPos: 1, render: () => <div>Host note</div> }] : undefined}
    onReady={ready.resolve} onCommentsSidebarOpenChange={open => probe.sidebar.push(open)}
    measurementFontProvider={measurementFontProvider} showToolbar={false}
    onError={error => probe.errors.push(error.message)} onPluginError={error => probe.errors.push(String(error.error))} />;
}
createRoot(document.getElementById('root')!).render(<Harness />);
