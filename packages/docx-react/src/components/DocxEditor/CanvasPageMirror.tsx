/**
 * Mounts the accessibility mirror (core `buildMirrorPage`) 1:1 under one
 * canvas page: same origin, same page-local pixel space, so
 * `getBoundingClientRect` on mirror nodes returns the rects the canvas
 * painted. The mirror is invisible (opacity 0) and inert to the pointer
 * (pointer-events none) but deliberately NOT aria-hidden — it is the
 * accessible content of the canvas. Updated whenever the page's display list
 * changes — the same trigger that re-rasters the canvas — in place, so only
 * the blocks that changed are rebuilt.
 *
 * Typing focus never lands here: the hidden input remains the editing
 * surface. Links are Tab stops; activating one follows it through
 * `followMirrorLink`.
 */

import { useContext, useEffect, useRef } from 'react';
import {
  buildMirrorPage,
  buildMirrorPageText,
  reduceMirrorToText,
  updateMirrorPage,
  type DisplayPage,
} from '@betteroffice/docx/layout/render';
import type { TFunction } from '@betteroffice/docx-i18n';
import { useTranslation } from '../../i18n';
import { usePageChrome, type PageChromeHandle, type PageChromeHold } from './usePageChrome';
import { followMirrorLink, MirrorLinkRouteContext } from './mirrorLinkRoute';

const mirrorLabels = (page: DisplayPage, t: TFunction) => {
  const name = t('a11y.pageLabel', { number: page.pageIndex + 1 });
  return {
    labels: {
      page: name,
      header: `${t('a11y.headerLabel')}, ${name}`,
      footer: `${t('a11y.footerLabel')}, ${name}`,
      chartNoData: t('a11y.chartNoData'),
      picture: t('a11y.pictureName'),
      bullet: t('a11y.bulletMarker'),
    },
  };
};
const makeMirror = (page: DisplayPage, t: TFunction): HTMLElement =>
  buildMirrorPage(page, mirrorLabels(page, t));
const updateMirror = (mirror: HTMLElement, page: DisplayPage, t: TFunction): boolean =>
  updateMirrorPage(mirror, page, mirrorLabels(page, t));
const makeMirrorText = (
  page: DisplayPage,
  t: TFunction,
  mirror: HTMLElement | null
): HTMLElement =>
  mirror ? reduceMirrorToText(mirror) : buildMirrorPageText(page, mirrorLabels(page, t));

export function CanvasPageMirror({
  page,
  zoom = 1,
  fitToWidth = false,
  active = true,
  defer = false,
  hold = null,
  visible = true,
  register,
  noteAnchorRevision = 0,
}: {
  page: DisplayPage;
  /**
   * `displayPageNoteAnchorRevision(page)`: an owned shift moves the note
   * anchors the mirror renders without replacing the page.
   */
  noteAnchorRevision?: number;
  zoom?: number;
  fitToWidth?: boolean;
  /** Holds the full mirror; an inactive page keeps readable text. */
  active?: boolean;
  /** The first build may wait for idle time. */
  defer?: boolean;
  /** While held, a first build and leaving the window wait until a frame after release. */
  hold?: PageChromeHold | null;
  /** In the page window: a rebuild after a content change never waits. */
  visible?: boolean;
  /** Receives the handle that builds the mirror at once. */
  register?: (handle: PageChromeHandle | null) => void;
}) {
  const hostRef = useRef<HTMLDivElement>(null);
  const { t } = useTranslation();
  const linkRoute = useContext(MirrorLinkRouteContext);
  useEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    const onClick = (event: MouseEvent) => {
      followMirrorLink(host, event, linkRoute);
    };
    host.addEventListener('click', onClick);
    return () => host.removeEventListener('click', onClick);
  }, [linkRoute]);
  usePageChrome(hostRef, {
    page,
    t,
    active,
    defer,
    hold,
    rebuildAtOnce: visible,
    urgentRevision: noteAnchorRevision,
    register,
    make: makeMirror,
    update: updateMirror,
    fallback: makeMirrorText,
  });

  return (<>
    <div
      ref={hostRef}
      className="canvas-page-mirror"
      // The mirror content is built in page-local px; when the canvas is
      // enlarged for zoom (CSS size = page * zoom), CSS-scale the mirror by the
      // same factor from its top-left origin so its nodes' `getBoundingClientRect`
      // still lands on the painted glyphs. At zoom = 1 this is an identity scale.
      style={{
        position: 'absolute',
        left: 0,
        top: 0,
        pointerEvents: 'none',
        zoom: fitToWidth ? zoom : undefined,
        transform: !fitToWidth && zoom !== 1 ? `scale(${zoom})` : undefined,
        transformOrigin: '0 0',
      }}
    />
    {!!page.tableGridlines?.length && <svg aria-hidden data-table-gridlines="" viewBox={`0 0 ${page.width} ${page.height}`} preserveAspectRatio="none"
      style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', pointerEvents: 'none', overflow: 'visible' }}>
      {page.tableGridlines.map((line, index) => <line key={index} x1={line.x1} y1={line.y1} x2={line.x2} y2={line.y2}
        stroke="#a6a6a6" strokeWidth={1} strokeDasharray="2 2" vectorEffect="non-scaling-stroke" shapeRendering="crispEdges" />)}
    </svg>}
  </>);
}
