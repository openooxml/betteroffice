import { useEffect, useRef, useState } from 'react';
import type { Ref } from 'react';
import { paintSlide, sizeCanvasForSlide } from '@betteroffice/pptx';
import type { CanvasImageResolver, PaintFontCoverage, ProposalDiffSlide, ProposalStripEntry } from '@betteroffice/pptx';
import { proposalImages, proposalPaintChanges } from './proposalImages';
import { useProposalTranslation } from '../i18n/useProposalTranslation';

interface ProposalThumbnailPreview extends ProposalDiffSlide {
  resolveImage?: CanvasImageResolver;
  release?(): void;
}

function Thumbnail({ slideId, load, resolveImage, decodeImage, fontCoverage }: {
  slideId: string;
  load(slideId: string): ProposalThumbnailPreview | Promise<ProposalThumbnailPreview>;
  resolveImage?: CanvasImageResolver;
  decodeImage?: (bytes: Uint8Array, message: string) => Promise<CanvasImageSource>;
  fontCoverage?: PaintFontCoverage;
}) {
  const { t } = useProposalTranslation();
  const decodeImageError = t('errors.decodeSlideImage');
  const canvas = useRef<HTMLCanvasElement>(null);
  useEffect(() => {
    let cancelled = false;
    void Promise.resolve().then(() => load(slideId)).then(async (diff) => {
      try {
        if (cancelled) return;
        const buffer = document.createElement('canvas');
        const context = buffer.getContext('2d');
        if (!context) return;
        const scale = 128 / diff.frame.width;
        sizeCanvasForSlide(buffer, diff.frame, 1, scale);
        const images = proposalImages(diff, diff.resolveImage ?? resolveImage ?? (() => null), decodeImageError, decodeImage);
        try {
          await paintSlide(context, diff.frame, 1, scale, { resolveImage: images.resolveImage, fontCoverage,
            textChanges: diff.textChanges.length ? diff.textChanges : undefined, shapeChanges: proposalPaintChanges(diff) });
        } finally { images.release(); }
        if (cancelled || !canvas.current) return;
        sizeCanvasForSlide(canvas.current, diff.frame, 1, scale);
        canvas.current.getContext('2d')?.drawImage(buffer, 0, 0);
      } finally { diff.release?.(); }
    }).catch(() => {});
    return () => { cancelled = true; };
  }, [slideId, load, resolveImage, decodeImageError, decodeImage, fontCoverage]);
  return <canvas ref={canvas} aria-hidden="true" style={{ width: 128, display: 'block' }} />;
}

export function ProposalSlideStrip({ entries, selectedSlideId, load, onSelect, resolveImage, decodeImage, fontCoverage, horizontal, activeButtonRef }: {
  entries: ProposalStripEntry[];
  selectedSlideId?: string | null;
  load(slideId: string): ProposalThumbnailPreview | Promise<ProposalThumbnailPreview>;
  onSelect(slideId: string): void;
  resolveImage?: CanvasImageResolver;
  decodeImage?: (bytes: Uint8Array, message: string) => Promise<CanvasImageSource>;
  fontCoverage?: PaintFontCoverage;
  horizontal?: boolean;
  activeButtonRef?: Ref<HTMLButtonElement>;
}) {
  const { t } = useProposalTranslation();
  return <div aria-label={t('proposals.slideStrip')} data-testid="pptx-proposal-slide-strip" style={horizontal ? { display: 'contents' } : undefined}>
    {entries.map((entry, index) => {
      const change = entry.status === 'inserted' ? t('proposals.insertedSlide')
        : entry.status === 'deleted' ? t('proposals.deletedSlide')
          : entry.status === 'moved' ? t('proposals.movedFrom', { number: (entry.liveIndex ?? 0) + 1 }) : null;
      return <button key={entry.slideId} type="button"
      ref={selectedSlideId === entry.slideId ? activeButtonRef : undefined}
      data-testid={`pptx-proposal-slide-${entry.status}`} data-slide-id={entry.slideId}
      aria-label={[t('proposals.previewSlide', { number: index + 1 }), change].filter(Boolean).join(', ')}
      aria-current={selectedSlideId === entry.slideId ? 'page' : undefined}
      onClick={() => onSelect(entry.slideId)}
      style={{ display: 'block', width: '100%', marginBottom: 12, padding: 4, cursor: 'pointer',
        border: '2px solid #4338ca', borderStyle: entry.status === 'inserted' ? 'dashed' : 'solid',
        borderRadius: 5, opacity: entry.status === 'deleted' ? 0.4 : 1,
        background: selectedSlideId === entry.slideId ? '#e0e7ff' : '#fff', color: '#4338ca' }}>
      <span>{index + 1}</span>
      <Thumbnail slideId={entry.slideId} load={load} resolveImage={resolveImage} decodeImage={decodeImage} fontCoverage={fontCoverage} />
      {entry.status === 'inserted' && <span aria-hidden="true">+</span>}
      {entry.status === 'deleted' && <span aria-hidden="true">-</span>}
      {entry.status === 'moved' && <span>{change}</span>}
    </button>;
    })}
  </div>;
}

export function AsyncProposalSlideStrip({ id, read, ...props }: Omit<Parameters<typeof ProposalSlideStrip>[0], 'entries'> & {
  id: string;
  read(id: string): Promise<ProposalStripEntry[]>;
}) {
  const [result, setResult] = useState<{ id: string; entries: ProposalStripEntry[] } | null>(null);
  useEffect(() => {
    let cancelled = false;
    void read(id).then(entries => { if (!cancelled) setResult({ id, entries }); }).catch(() => {});
    return () => { cancelled = true; };
  }, [id, read]);
  return <ProposalSlideStrip {...props} entries={result?.id === id ? result.entries : []} />;
}
