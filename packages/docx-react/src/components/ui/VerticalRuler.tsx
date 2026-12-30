/**
 * VerticalRuler Component
 *
 * A vertical ruler that displays alongside the document with:
 * - Page height scale with tick marks
 * - Top and bottom margin indicators
 * - Optional dragging to adjust margins
 * - Support for zoom levels
 *
 * Similar to Google Docs' vertical ruler.
 */

import React, { useState, useRef, useCallback, useEffect, useMemo } from 'react';
import type { CSSProperties } from 'react';
import type { SectionProperties } from '@betteroffice/docx/types/document';
import { twipsToPixels, pixelsToTwips, formatPx } from '@betteroffice/docx/utils';
import { useTranslation } from '../../i18n';
import { getMarginInUnits } from './HorizontalRuler';

// ============================================================================
// TYPES
// ============================================================================

export interface VerticalRulerProps {
  /** Section properties for page layout */
  sectionProps?: SectionProperties | null;
  /** Names the page in the marker labels when several rulers show at once */
  pageNumber?: number;
  /** Zoom level (1.0 = 100%) */
  zoom?: number;
  /** Whether margins can be dragged to adjust */
  editable?: boolean;
  /** Whether Tab reaches the markers of an editable ruler */
  tabStop?: boolean;
  onFocus?: () => void;
  onBlur?: () => void;
  /** Returning false refuses the drag. */
  onDragStart?: () => unknown;
  onDragEnd?: () => void;
  /** Callback when top margin changes (in twips) */
  onTopMarginChange?: (marginTwips: number) => void;
  /** Callback when bottom margin changes (in twips) */
  onBottomMarginChange?: (marginTwips: number) => void;
  /** Unit to display (inches or cm) */
  unit?: 'inch' | 'cm';
  /** Additional CSS class name */
  className?: string;
  /** Additional inline styles */
  style?: CSSProperties;
}

type MarkerType = 'topMargin' | 'bottomMargin';

// ============================================================================
// CONSTANTS
// ============================================================================

const DEFAULT_PAGE_HEIGHT_TWIPS = 15840; // 11 inches
const DEFAULT_MARGIN_TWIPS = 1440; // 1 inch
const TWIPS_PER_INCH = 1440;
const TWIPS_PER_CM = 567;

// Ruler styling - Google Docs style
// Exported so the outline toggle/panel can inset past the vertical ruler
// (it overlays the editor's left edge) instead of rendering on top of it.
export const RULER_WIDTH = 20;
const RULER_TEXT_COLOR = 'var(--doc-text-muted)';
const RULER_TICK_COLOR = 'var(--doc-text-subtle)';
const MARKER_COLOR = 'var(--doc-primary)';
const MARKER_HOVER_COLOR = 'var(--doc-primary)';
const MARKER_ACTIVE_COLOR = 'var(--doc-primary-hover)';

// ============================================================================
// MAIN COMPONENT
// ============================================================================

export function VerticalRuler({
  sectionProps,
  pageNumber,
  zoom = 1,
  editable = false,
  tabStop = true,
  onFocus,
  onBlur,
  onDragStart,
  onDragEnd,
  onTopMarginChange,
  onBottomMarginChange,
  unit = 'inch',
  className = '',
  style,
}: VerticalRulerProps): React.ReactElement {
  const { t, lang } = useTranslation();
  const [dragging, setDragging] = useState<MarkerType | null>(null);
  const [hoveredMarker, setHoveredMarker] = useState<MarkerType | null>(null);
  const [focusedMarker, setFocusedMarker] = useState<MarkerType | null>(null);
  const [dragValue, setDragValue] = useState<number | null>(null);
  const rulerRef = useRef<HTMLDivElement>(null);

  // Get page dimensions
  const pageHeightTwips = sectionProps?.pageHeight ?? DEFAULT_PAGE_HEIGHT_TWIPS;
  const topMarginTwips = sectionProps?.marginTop ?? DEFAULT_MARGIN_TWIPS;
  const bottomMarginTwips = sectionProps?.marginBottom ?? DEFAULT_MARGIN_TWIPS;

  // Convert to pixels with zoom
  const pageHeightPx = twipsToPixels(pageHeightTwips) * zoom;
  const topMarginPx = twipsToPixels(topMarginTwips) * zoom;
  const bottomMarginPx = twipsToPixels(bottomMarginTwips) * zoom;

  // Handle drag start
  const handleDragStart = useCallback(
    (e: React.MouseEvent, marker: MarkerType) => {
      if (!editable) return;
      e.preventDefault();
      if (onDragStart?.() === false) return;
      setDragging(marker);
    },
    [editable, onDragStart]
  );

  // Handle drag
  const handleDrag = useCallback(
    (e: MouseEvent) => {
      if (!dragging || !rulerRef.current) return;

      const rect = rulerRef.current.getBoundingClientRect();
      const y = e.clientY - rect.top;

      const positionTwips = pixelsToTwips(y / zoom);

      if (dragging === 'topMargin') {
        const maxMargin = pageHeightTwips - bottomMarginTwips - 720;
        const newMargin = Math.round(Math.max(0, Math.min(positionTwips, maxMargin)));
        setDragValue(newMargin);
        onTopMarginChange?.(newMargin);
      } else if (dragging === 'bottomMargin') {
        const fromBottom = pageHeightTwips - positionTwips;
        const maxMargin = pageHeightTwips - topMarginTwips - 720;
        const newMargin = Math.round(Math.max(0, Math.min(fromBottom, maxMargin)));
        setDragValue(newMargin);
        onBottomMarginChange?.(newMargin);
      }
    },
    [
      dragging,
      zoom,
      pageHeightTwips,
      topMarginTwips,
      bottomMarginTwips,
      onTopMarginChange,
      onBottomMarginChange,
    ]
  );

  // Handle drag end
  const handleDragEnd = useCallback(() => {
    onDragEnd?.();
    setDragging(null);
    setDragValue(null);
  }, [onDragEnd]);

  // Add/remove document event listeners
  useEffect(() => {
    if (dragging) {
      document.addEventListener('mousemove', handleDrag);
      document.addEventListener('mouseup', handleDragEnd);
      return () => {
        document.removeEventListener('mousemove', handleDrag);
        document.removeEventListener('mouseup', handleDragEnd);
      };
    }
  }, [dragging, handleDrag, handleDragEnd]);

  const scale = useMemo(
    () => <VerticalScale ticks={generateVerticalTicks(pageHeightTwips, zoom, unit)} />,
    [pageHeightTwips, zoom, unit]
  );
  const markerTip = (marker: MarkerType) => {
    const twips = (dragging === marker ? dragValue : null) ?? (marker === 'topMargin' ? topMarginTwips : bottomMarginTwips);
    const name = t(marker === 'topMargin' ? 'ruler.topMargin' : 'ruler.bottomMargin');
    return {
      text: t('ruler.markerValue', { name, value: getMarginInUnits(twips, unit, lang, t) }),
      positionPx: marker === 'topMargin' ? topMarginPx : pageHeightPx - bottomMarginPx,
    };
  };
  const activeMarker = dragging ?? hoveredMarker ?? focusedMarker;
  const activeTip = activeMarker ? markerTip(activeMarker) : null;

  const rulerStyle: CSSProperties = {
    position: 'relative',
    width: RULER_WIDTH,
    height: formatPx(pageHeightPx),
    // Set here and not in the drawing, where forced colors would not replace it.
    color: RULER_TEXT_COLOR,
    backgroundColor: 'transparent',
    overflow: 'visible',
    userSelect: 'none',
    cursor: dragging ? 'ns-resize' : 'default',
    ...style,
  };

  return (
    <div
      ref={rulerRef}
      className={`docx-vertical-ruler ${className}`}
      style={rulerStyle}
      onFocus={onFocus}
      onBlur={onBlur}
      role="slider"
      aria-label={t('ruler.vertical')}
      aria-orientation="vertical"
    >
      {scale}

      {/* Top margin marker */}
      <VerticalMarginMarker
        type="topMargin"
        position={topMarginPx}
        editable={editable}
        tabStop={tabStop}
        isDragging={dragging === 'topMargin'}
        isHovered={hoveredMarker === 'topMargin'}
        onMouseEnter={() => setHoveredMarker('topMargin')}
        onMouseLeave={() => setHoveredMarker(null)}
        onFocus={() => setFocusedMarker('topMargin')}
        onBlur={() => setFocusedMarker(null)}
        onMouseDown={(e) => handleDragStart(e, 'topMargin')}
        pageNumber={pageNumber}
        valueText={markerTip('topMargin').text}
      />

      {/* Bottom margin marker */}
      <VerticalMarginMarker
        type="bottomMargin"
        position={pageHeightPx - bottomMarginPx}
        editable={editable}
        tabStop={tabStop}
        isDragging={dragging === 'bottomMargin'}
        isHovered={hoveredMarker === 'bottomMargin'}
        onMouseEnter={() => setHoveredMarker('bottomMargin')}
        onMouseLeave={() => setHoveredMarker(null)}
        onFocus={() => setFocusedMarker('bottomMargin')}
        onBlur={() => setFocusedMarker(null)}
        onMouseDown={(e) => handleDragStart(e, 'bottomMargin')}
        pageNumber={pageNumber}
        valueText={markerTip('bottomMargin').text}
      />

      {activeTip && (
        <div
          role="tooltip"
          className="docx-ruler-tooltip"
          style={{
            position: 'absolute',
            top: formatPx(activeTip.positionPx),
            left: RULER_WIDTH + 4,
            transform: 'translateY(-50%)',
            backgroundColor: 'var(--doc-text)',
            color: 'var(--doc-on-primary)',
            fontSize: '10px',
            fontFamily: 'sans-serif',
            padding: '2px 6px',
            borderRadius: 3,
            whiteSpace: 'nowrap',
            pointerEvents: 'none',
            zIndex: 20,
          }}
        >
          {activeTip.text}
        </div>
      )}
    </div>
  );
}

// ============================================================================
// SUB-COMPONENTS
// ============================================================================

interface VerticalTickData {
  position: number;
  width: number;
  label?: string;
}

/** All ticks as one shape, because a scroll brings in a new scale with every page. Whole pixels keep them sharp. */
function VerticalScale({ ticks }: { ticks: VerticalTickData[] }): React.ReactElement {
  return (
    <svg
      aria-hidden="true"
      width="100%"
      height="100%"
      style={{ position: 'absolute', inset: 0, overflow: 'visible', pointerEvents: 'none' }}
    >
      <path
        d={ticks.map(({ position, width }) => `M${RULER_WIDTH - width} ${Math.round(position)}h${width}v1h-${width}z`).join('')}
        style={{ fill: RULER_TICK_COLOR }}
      />
      <g style={{ fill: 'currentColor', fontSize: '9px', fontFamily: 'sans-serif' }}>
        {ticks.map(({ position, label }) => label && (
          <text key={label} x={2} y={Math.round(position)} dominantBaseline="central">{label}</text>
        ))}
      </g>
    </svg>
  );
}

interface VerticalMarginMarkerProps {
  type: 'topMargin' | 'bottomMargin';
  position: number;
  editable: boolean;
  tabStop: boolean;
  isDragging: boolean;
  isHovered: boolean;
  onMouseEnter: () => void;
  onMouseLeave: () => void;
  onFocus: () => void;
  onBlur: () => void;
  onMouseDown: (e: React.MouseEvent) => void;
  pageNumber?: number;
  valueText: string;
}

function VerticalMarginMarker({
  type,
  position,
  editable,
  tabStop,
  isDragging,
  isHovered,
  onMouseEnter,
  onMouseLeave,
  onFocus,
  onBlur,
  onMouseDown,
  pageNumber,
  valueText,
}: VerticalMarginMarkerProps): React.ReactElement {
  const { t } = useTranslation();
  const name = t(type === 'topMargin' ? 'ruler.topMargin' : 'ruler.bottomMargin');
  const color = isDragging ? MARKER_ACTIVE_COLOR : isHovered ? MARKER_HOVER_COLOR : MARKER_COLOR;

  const markerStyle: CSSProperties = {
    position: 'absolute',
    top: formatPx(position - 5),
    right: 0,
    width: RULER_WIDTH,
    height: 10,
    cursor: editable ? 'ns-resize' : 'default',
    zIndex: isDragging ? 10 : 1,
  };

  // Triangle pointing left (for top) or right (for bottom)
  const triangleStyle: CSSProperties = {
    position: 'absolute',
    top: 0,
    right: 2,
    width: 0,
    height: 0,
    borderTop: '5px solid transparent',
    borderBottom: '5px solid transparent',
    borderRight: `8px solid ${color}`,
    transition: 'border-right-color 0.1s',
  };

  return (
    <div
      className={`docx-ruler-marker docx-ruler-marker-${type}`}
      style={markerStyle}
      onMouseEnter={onMouseEnter}
      onMouseLeave={onMouseLeave}
      onFocus={onFocus}
      onBlur={onBlur}
      onMouseDown={onMouseDown}
      role="slider"
      aria-label={pageNumber ? t('ruler.markerValue', { name, value: t('a11y.pageLabel', { number: pageNumber }) }) : name}
      aria-valuetext={valueText}
      aria-orientation="vertical"
      tabIndex={editable && tabStop ? 0 : -1}
    >
      <div style={triangleStyle} />
    </div>
  );
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

function generateVerticalTicks(
  pageHeightTwips: number,
  zoom: number,
  unit: 'inch' | 'cm'
): VerticalTickData[] {
  const ticks: VerticalTickData[] = [];

  if (unit === 'inch') {
    const eighthInchTwips = TWIPS_PER_INCH / 8;
    const totalEighths = Math.ceil(pageHeightTwips / eighthInchTwips);

    for (let i = 0; i <= totalEighths; i++) {
      const twipsPos = i * eighthInchTwips;
      if (twipsPos > pageHeightTwips) break;

      const pxPos = twipsToPixels(twipsPos) * zoom;

      if (i % 8 === 0) {
        const inches = i / 8;
        ticks.push({
          position: pxPos,
          width: 10,
          label: inches > 0 ? String(inches) : undefined,
        });
      } else if (i % 4 === 0) {
        ticks.push({ position: pxPos, width: 6 });
      } else if (i % 2 === 0) {
        ticks.push({ position: pxPos, width: 4 });
      } else {
        ticks.push({ position: pxPos, width: 2 });
      }
    }
  } else {
    const mmTwips = TWIPS_PER_CM / 10;
    const totalMm = Math.ceil(pageHeightTwips / mmTwips);

    for (let i = 0; i <= totalMm; i++) {
      const twipsPos = i * mmTwips;
      if (twipsPos > pageHeightTwips) break;

      const pxPos = twipsToPixels(twipsPos) * zoom;

      if (i % 10 === 0) {
        const cm = i / 10;
        ticks.push({
          position: pxPos,
          width: 10,
          label: cm > 0 ? String(cm) : undefined,
        });
      } else if (i % 5 === 0) {
        ticks.push({ position: pxPos, width: 6 });
      } else {
        ticks.push({ position: pxPos, width: 3 });
      }
    }
  }

  return ticks;
}

export default VerticalRuler;
