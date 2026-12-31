/**
 * Selection Overlay Component
 *
 * Renders the selection overlay for the paged editor, including:
 * - Caret cursor (blinking vertical line for collapsed selection)
 * - Selection highlights (blue rectangles for range selection)
 *
 * The overlay is positioned absolutely over the pages container and
 * renders selection rectangles in container-relative coordinates.
 */

import React, { useEffect, useState, useRef } from 'react';
import type { SelectionRect, CaretPosition } from '@betteroffice/docx/layout';
import { caretBar, type CaretBox } from './caretBar';

// =============================================================================
// TYPES
// =============================================================================

export interface SelectionOverlayProps {
  /** Selection rectangles for range selection. */
  selectionRects: SelectionRect[];
  /** Caret position for collapsed selection. */
  caretPosition: CaretPosition | null;
  /** Whether the editor is focused. */
  isFocused: boolean;
  /** Read-only: draw a range selection but never the caret. */
  readOnly?: boolean;
  /** Gap between pages (for coordinate adjustment). */
  pageGap?: number;
  /** Custom caret color. */
  caretColor?: string;
  /** Contrasting outline for a caret over a fill of unknown colour. */
  caretHalo?: string;
  /** Custom selection background color. */
  selectionColor?: string;
  /** Caret width in pixels. */
  caretWidth?: number;
  /** Blink interval in milliseconds (0 to disable). */
  blinkInterval?: number;
}

// =============================================================================
// CONSTANTS
// =============================================================================

// var so dark mode (.oox-root.dark sets --doc-caret light) shows a visible
// caret — the overlay sits outside the inverted page, so #000 would vanish.
const DEFAULT_CARET_COLOR = 'var(--doc-caret, #000)';
const DEFAULT_SELECTION_COLOR = 'rgba(66, 133, 244, 0.3)'; // Google Docs style blue
export const DEFAULT_CARET_WIDTH = 2;
export const DEFAULT_BLINK_INTERVAL = 530; // Standard cursor blink rate

// =============================================================================
// STYLES
// =============================================================================

const overlayStyles: React.CSSProperties = {
  position: 'absolute',
  top: 0,
  left: 0,
  right: 0,
  bottom: 0,
  pointerEvents: 'none',
  zIndex: 10,
  overflow: 'hidden',
};

const caretStyles = (
  caret: CaretBox,
  color: string,
  width: number,
  visible: boolean
): React.CSSProperties => ({
  position: 'absolute',
  left: caret.x,
  top: caret.y,
  ...caretBar(caret, width),
  backgroundColor: color,
  opacity: visible ? 1 : 0,
  transition: 'opacity 0.05s ease-out',
  pointerEvents: 'none',
});

const selectionRectStyles = (rect: SelectionRect, color: string): React.CSSProperties => ({
  position: 'absolute',
  left: rect.x,
  top: rect.y,
  width: rect.width,
  height: rect.height,
  backgroundColor: color,
  pointerEvents: 'none',
});

// =============================================================================
// COMPONENT
// =============================================================================

/**
 * Caret component with blinking animation.
 */
const Caret: React.FC<{
  position: CaretPosition;
  color: string;
  halo?: string;
  width: number;
  blinkInterval: number;
  isFocused: boolean;
}> = ({ position, color, halo, width, blinkInterval, isFocused }) => {
  const [visible, setVisible] = useState(isFocused);
  const blinkTimerRef = useRef<number | null>(null);

  useEffect(() => {
    // Clear any existing timer
    if (blinkTimerRef.current) {
      window.clearInterval(blinkTimerRef.current);
      blinkTimerRef.current = null;
    }

    // Only blink when focused and interval is set
    if (isFocused && blinkInterval > 0) {
      setVisible(true);
      blinkTimerRef.current = window.setInterval(() => {
        setVisible((v) => !v);
      }, blinkInterval);
    } else {
      // Hide caret when not focused
      setVisible(false);
    }

    return () => {
      if (blinkTimerRef.current) {
        window.clearInterval(blinkTimerRef.current);
      }
    };
  }, [isFocused, blinkInterval]);

  // Reset blink cycle when position changes (show immediately after typing/navigation)
  useEffect(() => {
    if (!isFocused) return;

    setVisible(true);

    // Restart blink timer from this moment
    if (blinkTimerRef.current) {
      window.clearInterval(blinkTimerRef.current);
    }
    if (blinkInterval > 0) {
      blinkTimerRef.current = window.setInterval(() => {
        setVisible((v) => !v);
      }, blinkInterval);
    }

    return () => {
      if (blinkTimerRef.current) {
        window.clearInterval(blinkTimerRef.current);
      }
    };
  }, [position.x, position.y, isFocused, blinkInterval]);

  const style = caretStyles(position, color, width, visible);
  return <div style={halo ? { ...style, boxShadow: `0 0 0 1px ${halo}` } : style} data-testid="caret" />;
};

/**
 * Selection rectangle component.
 */
const SelectionRectangle: React.FC<{
  rect: SelectionRect;
  color: string;
  index: number;
}> = ({ rect, color, index }) => {
  return (
    <div
      style={selectionRectStyles(rect, color)}
      data-testid={`selection-rect-${index}`}
      data-page-index={rect.pageIndex}
    />
  );
};

/**
 * Selection overlay component.
 *
 * Renders selection highlights and caret cursor over the paginated document.
 * Should be positioned as a child of the pages container with relative positioning.
 */
export const SelectionOverlay: React.FC<SelectionOverlayProps> = ({
  selectionRects,
  caretPosition,
  isFocused,
  readOnly = false,
  caretColor = DEFAULT_CARET_COLOR,
  caretHalo,
  selectionColor = DEFAULT_SELECTION_COLOR,
  caretWidth = DEFAULT_CARET_WIDTH,
  blinkInterval = DEFAULT_BLINK_INTERVAL,
}) => {
  // Determine if we have a range selection or collapsed selection
  const hasRangeSelection = selectionRects.length > 0;
  // read-only documents select without a caret
  if (readOnly && !hasRangeSelection) return null;
  const hasCollapsedSelection = !readOnly && caretPosition !== null && !hasRangeSelection;

  return (
    <div style={overlayStyles} data-testid="selection-overlay">
      {/* Render selection rectangles for range selection */}
      {hasRangeSelection &&
        selectionRects.map((rect, index) => (
          <SelectionRectangle
            key={`sel-${rect.pageIndex}-${rect.x}-${rect.y}-${index}`}
            rect={rect}
            color={selectionColor}
            index={index}
          />
        ))}

      {/* Render caret for collapsed selection */}
      {hasCollapsedSelection && caretPosition && (
        <Caret
          position={caretPosition}
          color={caretColor}
          halo={caretHalo}
          width={caretWidth}
          blinkInterval={blinkInterval}
          isFocused={isFocused}
        />
      )}
    </div>
  );
};

export default SelectionOverlay;
