/**
 * Option B floating selection pill anchored above Folio's painted text selection.
 *
 * Mounted OUTSIDE Folio's `wrapper` ref (as a sibling inside `folio-view`) and marked with
 * `data-tw-task-ui="true"` so Folio's capture choke point never intercepts clicks on it.
 * All buttons preventDefault on mousedown so text selection & ⌘C copy are never disturbed.
 */
import { Copy, ListTodo } from 'lucide-react';
import { t } from '../i18n';

export interface SelectionPillPosition {
  left: number;
  top: number;
  placement: 'above' | 'below';
}

interface SelectionTaskOverlayProps {
  position: SelectionPillPosition | null;
  onAssignTask: () => void;
  onCopyReference: () => void;
}

const PILL_ESTIMATED_WIDTH = 188;
const PILL_HEIGHT = 32;
const PILL_MARGIN = 8;

/** Computes pill coordinates relative to `containerRect` from Folio's viewport selection rect, flipping below if near top. */
export function computeSelectionPillPosition(
  selectionRect: { left: number; right: number; top: number; bottom: number; width: number; height: number },
  containerRect: { left: number; top: number; width: number; height: number },
): SelectionPillPosition | null {
  if (selectionRect.width <= 0 && selectionRect.height <= 0) return null;
  if (containerRect.width <= 0 || containerRect.height <= 0) return null;

  const relTop = selectionRect.top - containerRect.top;
  const relBottom = selectionRect.bottom - containerRect.top;
  const relCenterX = (selectionRect.left + selectionRect.right) / 2 - containerRect.left;

  // Don't float the pill when the selection is scrolled completely out of the visible viewport container.
  if (relBottom < 0 || relTop > containerRect.height) return null;

  const placement: 'above' | 'below' = relTop < 48 ? 'below' : 'above';
  const rawTop = placement === 'above' ? relTop - PILL_HEIGHT - PILL_MARGIN : relBottom + PILL_MARGIN;
  const top = Math.max(6, Math.min(containerRect.height - PILL_HEIGHT - 6, rawTop));

  const half = PILL_ESTIMATED_WIDTH / 2;
  const minLeft = Math.min(8, containerRect.width / 2);
  const maxLeft = Math.max(minLeft, containerRect.width - PILL_ESTIMATED_WIDTH - 8);
  const left = Math.max(minLeft, Math.min(maxLeft, relCenterX - half));

  return { left: Math.round(left), top: Math.round(top), placement };
}

export function SelectionTaskOverlay({
  position,
  onAssignTask,
  onCopyReference,
}: SelectionTaskOverlayProps) {
  if (!position) return null;

  return (
    <div
      data-testid="selection-task-pill"
      data-tw-task-ui="true"
      data-placement={position.placement}
      role="toolbar"
      aria-label={t('Akcje dla zaznaczonego fragmentu')}
      style={{ left: `${position.left}px`, top: `${position.top}px` }}
      className="absolute z-[46] inline-flex items-center gap-0.5 rounded-full bg-card/95 backdrop-blur-md border border-edge shadow-dialog px-1 py-0.5 text-meta select-none"
      onMouseDown={(e) => {
        // Keep ProseMirror selection intact so ⌘C never breaks when clicking or hovering.
        e.preventDefault();
      }}
    >
      <button
        type="button"
        data-testid="selection-pill-assign"
        data-tw-task-ui="true"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onAssignTask}
        title={t('Zleć Asystentowi zadanie dla zaznaczonego fragmentu (⌘⇧.)')}
        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-meta font-medium text-heading hover:bg-selected transition-colors whitespace-nowrap"
      >
        <ListTodo className="w-3.5 h-3.5 shrink-0" style={{ color: 'var(--tw-task)' }} aria-hidden="true" />
        <span>{t('Zleć Asystentowi')}</span>
      </button>

      <span className="w-px h-3.5 bg-rule shrink-0" aria-hidden="true" />

      <button
        type="button"
        data-testid="selection-pill-copy"
        data-tw-task-ui="true"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onCopyReference}
        aria-label={t('Kopiuj odnośnik dla Asystenta')}
        title={t('Kopiuj odnośnik dla Asystenta')}
        className="inline-flex items-center justify-center p-1 rounded-full text-muted hover:text-heading hover:bg-selected transition-colors"
      >
        <Copy className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
      </button>
    </div>
  );
}
