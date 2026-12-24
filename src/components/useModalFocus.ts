import { useEffect, type RefObject } from 'react';

const FOCUSABLE = [
  'a[href]', 'button:not([disabled])', 'input:not([disabled]):not([type="hidden"])', 'select:not([disabled])',
  'textarea:not([disabled])', '[tabindex]:not([tabindex="-1"])', '[contenteditable="true"]',
].join(',');

/** The elements Tab can reach inside `root`, in document order (visible ones only). */
export function focusableIn(root: HTMLElement): HTMLElement[] {
  return [...root.querySelectorAll<HTMLElement>(FOCUSABLE)].filter((el) => !el.closest('[inert]') && el.getClientRects().length > 0);
}

let handedOff: HTMLElement | null = null;

/**
 * One window opens another (command palette -> "Nowy dokument"): until the second one is there, nothing has the focus, so
 * keys typed meanwhile cannot land in the contract. The second window gives the focus back to `element` when it closes.
 */
export function handOffFocus(element: HTMLElement | null): void {
  handedOff = element;
}

/** Nothing has the focus (the element that had it is gone). */
export const focusIsFree = (): boolean => !document.activeElement || document.activeElement === document.body;

/**
 * QA R4 F2: a modal dialog takes the keyboard focus when it opens (`initial` or its first focusable element), keeps Tab and
 * Shift+Tab inside itself (so typing can never land in the contract behind it), and gives the focus back to the element
 * that had it when it closes.
 */
export function useModalFocus(dialogRef: RefObject<HTMLElement | null>, initialRef?: RefObject<HTMLElement | null>): void {
  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    const previous = focusIsFree() ? handedOff : document.activeElement instanceof HTMLElement ? document.activeElement : null;
    handedOff = null;
    const first = initialRef?.current ?? focusableIn(dialog)[0] ?? dialog;
    if (first === dialog && !dialog.hasAttribute('tabindex')) dialog.setAttribute('tabindex', '-1');
    if (!dialog.contains(document.activeElement)) first.focus({ preventScroll: true });

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== 'Tab') return;
      const items = focusableIn(dialog);
      if (items.length === 0) {
        event.preventDefault();
        dialog.focus();
        return;
      }
      const active = document.activeElement as HTMLElement | null;
      const index = active ? items.indexOf(active) : -1;
      if (event.shiftKey && (index <= 0 || !dialog.contains(active))) {
        event.preventDefault();
        items[items.length - 1].focus();
      } else if (!event.shiftKey && (index === items.length - 1 || !dialog.contains(active))) {
        event.preventDefault();
        items[0].focus();
      }
    };
    // Focus that escapes by a click outside or a script is brought back.
    const onFocusIn = (event: FocusEvent) => {
      if (event.target instanceof Node && !dialog.contains(event.target)) (focusableIn(dialog)[0] ?? dialog).focus({ preventScroll: true });
    };
    document.addEventListener('keydown', onKeyDown, true);
    document.addEventListener('focusin', onFocusIn, true);
    return () => {
      document.removeEventListener('keydown', onKeyDown, true);
      document.removeEventListener('focusin', onFocusIn, true);
      // Whoever took the focus on purpose while the dialog was closing keeps it.
      if (previous?.isConnected && focusIsFree()) previous.focus({ preventScroll: true });
    };
  }, [dialogRef, initialRef]);
}
