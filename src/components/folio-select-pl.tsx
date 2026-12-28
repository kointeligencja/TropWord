/**
 * Folio Select primitives injected through DocxEditor's `components` prop, identical to Folio's built-in ones
 * (same @base-ui/react parts, same `folio-default-select-*` classes; Folio does not export its defaults) except
 * that built-in paragraph style names are shown in Polish. Other pickers (font, size, zoom) render as before.
 */
import { cloneElement, createContext, isValidElement, useContext, type ReactElement, type ReactNode } from 'react';
import { Select } from '@base-ui/react/select';
import type { FolioUIComponents } from '@stll/folio-react';
import { POLISH_STYLE_ITEMS, styleItems, styleLabel } from './style-names-pl';
import { t } from '../i18n';

type FolioSelect = FolioUIComponents['Select'];
const cn = (...parts: Array<string | undefined>): string => parts.filter(Boolean).join(' ');

/** The style picker renders `<span style>{name}</span>`; keep the span (its look) and translate its text. */
function translateChildren(value: string, children: ReactNode): ReactNode {
  const byId = styleLabel(value);
  if (byId) {
    if (isValidElement(children)) return cloneElement(children as ReactElement<{ children?: ReactNode }>, {}, byId);
    return byId;
  }
  if (isValidElement(children)) {
    const inner = (children.props as { children?: ReactNode }).children;
    if (typeof inner === 'string') {
      const byName = styleLabel(inner);
      if (byName) return cloneElement(children as ReactElement<{ children?: ReactNode }>, {}, byName);
    }
  }
  return children;
}

/**
 * QA R4 F8: folio's formatting-bar pickers have no accessible name. The name is guessed from the picker's value (the
 * pickers share one Select): a style id, an alignment, a zoom factor, a font size or else a font name.
 */
export function pickerName(value: unknown, className?: string): string {
  if (className?.includes('folio-style-picker') || (typeof value === 'string' && Object.hasOwn(POLISH_STYLE_ITEMS, value))) return t('Styl akapitu');
  if (typeof value === 'string' && ['left', 'center', 'right', 'both', 'justify', 'start', 'end'].includes(value)) return t('Wyrównanie akapitu');
  const number = typeof value === 'number' ? value : typeof value === 'string' && /^\d+(?:[.,]\d+)?(?:\s*pt)?$/.test(value) ? Number.parseFloat(value.replace(',', '.')) : NaN;
  if (Number.isFinite(number)) return number <= 4 ? t('Powiększenie') : t('Rozmiar czcionki');
  return t('Czcionka');
}
const PickerValue = createContext<unknown>(undefined);

export const FOLIO_SELECT_PL: FolioSelect = {
  Root: ({ items, value, ...props }) => (
    // Style ids only: a selected id then shows its Polish label in the closed picker; font/size/zoom values never match.
    <PickerValue.Provider value={value}>
      <Select.Root
        {...props}
        value={value}
        items={items ?? (typeof value === 'string' && Object.hasOwn(POLISH_STYLE_ITEMS, value) ? styleItems() : undefined)}
      />
    </PickerValue.Provider>
  ),
  Trigger: function Trigger({ className, children, size, ...props }) {
    const value = useContext(PickerValue);
    const named = (props as { 'aria-label'?: string })['aria-label'];
    return (
    <Select.Trigger className={cn('folio-default-select-trigger', className)} data-size={size} aria-label={named ?? pickerName(value, className)} {...props}>
      {children}
      <Select.Icon className="folio-default-select-icon">
        <svg aria-hidden="true" fill="none" height="16" stroke="currentColor" strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" viewBox="0 0 24 24" width="16" xmlns="http://www.w3.org/2000/svg">
          <path d="m7 15 5 5 5-5M7 9l5-5 5 5" />
        </svg>
      </Select.Icon>
    </Select.Trigger>
    );
  },
  Value: ({ className, ...props }) => <Select.Value className={cn('folio-default-select-value', className)} {...props} />,
  Popup: ({ className, children, ...props }) => (
    <Select.Portal>
      <Select.Positioner align="start" alignItemWithTrigger={false} className="folio-default-select-positioner folio-root" side="bottom" sideOffset={4}>
        <Select.Popup className={cn('folio-default-select-popup', className)} {...props}>
          <Select.List>{children}</Select.List>
        </Select.Popup>
      </Select.Positioner>
    </Select.Portal>
  ),
  Item: ({ className, children, value, ...props }) => (
    <Select.Item className={cn('folio-default-select-item', className)} value={value} {...props}>
      <Select.ItemText>{typeof value === 'string' ? translateChildren(value, children) : children}</Select.ItemText>
    </Select.Item>
  ),
};
