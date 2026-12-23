import { createContext, useContext } from 'react';
import {
  humanAnchorLabel as polishAnchorLabel,
  humanLocationLabel as polishLocationLabel,
  makeAnchorLabeler as polishAnchorLabeler,
  type AnchorLabeler,
} from '../core/anchor-label';
import { tm } from '../i18n';

export type { AnchorLabeler };
/** Place of a paragraph in the interface language, looked up at display time (a language switch needs no new labeler). */
export const makeAnchorLabeler = (order?: readonly string[] | null): AnchorLabeler => {
  const polish = polishAnchorLabeler(order);
  return (anchorId) => tm(polish(anchorId));
};

/** "akapit 7" / "paragraph 7": the core's Polish place names in the interface language. */
export const humanAnchorLabel = (...args: Parameters<typeof polishAnchorLabel>): string => tm(polishAnchorLabel(...args));
export const humanLocationLabel = (...args: Parameters<typeof polishLocationLabel>): string => tm(polishLocationLabel(...args));

const fallbackLabeler = makeAnchorLabeler(null);

/** The labeler of the open document (App provides it from the snapshot); without a provider: ids give the number. */
export const AnchorLabelContext = createContext<AnchorLabeler>(fallbackLabeler);
export const useAnchorLabeler = (): AnchorLabeler => useContext(AnchorLabelContext);
