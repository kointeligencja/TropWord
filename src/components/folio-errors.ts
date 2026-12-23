import { t } from '../i18n';
/**
 * QA R4 F5/F3: folio reports some editor events in English. The lawyer gets them in Polish, and a fallback that still
 * saved the content is a calm note, not a red error.
 */
export function polishFolioError(message: string): { message: string; kind: 'info' | 'error' } {
  if (/fidelity fallback/i.test(message)) {
    // Not only a paste: any edit folio could not write by its narrow path (QA R4 round 2).
    return { message: t('Zmianę zapisano w trybie zgodności (edytor przepisał większą część pliku). Treść jest zachowana; sprawdź wygląd zmienionego fragmentu.'), kind: 'info' };
  }
  if (/unsupported canonical story content/i.test(message)) {
    return { message: t('Edytor nie potrafi zapisać tej zmiany (nieobsługiwana treść). Wklej ją jako zwykły tekst albo wpisz ręcznie.'), kind: 'error' };
  }
  return { message, kind: 'error' };
}
