import { getLang, t } from '../i18n';
const FORMAT: Intl.DateTimeFormatOptions = {
  day: '2-digit',
  month: '2-digit',
  year: 'numeric',
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
};
const LOCALE_DATE_TIME = { pl: new Intl.DateTimeFormat('pl-PL', FORMAT), en: new Intl.DateTimeFormat('en-GB', FORMAT) };

export function formatLocalDateTime(iso: string | null): string {
  if (!iso) return t('brak');
  const date = new Date(iso);
  return Number.isNaN(date.getTime()) ? t('data niedostępna') : LOCALE_DATE_TIME[getLang()].format(date);
}
