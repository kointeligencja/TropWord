import { messages as en } from '@stll/folio-react/messages/en';
import { messages as pl } from '@stll/folio-react/messages/pl';
import type { Lang } from '../i18n';

export const folioMessages = (lang: Lang) => (lang === 'en' ? en : pl);
