import { setLang, useLang, type Lang } from '../i18n';

const LANGUAGES: ReadonlyArray<readonly [Lang, string]> = [['pl', 'Polski'], ['en', 'English']];

/** Interface language. Each name is written in its own language, so it can be found from either one. */
export function LanguageSwitch({ inMenu = false }: { inMenu?: boolean }) {
  const lang = useLang();
  return (
    <div role="group" aria-label="Język / Language" data-testid="language-switch" className="inline-flex p-0.5 rounded-ui bg-surface border border-rule">
      {LANGUAGES.map(([code, name]) => (
        <button
          key={code}
          type="button"
          lang={code}
          role={inMenu ? 'menuitemradio' : undefined}
          aria-checked={inMenu ? lang === code : undefined}
          aria-pressed={inMenu ? undefined : lang === code}
          data-testid={`language-${code}`}
          onClick={() => setLang(code)}
          className={`px-2.5 py-1 rounded-ui text-meta transition-colors ${lang === code ? 'bg-card text-heading font-medium shadow-sm' : 'text-muted hover:text-ink'}`}
        >
          {name}
        </button>
      ))}
    </div>
  );
}
