import assert from 'node:assert/strict';
import path from 'node:path';
import { afterEach, test } from 'node:test';
import { EN } from './en';
import { EN_HUB } from './en-hub';
import { countText, detectLang, fill, getLang, setLang, t, tm } from './index';
import { sourceTexts } from './source-texts';

const found = sourceTexts(path.resolve(import.meta.dirname, '..'));
const placeholders = (text: string) => [...new Set(Array.from(text.matchAll(/\{(\d+)/g), (match) => match[1]))].sort();

afterEach(() => setLang('pl'));

test('every window text has an English version, and en.ts has no leftovers', () => {
  assert.ok(found.keys.size > 700, `only ${found.keys.size} texts found`);
  assert.deepEqual([...found.keys].filter(([key]) => !(key in EN)).map(([key, file]) => `${file}: ${key}`), []);
  assert.deepEqual(Object.keys(EN).filter((key) => !found.keys.has(key)), []);
});

test('no Polish window text is written outside t(), msg() or countText()', () => {
  // Not shown as text, or shown in Polish on purpose.
  const allowed = new Set([
    ' Potwierdź usunięcie.', // recognised at the end of a Hub message
    'Przyjmij zmianę', 'Odrzuć zmianę', // aria-labels of folio's own buttons, hidden with CSS
    'Przełącz interfejs na polski', 'język language english angielski polski polish', 'Język / Language',
    '/sciezka/do/akt-sprawy',
  ]);
  const left = found.plain.filter(({ text, file }) =>
    /[ąćęłńóśżźĄĆĘŁŃÓŚŻŹ]/.test(text) && !allowed.has(text) && !/style-names-pl|review-flow\.ts/.test(file));
  assert.deepEqual(left, []);
});

test('English texts keep every inserted value', () => {
  for (const [polish, english] of Object.entries({ ...EN, ...EN_HUB })) {
    assert.deepEqual(placeholders(english), placeholders(polish), polish);
    assert.notEqual(english.trim(), '', polish);
  }
});

test('the first start follows the browser language; a saved choice wins', () => {
  assert.equal(detectLang(null, ['pl-PL', 'en-US']), 'pl');
  assert.equal(detectLang(null, ['en-GB', 'pl']), 'en');
  assert.equal(detectLang(null, ['de-DE']), 'en');
  assert.equal(detectLang(null, []), 'pl');
  assert.equal(detectLang('en', ['pl-PL']), 'en');
  assert.equal(detectLang('pl', ['en-US']), 'pl');
  assert.equal(detectLang('xx', ['en-US']), 'en');
});

test('Polish is the default (Hub, MCP, unit tests) and returns texts unchanged', () => {
  assert.equal(getLang(), 'pl');
  assert.equal(t('Zamknij'), 'Zamknij');
  assert.equal(tm('Nie znaleziono pliku.'), 'Nie znaleziono pliku.');
  assert.equal(countText(3, 'zmiana', 'zmiany', 'zmian'), '3 zmiany');
});

test('plural forms', () => {
  assert.equal(fill('{0} {0|change|changes}', [1]), '1 change');
  assert.equal(fill('{0} {0|change|changes}', [0]), '0 changes');
  assert.equal(fill('{0#} {0|change|changes}', ['3 zmiany']), '3 changes');
  setLang('en');
  assert.equal(countText(1, 'zmiana', 'zmiany', 'zmian'), '1 change');
  assert.equal(countText(22, 'zmiana', 'zmiany', 'zmian'), '22 changes');
});

test('Hub messages are translated when displayed; names and document text in them are not', () => {
  setLang('en');
  assert.equal(tm('akapit 8'), 'paragraph 8');
  assert.equal(tm('tabela 2, wiersz 1, kolumna 3'), 'table 2, row 1, column 3');
  assert.equal(tm('Niezdefiniowany termin: „akapit”'), 'Undefined term: “akapit”');
  assert.equal(tm('Nie zapisano pliku „treść.docx”: dysk lub folder sprawy jest tylko do odczytu. Dokument w pamięci i plik na dysku nie zostały zmienione. Zmień uprawnienia folderu sprawy (albo skopiuj sprawę w inne miejsce) i spróbuj ponownie.'),
    'The file “treść.docx” was not saved: the disk or matter folder is read-only. The document in memory and the file on disk did not change. Change the folder permissions (or copy the matter to another place) and try again.');
  assert.equal(tm('Nie znaleziono pliku. Nie znaleziono dokumentu.'), 'The file was not found. The document was not found.');
  assert.equal(tm('Nieznany komunikat spoza listy.'), 'Nieznany komunikat spoza listy.');
  assert.equal(tm('Wykryto autora „Jan Kowalski” — prawdopodobny wariant nazwiska „r.pr. Jan Kowalski” (różnica w tytule, wielkości liter, znakach diakrytycznych lub odstępach) (2 otwarte zmiany śledzone i 1 komentarz).'),
    'Found the author “Jan Kowalski” — probably a variant of the name “r.pr. Jan Kowalski” (different title, letter case, diacritics or spacing) (2 open tracked changes and 1 comment).');
  assert.equal(tm(null), null);
});
