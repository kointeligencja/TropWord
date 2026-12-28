# Współpraca nad TropWord (Contributing)

Dziękujemy za zainteresowanie rozwojem **TropWord** (dawniej *LexDocx*) — lokalnego, działającego bez internetu edytora plików `.docx` sterowanego przez MCP dla prawników.

> **Licencja:** Projekt jest udostępniany na licencji **Apache-2.0** (zobacz [LICENSE](LICENSE) i [NOTICE](NOTICE)). Wysyłając Pull Request, wyrażasz zgodę na udostępnienie swojego wkładu na tej samej licencji.

---

## 1. Wymagania środowiskowe

- **Node.js 24** i **npm** (CI uruchamia się na `node-version: 24`).
- **Do pełnego zestawu testów (`npm test`):**
  - `xmllint` (pakiet `libxml2-utils` na Linuxie, wbudowane narzędzie systemowe na macOS) — walidacja XML części pakietu OOXML;
  - **LibreOffice** (`soffice` w `PATH`, na macOS `/Applications/LibreOffice.app/Contents/MacOS/soffice` lub ścieżka w `LEX_SOFFICE`) — testy konwersji eksportu do PDF.
- **Do testów przeglądarkowych E2E (`npm run test:e2e`):**
  - Chromium dla Playwright (`npx playwright install chromium` na nowej maszynie; testy E2E nie są częścią `npm test`).

## 2. Konfiguracja i podstawowe polecenia

```bash
npm ci                 # instalacja zależności dokładnie według package-lock.json
npm run lint           # sprawdzenie typów TypeScript (tsc --noEmit)
npm run build          # budowa interfejsu webowego do dist/ + gotowe pakiety serwera (dist/hub.mjs, dist/mcp-stdio.mjs)
npm test               # pełny zestaw testów (silnik folio)
npm test -- --bucket soffice   # tylko pliki testów uruchamiające LibreOffice (lista: scripts/list-tests.mjs)
npm run test:fuzz      # rozszerzone testy losowe integralności cudzej treści
npm run test:e2e       # budowa + testy przeglądarkowe Playwright
```

Uruchomienie pojedynczego pliku testowego:

```bash
npx tsx --test src/core/legal-audit.test.ts
```

Lista plików testowych dla `npm test` i wszystkich zadań CI jest jedna: `scripts/list-tests.mjs`. Nowy katalog z testami dopisz tam (nie w `package.json` ani w `ci.yml`).

Uruchomienie lokalne w trybie deweloperskim (Vite):

```bash
npm run dev -- --workspace "/sciezka/do/katalogu-testowego" --demo
```

### Dodatek do Claude Desktop

`npm run build:mcpb` buduje `out/TropWord.mcpb` (serwer MCP i Hub w jednym procesie, bez osobnego Node). Test `scripts/mcpb.test.ts` buduje paczkę na próbę i uruchamia ją; po zmianach w `src/mcp/`, `server.ts` lub `scripts/build-mcpb.mjs` uruchom go i zainstaluj paczkę w Claude Desktop przed wydaniem.

## 3. Najważniejsze zasady projektu

Bieżący kontrakt opisują [AGENTS.md](AGENTS.md) i [README.md](README.md). [docs/SPECYFIKACJA.md](docs/SPECYFIKACJA.md) to specyfikacja bazowa / historyczna z 2026-12-03 (pierwotne 8 narzędzi MCP, stan przed PDF). Każdy wkład (Pull Request) musi przestrzegać poniższych zasad:

1. **Wyłącznie dane syntetyczne albo publiczne.**
   Nigdy nie umieszczaj prawdziwych umów, danych klientów, imion i nazwisk osób prywatnych, adresów e-mail, numerów telefonów, danych identyfikacyjnych ani ścieżek do własnego katalogu domowego w kodzie, testach, fiksturach, zgłoszeniach (Issues) ani opisach PR.
2. **100% offline i zero telemetrii.**
   Aplikacja nie może wykonywać żadnych połączeń wychodzących do internetu, ładować zasobów z zewnętrznych CDN-ów (w tym fontów) ani wymagać kluczy API. Hub nasłuchuje wyłącznie na interfejsie lokalnym (`loopback`).
3. **Ochrona oryginału i cudzych zmian.**
   - Plik oryginalny `X.docx` jest wyłącznie do odczytu; wszelki zapis odbywa się atomowo do plików pochodnych (`X.asystent.docx`, `X.asystent.session.json`, `X.klient.docx`, `X.final.docx`, `X.final.pdf`, `X.redline.docx`).
   - Zmiany śledzone i komentarze innych autorów (drugiej strony) muszą pozostać nienaruszone, dopóki użytkownik sam nie podejmie co do nich decyzji.
   - Eksport dla klienta podlega skanowi wycieków tożsamości asystenta i metadanych.
4. **Kontrakt 9 narzędzi MCP i nazw plików.**
   Nazwy i semantyka 9 narzędzi MCP (`open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `propose_batch`, `run_legal_audit`, `apply_typography`, `save_working_copy`) oraz konwencja plików pobocznych w folderze sprawy mogą być rozwijane wyłącznie addytywnie i zgodnie ze specyfikacją.
5. **Testy razem ze zmianą (test-first).**
   Każda poprawka błędu i nowa funkcja powinna zawierać test regresyjny, który zawodzi bez poprawki i przechodzi po jej wprowadzeniu. Komunikaty widoczne dla prawnika muszą dokładnie opisywać to, co kod faktycznie sprawdził.
6. **Zależności i atrybucja.**
   Przed dodaniem nowej zależności sprawdź jej licencję (preferowane licencje permisywne: MIT, Apache-2.0, BSD, ISC; unikaj licencji copyleft niezgodnych z licencją projektu) i zaktualizuj [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

## 4. Dodawanie fikstur `.docx`

Każdy nowy plik w `tests/fixtures/` musi być:
- w 100% syntetyczny (wygenerowany skryptem z repozytorium albo zapisany w edytorze z syntetycznego źródła), **albo**
- publicznym plikiem na udokumentowanej wolnej licencji lub publicznym wzorem urzędowym po usunięciu danych osobowych z metadanych (`docProps/core.xml` i pokrewnych).

W odpowiednim pliku `OPIS.md` wpisz źródło, licencję (lub podstawę prawną) oraz sumę kontrolną `sha256`.

## 5. Jak zgłaszać błędy i propozycje zmian

- **Błędy i funkcje:** opisz oczekiwane i faktyczne zachowanie, wersję Node.js, system operacyjny oraz dołącz minimalny, **syntetyczny** plik `.docx` (lub skrypt generujący) odtwarzający problem.
- **Luki bezpieczeństwa:** nie zgłaszaj ich publicznie — postępuj zgodnie z [SECURITY.md](SECURITY.md).

---

## English Summary

**TropWord** (formerly *LexDocx*) is a local, 100% offline `.docx` editor for lawyers combining an MCP (`stdio`) server, a local loopback HTTP/WebSocket Hub, and a browser editor with native Track Changes, comments, deterministic legal checks, and safe client export.

- **Prerequisites:** Node.js 24, npm; for the full `npm test` suite also `xmllint` (`libxml2-utils`) and LibreOffice (`soffice`); for browser E2E (`npm run test:e2e`) Playwright Chromium.
- **Verify locally before opening a PR:**
  ```bash
  npm ci
  npm run lint
  npm run build
  npm test
  ```
- **Non-negotiable rules:**
  1. **Synthetic or public data only** — never commit or paste real contracts, client data, personal details, or local home-directory paths.
  2. **Offline-only** — no outbound network requests, no external CDNs/fonts, no API keys; the Hub binds strictly to loopback.
  3. **Read-only originals & foreign-change guard** — never modify `X.docx` in place, preserve third-party tracked changes/comments, and maintain the export leak scan.
  4. **Additive-only contracts** — preserve the 9 MCP tools (`open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `propose_batch`, `run_legal_audit`, `apply_typography`, `save_working_copy`) and sidecar naming conventions documented in `AGENTS.md` and `README.md`. `docs/SPECYFIKACJA.md` is the baseline/historical specification from 2026-12-03 (original 8-tool, pre-PDF contract).
  5. **Regression tests & notices** — include tests with every fix/feature, document provenance + license + SHA-256 for any new fixture in `OPIS.md`, and update `THIRD-PARTY-NOTICES.md` when adding dependencies.
- **Security issues:** report privately per [SECURITY.md](SECURITY.md).
- **License:** [Apache-2.0](LICENSE) (see [NOTICE](NOTICE) and [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)). Contributions are accepted under the same license.
