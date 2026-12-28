<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/brand/tropword-logo-light.png">
  <img src="docs/brand/tropword-logo.png" height="36" alt="TropWord">
</picture>

**Polski** · [English](README.en.md)

# Lokalny edytor `.docx` ze śledzeniem zmian i serwerem MCP dla prawników

[![License: Apache-2.0](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](LICENSE)

Lokalne, w 100% offline narzędzie open-source (dawna nazwa robocza: *LexDocx*) łączące serwer **MCP (`stdio`)**, wspólny **lokalny Hub HTTP + WebSocket** (wiele wątków Claude Desktop, Codex, Claude Code i T3 Code bez konfliktu portów) oraz przeglądarkowy edytor `.docx` z natywnym śledzeniem zmian (**Track Changes**), komentarzami, porównywaniem wersji, deterministycznym audytem prawniczym i bezpiecznym eksportem dla klienta.

![Główny ekran edytora TropWord](docs/instrukcja/01-ekran-glowny.png)

## Najważniejsze cechy
- **100% offline, bez kluczy API:** lokalne fonty (`@stll/folio-fonts`, `@fontsource/source-serif-4`) i moduły WebAssembly (`@stll/folio-core`, `@stll/docx-core`, `docxodus`), zero telemetrii, zero wbudowanego czatu AI.
- **Oryginał tylko do odczytu:** plik klienta (`X.docx`) nigdy nie jest nadpisywany; zapisy robocze trafiają atomowo do `X.asystent.docx` + `X.asystent.session.json`.
- **Nowy dokument i TropWord Legal Design v0:** tworzenie czystych plików `.docx` od zera bezpośrednio w oknie (**Nowy dokument** / `⌘K`) z 4 szablonów (*Umowa B2B — Light Legal Design*, *Umowa B2B — Classic-Clean*, *Pismo / Wezwanie*, *Pusty dokument*) i 3 profilami czcionek dobranymi bez ostrzeżeń przy eksporcie PDF (`Calibri 11 pt`, `Cambria 11 pt`, `Times New Roman 12 pt`). Dla istniejących umów TropWord nigdy nie narzuca swojego szablonu — zachowuje styl, sekcje i marginesy otwartego dokumentu.
- **Zadania dla Asystenta (z kartki A4, gotowe pod dyktowanie i z wybudzaniem agenta):** zaznacz fragment na kartce → pływająca pigułka **„Zleć Asystentowi”** (albo PPM / **`⌘⇧.`** / `⌘K`), wpisz lub podyktuj instrukcję (`Enter` = nowa linia, `⌘↵` = dodaj, `⌘⇧↵` = wyślij pojedyncze zadanie). Bieżące zaznaczenie (RAM Huba) i kolejka zadań (`#1`, `#2` na prawym marginesie, zapisane wyłącznie w `X.asystent.session.json`) są odczytywane przez asystenta w `inspect_document` i wiązane z propozycjami przez `instructionIds`, a przycisk **„Wyślij do Asystenta”** (z opcjonalnym **„Wysyłaj od razu”**) w T3 Code uruchamia nową turę w bezczynnym wątku przez lokalne `t3 thread send` (`tropword --bind-t3` — bez przycisku Stop w czacie), w **Claude Code (CLI)** wybudza bezczynną sesję hookiem `Stop` (`tropword --claude-stop-hook` z `"asyncRewake": true`, status **„Połączono z Claude Code”**), a w innych klientach budzi opcjonalny nasłuch `tropword --wait-for-tasks` — **nigdy nie są komentarzami Worda i nigdy nie trafiają do żadnego `.docx` ani `.pdf`**.
- **Szybka recenzja i ochrona zmian drugiej strony:** dwukierunkowa synchronizacja karta ↔ kartka A4 (`J`/`K`/`A`/`R`, `Esc`), grupowanie zmian w obrębie akapitu i zwijanie czysto technicznych zmian, pełne **Przyjmij / Odrzuć** również w nagłówkach, stopkach i przypisach, ochrona cudzych zmian bajt po bajcie oraz pasywny strażnik wykrywający równoległe edycje w MS Word, WordCraft lub LibreOffice.
- **Porównywanie wersji i podgląd `.redline.docx`:** wbudowane porównywanie dwóch wersji umowy z bezpiecznym podglądem tylko do odczytu.
- **Deterministyczny audyt prawniczy (bez AI):** definicje Wielką Literą (z polską odmianą), odesłania (`§`, `Załącznik`), detektor cytowań (`do sprawdzenia`), kontrole przed wysłaniem (placeholdery, znaki emoji, znaki `U+200B`/bidi, role stron, pary pojęć mylących, hiperłącza, ukryty tekst) oraz polska typografia dopasowana do trybu pracy (**Recenzja umowy** vs **Własny projekt**).
- **Bezpieczny eksport dla klienta:** `X.klient.docx` (śledzone zmiany z przemapowaniem `Asystent` → nazwisko prawnika we wszystkich częściach OOXML), `X.final.docx` (wersja czysta z czyszczeniem metadanych `w:rsid` dla tajemnicy zawodowej) oraz lokalny `X.final.pdf` z twardymi strażnikami kompletności tekstu, czcionek i nachodzenia nagłówków/stopek (przy bardzo złożonych układach wielostronicowych wymagających paginacji 1:1 z MS Word for Windows zalecany jest eksport `X.final.docx` i zapis do PDF w Wordzie).

**Dokumentacja dla prawnika:**
- Procedura pracy (nowy dokument + co robić, gdy klient przysyła plik): **[docs/procedura-pracy.md](docs/procedura-pracy.md)**
- Instrukcja obsługi (mapa ekranu, przyciski, filtry, skróty i komunikaty): **[docs/instrukcja-obslugi.md](docs/instrukcja-obslugi.md)**
- Standard szablonów i typografii (**Legal Design v0**): **[docs/legal-design.md](docs/legal-design.md)**

## Jak o tym myśleć (2 foldery, 2 okna)
1. **Folder programu (`TropWord`)** — ściągasz z GitHuba **raz** (np. do `~/Apps/TropWord`) i raz budujesz (`npm ci && npm run build`). Nigdy nie trzymasz w nim spraw ani dokumentów klientów.
2. **Folder Twoich spraw (np. `~/Sprawy/Klient-X`)** — Twój zwykły folder na dysku z plikami `.docx`. TropWord otwiera wskazany katalog (`--workspace`), nigdy nie nadpisuje oryginałów i zapisuje pliki wynikowe obok nich.
3. **Dwa okna obok siebie:** po jednej stronie Twój czat AI (Claude Desktop, Codex, Claude Code, T3 Code) podpięty przez MCP, po drugiej okno **TropWord** w przeglądarce (`127.0.0.1`, 100% lokalnie; układ dwukolumnowy kartka A4 + panel zmian działa już od `768 px` szerokości). Piszesz z AI, na żywo widzisz prawdziwe **Track Changes** i komentarze, klikasz **Przyjmij / Odrzuć**, robisz **Audyt** i eksportujesz gotowy plik dla klienta.

## Claude Desktop bez Terminala (macOS)
Dodatek `TropWord.mcpb` nie wymaga Node ani edycji konfiguracji: instalujesz go dwukrotnym kliknięciem i wskazujesz folder z umowami. Plik nie jest jeszcze publikowany — buduje się go z repozytorium: `npm ci && npm run build:mcpb` → `out/TropWord.mcpb`. Opis: [Instrukcja obsługi](docs/instrukcja-obslugi.md).

## Szybki start (Node.js 24+)
```bash
git clone https://github.com/kointeligencja/TropWord.git
cd TropWord
npm ci
npm run build          # buduje interfejs do dist/ (jednorazowo i po zmianach w kodzie)
npm start -- --workspace "/sciezka/do/spraw" --author "r.pr. Jan Kowalski"
```
Hub nasłuchuje wyłącznie na `127.0.0.1`, wypisuje **jednorazowy adres** `http://127.0.0.1:<port>/#token=…` i otwiera go w przeglądarce (`--no-open` wyłącza otwieranie). Adres działa raz i przez 10 minut; strona wymienia go na ciasteczko sesji (`HttpOnly`), więc przeładowanie karty działa bez niego. Nowy adres wypisze `tropword --print-url` (lub zachowany alias `lex-docx-mcp --print-url`).

Hub serwuje wyłącznie zbudowany interfejs z `dist/`. Pliki spraw, sesje i token nie są dostępne przez HTTP. Token leży w `~/.lex-docx-mcp/hub-<port>.json` (prawa `0600`, katalog `0700`; zmiana: `LEX_HUB_STATE_DIR`) i znika po zamknięciu huba.

Tryb deweloperski (Vite, tylko do pracy nad kodem): `npm run dev -- --workspace "/sciezka/do/spraw"`.

Hub nie dopisuje do katalogu spraw plików przykładowych; zapisuje tylko wgrane dokumenty i pliki pochodne (`.asystent.docx`, `.asystent.session.json`, `.klient.docx`, `.final.docx`, `.final.pdf`, `.redline.docx`). Trzy syntetyczne umowy próbne trafiają do **pustego** katalogu wyłącznie z jawnym `--demo` (albo `LEX_DEMO=1`).

## Serwer MCP (`stdio`)
Serwer działa uruchomiony z **dowolnego katalogu**, sam odnajduje działający hub (`hub-<port>.json`) albo — gdy podano `--workspace` — uruchamia go przy pierwszym wywołaniu narzędzia. Wiele wątków na jednym porcie dzieli jeden hub (bez `EADDRINUSE`).

| Argument | Znaczenie |
|---|---|
| `--workspace <katalog>` | katalog spraw; hub na wskazanym porcie z innym katalogiem jest odrzucany z komunikatem |
| `--port <n>` | port huba (bez tego: dowolny wolny; istniejący hub dobierany po katalogu) |
| `--author <nazwa>` | nazwa prawnika dla nowego huba |
| `--no-open` | nie otwiera przeglądarki |
| `--print-url` | wypisuje świeży jednorazowy adres przeglądarki działającego huba i kończy |
| `--bind-t3` / `--unbind-t3` | jednorazowo podpina (lub odpina) bieżący wątek T3 Code (`T3CODE_THREAD_ID` / `--t3-thread`, `T3CODE_CLI_PATH` / `--t3-cli`) do Huba, aby przycisk **„Wyślij do Asystenta”** uruchamiał nową turę przez `t3 thread send` bez blokowania czatu |
| `--wait-for-tasks` | opcjonalny nasłuch w tle (0 CPU/tokenów podczas czekania) dla klientów bez `t3 thread send`; kończy z JSON-em zadań na `stdout` (opcjonalnie `--doc <docId>`, `--after-seq <n>`) |
| `--claude-stop-hook` | hook `Stop` dla **Claude Code (CLI)** (z `"async": true`, `"asyncRewake": true`): czeka w tle na „Wyślij do Asystenta” i wybudza bezczynną sesję kodem `2` z krótkim wskaźnikiem na `stderr` (bez treści zadań; `--port <n>`, `--timeout <sekundy>`, domyślnie 1740 s = 29 min) |

Polecenie: `node /sciezka/do/TropWord/bin/lex-docx-mcp.mjs …` (po `npm link` w katalogu projektu dostępne są polecenia `tropword …` oraz zgodny wstecznie alias `lex-docx-mcp …`).

Udostępniane narzędzia MCP (9, w stałej kolejności): `open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `propose_batch` (atomowa partia do 50 niezależnych zmian w jednym zapisie), `run_legal_audit`, `apply_typography`, `save_working_copy`. Narzędzia `propose_*` przyjmują stałe identyfikatory akapitów `stableId` (`pid_…`, odporne na dodawanie i usuwanie akapitów wyżej w umowie) oraz kotwice pozycyjne `p_NNN` / `tbl_…`, a opcjonalne `instructionIds` wiąże propozycje z zadaniami z prywatnej kolejki **„Zadania dla Asystenta”** (odczytywanej obok żywego zaznaczenia w `inspect_document`). Serwer korzysta z MCP TypeScript SDK 2.x (`serveStdio`): obsługuje jednocześnie klientów w rewizji **2026-07-28** (`server/discover`, bezstanowa koperta `_meta`) oraz starszych klientów **2025-xx** (`initialize`, np. Claude Desktop, Claude Code, Codex, T3 Code, Cursor); obok niezmienionej odpowiedzi tekstowej JSON udostępnia addytywne `outputSchema` i `structuredContent`.

## Konfiguracja klientów AI

Gotowe fragmenty z rzeczywistym portem działającego Huba, ścieżką do `bin/lex-docx-mcp.mjs` i nazwiskiem autora możesz też skopiować jednym kliknięciem w aplikacji: **`⋯` → Połączenie z asystentem → Konfiguracja**.

### Claude Desktop (`claude_desktop_config.json`)
Na macOS prościej jest zainstalować dodatek `TropWord.mcpb` (patrz wyżej) — wtedy tego wpisu nie dodawaj.

```json
{
  "mcpServers": {
    "tropword": {
      "command": "node",
      "args": ["/sciezka/do/TropWord/bin/lex-docx-mcp.mjs", "--workspace", "/sciezka/do/spraw", "--port", "43123", "--no-open", "--author", "r.pr. Jan Kowalski"]
    }
  }
}
```

### Codex (`~/.codex/config.toml`)
```toml
[mcp_servers.tropword]
command = "node"
args = ["/sciezka/do/TropWord/bin/lex-docx-mcp.mjs", "--workspace", "/sciezka/do/spraw", "--port", "43123", "--no-open", "--author", "r.pr. Jan Kowalski"]
```

### T3 Code (wiele wątków jednocześnie)
Wszystkie wątki podpinają się do jednego huba przez plik tokenu `0600` w `~/.lex-docx-mcp/` bez błędu `EADDRINUSE`:
```bash
node /sciezka/do/TropWord/bin/lex-docx-mcp.mjs --workspace "/sciezka/do/spraw" --port 43123 --no-open --author "r.pr. Jan Kowalski"
```
W **T3 Code** (dowolny model, w tym Codex i Claude) jednorazowe `tropword --bind-t3` podłącza bieżący wątek i wybudza go przez `t3 thread send` bez blokowania czatu.

### Claude Code (CLI) — bezblokadowe wybudzanie (`Stop` + `asyncRewake`)
W **Claude Code (CLI)** dodaj do `.claude/settings.json` hook `Stop` z `"async": true` i `"asyncRewake": true`. Po każdym zakończonym przebiegu hook czeka bezczynnie (0 CPU/tokenów) i budzi sesję dopiero po kliknięciu **„Wyślij do Asystenta”**:
```json
{
  "hooks": {
    "Stop": [
      {
        "hooks": [
          {
            "type": "command",
            "command": "node \"/sciezka/do/TropWord/bin/lex-docx-mcp.mjs\" --claude-stop-hook --port 43123 --timeout 1740",
            "timeout": 1800,
            "async": true,
            "asyncRewake": true
          }
        ]
      }
    ]
  }
}
```
Gotowy fragment z rzeczywistą ścieżką i portem działającego Huba jest też w **`⋯` → Połączenie z asystentem → Konfiguracja** (sekcja **Claude Code (CLI)**). **Claude Desktop** i **Codex App** korzystają z pełnego MCP oraz przycisku **„Kopiuj dla Asystenta”**.

## Silnik i testy
Hub ma jeden silnik i jedno okno: **folio** (`@stll/folio-core`, `@stll/folio-react`). Starszy silnik `ooxml` i starsze okno `sheet` zostały **usunięte** (decyzja właściciela D16 z 2026-12-14); flagi `LEXDOCX_ENGINE` i `LEXDOCX_UI` już nie istnieją.

- `npm run lint` — sprawdzanie typów (`tsc --noEmit`)
- `npm test` — pełny zestaw testów (wymaga `xmllint` i LibreOffice `soffice`)
- `npm run test:fuzz` — testy rozmyte
- `npm run test:e2e` — testy przeglądarkowe (Playwright Chromium)

## Przenośne skille MCP (`/skills`)
- `skills/review-contract/SKILL.md`
- `skills/nda-check/SKILL.md`
- `skills/polish-and-verify/SKILL.md`

## Podziękowania i komponenty open-source
- **`@stll/folio-react` i `@stll/folio-core`** (Apache-2.0) — silnik paginowanego edytora `.docx`, wraz z jego kodem źródłowym wywodzącym się z **[Eigenpal docx-editor](https://github.com/eigenpal/docx-editor)** (MIT). Pełne noty praw autorskich, lista pakietów `@stll/*`, `docxodus` (MIT) oraz czcionek (SIL OFL-1.1) znajdują się w **[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)**.
- **WordCraft** — ciepłe podziękowania jako inspiracja w zakresie ergonomii przeglądania umów i punkt odniesienia dla zgodności na poziomie plików `.docx` (równoległa praca na tym samym dokumencie). TropWord jest niezależnym projektem open-source: nie zawiera żadnego kodu WordCraft ani nie jest z nim powiązany ani przez niego wspierany.
- **WorldCC Contract Design Pattern Library** (Stefania Passera, Helena Haapio) oraz **[commercial-legal-pl](https://github.com/apiotrowski-afk/commercial-legal-pl)** (Apache-2.0) — inspiracja dla otwartego standardu szablonów startowych **[TropWord Legal Design v0](docs/legal-design.md)**. TropWord naturalnie współpracuje przez MCP z zewnętrznymi serwerami weryfikacji prawa i podmiotów (np. `legal-cite-pl`, `krs-verify`).

## Licencja
Projekt **TropWord** jest udostępniany na licencji **[Apache License 2.0](LICENSE)** (zobacz także [NOTICE](NOTICE) oraz [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)). Dokumenty `.docx` tworzone i edytowane przez użytkowników pozostają w pełni ich własnością i nie podlegają licencji oprogramowania.

---

## English Overview

**TropWord** (formerly *LexDocx*) is a 100% offline, open-source `.docx` workbench for lawyers combining a loopback-only **HTTP + WebSocket Hub**, a multi-client **MCP (`stdio`) server** (9 tools), and a paginated browser editor built on `@stll/folio-react` / `@stll/folio-core`. It supports native Word **Track Changes** (including headers, footers, and footnotes), comments, `.redline.docx` comparison, mode-aware deterministic legal checks (**Review** vs **Draft**), **Assistant Tasks** (select text on the A4 canvas → floating pill / `⌘⇧.` / right-click → dictation-friendly private task queue stored strictly in `X.asystent.session.json` and Hub RAM, never written to any `.docx` or `.pdf`), **Legal Design v0** starter `.docx` templates, and safe client export (`X.klient.docx`, `X.final.docx`, `X.final.pdf`).

### Scope & Honest Limitations
- **`.docx` round-trip fidelity (core focus):** Originals (`X.docx`) are strictly read-only. Text edits and Track Changes preserve Word package parts, styles, sections, page sizes, orientations, margins, and counterparty revisions byte-for-byte. On clean/client export (`X.final.docx` / `X.klient.docx`), TropWord intentionally scrubs `w:rsid` editing-session metadata for lawyer confidentiality and remaps `Asystent` changes to the lawyer's name.
- **Word → PDF layout fidelity (known gap / next focus):** Built-in local PDF export (`X.final.pdf`) works well for typical Polish contracts and letters and is protected by hard completeness, font-substitution, and header/footer overlap guards — refusing to write a PDF rather than silently dropping a paragraph. It does **not** guarantee 1:1 MS Word for Windows pagination on complex multi-page documents (charts, text boxes, Windows-only fonts, Arabic RTL). When exact MS Word pagination is required or the completeness guard refuses export, export `X.final.docx` and save to PDF in Word. Evaluating dedicated layout/PDF backends (such as F-Office) is an explicit next step on the roadmap.

### How It Works (Two Folders, Two Windows)
1. **Program folder (`TropWord`)** — cloned and built **once** (`npm ci && npm run build`). Keep no client files here.
2. **Your case folder (e.g., `~/Cases/Client-X`)** — your normal `.docx` folder passed via `--workspace`. Originals stay read-only; working copies and client exports are written alongside them.
3. **Two windows side by side** — your AI assistant (Claude Desktop, Codex, Claude Code, T3 Code) connected via MCP, and **TropWord** open locally in your browser (`127.0.0.1`; side-by-side A4 + change cards layout works from `768 px` width) showing live Track Changes, comments, audit, and export.

### Claude Desktop without a terminal (macOS)
The `TropWord.mcpb` extension needs no Node install and no config editing: double-click it and choose your contracts folder. It is not published yet; build it with `npm ci && npm run build:mcpb` → `out/TropWord.mcpb`. The editor window opens by itself in your default browser.

### Quick Start (Node.js 24+)
```bash
git clone https://github.com/kointeligencja/TropWord.git
cd TropWord
npm ci
npm run build
npm start -- --workspace "/path/to/cases" --author "Lawyer Name"
```
The Hub listens only on `127.0.0.1`, prints a one-time URL `http://127.0.0.1:<port>/#token=…`, and opens it in the browser (`--no-open` disables that). The URL works once and expires after 10 minutes; the page exchanges it for an `HttpOnly` session cookie. A fresh URL is printed by `tropword --print-url` (or the backward-compatible alias `lex-docx-mcp --print-url`). Empty case folders receive the three synthetic sample contracts only with explicit `--demo` (or `LEX_DEMO=1`).

### MCP Server (`stdio`) and CLI Flags
Run the MCP `stdio` server from any directory (multiple clients such as Claude Desktop, Codex, Claude Code, T3 Code, and Cursor share one Hub via `~/.lex-docx-mcp/hub-<port>.json`, mode `0600`; built on MCP TypeScript SDK 2.x `serveStdio`, serving both `2026-07-28` and `2025-xx` clients with deterministic tool order and additive `outputSchema`/`structuredContent`):
```bash
node /path/to/TropWord/bin/lex-docx-mcp.mjs --workspace "/path/to/cases" --port 43123 --no-open --author "Lawyer Name"
```

| Flag | Meaning |
|---|---|
| `--workspace <dir>` | case folder; a Hub on the given port with a different folder is refused |
| `--port <n>` | Hub port (otherwise any free port; an existing Hub is matched by folder) |
| `--author <name>` | lawyer name for a newly started Hub |
| `--no-open` | do not open the browser |
| `--print-url` | print a fresh one-time browser URL for the running Hub and exit |
| `--demo` | seed an **empty** workspace with three synthetic sample contracts (`LEX_DEMO=1`) |
| `--bind-t3` / `--unbind-t3` | one-shot bind (or unbind) of the current T3 Code thread (`T3CODE_THREAD_ID` / `--t3-thread`, `T3CODE_CLI_PATH` / `--t3-cli`) so **Send to Assistant** starts a new turn via local `t3 thread send` without blocking the chat |
| `--wait-for-tasks` | optional background listener (0 CPU / 0 tokens while waiting) for clients without `t3 thread send`; exits with the task JSON on stdout (optional `--doc <docId>`, `--after-seq <n>`) |
| `--claude-stop-hook` | **Claude Code (CLI)** `Stop` hook (`"async": true`, `"asyncRewake": true`): waits in the background for **Send to Assistant** and wakes the idle session with exit code `2` and a compact privacy-safe pointer on `stderr` (no task text; `--port <n>`, `--timeout <sec>`, default 1740 s = 29 min) |

The 9 MCP tools, in stable order: `open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `propose_batch` (atomic batch of up to 50 independent steps in one write), `run_legal_audit`, `apply_typography`, `save_working_copy`. `propose_*` tools accept stable paragraph ids `stableId` (`pid_…`) as well as positional anchors `p_NNN` / `tbl_…`. Optional `instructionIds` binds a proposal to tasks from the private **Assistant Tasks** queue (returned by `inspect_document` together with the live `lawyerSelection`).

### Assistant Tasks and Idle-Safe Wakeup
Select a passage on the A4 canvas, then use the floating **Assign to Assistant** pill, right-click, `⌘⇧.`, or `⌘K`. Tasks stay private in `X.asystent.session.json` and Hub RAM. In **T3 Code**, `tropword --bind-t3` (or `--unbind-t3`) attaches the idle thread; **Send to Assistant** then starts a new turn through local `t3 thread send` with no Stop button and no blocking turn. In **Claude Code (CLI)**, the `.claude/settings.json` `Stop` hook running `tropword --claude-stop-hook` (`"async": true`, `"asyncRewake": true`) waits in the background and wakes the idle session with exit code `2` — the chat stays idle and shows **Connected to Claude Code**. **Claude Desktop** and **Codex App** use the full MCP connection plus **Copy for Assistant**. Other clients can use the optional `--wait-for-tasks` fallback.

### Credits & Open-Source Components
- **`@stll/folio-react` / `@stll/folio-core`** (Apache-2.0) and its upstream origin in **[Eigenpal docx-editor](https://github.com/eigenpal/docx-editor)** (MIT), plus `docxodus` (MIT) and bundled SIL OFL-1.1 fonts — see **[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)** for full notices.
- **WordCraft** — warm shout-out for UX inspiration and `.docx` file-level interoperability testing. TropWord is an independent project, contains no WordCraft code, and implies no affiliation or endorsement.
- **WorldCC Contract Design Pattern Library** and **[commercial-legal-pl](https://github.com/apiotrowski-afk/commercial-legal-pl)** (Apache-2.0) — inspiration for **[TropWord Legal Design v0](docs/legal-design.md)** starter templates.

### License & Documentation
- [LICENSE](LICENSE) & [NOTICE](NOTICE) — Apache License, Version 2.0
- [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) — third-party dependencies, WebAssembly modules, and fonts
- [CONTRIBUTING.md](CONTRIBUTING.md) — development setup, testing, and contribution rules (Polish with English summary)
- [SECURITY.md](SECURITY.md) — local-only threat model and private vulnerability reporting
- [docs/instrukcja-obslugi.md](docs/instrukcja-obslugi.md) — full lawyer user manual (Polish)
- [docs/procedura-pracy.md](docs/procedura-pracy.md) — working procedure for contracts and letters (Polish)
- [docs/legal-design.md](docs/legal-design.md) — TropWord Legal Design v0 templates & typography standard (Polish)
- [docs/SPECYFIKACJA.md](docs/SPECYFIKACJA.md) — baseline/historical technical specification from 2026-12-03 (original 8-tool, pre-PDF contract; Polish). Current contract: this README and [AGENTS.md](AGENTS.md).
