# Polityka bezpieczeństwa (Security Policy)

## 1. Model zagrożeń (wyłącznie praca lokalna)

**TropWord** (dawniej *LexDocx*) jest narzędziem przeznaczonym do uruchamiania **wyłącznie lokalnie** na stacji roboczej jednego użytkownika (prawnika), całkowicie **offline**:

- **Zero połączeń wychodzących z aplikacji:** edytor i Hub nie wymagają kluczy API, nie wysyłają telemetrii i nie pobierają zasobów z internetu (czcionki i moduły WebAssembly są wbudowane lokalnie).
- **Katalog roboczy z aktami spraw (`--workspace`) pozostaje lokalny:** Hub nie udostępnia katalogu spraw ani plików stanu przez statyczny serwer HTTP; obsługuje z dysku wyłącznie zbudowany interfejs (`dist/`).

### Co model bezpieczeństwa chroni

1. **Izolacja sieciowa (wyłącznie `loopback`):**
   - Hub domyślnie nasłuchuje na `127.0.0.1` (`--host localhost` jest mapowane na `127.0.0.1`).
   - Dozwolone są wyłącznie adresy pętli zwrotnej: `127.0.0.0/8` oraz `::1`. Próba uruchomienia na adresie nielokalnym (np. `0.0.0.0` lub adresie LAN) jest odrzucana błędem startowym (`server.ts`).
2. **Ochrona przed CSRF, DNS rebinding i podsłuchem między portami lokalnymi:**
   - Każde żądanie HTTP i połączenie WebSocket (`/ws`) przechodzi ścisłą weryfikację nagłówka `Host` (`127.0.0.1:<port>`, `localhost:<port>` lub `[::1]:<port>`).
   - Wywołania `/api/*` z nagłówkiem `Origin` oraz uaktualnienia WebSocket wymagają dokładnego dopasowania `Origin` do `http://<host>:<port>` Huba.
   - Startowe uwierzytelnienie przeglądarki używa **jednorazowego tokenu** w fragmencie URL (`/#token=…`, czas życia domyślnie 10 minut), wymienianego przez `POST /api/auth/exchange` (wyłącznie z gniazda `loopback`) na ciasteczko sesji `lex_docx_session_<port>` z flagami `HttpOnly; SameSite=Strict`.
   - Wszystkie operacje zapisu HTTP (`POST`, `PUT`, `PATCH`, `DELETE`) wymagają jawnego nagłówka `X-LexDocx-Token` (porównywanego w czasie stałym `crypto.timingSafeEqual`). Samo ciasteczko nigdy nie wystarcza do mutacji, co chroni przed atakiem CSRF z innego portu `127.0.0.1`.
   - Połączenie WebSocket `/ws` wymaga aktywnej sesji przeglądarkowej i jest zamykane kodem `4401` po jej wygaśnięciu (domyślny czas życia sesji: 12 godzin).
3. **Ochrona tokenów i plików stanu:**
   - Plik odnajdywania Huba (`hub-<port>.json`) i skróty SHA-256 sesji przeglądarkowych (`browser-sessions-<port>.json`, powiązane z hashem `realpath` katalogu spraw) są zapisywane poza katalogiem spraw, w katalogu stanu użytkownika `~/.lex-docx-mcp/` (zmienna `LEX_HUB_STATE_DIR`) z prawami `0700` dla katalogu, weryfikacją UID właściciela na systemach POSIX oraz prawami `0600` dla plików.
   - Plik `hub-<port>.json` jest usuwany przy zamykaniu Huba.
   - Hub odmawia startu, jeśli katalog interfejsu (`dist/`, a w trybie `--dev` również katalog pakietu/`public/`) nakłada się (po `realpath`) z katalogiem spraw lub katalogiem stanu Huba.
4. **Piaskownica plików i integralność dokumentów:**
   - Dostęp do plików w `--workspace` jest sprawdzany przez `realpath` (`resolveSandboxPath`); ścieżki i dowiązania symboliczne wychodzące poza katalog roboczy są odrzucane.
   - Plik oryginalny `X.docx` jest traktowany wyłącznie do odczytu; zapisy trafiają atomowo do plików pochodnych (`X.asystent.docx`, `X.asystent.session.json`, `X.klient.docx`, `X.final.docx`, `X.final.pdf`, `X.redline.docx`).
   - Przed eksportem dla klienta uruchamiany jest skan wycieków tożsamości asystenta, metadanych oraz tekstu ukrytego (`w:vanish`), a strażnik cudzego XML blokuje nieautoryzowaną modyfikację zmian i komentarzy drugiej strony.

### Dodatek do Claude Desktop (`TropWord.mcpb`)

Zasady są te same, z dwiema różnicami: Hub działa w jednym procesie z serwerem MCP (nie jako osobny proces) i sam otwiera okno edytora w domyślnej przeglądarce, gdy żadne nie jest połączone. Adres z jednorazowym tokenem trafia wprost do systemowego polecenia otwarcia przeglądarki; nie ma go w odpowiedziach narzędzi MCP ani w dziennikach. Liczbę połączonych okien odczytuje `GET /api/windows` (wymaga tokenu Huba).

**Nie wklejaj adresu `#token=…` do przeglądarki, którą steruje asystent AI** (np. wbudowanej w Claude), i nie proś asystenta o uruchomienie `--print-url`: w obu przypadkach model może zobaczyć token.

### Czego model bezpieczeństwa NIE chroni (poza zakresem)

- **Złośliwy proces uruchomiony na tym samym koncie użytkownika systemu operacyjnego** (ma taki sam dostęp do `~/.lex-docx-mcp/` i katalogu spraw `--workspace` jak sam użytkownik).
- **Wystawienie Huba poza `loopback`** przez ręczne przekierowanie portów, tunel SSH lub reverse proxy — nie jest to wspierany tryb pracy (brak TLS i brak wielodostępu).
- **Prywatność po stronie zewnętrznego klienta AI**, którego użytkownik sam podłączył przez MCP `stdio` (treść przekazywana w odpowiedziach narzędzi MCP podlega polityce wybranego klienta AI).
- **Systemy wieloużytkownikowe Windows bez odseparowanych uprawnień profilu użytkownika** — blokady `chmod 0700/0600` i kontrola `getuid()` działają na systemach POSIX (macOS/Linux); na Windows ochrona opiera się na uprawnieniach ACL katalogu domowego użytkownika.

## 2. Zgłaszanie podatności

Prosimy **nie otwierać publicznych zgłoszeń (Issues)** dla niezałatanych luk bezpieczeństwa.

- **Preferowany i jedyny kanał zgłoszeń poufnych:** zakładka **Security → Advisories → Report a vulnerability** w repozytorium GitHub ([GitHub Private Vulnerability Reporting](https://github.com/kointeligencja/TropWord/security/advisories/new)).

### Co zawrzeć w zgłoszeniu

- Opis podatności i jej potencjalnego wpływu (np. obejście sandboxa `--workspace`, wyciek metadanych przy eksporcie, obejście uwierzytelniania Huba).
- Kroki odtworzenia oraz wersję Node.js i systemu operacyjnego.
- Minimalny, **wyłącznie syntetyczny** plik `.docx` lub przykład żądania — **nigdy nie przesyłaj prawdziwych umów ani danych klientów**.

---

## English Summary

**TropWord** (formerly *LexDocx*) uses a **local-only, single-user, offline** threat model:

- **Loopback binding only:** The Hub listens exclusively on loopback (`127.0.0.1` by default, `127.0.0.0/8`, or `::1`) and refuses non-loopback addresses (`server.ts`).
- **Authentication & CSRF protection:** Strict `Host` and `Origin` checks; one-time launch token (`/#token=…`, 10-minute TTL) exchanged on loopback for an `HttpOnly; SameSite=Strict` browser session cookie (`lex_docx_session_<port>`); all HTTP mutations require the explicit `X-LexDocx-Token` header verified with `crypto.timingSafeEqual`; WebSocket `/ws` requires an active session and closes (`4401`) on expiry.
- **Claude Desktop extension (`TropWord.mcpb`):** same rules; the Hub runs inside the MCP process and opens the editor in the default browser by itself. The one-time URL goes only to the system browser opener, never into tool answers or logs. Do not paste a `#token=` URL into a browser an AI assistant controls, or ask an assistant to run `--print-url`: the model can then see the token.
- **Local secret storage:** Hub discovery (`hub-<port>.json`) and hashed browser session records (`browser-sessions-<port>.json`) are stored in `~/.lex-docx-mcp/` (`LEX_HUB_STATE_DIR`) with `0700`/`0600` permissions and UID verification on POSIX, never inside `--workspace` or `dist/`.
- **Workspace isolation & document safety:** All workspace file access is validated via `realpath` (`resolveSandboxPath`); originals (`X.docx`) are read-only; client exports run an automated leak scan for assistant identity, metadata, and hidden text (`w:vanish`).
- **Out of scope:** Compromise of the same OS user account, manually exposing the Hub beyond loopback via proxies/tunnels, and data handling by external MCP AI clients configured by the user.
- **Reporting:** Please report vulnerabilities privately via [GitHub Private Vulnerability Reporting](https://github.com/kointeligencja/TropWord/security/advisories/new) (`Security → Advisories → Report a vulnerability`). Never include real client documents; use minimal synthetic reproducers only.
