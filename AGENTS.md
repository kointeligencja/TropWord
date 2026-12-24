# AGENTS.md

Instructions for AI agents (Claude Code, Codex, Gemini and others) working in this repository.

## Living user procedure: keep it current

- The lawyer-facing working procedure is **[docs/procedura-pracy.md](docs/procedura-pracy.md)** (Polish). It describes what the program really does today when a client sends a document: clean version, version with tracked changes, silently changed version, PDF export, working with another editor.
- The lawyer-facing user manual ("where is what" guide: launching, screen map, buttons, tabs, filters, shortcuts, files, MCP tools, troubleshooting) is **[docs/instrukcja-obslugi.md](docs/instrukcja-obslugi.md)** (Polish, with screenshots in `docs/instrukcja/`).
- **Any change that alters how the lawyer works or changes user-visible behaviour must update both `docs/procedura-pracy.md` (if workflow changes) and `docs/instrukcja-obslugi.md` in the same commit or branch.** This includes:
  - a new or changed button, tab, filter, shortcut, file, export, refusal or warning;
  - a changed file name or CLI launch flag;
  - a finished item from the "Czego jeszcze nie ma" list.

  Also update the "Ostatnia aktualizacja" line in each updated document.
- Reviewers: a branch that changes user-visible behaviour without updating those documents is not ready to merge.

## Test gate on GitHub Actions

- **[.github/workflows/ci.yml](.github/workflows/ci.yml)** runs on `push` to `main`, `pull_request` to `main`, and manual `workflow_dispatch` (`gh workflow run ci.yml --ref <branch>`), with `concurrency` (`cancel-in-progress: true` per branch). On the public repository `kointeligencja/TropWord`, standard Linux GitHub Actions runners are free and unlimited:
  - `lint-build-fuzz` (`npm run lint`, `npm run build`, `npm run test:fuzz`);
  - `test` (`npm test` files without LibreOffice, with `xmllint`, split into 4 parallel shards);
  - `test-soffice` (the test files that run LibreOffice; the only job installing `libreoffice-writer`);
  - `e2e` (Chromium Playwright suite `tests/e2e/`, split into 2 parallel shards; Playwright Chromium is cached per Playwright version).
- **Test files come from one list:** [scripts/list-tests.mjs](scripts/list-tests.mjs) (run by `scripts/run-tests.mjs`, behind `npm test` and every CI test job). Add new test directories there, never as globs in `package.json` or `ci.yml`. A test file that calls LibreOffice (`convertToPdf`, `SOFFICE`, `spawnSync('soffice', …)`) lands in the `soffice` bucket automatically; `scripts/prebuilt.test.ts` checks that the buckets cover every file exactly once.
- **`npm run build`** also bundles the server (`scripts/build-server.mjs`): `dist/hub.mjs`, `dist/mcp-stdio.mjs` and the two workers. `bin/lex-docx-mcp.mjs`, `npm start` and the MCP hub auto-start use them when they are newer than every source file they were built from, and otherwise run the TypeScript sources through `tsx` as before (`LEX_NO_PREBUILT=1` forces the sources).
- **Mandatory workflow rules for agents:**
  1. **Before running the GitHub gate**, run locally `npm run lint` and **all test files touched or affected by your change** (`npx tsx --test <file>`, `npx playwright test <spec>`).
  2. **Trigger the GitHub Actions gate once**, on a finished, reviewed branch (via a PR to `main` or `gh workflow run ci.yml --ref <branch>`), **never after every incremental fix**.
  3. **Documentation-only commits do not need the GitHub gate.**
  4. **Never change GitHub billing settings, spending limits, budgets, or payment methods.**

## Other rules

- **Every action leaves the cursor where the user needs it next (owner rule, 2026-12-24).** No extra click before typing or dictating. Every dialog uses `useModalFocus` (keys never reach the contract behind it) and starts in its main field; a field that opens takes the focus before the next key press; finishing an action returns the focus. Unfinished text is never dropped silently. Cover each new dialog or field in `tests/e2e/cursor-ready.spec.ts`.
- **The legacy `ooxml` engine and the `sheet` window were removed (owner decision D16, 2026-12-14).** `folio` is the only engine and window; there is no `LEXDOCX_ENGINE`, `LEXDOCX_UI` or `LEXDOCX_ACCEPTANCE_ENGINES`. `src/core/docx-model.ts` is a shared OOXML library (parse, serialise, story/revision helpers) used by `folio`, export, compare and the tests; it is not an engine. Do not reintroduce an engine switch without a separate owner OK.
- Contributor rules: [CONTRIBUTING.md](CONTRIBUTING.md). Security: [SECURITY.md](SECURITY.md).
- Do not change the Trop file contract without an explicit owner decision. That covers:
  - file names `X.docx`, `X.asystent.docx`, `X.asystent.session.json`, `X.klient.docx`, `X.final.docx`;
  - the `verification` field;
  - the 9 MCP tools (original 8 + owner-approved additive D18 `propose_batch`);
  - the action values.

  Changes must be additive only.
- Use synthetic or public test data only. Never commit real contracts or personal data.
