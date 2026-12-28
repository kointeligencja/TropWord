# TropWord

[Polski](README.md) · **English**

A local Word (`.docx`) editor for lawyers who work with an AI assistant. You and the assistant work in the same contract: it suggests tracked changes, you accept or reject each one.

![TropWord: a contract with an Assistant suggestion and your own edit](docs/instrukcja/en-main-window.png)

TropWord is free and open source, and runs on your computer. It has no AI of its own: you connect the assistant you already use (Claude, Codex, T3 Code, Cursor).

## What you can do

- **Ask in chat.** The change appears in the contract as a tracked change.
- **Edit it yourself**, in the same document and at the same time.
- **Select text and say what to change.** The task goes to the assistant.
- **Decide.** Nothing is accepted without you. Changes and comments by the other party are protected.
- **Keep the original.** TropWord works on a copy next to it and never writes to the client’s file.
- **Compare two versions** and see changes that nobody marked.
- **Export** a version with tracked changes, a clean version or a PDF, without traces of the assistant.

## What goes to the AI provider

- **TropWord itself sends nothing.** Files stay on your disk; the program collects no statistics.
- **A connected assistant passes the document text to its provider** (for example Anthropic, OpenAI or Google) while it works on the contract.
- **Without an assistant** nothing leaves your computer. Editing, comparison, audit and export still work.

Before you open a real contract with an assistant, check your plan’s terms: whether the provider trains on your data, how long it keeps it, and whether you need a data processing agreement.

## Claude Desktop without a terminal (macOS)

The `TropWord.mcpb` extension needs no Node, Git or config editing: double-click it, choose your contracts folder and enter your name (the author of your changes). Ask Claude to open a `.docx` from that folder and the editor opens in your default browser.

The file is not published as a download yet. Build it from the repository with `npm ci && npm run build:mcpb`, which writes `out/TropWord.mcpb`. It is for macOS only, and its install settings are in Polish. If you already added `tropword` to `claude_desktop_config.json`, remove that entry first, so TropWord is not connected twice.

## Quick start

You need [Node.js](https://nodejs.org) 24 or newer and [Git](https://git-scm.com). Tested on macOS and Linux; Windows is not tested.

**1. Download and build** (once; needs the internet):

```bash
git clone https://github.com/kointeligencja/TropWord.git
cd TropWord
npm ci
npm run build
```

**2. Start it with a folder that contains your `.docx` files:**

```bash
npm start -- --workspace "/path/to/matters" --port 43123 --author "Emma Clarke"
```

The editor opens in your browser. Keep the terminal window open; closing it closes the program.

**3. Connect your assistant.** In the editor choose **`⋯` → Assistant connection → Setup** and copy the ready snippet for your program. The port and folder must be the same as in step 2.

## Language

- The first start follows your browser: Polish for a Polish browser, English for any other.
- To change it, open **`⋯`** in the top bar and choose **Polski** or **English**. It changes at once; your text, undo history and unsaved edits stay as they are. TropWord remembers the choice.
- The language changes only the interface, never your document or its file names. Output names stay the same in both languages: `X.asystent.docx` (working copy), `X.klient.docx` (for the other party, with tracked changes), `X.final.docx` (clean).

## What is still only for Polish

- **Legal audit.** Checks of definitions, cross-references, citations and party roles know Polish contracts and Polish law. In a document in another language TropWord checks only empty template fields, double spaces, links, emoji and hidden characters, and says so in the Audit tab.
- **Templates** for new documents are in Polish. A blank document works for any language.
- **The assistant’s tools** answer the AI in Polish. This does not affect the language of your chat or of the suggestions.
- **The full manual** is in Polish: [user manual](docs/instrukcja-obslugi.md), [working procedure](docs/procedura-pracy.md).

## Limits

- TropWord does not replace legal judgement. Citations in AI suggestions are marked **“to check”**.
- PDF pages may break differently than in Word. When it matters, export `.docx` and save the PDF in Word.
- Files are tested automatically in LibreOffice, not in Microsoft Word. Open an important file in Word before you send it.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) and [SECURITY.md](SECURITY.md). To add a text to the window, write it in Polish with `t('…')` and add the English version to [src/i18n/en.ts](src/i18n/en.ts); a test fails when one is missing.
