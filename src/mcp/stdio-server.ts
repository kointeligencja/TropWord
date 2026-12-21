#!/usr/bin/env tsx
/**
 * TropWord (LexDocx) MCP Stdio Server (Layer 1 — Apache-2.0)
 *
 * Multi-session architecture (PRD §3):
 * - Connects to a running local Hub (127.0.0.1:<port>) authenticating via the 0600 discovery file
 *   in the per-user state directory; works from any working directory. With --workspace it starts
 *   the hub itself when none runs. Arguments: --workspace, --port, --author, --no-open, --print-url.
 * - Allows multiple AI client threads (e.g. 2 T3 Code threads + Claude Desktop + Codex)
 *   to share the exact same pinned browser editor tab without EADDRINUSE conflicts.
 * - Uses MCP TypeScript SDK 2.x `serveStdio` so one server factory serves both 2026-07-28 clients
 *   (stateless per-request envelope, `server/discover`) and 2025-era clients (`initialize`).
 */
import { McpServer } from '@modelcontextprotocol/server';
import { serveStdio } from '@modelcontextprotocol/server/stdio';
import { z } from 'zod';
import fs from 'node:fs';
import { verificationFlagDescription } from '../core/legal-audit';
import { runClaudeStopHook } from '../hub/claude-stop-hook';
import {
  createHubToolCaller,
  formatMcpToolResult,
  MCP_TOOL_ANNOTATIONS,
} from './hub-call';
import {
  bindT3ThreadOnHub,
  parseMcpArgs,
  requestLaunchUrl,
  resolveHub,
  unbindT3ThreadOnHub,
  waitForDispatchedTasks,
  type McpOptions,
} from './hub-connection';

import { withDesktopWindow } from './desktop-window';
import { inProcessHubLauncher } from './hub-launcher';

type HubToolCaller = (tool: string, args: Record<string, unknown>) => Promise<unknown>;

const verificationSchema = z.object({
  citation: z.object({
    kind: z.enum(['ruling', 'act', 'eu', 'interpretation']),
    text: z.string(),
    normalized: z.record(z.string(), z.string()).optional(),
  }),
  checks: z.array(
    z.union([
      z.object({
        check: z.literal('register'),
        registry: z.enum(['SAOS', 'ELI', 'SN', 'CBOSA', 'EUR-Lex', 'EUREKA', 'TK']),
        status: z.enum(['found', 'not_found', 'mismatch', 'not_checkable', 'not_checked', 'not-found']),
        reason: z.string().optional(),
        url: z.string().optional(),
        checked_at: z.string().optional(),
      }),
      z.object({
        check: z.literal('quotation'),
        status: z.enum(['checked_found', 'not_found', 'not_checked', 'checked-found', 'not-found']),
        source_url: z.string().optional(),
        source_sha256: z.string().optional(),
      }),
      z.object({
        check: z.literal('in_force'),
        status: z.enum(['in_force', 'repealed', 'unknown']),
        as_of: z.string().optional(),
      }),
    ])
  ),
  words: z.string(),
  verifier: z.object({ name: z.string(), version: z.string() }).optional(),
}).describe(verificationFlagDescription);

const instructionIdsSchema = z
  .array(z.string())
  .optional()
  .describe('Opcjonalnie: identyfikatory zadań dla Asystenta (lawyerInstructions[].id z inspect_document), na które odpowiada ta propozycja.');

const batchEditArgsSchema = z.object({
  anchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId (pid_<8 znaków hex>) z inspect_document; akceptuje też kotwicę pozycyjną (p_001, tbl_0.r_1.c_2.p_0).'),
  oldText: z.string(),
  newText: z.string(),
  occurrence: z.number().int().min(1).optional(),
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  reason: z.string(),
  legalBasis: z.array(z.string()).optional(),
  author: z.unknown().optional(),
  verifications: z.array(verificationSchema).optional(),
  instructionIds: instructionIdsSchema,
});

const batchInsertArgsSchema = z.object({
  afterAnchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId (pid_<8 znaków hex>) z inspect_document; akceptuje też kotwicę pozycyjną (p_001, tbl_0).'),
  afterText: z.string().optional().describe('Opcjonalnie (zalecane przy kotwicach pozycyjnych): fragment tekstu akapitu afterAnchorId.'),
  text: z.string(),
  style: z.enum(['Normal', 'Heading1', 'Heading2', 'ListParagraph']).optional(),
  reason: z.string(),
  legalBasis: z.array(z.string()).optional(),
  author: z.unknown().optional(),
  verifications: z.array(verificationSchema).optional(),
  instructionIds: instructionIdsSchema,
});

const batchCommentArgsSchema = z.object({
  anchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId (pid_<8 znaków hex>) z inspect_document; akceptuje też kotwicę pozycyjną (p_001, tbl_0.r_1.c_2.p_0).'),
  quote: z.string(),
  body: z.string(),
  replyToCommentId: z.string().optional(),
  category: z.enum(['risk', 'question', 'drafting']).optional(),
  legalBasis: z.array(z.string()).optional(),
  author: z.unknown().optional(),
  verifications: z.array(verificationSchema).optional(),
  instructionIds: instructionIdsSchema,
});

const batchStepSchema = z.discriminatedUnion('tool', [
  z.object({
    stepId: z.string().describe('Unikalny identyfikator kroku w partii (np. "s1").'),
    tool: z.literal('propose_edit'),
    args: batchEditArgsSchema,
  }),
  z.object({
    stepId: z.string().describe('Unikalny identyfikator kroku w partii (np. "s2").'),
    tool: z.literal('propose_insert_paragraph'),
    args: batchInsertArgsSchema,
  }),
  z.object({
    stepId: z.string().describe('Unikalny identyfikator kroku w partii (np. "s3").'),
    tool: z.literal('propose_comment'),
    args: batchCommentArgsSchema,
  }),
]);

// One permissive output schema for every tool: an object root (so 2025-era clients get structuredContent unwrapped)
// with no required fields and no enums. The SDK validates every non-error result against the outputSchema and turns
// a mismatch into an error, even after the hub has applied the change; the hub is a separate, long-running process
// that may be newer or older than this server, so any field or value it adds must never make a result fail here
// (D19b review). Field-level documentation stays in the tool descriptions.
const permissiveOutputSchema = z.looseObject({});

function createMcpServer(callHubTool: HubToolCaller): McpServer {
  const server = new McpServer(
    {
      name: 'lex-docx-mcp',
      version: '1.0.0',
    },
    {
      capabilities: {
        tools: { listChanged: false },
      },
      cacheHints: {
        'server/discover': { ttlMs: 300_000, cacheScope: 'private' },
        'tools/list': { ttlMs: 300_000, cacheScope: 'private' },
      },
    }
  );

  server.registerTool(
    'open_document',
    {
      description:
        'Otwiera dokument .docx z katalogu roboczego w przeglądarkowym edytorze Track Changes (oryginał pozostaje 100% read-only).',
      inputSchema: z.object({
        filePath: z.string().describe('Ścieżka względna lub bezwzględna wewnątrz sandboxa --workspace'),
        mode: z.enum(['review', 'draft']).optional().describe('Tryb pracy: review (Track Changes) lub draft'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.open_document,
    },
    async (args) => formatMcpToolResult(await callHubTool('open_document', args))
  );

  server.registerTool(
    'inspect_document',
    {
      description:
        'Zwraca ustrukturyzowany snapshot dokumentu z kotwicami pozycyjnymi akapitów (anchorId: p_001, tbl_0.r_1.c_2.p_0) oraz stałymi identyfikatorami akapitów (stableId: pid_<8 znaków hex>, np. pid_1A000001). Gdy prawnik ma zaznaczony fragment w oknie lub zlecił prywatne zadania w kolejce „Zadania dla Asystenta”, zwraca też pola lawyerSelection oraz lawyerInstructions. Preferuj stableId w narzędziach propose_* — nie przesuwa się przy wstawianiu ani usuwaniu akapitów; kotwice pozycyjne p_NNN nadal działają, ale przesuwają się przy każdej zmianie liczby akapitów.',
      inputSchema: z.object({
        docId: z.string().optional().describe('ID dokumentu zwrócone przez open_document'),
        sectionFilter: z.string().optional().describe('Opcjonalny filtr sekcji, frazy, kotwicy lub stableId'),
        includeTables: z.boolean().optional().describe('Czy uwzględnić komórki tabel (domyślnie true)'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.inspect_document,
    },
    async (args) => formatMcpToolResult(await callHubTool('inspect_document', args))
  );

  server.registerTool(
    'propose_edit',
    {
      description:
        'Proponuje zmianę zakotwiczoną w trybie Track Changes autora Asystent (newText="" oznacza usunięcie; zakaz podziału akapitu znakiem nowej linii). Preferuj stały identyfikator stableId (pid_<8 znaków hex>) z inspect_document zamiast kotwicy pozycyjnej p_NNN — p_NNN nadal działa, ale przesuwa się przy wstawianiu lub usuwaniu akapitów; po przeładowaniu lub przywróceniu oryginału przez prawnika podawaj ze stałym identyfikatorem expectedDocRevision z inspect_document. Nie wstawiaj emoji; przy recenzji cudzej umowy zachowuj styl oryginału.',
      inputSchema: z.object({
        docId: z.string(),
        anchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId z inspect_document (format pid_<8 znaków hex>, np. pid_1A000001; po przeładowaniu lub przywróceniu oryginału podawaj z expectedDocRevision). Akceptuje też kotwicę pozycyjną (p_001, tbl_0.r_1.c_2.p_0), ale kotwice pozycyjne przesuwają się przy zmianach układu akapitów.'),
        oldText: z.string(),
        newText: z.string(),
        occurrence: z.number().int().min(1).optional(),
        prefix: z.string().optional(),
        suffix: z.string().optional(),
        reason: z.string(),
        legalBasis: z.array(z.string()).optional(),
        author: z.unknown().optional(),
        verifications: z.array(verificationSchema).optional(),
        instructionIds: instructionIdsSchema,
        expectedDocRevision: z.number().int().optional().describe('Opcjonalnie: docRevision z inspect_document; przy innej wersji dokumentu propozycja jest odrzucana'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.propose_edit,
    },
    async (args) => formatMcpToolResult(await callHubTool('propose_edit', args))
  );

  server.registerTool(
    'propose_insert_paragraph',
    {
      description:
        'Wstawia nowy akapit / klauzulę po wskazanej kotwicy afterAnchorId w trybie Track Changes autora Asystent i zwraca kotwicę (anchorId) oraz stały identyfikator (stableId) nowego akapitu. Style szablonu TropWord Legal Design: Heading1 = tytuł dokumentu (z dolną linią), Heading2 = tytuł paragrafu „§ X. Nazwa” (z dolną linią), ListParagraph = ustępy/punkty numerowane, Normal = treść zwykła. Nie wstawiaj emoji. Preferuj stały identyfikator stableId (pid_<8 znaków hex>) z inspect_document — nie przesuwa się przy kolejnych wstawieniach (po przeładowaniu lub przywróceniu oryginału przez prawnika podawaj ze stałym identyfikatorem expectedDocRevision z inspect_document); kotwice pozycyjne p_NNN (i tbl_N) nadal działają, ale p_NNN przesuwają się po każdym wstawionym akapicie (przy użyciu p_NNN podawaj afterText albo wywołuj inspect_document przed każdym kolejnym).',
      inputSchema: z.object({
        docId: z.string(),
        afterAnchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId z inspect_document (format pid_<8 znaków hex>, np. pid_1A000001; po przeładowaniu lub przywróceniu oryginału podawaj z expectedDocRevision). Akceptuje też kotwicę pozycyjną akapitu głównego lub tabeli (p_001, tbl_0), ale kotwice p_NNN przesuwają się po wstawieniu lub usunięciu akapitu.'),
        afterText: z.string().optional().describe('Opcjonalnie (zalecane): fragment tekstu akapitu afterAnchorId; gdy akapit go nie zawiera (kotwica się przesunęła), wstawienie jest odrzucane'),
        text: z.string(),
        style: z.enum(['Normal', 'Heading1', 'Heading2', 'ListParagraph']).optional(),
        reason: z.string(),
        legalBasis: z.array(z.string()).optional(),
        author: z.unknown().optional(),
        verifications: z.array(verificationSchema).optional(),
        instructionIds: instructionIdsSchema,
        expectedDocRevision: z.number().int().optional().describe('Opcjonalnie: docRevision z inspect_document; przy innej wersji dokumentu propozycja jest odrzucana'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.propose_insert_paragraph,
    },
    async (args) => formatMcpToolResult(await callHubTool('propose_insert_paragraph', args))
  );

  server.registerTool(
    'propose_comment',
    {
      description:
        'Dodaje komentarz zakotwiczony na cytacie lub odpowiedź w istniejącym wątku (replyToCommentId) bez modyfikacji treści dokumentu. Preferuj stały identyfikator stableId (pid_<8 znaków hex>) z inspect_document zamiast kotwicy pozycyjnej p_NNN — p_NNN nadal działa, ale przesuwa się przy wstawianiu lub usuwaniu akapitów; po przeładowaniu lub przywróceniu oryginału przez prawnika podawaj ze stałym identyfikatorem expectedDocRevision z inspect_document.',
      inputSchema: z.object({
        docId: z.string(),
        anchorId: z.string().describe('Preferowane: stały identyfikator akapitu stableId z inspect_document (format pid_<8 znaków hex>, np. pid_1A000001; po przeładowaniu lub przywróceniu oryginału podawaj z expectedDocRevision). Akceptuje też kotwicę pozycyjną (p_001, tbl_0.r_1.c_2.p_0), ale kotwice pozycyjne przesuwają się przy zmianach układu akapitów.'),
        quote: z.string(),
        body: z.string(),
        replyToCommentId: z.string().optional(),
        category: z.enum(['risk', 'question', 'drafting']).optional(),
        legalBasis: z.array(z.string()).optional(),
        author: z.unknown().optional(),
        verifications: z.array(verificationSchema).optional(),
        instructionIds: instructionIdsSchema,
        expectedDocRevision: z.number().int().optional().describe('Opcjonalnie: docRevision z inspect_document; przy innej wersji dokumentu propozycja jest odrzucana'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.propose_comment,
    },
    async (args) => formatMcpToolResult(await callHubTool('propose_comment', args))
  );

  server.registerTool(
    'propose_batch',
    {
      description:
        'Proponuje atomową partię do 50 niezależnych zmian (propose_edit, propose_insert_paragraph, propose_comment) w jednym wywołaniu i jednym zapisie kopii roboczej (wszystko albo nic; docRevision +1). Preferuj propose_batch przy 3 lub więcej niezależnych zmianach zamiast wielokrotnego wywoływania pojedynczych narzędzi. Używaj stałych identyfikatorów akapitów stableId (pid_<8 znaków hex>) z inspect_document (po przeładowaniu lub przywróceniu oryginału podawaj z expectedDocRevision). W jednej partii dozwolona jest najwyżej jedna operacja na akapit lub wątek komentarza; krok nie może odwoływać się do akapitu dodanego w tej samej partii (wyślij go w osobnym wywołaniu, używając zwróconego stableId). Nie wstawiaj emoji; przy recenzji cudzej umowy zachowuj styl oryginału.',
      inputSchema: z.object({
        docId: z.string(),
        expectedDocRevision: z.number().int().optional().describe('Opcjonalnie: docRevision z inspect_document; przy innej wersji dokumentu cała partia jest odrzucana'),
        steps: z.array(batchStepSchema).describe('Lista od 1 do 50 niezależnych kroków propozycji (propose_edit, propose_insert_paragraph, propose_comment) z unikalnymi stepId.'),
        author: z.unknown().optional(),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.propose_batch,
    },
    async (args) => formatMcpToolResult(await callHubTool('propose_batch', args))
  );

  server.registerTool(
    'run_legal_audit',
    {
      description: `Uruchamia deterministyczny lokalny audyt prawniczy (definicje Wielką Literą, odesłania §, cytowania prawne). ${verificationFlagDescription} Obejmuje również kontrole przed wysłaniem (pre_send: puste pola szablonu, pary mylące, polska typografia, hiperłącza i adresy URL).`,
      inputSchema: z.object({
        docId: z.string(),
        checks: z.array(z.enum(['definitions', 'cross_refs', 'citations', 'pre_send'])).optional(),
        includeOrphanSpaces: z
          .boolean()
          .optional()
          .describe('Opcjonalnie: włącza zgrupowaną kontrolę brakujących twardych spacji po jednoliterowych wyrazach (a, i, o, u, w, z); domyślnie false.'),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.run_legal_audit,
    },
    async (args) => formatMcpToolResult(await callHubTool('run_legal_audit', args))
  );

  server.registerTool(
    'apply_typography',
    {
      description:
        'Stosuje polskie reguły typograficzne (twarde spacje, „…”, półpauzy). Zablokowane dla całego dokumentu w trybie Track Changes.',
      inputSchema: z.object({
        docId: z.string(),
        scope: z.enum(['new_changes_only', 'full_clean_no_track_changes']),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.apply_typography,
    },
    async (args) => formatMcpToolResult(await callHubTool('apply_typography', args))
  );

  server.registerTool(
    'save_working_copy',
    {
      description:
        'Wymusza natychmiastowy zapis kopii roboczej .asystent.docx i metadanych .asystent.session.json bez nadpisywania oryginału.',
      inputSchema: z.object({
        docId: z.string(),
      }),
      outputSchema: permissiveOutputSchema,
      annotations: MCP_TOOL_ANNOTATIONS.save_working_copy,
    },
    async (args) => formatMcpToolResult(await callHubTool('save_working_copy', args))
  );

  return server;
}

/**
 * `--print-url` only prints the one-time URL. It never opens a browser: the browser would exchange the
 * single-use token at once, leaving the printed URL dead (and would open an unwanted tab). `--no-open`
 * is still accepted and is a no-op here.
 */
async function printUrl(options: McpOptions) {
  const hub = await resolveHub(options);
  const url = await requestLaunchUrl(hub);
  console.log(url);
}

/**
 * `--wait-for-tasks` attaches a zero-CPU long-poll listener to the local Hub and exits with the JSON payload
 * of the next batch sent via "Wyślij do Asystenta" (so background-task-aware agents wake up automatically).
 */
async function waitForTasks(options: McpOptions) {
  const hub = await resolveHub({ ...options, noOpen: true });
  const ac = new AbortController();
  const stop = () => ac.abort();
  process.once('SIGINT', stop);
  process.once('SIGTERM', stop);
  console.error(`[tropword] Nasłuchuję na „Zadania dla Asystenta” (Hub 127.0.0.1:${hub.port})…`);
  try {
    const event = await waitForDispatchedTasks(hub, {
      docId: options.docId,
      afterSeq: options.afterSeq,
      signal: ac.signal,
    });
    if (event) {
      console.log(JSON.stringify(event, null, 2));
    }
  } finally {
    process.off('SIGINT', stop);
    process.off('SIGTERM', stop);
  }
}

/** One-shot bind (`--bind-t3`): registers the current T3 Code thread on the Hub and exits immediately (chat stays idle). */
async function bindT3Thread(options: McpOptions) {
  const threadId = (options.t3ThreadId || process.env.T3CODE_THREAD_ID || '').trim();
  if (!threadId) {
    throw new Error(
      'Brak identyfikatora wątku T3 Code (nie znaleziono zmiennej T3CODE_THREAD_ID ani argumentu --t3-thread).',
    );
  }
  const cliPath = (options.t3CliPath || process.env.T3CODE_CLI_PATH || '').trim() || undefined;
  const baseDir = (process.env.T3CODE_HOME || '').trim() || undefined;
  const hub = await resolveHub({ ...options, noOpen: true });
  const bound = await bindT3ThreadOnHub(hub, { threadId, cliPath, baseDir });
  console.log(JSON.stringify({ ok: true, port: hub.port, ...bound }, null, 2));
}

/** One-shot unbind (`--unbind-t3`): removes the bound T3 Code thread target from the Hub and exits immediately. */
async function unbindT3Thread(options: McpOptions) {
  const hub = await resolveHub({ ...options, noOpen: true });
  const out = await unbindT3ThreadOnHub(hub);
  console.log(JSON.stringify({ ok: true, port: hub.port, ...out }, null, 2));
}

/**
 * Idle-safe Claude Code Stop hook (`--claude-stop-hook`): exits `2` with a compact privacy-safe pointer on
 * `stderr` when a task batch is dispatched, and `0` silently on timeout, signal, duplicate singleton or when
 * the Hub is unavailable. Uses synchronous fd 2 writes so the pointer is never truncated at process exit.
 */
async function claudeStopHook(options: McpOptions) {
  const outcome = await runClaudeStopHook({
    port: options.port,
    timeoutSec: options.timeoutSec,
  });
  if (outcome.stderr) {
    try {
      fs.writeSync(2, outcome.stderr.endsWith('\n') ? outcome.stderr : `${outcome.stderr}\n`);
    } catch {
      // Nothing more can be done if stderr is closed.
    }
  }
  process.exit(outcome.exitCode);
}

async function main() {
  const options = parseMcpArgs(process.argv.slice(2));
  let autoBoundT3 = false;
  const resolveHubWithAutoT3 = async () => {
    const hub = await resolveHub(options);
    if (!autoBoundT3 && process.env.T3CODE_THREAD_ID?.trim()) {
      autoBoundT3 = true;
      void bindT3ThreadOnHub(hub, {
        threadId: process.env.T3CODE_THREAD_ID.trim(),
        cliPath: process.env.T3CODE_CLI_PATH?.trim() || undefined,
        baseDir: process.env.T3CODE_HOME?.trim() || undefined,
      }).catch(() => {
        // Best-effort auto-bind: never block MCP tool calls if T3 CLI is unavailable.
      });
    }
    return hub;
  };
  const callHub = createHubToolCaller({ resolveHub: resolveHubWithAutoT3 });
  const callHubTool = inProcessHubLauncher() && !options.noOpen
    ? withDesktopWindow(callHub, { resolveHub: resolveHubWithAutoT3 })
    : callHub;
  if (options.claudeStopHook) {
    await claudeStopHook(options);
    return;
  }
  for (const arg of options.unknown) console.error(`[lex-docx-mcp] Pominięto nieznany argument: ${arg}`);
  if (options.printUrl) {
    await printUrl(options);
    return;
  }
  if (options.bindT3) {
    await bindT3Thread(options);
    return;
  }
  if (options.unbindT3) {
    await unbindT3Thread(options);
    return;
  }
  if (options.waitForTasks) {
    await waitForTasks(options);
    return;
  }

  const handle = serveStdio(() => createMcpServer(callHubTool), {
    onerror: (err) => {
      console.error('[lex-docx-mcp] Błąd transportu MCP:', err.message);
    },
  });

  const shutdown = () => {
    void handle.close();
  };
  process.once('SIGINT', shutdown);
  process.once('SIGTERM', shutdown);
}

main().catch((err) => {
  console.error('[lex-docx-mcp] Błąd krytyczny:', err instanceof Error ? err.message : err);
  process.exit(1);
});
