import { useModalFocus } from './useModalFocus';
import { useEffect, useMemo, useRef, useState } from 'react';
import { formatLocalDateTime } from './format-local-date';
import { humanAnchorLabel, useAnchorLabeler } from './para-label';
import { Check, Copy, Play, Terminal, X } from 'lucide-react';
import type { SessionLogEntry, SnapshotAnchor, TrackedChangeSummary, WorkMode } from '../core/types';

interface McpConnectModalProps {
  docId: string;
  workspaceDir: string;
  defaultAuthor: string;
  hubPort?: number;
  mcpBinPath?: string;
  anchors?: SnapshotAnchor[];
  trackedChanges?: TrackedChangeSummary[];
  workMode?: WorkMode;
  logs: SessionLogEntry[];
  onClose: () => void;
  onExecuteTool: (tool: string, args: Record<string, unknown>) => Promise<unknown>;
  initialTab?: 'runner' | 'config';
  /** Zadania dla Asystenta (1A): opt-out toggle for live selection sharing over WebSocket (default true). */
  shareSelectionWithAssistant?: boolean;
  onChangeShareSelectionWithAssistant?: (enabled: boolean) => void;
  /** True when a local T3 Code thread is bound for idle-safe `t3 thread send` wakeups. */
  t3ThreadBound?: boolean;
  onUnbindT3Thread?: () => Promise<void>;
}

export interface PresetCall {
  id: string;
  label: string;
  description: string;
  tool: string;
  args: (docId: string) => Record<string, unknown>;
}

function pickQuoteSnippet(text: string): string {
  const trimmed = text.trim();
  if (!trimmed) return '';
  if (trimmed.length <= 36) return trimmed;
  const words = trimmed.split(/\s+/);
  let out = words[0] ?? '';
  for (let i = 1; i < words.length; i += 1) {
    const candidate = `${out} ${words[i]}`;
    if (candidate.length > 36) break;
    out = candidate;
    if (i >= 3) break;
  }
  return out;
}

export function buildPresetCalls(options: {
  anchors?: SnapshotAnchor[];
  trackedChanges?: TrackedChangeSummary[];
  defaultAuthor?: string;
  workMode?: WorkMode;
  formatAnchor?: (anchorId: string) => string;
}): PresetCall[] {
  const anchors = options.anchors ?? [];
  const trackedChanges = options.trackedChanges ?? [];
  const ownAuthor = (options.defaultAuthor ?? '').trim();
  const labelFor = options.formatAnchor ?? ((id: string) => humanAnchorLabel(id));

  const bodyAnchors = anchors.filter((a) => a.kind === 'paragraph' && a.visibleText.trim().length > 0);
  const cleanBodyAnchors = bodyAnchors.filter((a) => !a.hasTrackedChanges);
  const commentTarget = cleanBodyAnchors.find((a) => a.visibleText.trim().length >= 12) ?? cleanBodyAnchors[0] ?? bodyAnchors[0];
  const insertTarget =
    cleanBodyAnchors.filter((a) => a.anchorId !== commentTarget?.anchorId).at(-1)
    ?? bodyAnchors.filter((a) => a.anchorId !== commentTarget?.anchorId).at(-1)
    ?? commentTarget;

  const commentTargetId = commentTarget?.stableId || commentTarget?.anchorId || 'p_001';
  const insertTargetId = insertTarget?.stableId || insertTarget?.anchorId || commentTargetId;
  const commentQuote = commentTarget ? pickQuoteSnippet(commentTarget.visibleText) : '';
  const commentPlace = commentTarget ? labelFor(commentTarget.anchorId) : 'otwartego akapitu';
  const insertPlace = insertTarget ? labelFor(insertTarget.anchorId) : 'otwartego akapitu';

  const batchSteps: Array<Record<string, unknown>> = [];
  if (commentTarget && commentQuote && insertTarget && insertTarget.anchorId !== commentTarget.anchorId) {
    batchSteps.push({
      stepId: 's1',
      tool: 'propose_comment',
      args: {
        anchorId: commentTargetId,
        quote: commentQuote,
        body: 'Testowy komentarz z wywołania propose_batch — do przeglądu w panelu zmian.',
        category: 'question',
      },
    });
    batchSteps.push({
      stepId: 's2',
      tool: 'propose_insert_paragraph',
      args: {
        afterAnchorId: insertTargetId,
        style: 'Normal',
        text: 'Odpowiedzialność Stron z tytułu szkody wyrządzonej umyślnie nie podlega wyłączeniu (art. 473 § 2 k.c.).',
        reason: 'Standardowe zastrzeżenie granic wyłączenia odpowiedzialności.',
        legalBasis: ['art. 473 § 2 k.c.'],
      },
    });
  } else {
    batchSteps.push({
      stepId: 's1',
      tool: 'propose_insert_paragraph',
      args: {
        afterAnchorId: insertTargetId,
        style: 'Normal',
        text: 'Odpowiedzialność Stron z tytułu szkody wyrządzonej umyślnie nie podlega wyłączeniu (art. 473 § 2 k.c.).',
        reason: 'Standardowe zastrzeżenie granic wyłączenia odpowiedzialności.',
        legalBasis: ['art. 473 § 2 k.c.'],
      },
    });
  }

  const batchDesc =
    batchSteps.length === 2
      ? `Wysyła pakiet 2 kroków na bieżącym dokumencie: komentarz (${commentPlace}) i klauzulę po ${insertPlace} z flagą „do sprawdzenia”.`
      : `Wstawia nową klauzulę po ${insertPlace} z podstawą prawną art. 473 § 2 k.c. i flagą „do sprawdzenia”.`;

  const staleAnchor = bodyAnchors[0] ?? anchors[0];
  const staleAnchorId = staleAnchor?.stableId || staleAnchor?.anchorId || 'p_001';
  const stalePlace = staleAnchor ? labelFor(staleAnchor.anchorId) : 'pierwszego akapitu';

  const foreignChange = trackedChanges.find(
    (c) =>
      c.author !== 'Asystent'
      && (ownAuthor ? c.author !== ownAuthor : c.author !== 'Prawnik')
      && Boolean(c.anchorId)
      && Boolean((c.newText || c.oldText || '').trim()),
  );

  const presets: PresetCall[] = [
    {
      id: 'inspect_doc',
      label: 'inspect_document (odczyt struktury)',
      description: 'Zwraca aktualne akapity bieżącego dokumentu wraz ze stałymi identyfikatorami stableId (pid_*).',
      tool: 'inspect_document',
      args: (docId) => ({ docId }),
    },
    {
      id: 'propose_batch_live',
      label: 'propose_batch (pakiet zmian na żywo)',
      description: batchDesc,
      tool: 'propose_batch',
      args: (docId) => ({
        docId,
        steps: batchSteps,
      }),
    },
    {
      id: 'run_audit',
      label: 'run_legal_audit (audyt prawniczy)',
      description: 'Uruchamia deterministyczny lokalny audyt definicji, odesłań §, cytowań i kontroli przed wysłaniem.',
      tool: 'run_legal_audit',
      args: (docId) => ({ docId }),
    },
    {
      id: 'stale_anchor',
      label: 'Test odrzucenia błędnej kotwicy',
      description: `Wysyła nieistniejący cytat oldText do ${stalePlace} — walidator zwraca jawne „nie zastosowano”.`,
      tool: 'propose_edit',
      args: (docId) => ({
        docId,
        anchorId: staleAnchorId,
        oldText: 'nieistniejący fragment testowy',
        newText: 'zastąpiony fragment testowy',
        reason: 'Symulacja nieaktualnej kotwicy po ręcznej edycji prawnika.',
      }),
    },
  ];

  if (foreignChange) {
    const foreignQuote = pickQuoteSnippet(foreignChange.newText || foreignChange.oldText);
    const foreignPlace = labelFor(foreignChange.anchorId);
    presets.push({
      id: 'foreign_track_change_guard',
      label: 'Test blokady edycji cudzej zmiany',
      description: `Próbuje edytować fragment wewnątrz otwartej zmiany autora ${foreignChange.author} (${foreignPlace}) — twarde odrzucenie.`,
      tool: 'propose_edit',
      args: (docId) => ({
        docId,
        anchorId: foreignChange.anchorId,
        oldText: foreignQuote,
        newText: `${foreignQuote} (korekta)`,
        reason: `Test ochrony otwartej zmiany autora ${foreignChange.author}.`,
      }),
    });
  } else if (options.workMode === 'draft') {
    presets.push({
      id: 'save_working_copy',
      label: 'save_working_copy (zapis kopii roboczej)',
      description: 'Zapisuje kopię roboczą (.asystent.docx) i sesję bez naruszania pliku oryginalnego.',
      tool: 'save_working_copy',
      args: (docId) => ({ docId }),
    });
  } else {
    presets.push({
      id: 'typography_guard',
      label: 'Test blokady typografii (Track Changes)',
      description: 'Próbuje uruchomić typografię na całym dokumencie w trybie recenzji — blokada bezpieczeństwa.',
      tool: 'apply_typography',
      args: (docId) => ({
        docId,
        scope: 'full_clean_no_track_changes',
      }),
    });
  }

  return presets;
}

export function buildMcpConfigs(options: {
  workspaceDir: string;
  defaultAuthor: string;
  hubPort?: number;
  mcpBinPath?: string;
}): {
  claudeConfig: string;
  codexConfig: string;
  t3CodeCmd: string;
  claudeCodeHookConfig: string;
  port: string;
  binPath: string;
} {
  const binPath = options.mcpBinPath?.trim() || '<ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs';
  const workspace = options.workspaceDir || '/sciezka/do/akt-sprawy';
  const port = String(options.hubPort && Number.isInteger(options.hubPort) && options.hubPort > 0 ? options.hubPort : 43123);
  const authorPlaceholder = options.defaultAuthor.trim() || 'Twoje imię i nazwisko';

  const claudeConfig = JSON.stringify(
    {
      mcpServers: {
        tropword: {
          command: 'node',
          args: [
            binPath,
            '--workspace',
            workspace,
            '--port',
            port,
            '--no-open',
            '--author',
            authorPlaceholder,
          ],
        },
      },
    },
    null,
    2
  );

  const codexConfig = `[mcp_servers.tropword]
command = "node"
args = [
  "${binPath}",
  "--workspace", "${workspace}",
  "--port", "${port}",
  "--no-open",
  "--author", "${authorPlaceholder}"
]`;

  const t3CodeCmd = `node ${binPath} --workspace "${workspace}" --port ${port} --no-open --author "${authorPlaceholder}"`;

  const claudeCodeHookConfig = JSON.stringify(
    {
      hooks: {
        Stop: [
          {
            hooks: [
              {
                type: 'command',
                command: `node "${binPath}" --claude-stop-hook --port ${port} --timeout 1740`,
                timeout: 1800,
                async: true,
                asyncRewake: true,
              },
            ],
          },
        ],
      },
    },
    null,
    2
  );

  return { claudeConfig, codexConfig, t3CodeCmd, claudeCodeHookConfig, port, binPath };
}

export function McpConnectModal({
  docId,
  workspaceDir,
  defaultAuthor,
  hubPort,
  mcpBinPath,
  anchors,
  trackedChanges,
  workMode,
  logs,
  onClose,
  onExecuteTool,
  initialTab = 'runner',
  shareSelectionWithAssistant = true,
  onChangeShareSelectionWithAssistant,
  t3ThreadBound = false,
  onUnbindT3Thread,
}: McpConnectModalProps) {
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef);
  const anchorLabel = useAnchorLabeler();
  const [tab, setTab] = useState<'runner' | 'config'>(initialTab);
  // R4h B6: the newest entries first; the older ones are one click away, none is dropped.
  const [showAllLogs, setShowAllLogs] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [runningId, setRunningId] = useState<string | null>(null);
  const [lastOutput, setLastOutput] = useState<{ tool: string; result: unknown } | null>(null);
  // Hydrogen QA P1-2: Folio uses slim snapshots (`anchors: []`), so hydrate full anchors once when opening the modal.
  const [fetchedAnchors, setFetchedAnchors] = useState<SnapshotAnchor[] | null>(null);
  const onExecuteRef = useRef(onExecuteTool);
  onExecuteRef.current = onExecuteTool;
  const hasPropAnchors = Boolean(anchors && anchors.length > 0);
  useEffect(() => {
    setFetchedAnchors(null);
    if (hasPropAnchors || !docId) return;
    let alive = true;
    void onExecuteRef.current('inspect_document', { docId })
      .then((res) => {
        if (!alive) return;
        const list = (res as { anchors?: SnapshotAnchor[] } | null)?.anchors;
        if (Array.isArray(list) && list.length > 0) setFetchedAnchors(list);
      })
      .catch(() => undefined);
    return () => { alive = false; };
  }, [docId, hasPropAnchors]);

  const effectiveAnchors = hasPropAnchors ? anchors : (fetchedAnchors ?? anchors);

  const presetCalls = useMemo(
    () =>
      buildPresetCalls({
        anchors: effectiveAnchors,
        trackedChanges,
        defaultAuthor,
        workMode,
        formatAnchor: (id) => humanAnchorLabel(id, anchorLabel),
      }),
    [effectiveAnchors, trackedChanges, defaultAuthor, workMode, anchorLabel],
  );

  const { claudeConfig, codexConfig, t3CodeCmd, claudeCodeHookConfig } = useMemo(
    () => buildMcpConfigs({ workspaceDir, defaultAuthor, hubPort, mcpBinPath }),
    [workspaceDir, defaultAuthor, hubPort, mcpBinPath],
  );

  const copyText = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      setTimeout(() => setCopiedId(null), 1800);
    } catch {
      // Clipboard fallback ignored
    }
  };

  const runPreset = async (preset: PresetCall) => {
    setRunningId(preset.id);
    try {
      const result = await onExecuteTool(preset.tool, preset.args(docId));
      setLastOutput({ tool: preset.tool, result });
    } finally {
      setRunningId(null);
    }
  };

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="mcp-modal-title"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-2xl max-h-[88vh] bg-card border border-rule rounded-[12px] shadow-dialog flex flex-col overflow-hidden">
        <div className="px-6 py-4 border-b border-rule flex items-center justify-between gap-4 shrink-0">
          <div>
            <h2 id="mcp-modal-title" className="text-dialog-title font-medium text-heading">
              Połączenie z asystentem AI (MCP)
            </h2>
            <p className="text-label text-muted mt-0.5">
              Lokalny hub obsługuje wiele sesji przez stdio. Połączenie nie wymaga kluczy API.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zamknij okno połączenia MCP"
            className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        {/* Sub-tabs */}
        <div className="px-6 border-b border-rule flex items-center gap-4 sm:gap-6 shrink-0 bg-surface">
          <button
            type="button"
            onClick={() => setTab('runner')}
            className={`py-2.5 -mb-px text-label font-medium text-left border-b-2 transition-colors ${
              tab === 'runner'
                ? 'border-ink text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            Testowe wywołania MCP (na żywo)
          </button>
          <button
            type="button"
            onClick={() => setTab('config')}
            className={`py-2.5 -mb-px text-label font-medium text-left border-b-2 transition-colors ${
              tab === 'config'
                ? 'border-ink text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            Konfiguracja: Claude Desktop · Claude Code · Codex · T3 Code
          </button>
        </div>

        {onChangeShareSelectionWithAssistant && (
          <div className="px-6 py-2.5 border-b border-rule bg-paper shrink-0 space-y-2">
            <div className="flex items-center justify-between gap-4">
              <label className="flex items-center gap-2 text-label text-ink cursor-pointer select-none">
                <input
                  type="checkbox"
                  data-testid="share-selection-toggle"
                  checked={shareSelectionWithAssistant}
                  onChange={(e) => onChangeShareSelectionWithAssistant(e.target.checked)}
                  className="accent-primary"
                />
                <span className="font-medium">Udostępniaj Asystentowi bieżące zaznaczenie</span>
              </label>
              <span className="text-meta text-muted shrink-0">tylko w RAM, bez zapisu na dysk</span>
            </div>
            {t3ThreadBound && (
              <div
                data-testid="mcp-modal-t3-status"
                className="flex items-center justify-between gap-4 text-meta text-muted"
              >
                <span className="inline-flex items-center gap-1.5 text-heading font-medium">
                  <span className="w-2 h-2 rounded-full shrink-0" style={{ background: 'var(--s-ok)' }} aria-hidden="true" />
                  <span>Połączono z T3 Code — „Wyślij” wybudza rozmowę bez blokowania czatu</span>
                </span>
                {onUnbindT3Thread && (
                  <button
                    type="button"
                    data-testid="mcp-modal-unbind-t3"
                    onClick={() => void onUnbindT3Thread()}
                    className="text-meta text-muted hover:text-danger font-medium transition-colors shrink-0"
                  >
                    Odłącz
                  </button>
                )}
              </div>
            )}
          </div>
        )}

        <div className="flex-1 overflow-y-auto p-6 space-y-5">
          {tab === 'runner' ? (
            <>
              <p className="text-label text-muted leading-relaxed">
                „Wywołaj narzędzie” wysyła żądanie do lokalnego Huba
                (<code className="font-mono">POST /api/mcp/call</code>). Edytor synchronizuje się
                na bieżąco przez WebSocket.
              </p>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                {presetCalls.map((preset) => (
                  <div
                    key={preset.id}
                    className="p-3.5 border border-rule rounded-ui bg-surface flex flex-col justify-between gap-3"
                  >
                    <div>
                      <div className="font-mono text-label font-medium text-ink">
                        {preset.label}
                      </div>
                      <p className="text-label text-muted mt-1 leading-relaxed">
                        {preset.description}
                      </p>
                    </div>
                    <button
                      type="button"
                      disabled={runningId !== null}
                      onClick={() => runPreset(preset)}
                      className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-label font-medium action-primary transition-colors"
                    >
                      <Play className="w-3 h-3" aria-hidden="true" />
                      <span>{runningId === preset.id ? 'Wykonywanie…' : 'Wywołaj narzędzie'}</span>
                    </button>
                  </div>
                ))}
              </div>

              {lastOutput && (
                <div className="space-y-1.5">
                  <div className="flex items-center gap-1.5 text-label font-medium text-ink">
                    <Terminal className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>Odpowiedź narzędzia: {lastOutput.tool}</span>
                  </div>
                  <pre className="p-3.5 bg-canvas text-ink border border-rule rounded-ui text-meta font-mono overflow-x-auto leading-relaxed">
                    {JSON.stringify(lastOutput.result, null, 2)}
                  </pre>
                </div>
              )}

              {logs.length > 0 && (
                <div className="space-y-2 pt-2 border-t border-rule">
                  <h3 className="text-label font-medium text-ink">
                    Ostatnie zdarzenia w historii dokumentu
                  </h3>
                  <div className="divide-y divide-rule border border-rule rounded-ui bg-paper">
                    {(showAllLogs ? logs : logs.slice(0, 6)).map((entry) => (
                      <div key={entry.id} className="px-3 py-2 text-label flex items-start justify-between gap-3">
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5">
                            <span className="font-mono text-meta font-medium text-ink">
                              {entry.tool}
                            </span>
                            <span className="text-control" aria-hidden="true">
                              ·
                            </span>
                            <span
                              className={
                                entry.status === 'applied'
                                  ? 'text-confirm font-medium'
                                  : 'text-danger font-medium'
                              }
                            >
                              {entry.status === 'applied' ? 'zastosowano' : 'odrzucono'}
                            </span>
                          </div>
                          <p className="text-muted mt-0.5">{entry.reason || entry.summary}</p>
                        </div>
                        <span className="font-mono text-meta text-muted shrink-0 tabular-nums">
                          {formatLocalDateTime(entry.timestamp)}
                        </span>
                      </div>
                    ))}
                  </div>
                  {logs.length > 6 && (
                    <button type="button" onClick={() => setShowAllLogs((value) => !value)} className="text-label text-ink font-medium hover:underline">
                      {showAllLogs ? 'Pokaż tylko najnowsze wpisy' : `Pokaż starsze wpisy (liczba wszystkich wpisów: ${logs.length})`}
                    </button>
                  )}
                </div>
              )}
            </>
          ) : (
            <div className="space-y-5 text-label">
              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">
                    Claude Desktop (claude_desktop_config.json)
                  </span>
                  <button
                    type="button"
                    onClick={() => copyText('claude', claudeConfig)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 'claude' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 'claude' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {claudeConfig}
                </pre>
              </div>

              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">Codex (~/.codex/config.toml)</span>
                  <button
                    type="button"
                    onClick={() => copyText('codex', codexConfig)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 'codex' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 'codex' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {codexConfig}
                </pre>
              </div>

              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">
                    T3 Code (wiele wątków na jednym porcie)
                  </span>
                  <button
                    type="button"
                    onClick={() => copyText('t3', t3CodeCmd)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 't3' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 't3' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {t3CodeCmd}
                </pre>
                <p className="text-muted">
                  W katalogu <code className="font-mono">/skills</code> znajdują się gotowe szablony
                  przenośne: <code className="font-mono">review-contract</code>,{' '}
                  <code className="font-mono">nda-check</code> oraz{' '}
                  <code className="font-mono">polish-and-verify</code>.
                </p>
              </div>

              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">
                    Claude Code (CLI) — bezblokadowe wybudzanie (.claude/settings.json)
                  </span>
                  <button
                    type="button"
                    data-testid="copy-claude-code-hook"
                    onClick={() => copyText('claude-hook', claudeCodeHookConfig)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 'claude-hook' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 'claude-hook' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {claudeCodeHookConfig}
                </pre>
                <p className="text-muted leading-relaxed">
                  <span className="font-medium text-ink">T3 Code</span> (dowolny model, w tym Codex i Claude)
                  używa jednorazowego <code className="font-mono">--bind-t3</code> — czat zostaje wolny bez
                  przycisku Stop. <span className="font-medium text-ink">Claude Code (CLI)</span> używa tego
                  hooka <code className="font-mono">Stop</code> w <code className="font-mono">.claude/settings.json</code>{' '}
                  — po każdym zakończonym przebiegu czat pozostaje bezczynny, a „Wyślij do Asystenta” wybudza go
                  automatycznie (status „Połączono z Claude Code”).{' '}
                  <span className="font-medium text-ink">Claude Desktop</span> i{' '}
                  <span className="font-medium text-ink">Codex App</span> korzystają z pełnego MCP oraz przycisku
                  „Kopiuj dla Asystenta”.
                </p>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
