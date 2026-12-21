/**
 * UI & pure helper unit tests for "Zadania dla Asystenta":
 * - buildTaskMarkerCss (right-margin ::after badges, stacked 1·2, secondary bar, hex sanitization, non-body & print exclusions, never ::before)
 * - formatTasksForAssistant & formatSelectionReference
 * - InspectorPanel / ChangesTab renders ZERO task chrome at 0 tasks & composer closed, and renders section when tasks >= 1
 * - isFolioAppShortcut accepts ⌘⇧. (`Period`) and rejects ⌘⇧L
 * - captureBodySelection skips tracked deletion marks & clips prefix/suffix
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { LawyerInstructionView } from '../core/types';
import {
  formatSelectionReference,
  formatTasksForAssistant,
  instructionCharCounter,
  LAWYER_TASK_LIMITS,
  LAWYER_TASK_PASTE_TRUNCATION_NOTICE,
  pasteExceedsInstructionLimit,
} from '../core/lawyer-tasks';
import { buildTaskMarkerCss } from './task-marker-style';
import { isFolioAppShortcut, shouldIgnoreAssignShortcutElement } from './folio-shortcuts';
import { InspectorPanel } from './InspectorPanel';
import { LawyerTasksSection } from './inspector/LawyerTasksSection';
import { pushNotice, resetNoticeStoreForTests } from '../app/notice-store';
import { captureBodySelection, findPassageRangeInParagraph, type CapturePmNode } from './selection-capture';
import { computeSelectionPillPosition } from './SelectionTaskOverlay';
import { buildMcpConfigs } from './McpConnectModal';

function makeTask(seq: number, overrides: Partial<LawyerInstructionView> = {}): LawyerInstructionView {
  return {
    id: `li_0000000${seq}`,
    seq,
    instruction: `Zadanie numer ${seq}`,
    status: 'open',
    stableIds: ['pid_1A2B3C4D'],
    anchorId: 'p_001',
    locationLabel: '§ 2 ust. 1',
    quote: 'termin płatności 14 dni',
    anchorState: 'ok',
    createdAt: '2026-12-17T08:00:00Z',
    updatedAt: '2026-12-17T08:00:00Z',
    ...overrides,
  };
}

test('buildTaskMarkerCss: right-margin ::after badges, stacked 1·2, secondary bar, sanitization, non-body/print hide, never ::before', () => {
  assert.equal(buildTaskMarkerCss([]), '');
  assert.equal(buildTaskMarkerCss([makeTask(1, { status: 'done' })]), '');

  const css = buildTaskMarkerCss([
    makeTask(1, { stableIds: ['pid_1a2b3c4d', 'pid_5e6f7a8b'] }),
    makeTask(2, { stableIds: ['pid_1A2B3C4D'] }),
    makeTask(3, { stableIds: ['pid_INVALID!'] }),
  ]);

  assert.match(css, /\[data-para-id="1A2B3C4D" i\]::after/);
  assert.match(css, /content: "1·2"/);
  assert.match(css, /right: -22px/);
  assert.match(css, /\[data-para-id="5E6F7A8B" i\]::after/);
  assert.match(css, /right: -16px/);
  assert.match(css, /@media print/);
  assert.match(css, /content: none !important/);
  assert.doesNotMatch(css, /INVALID/);
  assert.doesNotMatch(css, /::before/);
});

test('formatTasksForAssistant & formatSelectionReference produce clean Polish Markdown without comment terminology', () => {
  const md = formatTasksForAssistant('Umowa.docx', 3, [makeTask(1), makeTask(2, { stableIds: ['pid_99999999'], quote: '' })]);
  assert.match(md, /## Zadania dla Asystenta — Umowa\.docx \(wersja 3\)/);
  assert.match(md, /### Zadanie #1 — § 2 ust\. 1/);
  assert.match(md, /instructionId: li_00000001/);
  assert.match(md, /stableId: pid_1A2B3C4D/);
  assert.match(md, /> „termin płatności 14 dni”/);
  assert.doesNotMatch(md, /komentarz|wątek|uwaga/i);

  const ref = formatSelectionReference('§ 3', ['pid_1A2B3C4D'], 'kara umowna 10%');
  assert.match(ref, /Fragment dokumentu: § 3 \(stableId: pid_1A2B3C4D\)/);
  assert.match(ref, /> „kara umowna 10%”/);
});

test('InspectorPanel / ChangesTab renders ZERO task UI at 0 tasks & composer closed, and renders section when tasks >= 1', () => {
  const baseProps = {
    trackedChanges: [],
    comments: [],
    audit: null,
    activeTab: 'changes' as const,
    activeChangeId: null,
    isAuditing: false,
    onChangeTab: () => undefined,
    onJumpToAnchor: () => undefined,
    onAcceptChange: () => undefined,
    onRejectChange: () => undefined,
    onAcceptAllAi: () => undefined,
    onRunAudit: () => undefined,
    onResolveComment: () => undefined,
  };

  const noopTaskProps = {
    composerTarget: null,
    hasCurrentSelection: false,
    onCancelComposer: () => undefined,
    onCreateTask: async () => true,
    onUpdateTask: async () => true,
    onRepinTask: async () => true,
    onDeleteTask: async () => undefined,
    onClearDone: async () => undefined,
    onCopyAllForAssistant: () => undefined,
    onJumpToTask: () => undefined,
    onJumpToLinkedChange: () => undefined,
  };

  const htmlZero = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseProps,
      lawyerTasksProps: { ...noopTaskProps, tasks: [] },
    }),
  );
  assert.equal(htmlZero.includes('lawyer-tasks-section'), false, '0 tasks + composer closed renders null');

  const htmlOne = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseProps,
      lawyerTasksProps: { ...noopTaskProps, tasks: [makeTask(1)] },
    }),
  );
  assert.equal(htmlOne.includes('lawyer-tasks-section'), true, '1 task renders LawyerTasksSection');
  assert.equal(htmlOne.includes('Zadania dla Asystenta'), true);
  assert.equal(htmlOne.includes('Kopiuj dla Asystenta (1)'), true);
  assert.equal(htmlOne.includes('#1'), true);
  // Strict zero-confusion check inside the task section markup.
  const sectionSlice = htmlOne.slice(htmlOne.indexOf('lawyer-tasks-section'), htmlOne.indexOf('</section>'));
  assert.doesNotMatch(sectionSlice, /komentarz|wątek|uwaga|polecenia/i);
});

test('task instruction counter and paste-truncation detection respect the limit and stay free of comment terminology', () => {
  const limit = LAWYER_TASK_LIMITS.instruction;
  assert.equal(instructionCharCounter(1600), null);
  assert.equal(instructionCharCounter(1601), `1601/${limit} znaków`);
  assert.equal(instructionCharCounter(limit), `${limit}/${limit} znaków`);

  assert.equal(pasteExceedsInstructionLimit('a'.repeat(limit - 5), limit - 5, limit - 5, '12345'), false);
  assert.equal(pasteExceedsInstructionLimit('a'.repeat(limit - 5), limit - 5, limit - 5, '123456'), true);
  assert.equal(pasteExceedsInstructionLimit('a'.repeat(limit), 0, 100, 'x'.repeat(100)), false);
  assert.equal(pasteExceedsInstructionLimit('a'.repeat(limit), 0, 100, 'x'.repeat(101)), true);
  assert.equal(pasteExceedsInstructionLimit('abc', 99, 120, 'x'.repeat(limit - 3)), false);
  assert.equal(pasteExceedsInstructionLimit('abc', -5, 2, 'x'.repeat(limit)), true);

  assert.equal(LAWYER_TASK_PASTE_TRUNCATION_NOTICE, `Skrócono wklejony tekst do limitu ${limit} znaków.`);
  assert.doesNotMatch(LAWYER_TASK_PASTE_TRUNCATION_NOTICE, /komentarz|wątek|uwaga|polecenia/i);

  // The open composer markup (with the new counter/hint area) keeps the existing copy guard.
  const htmlComposer = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      tasks: [],
      composerTarget: { stableIds: ['pid_1A2B3C4D'], quote: 'termin płatności 14 dni', locationLabel: '§ 2 ust. 1' },
      hasCurrentSelection: true,
      onCancelComposer: () => undefined,
      onCreateTask: async () => true,
      onUpdateTask: async () => true,
      onRepinTask: async () => true,
      onDeleteTask: async () => undefined,
      onClearDone: async () => undefined,
      onCopyAllForAssistant: () => undefined,
      onJumpToTask: () => undefined,
      onJumpToLinkedChange: () => undefined,
    }),
  );
  assert.equal(htmlComposer.includes('data-testid="task-composer-textarea"'), true);
  assert.equal(htmlComposer.includes('data-testid="task-composer-counter"'), true);
  assert.doesNotMatch(htmlComposer, /komentarz|wątek|uwaga|polecenia/i);
});

test('isFolioAppShortcut whitelists ⌘⇧. (`Period`) and never binds ⌘⇧L', () => {
  assert.equal(
    isFolioAppShortcut({ metaKey: true, ctrlKey: false, shiftKey: true, altKey: false, key: '>', code: 'Period' }),
    true,
  );
  assert.equal(
    isFolioAppShortcut({ metaKey: false, ctrlKey: true, shiftKey: true, altKey: false, key: '.', code: 'Period' }),
    true,
  );
  assert.equal(
    isFolioAppShortcut({ metaKey: true, ctrlKey: false, shiftKey: true, altKey: false, key: 'L', code: 'KeyL' }),
    false,
  );
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'INPUT' }, false), true);
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'TEXTAREA' }, false), true);
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'SELECT' }, false), true);
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'DIV', isContentEditable: true }, false), true);
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'DIV', isContentEditable: true }, true), false);
  assert.equal(shouldIgnoreAssignShortcutElement({ tagName: 'BODY', isContentEditable: false }, false), false);
});

test('LawyerTasksSection shows re-pin button on text_changed and jump button on comment-linked tasks', () => {
  const noop = {
    composerTarget: null,
    hasCurrentSelection: true,
    onCancelComposer: () => undefined,
    onCreateTask: async () => true,
    onUpdateTask: async () => true,
    onRepinTask: async () => true,
    onDeleteTask: async () => undefined,
    onClearDone: async () => undefined,
    onCopyAllForAssistant: () => undefined,
    onJumpToTask: () => undefined,
    onJumpToLinkedChange: () => undefined,
    onJumpToLinkedComment: () => undefined,
  };
  const htmlChanged = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [makeTask(1, { anchorState: 'text_changed' })],
    }),
  );
  assert.equal(htmlChanged.includes('data-testid="task-anchor-warning"'), true);
  assert.equal(htmlChanged.includes('data-testid="task-repin-btn"'), true);
  assert.equal(htmlChanged.includes('Przypnij do zaznaczenia'), true);

  // Comment-linked open/visible card shows "Zobacz komentarz" when linkedCommentIds is present.
  const htmlCommentLinked = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [makeTask(2, { linkedCommentIds: ['cmt_1'] })],
    }),
  );
  assert.equal(htmlCommentLinked.includes('data-testid="task-see-comment-btn"'), true);
  assert.equal(htmlCommentLinked.includes('Zobacz komentarz'), true);

  // At 0 tasks + T3 Code bound, compact listener bar renders live with "Połączono z T3 Code" & "Odłącz" without full task section chrome.
  const htmlT3Zero = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [],
      assistantListenerCount: 1,
      t3ThreadBound: true,
      onUnbindT3Thread: async () => undefined,
    }),
  );
  assert.equal(htmlT3Zero.includes('data-testid="lawyer-tasks-t3-bar"'), true);
  assert.equal(htmlT3Zero.includes('Połączono z T3 Code'), true);
  assert.equal(htmlT3Zero.includes('data-t3-bound="true"'), true);
  assert.equal(htmlT3Zero.includes('data-testid="lawyer-tasks-unbind-t3"'), true);
  assert.equal(htmlT3Zero.includes('data-testid="lawyer-tasks-section"'), false);

  // Consecutive pushNotice calls in the same millisecond produce distinct monotonic ids.
  resetNoticeStoreForTests();
  const id1 = pushNotice('Usunięto zadanie #1.');
  const id2 = pushNotice('Usunięto zadanie #2.');
  assert.ok(id2 > id1);
  resetNoticeStoreForTests();
});

test('LawyerTasksSection renders Claude Code hook status combinations, compact 0-task bar, and copy guards', () => {
  const noop = {
    composerTarget: null,
    hasCurrentSelection: false,
    onCancelComposer: () => undefined,
    onCreateTask: async () => true,
    onUpdateTask: async () => true,
    onRepinTask: async () => true,
    onDeleteTask: async () => undefined,
    onClearDone: async () => undefined,
    onCopyAllForAssistant: () => undefined,
    onJumpToTask: () => undefined,
    onJumpToLinkedChange: () => undefined,
    onJumpToLinkedComment: () => undefined,
  };

  const claudeOnly = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [],
      assistantListenerCount: 1,
      claudeHookConnected: true,
    }),
  );
  assert.equal(claudeOnly.includes('data-testid="lawyer-tasks-t3-bar"'), true);
  assert.equal(claudeOnly.includes('lawyer-tasks-listener-status'), true);
  assert.equal(claudeOnly.includes('data-claude-hook="true"'), true);
  assert.equal(claudeOnly.includes('data-t3-bound="false"'), true);
  assert.equal(claudeOnly.includes('data-listening="true"'), true);
  assert.equal(claudeOnly.includes('Połączono z Claude Code'), true);
  assert.equal(claudeOnly.includes('data-testid="lawyer-tasks-section"'), false);
  assert.doesNotMatch(claudeOnly, /komentarz|wątek|uwaga|polecenia/i);

  const both = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [],
      assistantListenerCount: 2,
      t3ThreadBound: true,
      claudeHookConnected: true,
      onUnbindT3Thread: async () => undefined,
    }),
  );
  assert.equal(both.includes('Połączono z T3 Code i Claude Code'), true);
  assert.equal(both.includes('data-t3-bound="true"'), true);
  assert.equal(both.includes('data-claude-hook="true"'), true);
  assert.equal(both.includes('data-testid="lawyer-tasks-unbind-t3"'), true);
  assert.doesNotMatch(both, /komentarz|wątek|uwaga|polecenia/i);

  const withTasks = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [makeTask(1)],
      assistantListenerCount: 1,
      claudeHookConnected: true,
    }),
  );
  assert.equal(withTasks.includes('Połączono z Claude Code'), true);
  assert.equal(withTasks.includes('data-claude-hook="true"'), true);
  const sectionSlice = withTasks.slice(withTasks.indexOf('lawyer-tasks-section'), withTasks.indexOf('</section>'));
  assert.doesNotMatch(sectionSlice, /komentarz|wątek|uwaga|polecenia/i);

  // No listeners, no T3/Claude connection -> still hidden at 0 tasks (no regression).
  const hidden = renderToStaticMarkup(
    createElement(LawyerTasksSection, {
      ...noop,
      tasks: [],
      assistantListenerCount: 0,
      t3ThreadBound: false,
      claudeHookConnected: false,
    }),
  );
  assert.equal(hidden, '');

  // Claude Code CLI Stop-hook settings snippet uses the real bin path, live port, asyncRewake + timeout 1800.
  const cfg = buildMcpConfigs({
    workspaceDir: '/sprawy/2026',
    defaultAuthor: 'r.pr. Jan Kowalski',
    hubPort: 4512,
    mcpBinPath: '/opt/tropword/bin/lex-docx-mcp.mjs',
  });
  assert.ok(cfg.claudeCodeHookConfig.includes('/opt/tropword/bin/lex-docx-mcp.mjs'));
  assert.ok(cfg.claudeCodeHookConfig.includes('--claude-stop-hook'));
  assert.ok(cfg.claudeCodeHookConfig.includes('--port 4512'));
  assert.ok(cfg.claudeCodeHookConfig.includes('"asyncRewake": true'));
  assert.ok(cfg.claudeCodeHookConfig.includes('"async": true'));
  assert.ok(cfg.claudeCodeHookConfig.includes('"timeout": 1800'));
  const parsedHook = JSON.parse(cfg.claudeCodeHookConfig) as {
    hooks: { Stop: Array<{ hooks: Array<{ type: string; command: string; timeout: number; async: boolean; asyncRewake: boolean }> }> };
  };
  const hook = parsedHook.hooks.Stop[0]?.hooks[0];
  assert.equal(hook?.type, 'command');
  assert.equal(hook?.async, true);
  assert.equal(hook?.asyncRewake, true);
  assert.equal(hook?.timeout, 1800);
});

test('captureBodySelection skips tracked deletion marks and findPassageRangeInParagraph maps quote to PM range', () => {
  // Synthetic 1-paragraph PM doc: "Ala " + <del>"stara "</del> + "ma kota"
  const children: Array<{ node: CapturePmNode; relPos: number }> = [
    {
      relPos: 0,
      node: {
        isText: true,
        text: 'Ala ',
        content: { size: 4 },
        nodesBetween: () => undefined,
        descendants: () => undefined,
      },
    },
    {
      relPos: 4,
      node: {
        isText: true,
        text: 'stara ',
        marks: [{ type: { name: 'deletion' } }],
        content: { size: 6 },
        nodesBetween: () => undefined,
        descendants: () => undefined,
      },
    },
    {
      relPos: 10,
      node: {
        isText: true,
        text: 'ma kota',
        content: { size: 7 },
        nodesBetween: () => undefined,
        descendants: () => undefined,
      },
    },
  ];
  const para: CapturePmNode = {
    isTextblock: true,
    attrs: { paraId: '1a2b3c4d' },
    content: { size: 17 },
    nodesBetween: () => undefined,
    descendants: (fn) => {
      for (const c of children) fn(c.node, c.relPos);
    },
  };
  const doc: CapturePmNode = {
    content: { size: 19 },
    nodesBetween: (_from, _to, fn) => {
      fn(para, 0);
    },
    descendants: (fn) => {
      fn(para, 0);
    },
  };

  // Block starts at pos 1; selecting [1, 18] covers entire paragraph, skipping "stara ".
  const sel = captureBodySelection(doc, 1, 18);
  assert.ok(sel);
  assert.equal(sel.kind, 'range');
  assert.deepEqual(sel.stableIds, ['pid_1A2B3C4D']);
  assert.equal(sel.quote, 'Ala ma kota');

  // Passage lookup finds "ma kota" at PM positions [11, 18] (after pos 1 + relPos 10).
  const range = findPassageRangeInParagraph(doc, '1a2b3c4d', 'ma kota');
  assert.deepEqual(range, { from: 11, to: 18 });

  // Pill positioning flips below when near top (< 48px) and clamps inside 830px container.
  const flipped = computeSelectionPillPosition(
    { left: 10, right: 60, top: 20, bottom: 38, width: 50, height: 18 },
    { left: 0, top: 0, width: 500, height: 800 },
  );
  assert.equal(flipped?.placement, 'below');
  assert.ok((flipped?.left ?? -1) >= 8);
});
