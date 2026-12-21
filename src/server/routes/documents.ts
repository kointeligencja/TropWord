import express from 'express';
import {
  DocumentNotFoundError,
  ExternalChangeError,
  LawyerTaskConflictError,
  LawyerTaskNotFoundError,
  LawyerTaskValidationError,
  ReloadConfirmationRequiredError,
} from '../../hub/hub-service';
import type { WorkMode } from '../../core/types';
import type { ServerRouteContext } from './route-context';

export function registerDocumentRoutes({ app, hub, requireAuth, withStateStamp }: ServerRouteContext): void {
  app.post('/api/documents/open', requireAuth, async (req, res) => {
    try {
      const filePath = String(req.body?.filePath || '');
      const mode: WorkMode = req.body?.mode === 'draft' ? 'draft' : 'review';
      const opened = await hub.openDocument(filePath, mode);
      res.json(withStateStamp({
        docId: opened.docId,
        restoredFromCheckpoint: opened.restoredFromCheckpoint,
        model: opened.model,
        snapshot: opened.snapshot,
        audit: opened.audit,
        logs: hub.getSessionLogs(opened.docId),
        ...(opened.externalChange ? { externalChange: opened.externalChange } : {}),
      }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się otworzyć dokumentu.' });
    }
  });

  // R-WC1 / G2: discards the in-memory session and reloads the document from disk without restarting the hub.
  app.post('/api/reload', requireAuth, async (req, res) => {
    try {
      const docId = typeof req.body?.docId === 'string' ? req.body.docId.trim() : '';
      if (!docId) {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Wskaż otwarty dokument (docId), który ma zostać przeładowany z dysku.' });
        return;
      }
      if (req.body?.confirm !== undefined && typeof req.body.confirm !== 'boolean') {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Pole confirm przeładowania musi być wartością logiczną (true lub false).' });
        return;
      }
      const reloaded = await hub.reloadDocument(docId, { confirm: req.body?.confirm === true });
      res.json(withStateStamp({
        ok: true,
        ...reloaded,
        logs: hub.getSessionLogs(reloaded.docId),
      }));
    } catch (err) {
      if (err instanceof ReloadConfirmationRequiredError) {
        res.status(409).json({
          ok: false,
          code: err.code,
          error: err.message,
          reason: err.message,
          assistantChangesCount: err.assistantChangesCount,
          assistantCommentsCount: err.assistantCommentsCount,
          dirtyParagraphsCount: err.dirtyParagraphsCount,
        });
        return;
      }
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof ExternalChangeError) {
        res.status(409).json({ ok: false, code: err.code, error: err.message, externalChange: err.info });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się przeładować dokumentu z dysku.' });
    }
  });

  app.get('/api/documents/active', requireAuth, async (req, res) => {
    // R3h item 4: the window asks for the document it last showed; if it is open it becomes the active one.
    const wanted = typeof req.query.docId === 'string' ? req.query.docId : '';
    if (wanted) hub.activateDocument(wanted);
    const activeId = hub.getActiveDocId();
    // QA P1-2 (additive): `hubEpoch` also when nothing is open, so a window can tell that the hub restarted and lost
    // the session of the document it shows (instead of looking connected and failing on the next edit).
    if (!activeId) {
      res.json({ active: null, hubEpoch: hub.hubEpoch });
      return;
    }
    const model = hub.getDocument(activeId);
    if (!model) {
      res.json({ active: null, hubEpoch: hub.hubEpoch });
      return;
    }
    // PR4: read the stamp before building the snapshot, so a state emitted meanwhile is never shadowed by this one.
    const stateSeq = hub.currentStateSeq(activeId);
    const snapshot = await hub.getActiveSnapshot(activeId);
    if (!snapshot) {
      res.json({ active: null, hubEpoch: hub.hubEpoch });
      return;
    }
    const audit = hub.getAudit(activeId);
    const externalChange = hub.checkExternalChange(activeId, 'watch');
    res.json({
      active: {
        docId: activeId,
        model,
        snapshot,
        audit,
        logs: hub.getSessionLogs(activeId),
        ...(stateSeq > 0 ? { stateSeq } : {}),
        hubEpoch: hub.hubEpoch,
        ...(externalChange ? { externalChange } : {}),
      },
      hubEpoch: hub.hubEpoch,
    });
  });

  app.post('/api/documents/:docId/mode', requireAuth, async (req, res) => {
    try {
      const mode: WorkMode = req.body?.mode === 'draft' ? 'draft' : 'review';
      const model = await hub.setWorkMode(req.params.docId, mode);
      res.json({ ok: true, mode: model.mode, docRevision: model.docRevision });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd zmiany trybu.' });
    }
  });

  app.post('/api/documents/:docId/manual-proposal/:tool(propose_insert_paragraph|propose_comment)', requireAuth, async (req, res) => {
    try {
      const tool = req.params.tool === 'propose_comment' ? 'propose_comment' : 'propose_insert_paragraph';
      const result = await hub.applyLawyerProposal(tool, { ...req.body, docId: req.params.docId });
      res.json({ tool, result });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd ręcznej edycji.' });
    }
  });

  app.post('/api/documents/:docId/changes/:changeId/:action', requireAuth, async (req, res) => {
    try {
      // QA R4 P0 (additive): `approve` keeps an own-side change tracked for `.klient.docx` (see hub.approveChange).
      const out = req.params.action === 'approve'
        ? await hub.approveChange(req.params.docId, req.params.changeId)
        : await hub.resolveChange(req.params.docId, req.params.changeId, req.params.action === 'reject' ? 'reject' : 'accept');
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd obsługi zmiany.' });
    }
  });

  app.post('/api/documents/:docId/changes/approve-batch', requireAuth, async (req, res) => {
    try {
      const raw = req.body?.changeIds;
      if (!Array.isArray(raw) || raw.some((id) => typeof id !== 'string' || !id.trim())) {
        res.status(400).json({ error: 'Podaj listę identyfikatorów zmian (changeIds).' });
        return;
      }
      const out = await hub.approveChanges(req.params.docId, raw);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd obsługi zmiany.' });
    }
  });

  app.post('/api/documents/:docId/changes/:action(accept-all|reject-all)', requireAuth, async (req, res) => {
    try {
      const onlyAuthor = typeof req.body?.onlyAuthor === 'string' ? req.body.onlyAuthor : undefined;
      const out = req.params.action === 'reject-all'
        ? await hub.rejectAllChanges(req.params.docId, onlyAuthor ?? '')
        : await hub.acceptAllChanges(req.params.docId, onlyAuthor);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd obsługi zmiany.' });
    }
  });

  app.post('/api/documents/:docId/comments/:commentId/resolve', requireAuth, async (req, res) => {
    try {
      const resolved = Boolean(req.body?.resolved);
      const out = await hub.resolveCommentThread(req.params.docId, req.params.commentId, resolved);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd aktualizacji komentarza.' });
    }
  });

  // R4g D9: deletes a whole thread of the assistant (needs `confirm: true`; without it the answer states the numbers).
  app.post('/api/documents/:docId/comments/:commentId/delete-thread', requireAuth, async (req, res) => {
    try {
      const out = await hub.deleteAssistantCommentThread(req.params.docId, req.params.commentId, req.body?.confirm === true);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się usunąć wątku komentarzy.' });
    }
  });

  // R4g B5: the lawyer marks a comment of their own internal (kept out of the exports for the other side).
  app.post('/api/documents/:docId/comments/:commentId/internal', requireAuth, async (req, res) => {
    try {
      const out = await hub.setCommentInternal(req.params.docId, req.params.commentId, req.body?.internal as boolean);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się oznaczyć komentarza.' });
    }
  });

  // R-WC5 (G4, additive): lawyer explicitly confirms (or revokes) an author alias as their own for this document.
  app.post('/api/documents/:docId/author-aliases', requireAuth, async (req, res) => {
    try {
      const alias = typeof req.body?.alias === 'string' ? req.body.alias : '';
      if (!alias.trim()) {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Podaj nazwę aliasu autora (pole alias).' });
        return;
      }
      if (req.body?.treatAsOwn !== undefined && typeof req.body.treatAsOwn !== 'boolean') {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Pole treatAsOwn musi być wartością logiczną (true lub false).' });
        return;
      }
      const treatAsOwn = req.body?.treatAsOwn !== false;
      const out = await hub.setAuthorAlias(req.params.docId, alias, treatAsOwn);
      res.json(withStateStamp({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się zapisać decyzji o aliasie autora.' });
    }
  });

  // Zadania dla Asystenta (1B): private lawyer task queue (persisted only in X.asystent.session.json).
  app.post('/api/documents/:docId/instructions', requireAuth, async (req, res) => {
    try {
      const out = await hub.createLawyerInstruction(req.params.docId, {
        instruction: req.body?.instruction,
        anchor: req.body?.anchor,
      });
      res.status(201).json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof LawyerTaskValidationError) {
        res.status(400).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się dodać zadania dla Asystenta.' });
    }
  });

  app.post('/api/documents/:docId/instructions/clear-done', requireAuth, async (req, res) => {
    try {
      const out = await hub.clearDoneLawyerInstructions(req.params.docId);
      res.json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się usunąć zrobionych zadań.' });
    }
  });

  app.patch('/api/documents/:docId/instructions/:id', requireAuth, async (req, res) => {
    try {
      const out = await hub.updateLawyerInstruction(req.params.docId, req.params.id, {
        instruction: req.body?.instruction,
        done: req.body?.done,
        anchor: req.body?.anchor,
        expectedUpdatedAt: req.body?.expectedUpdatedAt,
      });
      res.json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof LawyerTaskConflictError) {
        res.status(409).json({ ok: false, code: err.code, error: err.message, currentUpdatedAt: err.currentUpdatedAt });
        return;
      }
      if (err instanceof DocumentNotFoundError || err instanceof LawyerTaskNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof LawyerTaskValidationError) {
        res.status(400).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się zaktualizować zadania dla Asystenta.' });
    }
  });

  app.delete('/api/documents/:docId/instructions/:id', requireAuth, async (req, res) => {
    try {
      const out = await hub.deleteLawyerInstruction(req.params.docId, req.params.id);
      res.json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof DocumentNotFoundError || err instanceof LawyerTaskNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się usunąć zadania dla Asystenta.' });
    }
  });

  app.post('/api/documents/:docId/instructions/:id/restore', requireAuth, async (req, res) => {
    try {
      const out = await hub.restoreLawyerInstruction(req.params.docId, req.params.id);
      res.json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof DocumentNotFoundError || err instanceof LawyerTaskNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof LawyerTaskValidationError) {
        res.status(400).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się przywrócić usuniętego zadania.' });
    }
  });

  // Zadania dla Asystenta: live push dispatch ("Wyślij do Asystenta"), idle-safe T3 Code bind, and long-poll watcher.
  app.get('/api/instructions/listeners', requireAuth, (req, res) => {
    const docId = typeof req.query.docId === 'string' && req.query.docId.trim() ? req.query.docId.trim() : undefined;
    res.json({
      ok: true,
      ...hub.getTaskListenerStatus(docId),
    });
  });

  app.get('/api/instructions/t3-target', requireAuth, (_req, res) => {
    const target = hub.getT3ThreadTarget();
    res.json({
      ok: true,
      bound: target !== null,
      target: target ? { threadId: target.threadId, boundAt: target.boundAt } : null,
    });
  });

  app.post('/api/instructions/t3-target', requireAuth, (req, res) => {
    try {
      const target = hub.bindT3Thread({
        threadId: req.body?.threadId,
        cliPath: req.body?.cliPath,
        baseDir: req.body?.baseDir,
      });
      res.json({
        ok: true,
        target: { threadId: target.threadId, boundAt: target.boundAt },
        ...hub.getTaskListenerStatus(),
      });
    } catch (err) {
      if (err instanceof LawyerTaskValidationError) {
        res.status(400).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się podpiąć wątku T3 Code.' });
    }
  });

  app.delete('/api/instructions/t3-target', requireAuth, (_req, res) => {
    const removed = hub.unbindT3Thread();
    res.json({
      ok: true,
      removed,
      ...hub.getTaskListenerStatus(),
    });
  });

  app.get('/api/instructions/wait', requireAuth, async (req, res) => {
    const docId = typeof req.query.docId === 'string' && req.query.docId.trim() ? req.query.docId.trim() : undefined;
    const watcherId = typeof req.query.watcherId === 'string' && /^[A-Za-z0-9_-]{4,40}$/.test(req.query.watcherId)
      ? req.query.watcherId
      : undefined;
    const afterSeqRaw = typeof req.query.afterSeq === 'string' ? Number(req.query.afterSeq) : undefined;
    const afterSeq = afterSeqRaw !== undefined && Number.isInteger(afterSeqRaw) && afterSeqRaw >= 0 ? afterSeqRaw : undefined;
    const timeoutRaw = typeof req.query.timeoutMs === 'string' ? Number(req.query.timeoutMs) : undefined;
    const timeoutMs = timeoutRaw !== undefined && Number.isFinite(timeoutRaw) ? timeoutRaw : 25_000;
    const client = req.query.client === 'claude-code' ? 'claude-code' : 'wait';

    const ac = new AbortController();
    res.on('close', () => {
      if (!res.writableEnded) ac.abort();
    });

    try {
      const event = await hub.waitForTaskDispatch({
        docId,
        afterSeq,
        watcherId,
        client,
        timeoutMs,
        signal: ac.signal,
      });
      if (res.writableEnded || ac.signal.aborted) return;
      if (event) {
        res.json({ ok: true, event });
      } else {
        res.json({ ok: true, timeout: true, timedOut: true, lastDispatchSeq: hub.getLastTaskDispatchSeq() });
      }
    } catch (err) {
      if (!res.writableEnded) {
        res.status(500).json({ ok: false, error: err instanceof Error ? err.message : 'Błąd oczekiwania na zadania.' });
      }
    }
  });

  app.post('/api/documents/:docId/instructions/dispatch', requireAuth, async (req, res) => {
    try {
      const mode = req.body?.mode === 'auto' ? 'auto' : 'manual';
      const taskIds = Array.isArray(req.body?.taskIds)
        ? (req.body.taskIds as unknown[]).filter((id): id is string => typeof id === 'string' && id.trim().length > 0)
        : undefined;
      const out = await hub.dispatchLawyerInstructions(req.params.docId, mode, taskIds);
      res.json({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) });
    } catch (err) {
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof LawyerTaskValidationError) {
        res.status(400).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się wysłać zadań do Asystenta.' });
    }
  });

  app.post('/api/documents/:docId/reset', requireAuth, async (req, res) => {
    try {
      const out = await hub.resetToOriginal(req.params.docId);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(out.model.docId) }));
    } catch (err) {
      if (err instanceof ExternalChangeError) {
        res.status(409).json({ error: err.message, code: err.code, externalChange: err.info });
        return;
      }
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się przywrócić oryginału.' });
    }
  });

  // R-WC3 (G1 / G2): save the live session (or live window bytes) as a new standalone copy without touching modified disk files.
  app.post(
    '/api/documents/:docId/save-copy',
    requireAuth,
    express.raw({ type: 'application/octet-stream', limit: '25mb' }),
    async (req, res) => {
      try {
        let windowBytes: Uint8Array | undefined;
        if (Buffer.isBuffer(req.body) && req.body.byteLength > 0) {
          windowBytes = new Uint8Array(req.body.buffer, req.body.byteOffset, req.body.byteLength);
        } else if (req.body && typeof req.body === 'object' && typeof (req.body as { windowBytesBase64?: unknown }).windowBytesBase64 === 'string') {
          const rawB64 = (req.body as { windowBytesBase64: string }).windowBytesBase64;
          if (!/^[A-Za-z0-9+/]*={0,2}$/.test(rawB64)) {
            res.status(400).json({ ok: false, error: 'Nieprawidłowy format windowBytesBase64.' });
            return;
          }
          const buf = Buffer.from(rawB64, 'base64');
          if (buf.byteLength > 0) windowBytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
        }
        const saved = await hub.saveSessionAsCopy(req.params.docId, windowBytes ? { windowBytes } : {});
        res.json({ ...saved, logs: hub.getSessionLogs(req.params.docId) });
      } catch (err) {
        if (err instanceof DocumentNotFoundError) {
          res.status(404).json({ ok: false, code: err.code, error: err.message });
          return;
        }
        const errnoCode = (err as NodeJS.ErrnoException)?.code;
        if (typeof errnoCode === 'string' && ['ENOSPC', 'EACCES', 'EIO', 'EROFS', 'EMFILE', 'ENFILE'].includes(errnoCode)) {
          res.status(500).json({ ok: false, error: err instanceof Error ? err.message : 'Błąd zapisu pliku kopii na dysk.' });
          return;
        }
        const msg = err instanceof Error ? err.message : 'Nie udało się zapisać kopii sesji.';
        const status = /zamknięty/i.test(msg) ? 503 : 400;
        res.status(status).json({ ok: false, error: msg });
      }
    },
  );

}
