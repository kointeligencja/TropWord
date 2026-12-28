import { useRef, useState, type MutableRefObject } from 'react';
import type {
  CompareWorkspaceResult,
  DocumentModel,
  ExternalChangeNotice,
  WorkspaceFileSummary,
} from '../core/types';
import { hubClient } from '../api/hub-client';
import type { DiskCompareContext, OpenChangesChoice } from '../components/CompareVersionsModal';
import { pushNotice as notify } from './notice-store';
import { t } from '../i18n';

interface UseCompareFlowArgs {
  model: DocumentModel | null;
  externalChange: ExternalChangeNotice | null;
  setWorkspaceFiles: (files: WorkspaceFileSummary[]) => void;
  /** QA R4 F4: the sent versions (`.final` / `.klient`), offered as Wersja A. */
  setSentFiles?: (files: WorkspaceFileSummary[]) => void;
  setWorkspaceDir: (dir: string) => void;
  refreshWorkspaceList: () => Promise<void>;
  /** Assigned by App after render (it needs the editor ref); returns the unsaved window bytes, if any. */
  captureWindowBytesRef: MutableRefObject<() => Promise<Uint8Array | undefined>>;
}

/** Version-compare modal state (two files, or session vs. disk) and its handlers. */
export function useCompareFlow({
  model,
  externalChange,
  setWorkspaceFiles,
  setSentFiles,
  setWorkspaceDir,
  refreshWorkspaceList,
  captureWindowBytesRef,
}: UseCompareFlowArgs) {
  const [showCompareModal, setShowCompareModal] = useState(false);
  const showCompareModalRef = useRef(false);
  showCompareModalRef.current = showCompareModal;
  const [compareLeft, setCompareLeft] = useState('');
  const [compareRight, setCompareRight] = useState('');
  const [compareLeftPolicy, setCompareLeftPolicy] = useState<OpenChangesChoice | null>(null);
  const [compareRightPolicy, setCompareRightPolicy] = useState<OpenChangesChoice | null>(null);
  const [compareOverwrite, setCompareOverwrite] = useState(false);
  const [isComparing, setIsComparing] = useState(false);
  const [compareResult, setCompareResult] = useState<CompareWorkspaceResult | null>(null);
  const [compareError, setCompareError] = useState<string | null>(null);
  const [diskCompare, setDiskCompare] = useState<(DiskCompareContext & { target: 'oryginał' | 'kopia robocza' }) | null>(null);
  const compareSeq = useRef(0);
  const diskCompareRef = useRef(diskCompare);
  diskCompareRef.current = diskCompare;

  const resetCompareOutcome = () => {
    setCompareLeftPolicy(null);
    setCompareRightPolicy(null);
    setCompareOverwrite(false);
    setCompareResult(null);
    setCompareError(null);
  };

  /** Drops an in-flight/finished session-vs-disk compare (supersedes any pending result). */
  const dismissDiskCompare = () => {
    compareSeq.current += 1;
    setDiskCompare(null);
    resetCompareOutcome();
    setIsComparing(false);
  };

  const handleOpenCompareModal = async () => {
    if (diskCompare) dismissDiskCompare();
    setShowCompareModal(true);
    try {
      const ws = await hubClient.listWorkspaceFiles();
      setWorkspaceFiles(ws.files);
      setSentFiles?.(ws.sentFiles ?? []);
      setWorkspaceDir(ws.workspaceDir);
      if (!isComparing) {
        const paths = new Set(ws.files.map((f) => f.relativePath));
        const leftValid = compareLeft && (paths.has(compareLeft) || (ws.sentFiles ?? []).some((f) => f.relativePath === compareLeft));
        const rightValid = compareRight && paths.has(compareRight);
        if (!leftValid || !rightValid) {
          // With one original and a sent version: the sent one is Wersja A, the original Wersja B (variant C).
          const onlyOne = ws.files.length === 1 && (ws.sentFiles?.length ?? 0) > 0;
          setCompareLeft(onlyOne ? ws.sentFiles![0].relativePath : ws.files[0]?.relativePath ?? '');
          setCompareRight(onlyOne ? ws.files[0].relativePath : ws.files[1]?.relativePath ?? '');
          resetCompareOutcome();
        }
      }
    } catch {
      // Keep current workspace list if refresh transiently fails.
    }
  };

  const executeDiskCompare = async (
    docId: string,
    target: 'oryginał' | 'kopia robocza',
    options: {
      openChanges?: { left?: OpenChangesChoice; right?: OpenChangesChoice };
      overwrite?: boolean;
    } = {},
  ) => {
    const seq = ++compareSeq.current;
    setIsComparing(true);
    setCompareError(null);
    try {
      const windowBytes = await captureWindowBytesRef.current();
      const res = await hubClient.compareSessionWithDisk(docId, {
        target,
        ...(options.openChanges ? { openChanges: options.openChanges } : {}),
        ...(options.overwrite ? { overwrite: true } : {}),
        ...(windowBytes ? { windowBytes } : {}),
      });
      if (seq !== compareSeq.current) return;
      setCompareResult(res);
      if (res.ok) {
        setCompareOverwrite(false);
        void refreshWorkspaceList();
        if (!showCompareModalRef.current) {
          notify(t`Porównanie z dyskiem zakończone: zapisano ${res.outputFileName}.`);
        }
      } else if (!showCompareModalRef.current) {
        notify(res.reason, 'error');
      }
    } catch (err) {
      if (seq !== compareSeq.current) return;
      const msg = err instanceof Error ? err.message : t('Nie udało się porównać sesji z wersją na dysku.');
      setCompareError(msg);
      if (!showCompareModalRef.current) {
        notify(msg, 'error');
      }
    } finally {
      if (seq === compareSeq.current) setIsComparing(false);
    }
  };

  const handleCompareWithDisk = async () => {
    if (!model || !externalChange || isComparing) return;
    const target = externalChange.role;
    const expectedOutputName = `${model.fileName.replace(/\.docx$/i, '')}.redline.docx`;
    setDiskCompare({
      target,
      sessionLabel: t`${model.fileName} (sesja w TropWord, rev. ${model.docRevision})`,
      diskLabel: t`${externalChange.fileName} (wersja na dysku — ${target})`,
      expectedOutputName,
    });
    resetCompareOutcome();
    setShowCompareModal(true);
    await executeDiskCompare(model.docId, target);
  };

  const handleRunCompare = async () => {
    if (isComparing) return;
    const openChanges =
      compareLeftPolicy || compareRightPolicy
        ? {
            ...(compareLeftPolicy ? { left: compareLeftPolicy } : {}),
            ...(compareRightPolicy ? { right: compareRightPolicy } : {}),
          }
        : undefined;
    if (diskCompare && model) {
      await executeDiskCompare(model.docId, diskCompare.target, {
        openChanges,
        overwrite: compareOverwrite,
      });
      return;
    }
    const seq = ++compareSeq.current;
    setIsComparing(true);
    setCompareError(null);
    try {
      const res = await hubClient.compareWorkspaceDocuments({
        left: compareLeft,
        right: compareRight,
        ...(openChanges ? { openChanges } : {}),
        ...(compareOverwrite ? { overwrite: true } : {}),
      });
      if (seq !== compareSeq.current) return;
      setCompareResult(res);
      if (res.ok) {
        setCompareOverwrite(false);
        void refreshWorkspaceList();
        if (!showCompareModalRef.current) {
          notify(t`Porównanie zakończone: zapisano ${res.outputFileName}.`);
        }
      } else if (!showCompareModalRef.current) {
        notify(res.reason, 'error');
      }
    } catch (err) {
      if (seq !== compareSeq.current) return;
      const msg = err instanceof Error ? err.message : t('Nie udało się porównać wersji dokumentów.');
      setCompareError(msg);
      if (!showCompareModalRef.current) {
        notify(msg, 'error');
      }
    } finally {
      if (seq === compareSeq.current) setIsComparing(false);
    }
  };

  return {
    showCompareModal,
    setShowCompareModal,
    compareLeft,
    setCompareLeft,
    compareRight,
    setCompareRight,
    compareLeftPolicy,
    setCompareLeftPolicy,
    compareRightPolicy,
    setCompareRightPolicy,
    compareOverwrite,
    setCompareOverwrite,
    isComparing,
    compareResult,
    compareError,
    diskCompare,
    diskCompareRef,
    resetCompareOutcome,
    dismissDiskCompare,
    handleOpenCompareModal,
    handleCompareWithDisk,
    handleRunCompare,
  };
}
