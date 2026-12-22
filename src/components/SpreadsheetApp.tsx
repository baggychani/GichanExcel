import { getCurrentWindow } from "@tauri-apps/api/window";
import { listen } from "@tauri-apps/api/event";
import { invoke } from "@tauri-apps/api/core";
import { createBlankWorkbook } from "../lib/sheet-defaults";
import { useCallback, useEffect, useRef, useState } from "react";
import type { IWorkbookData } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/facade";
import {
  getFileName,
  getWindowTitle,
  loadWorkbookData,
  openPath,
  openSpreadsheet,
  saveSpreadsheet,
  saveSpreadsheetAs,
  readRecentFiles,
  addRecentFile,
  clearRecentFiles,
  type DocumentState,
} from "../lib/files";
import {
  splitActiveRange,
  type DelimiterMode,
} from "../lib/text-to-columns";
import {
  AUTOSAVE_IDLE_MS,
  AUTOSAVE_MAX_INTERVAL_MS,
  announceAutoSaveOwner,
  clearAutoSave,
  deferDocumentComparison,
  documentFingerprint,
  readRecoveryPoints,
  removeRecoveryPoint,
  type RecoveryPoint,
  writeAutoSave,
} from "../lib/autosave";
import { TEXT_SPLIT_EVENT } from "../plugins/text-split";
import { setupUniver } from "../setup-univer";
import { APP_NAME, APP_VERSION } from "../lib/version";
import { UpdateControl } from "./UpdateDialog";
import { UnsavedChangesDialog } from "./UnsavedChangesDialog";
import { Dialog } from "./Dialog";
import { SizeDialog } from "./SizeDialog";
import type { SizeRequest } from "../plugins/context-menu";
import { RecentFiles } from "./RecentFiles";
import { AppIcon } from "./icons";

type UnsavedChoice = "save" | "discard" | "cancel";

const INITIAL_DOC: DocumentState = { path: null, dirty: false };

const UNDO_COMMAND_ID = "univer.command.undo";
const REDO_COMMAND_ID = "univer.command.redo";

// 앱은 <dialog>를, Univer는 포털에 열린 ARIA 대화상자를 사용합니다.
function hasOpenDialog(): boolean {
  return !!document.querySelector('dialog[open], [role="dialog"][data-state="open"], [role="alertdialog"][data-state="open"]');
}

function hasFormulas(snapshot: IWorkbookData): boolean {
  for (const sheet of Object.values(snapshot.sheets)) {
    for (const row in sheet.cellData) {
      const cells = sheet.cellData[Number(row)];
      for (const col in cells) if (cells[Number(col)]?.f) return true;
    }
  }
  return false;
}

/**
 * 시스템이 알아서 쏘는 mutation만 제외합니다.
 * - 자동 행높이: 줄바꿈 기본값 때문에 열기/클릭만으로도 발생
 * - 기본 스타일 적용: 워크북 생성 직후 내부 적용
 *
 * 사용자가 직접 한 작업은 dirty로 칩니다.
 * - 셀 값/수식 입력
 * - 굵게·색·정렬 등 스타일
 * - 행/열 수동 크기 조절
 * - 병합, 삽입/삭제 등
 */
const SYSTEM_MUTATION_IDS = new Set([
  "sheet.mutation.set-worksheet-row-is-auto-height",
  "sheet.mutation.set-worksheet-default-style",
]);

export function SpreadsheetApp() {
  const containerRef = useRef<HTMLDivElement>(null);
  const univerRef = useRef<FUniver | null>(null);
  const docRef = useRef<DocumentState>(INITIAL_DOC);
  const busyRef = useRef(false);
  const installingRef = useRef(false);
  const documentLoadInProgressRef = useRef(false);
  const suppressDirtyRef = useRef(false);
  const unsavedChoiceResolverRef = useRef<((choice: UnsavedChoice) => void) | null>(
    null,
  );
  const lastAutoSaveFingerprintRef = useRef<string | null>(null);
  const lastAutoSaveAtRef = useRef(0);
  const autoSaveInFlightRef = useRef(false);
  const autoSaveOwnerIdRef = useRef(crypto.randomUUID());
  const recoveryPromptActiveRef = useRef(false);
  const cleanDocumentFingerprintRef = useRef<string | null>(null);
  const [doc, setDoc] = useState<DocumentState>(INITIAL_DOC);
  const [ready, setReady] = useState(false);
  const [startupOpenChecked, setStartupOpenChecked] = useState(false);
  const [autoSaveVersion, setAutoSaveVersion] = useState(0);
  const [status, setStatus] = useState("준비");
  const [error, setError] = useState<string | null>(null);
  const [delimiterMode, setDelimiterMode] = useState<DelimiterMode>("spaces");
  const [customDelimiter, setCustomDelimiter] = useState("");
  const [mergeDelimiters, setMergeDelimiters] = useState(true);
  const [splitDialogOpen, setSplitDialogOpen] = useState(false);
  const [sizeRequest, setSizeRequest] = useState<SizeRequest | null>(null);
  const [installing, setInstalling] = useState(false);
  const [busy, setBusy] = useState(false);
  const [startupComplete, setStartupComplete] = useState(false);
  const [recoveryPoints, setRecoveryPoints] = useState<RecoveryPoint[]>([]);
  const [unsavedDialogOpen, setUnsavedDialogOpen] = useState(false);
  const [unsavedDialogSaving, setUnsavedDialogSaving] = useState(false);
  const [recentFiles, setRecentFiles] = useState<string[]>([]);
  const [recentMenuOpen, setRecentMenuOpen] = useState(false);

  const syncTitle = useCallback(async (state: DocumentState) => {
    const title = getWindowTitle(state.path, state.dirty);
    document.title = title;
    await getCurrentWindow().setTitle(title);
  }, []);

  const captureCleanFingerprint = useCallback(() => {
    const workbook = univerRef.current?.getActiveWorkbook();
    if (!workbook) {
      cleanDocumentFingerprintRef.current = null;
      return;
    }
    cleanDocumentFingerprintRef.current = documentFingerprint(workbook.save());
  }, []);

  const updateDoc = useCallback((state: DocumentState) => {
    docRef.current = state;
    setDoc(state);
  }, []);

  const clearRecovery = useCallback(async () => {
    lastAutoSaveFingerprintRef.current = null;
    lastAutoSaveAtRef.current = 0;
    try {
      await clearAutoSave(autoSaveOwnerIdRef.current);
    } catch {
      setError("이전 복구본을 정리하지 못했습니다.");
    }
  }, []);

  const setDocumentDirty = useCallback((dirty: boolean) => {
    const current = docRef.current;
    if (dirty !== current.dirty) {
      updateDoc({ ...current, dirty });
      if (dirty) {
        lastAutoSaveAtRef.current = Date.now();
        setStatus("");
      } else {
        setStatus("변경 내용 없음");
        void clearRecovery();
      }
    }
  }, [clearRecovery, updateDoc]);

  const markDirty = useCallback(() => {
    if (documentLoadInProgressRef.current || suppressDirtyRef.current) return;
    const workbook = univerRef.current?.getActiveWorkbook();
    if (!workbook) return;
    const clean = cleanDocumentFingerprintRef.current;
    const dirty = deferDocumentComparison(clean) || documentFingerprint(workbook.save()) !== clean;
    setDocumentDirty(dirty);
    if (dirty) setAutoSaveVersion((version) => version + 1);
  }, [setDocumentDirty]);

  const runDocumentLoad = useCallback(async <T,>(operation: () => Promise<T>): Promise<T> => {
    documentLoadInProgressRef.current = true;
    try {
      return await operation();
    } finally {
      documentLoadInProgressRef.current = false;
    }
  }, []);

  const applyDocument = useCallback(
    async (state: DocumentState, message: string, savedFingerprint?: string) => {
      if (savedFingerprint !== undefined) cleanDocumentFingerprintRef.current = savedFingerprint;
      else if (state.dirty) cleanDocumentFingerprintRef.current = null;
      else captureCleanFingerprint();
      updateDoc(state);
      setStatus(message);
      setError(null);
      if (state.path) void addRecentFile(state.path).then(setRecentFiles);
      if (!state.dirty) await clearRecovery();
    },
    [captureCleanFingerprint, clearRecovery, updateDoc],
  );

  const commitEditor = useCallback(async (checkChanges = true) => {
    const workbook = univerRef.current?.getActiveWorkbook();
    if (!workbook) throw new Error("열린 통합 문서가 없습니다.");
    if (workbook.isCellEditing()) {
      await workbook.endEditingAsync(true);
      if (workbook.isCellEditing()) throw new Error("셀 입력을 완료한 후 다시 시도해 주세요.");
      markDirty();
    }
    const clean = cleanDocumentFingerprintRef.current;
    if (checkChanges && docRef.current.dirty && clean !== null && deferDocumentComparison(clean)) {
      setDocumentDirty(documentFingerprint(workbook.save()) !== clean);
    }
    return workbook;
  }, [markDirty, setDocumentDirty]);

  const saveCurrentDocument = useCallback(async (saveAs = false): Promise<boolean> => {
    if (!univerRef.current) return false;
    try {
      const workbook = await commitEditor(false);
      // Enter 직후 저장해도 수식과 계산된 값이 같은 시점의 데이터여야 합니다.
      if (hasFormulas(workbook.getWorkbook().getSnapshot())) {
        try {
          await univerRef.current.getFormula().onCalculationResultApplied(30_000);
        } catch {
          throw new Error("수식 계산이 끝나지 않아 저장하지 못했습니다. 계산 후 다시 저장해 주세요.");
        }
      }
      // 계산 완료 후 같은 스냅샷을 파일 출력과 변경 감지 양쪽에 사용합니다.
      const snapshot = workbook.save();
      const saved = documentFingerprint(snapshot);
      const save = saveAs ? saveSpreadsheetAs : saveSpreadsheet;
      const state = await save(univerRef.current, docRef.current.path, snapshot);
      if (state.exportedSheetOnly) {
        setError(null);
        setStatus("현재 시트만 내보냈습니다. 전체 문서는 Excel 파일로 저장해 주세요.");
        return false;
      }
      const changed = documentFingerprint(workbook.save()) !== saved || workbook.isCellEditing();
      await applyDocument(
        { path: state.path, dirty: changed },
        changed ? "저장 후 변경된 내용이 있습니다." : "저장했습니다.",
        saved,
      );
      return !docRef.current.dirty && !workbook.isCellEditing();
    } catch (err) {
      if (!(err instanceof Error && err.message === "cancelled")) {
        setError(err instanceof Error ? err.message : typeof err === "string" ? err : "저장하지 못했습니다.");
      }
      return false;
    }
  }, [applyDocument, commitEditor]);

  const prepareUpdate = useCallback(async () => {
    try {
      await commitEditor();
      return !docRef.current.dirty || await saveCurrentDocument();
    } catch {
      setError("셀 입력을 완료한 후 업데이트해 주세요.");
      return false;
    }
  }, [commitEditor, saveCurrentDocument]);

  const confirmUnsavedAction = useCallback(async (): Promise<boolean> => {
    await commitEditor();
    if (!docRef.current.dirty) return true;
    setUnsavedDialogOpen(true);
    const choice = await new Promise<UnsavedChoice>((resolve) => {
      unsavedChoiceResolverRef.current = resolve;
    });
    unsavedChoiceResolverRef.current = null;
    let canContinue = choice === "discard";
    if (choice === "save") {
      setUnsavedDialogSaving(true);
      canContinue = await saveCurrentDocument();
      setUnsavedDialogSaving(false);
    }
    setUnsavedDialogOpen(false);
    return canContinue;
  }, [commitEditor, saveCurrentDocument]);

  const handleUnsavedChoice = useCallback((choice: UnsavedChoice) => {
    unsavedChoiceResolverRef.current?.(choice);
  }, []);

  const runAction = useCallback(async (action: () => Promise<unknown>) => {
    if (busyRef.current || installingRef.current || recoveryPromptActiveRef.current ||
        hasOpenDialog() || !univerRef.current) return;
    busyRef.current = true;
    setBusy(true);
    setRecentMenuOpen(false);
    try {
      await action();
    } catch (err) {
      if (!(err instanceof Error && err.message === "cancelled")) {
        setError(err instanceof Error ? err.message : typeof err === "string" ? err : "작업을 완료하지 못했습니다.");
      }
    } finally {
      busyRef.current = false;
      setBusy(false);
    }
  }, []);

  const handleOpen = useCallback((path?: string) => runAction(async () => {
    if (!await confirmUnsavedAction()) return;
    const state = await runDocumentLoad(() => path
      ? openPath(univerRef.current!, path)
      : openSpreadsheet(univerRef.current!));
    await applyDocument(state, "파일을 열었습니다.");
  }), [applyDocument, confirmUnsavedAction, runAction, runDocumentLoad]);

  const handleNew = useCallback(() => runAction(async () => {
    if (!await confirmUnsavedAction()) return;
    await runDocumentLoad(async () => {
      const api = univerRef.current!;
      const current = api.getActiveWorkbook();
      if (current) api.disposeUnit(current.getId());
      createBlankWorkbook(api, APP_NAME);
    });
    await applyDocument(INITIAL_DOC, "준비");
  }), [applyDocument, confirmUnsavedAction, runAction, runDocumentLoad]);

  const handleSave = useCallback((saveAs = false) => runAction(() => saveCurrentDocument(saveAs)),
    [runAction, saveCurrentDocument]);

  useEffect(() => {
    void readRecentFiles().then(setRecentFiles);
  }, []);

  const toggleRecentMenu = useCallback((open: boolean) => {
    setRecentMenuOpen(open);
    if (open) void readRecentFiles().then(setRecentFiles);
  }, []);

  const handleClearRecent = useCallback(async () => {
    try {
      await clearRecentFiles();
      setRecentFiles([]);
      setRecentMenuOpen(false);
    } catch {
      setError("최근 문서 목록을 지우지 못했습니다. 잠시 후 다시 시도해 주세요.");
    }
  }, []);

  const openSplitDialog = useCallback(() => {
    const workbook = univerRef.current?.getActiveWorkbook();
    const activeRange = workbook?.getActiveRange();
    if (!activeRange) {
      setError("먼저 분할할 셀이나 범위를 선택해 주세요.");
      return;
    }

    setSplitDialogOpen(true);
    setError(null);
  }, []);

  const focusActiveWorkbook = useCallback(() => {
    const univerAPI = univerRef.current;
    const workbook = univerAPI?.getActiveWorkbook();
    const unitId = workbook?.getId();
    if (!univerAPI || !unitId) {
      return false;
    }

    const instanceService = (
      univerAPI as unknown as {
        _univerInstanceService?: {
          focusUnit: (unitId: string | null) => void;
        };
      }
    )._univerInstanceService;
    instanceService?.focusUnit(unitId);
    return true;
  }, []);

  const runWithoutDirty = useCallback(<T,>(operation: () => T): T => {
    suppressDirtyRef.current = true;
    try {
      return operation();
    } finally {
      suppressDirtyRef.current = false;
    }
  }, []);

  // 포커스가 사라진 경우에만 시트 편집기로 되돌립니다.
  const restoreSheetFocus = useCallback(() => {
    focusActiveWorkbook();
    const container = containerRef.current;
    const target =
      container?.querySelector<HTMLElement>(
        '[data-u-comp="editor"], [data-u-comp="render-canvas"], [data-u-comp="workbench-layout"], canvas',
      ) ?? container;
    const active = document.activeElement;
    if (
      target &&
      (!active || active === document.body || active === document.documentElement)
    ) {
      if (!target.hasAttribute("tabindex")) {
        target.setAttribute("tabindex", "-1");
      }
      target.focus({ preventScroll: true });
    }
  }, [focusActiveWorkbook]);

  // 저장 중에는 시트가 inert라 브라우저가 편집기의 포커스를 해제합니다.
  const sheetInert = !startupComplete || busy || installing;
  useEffect(() => {
    if (!sheetInert && !hasOpenDialog()) restoreSheetFocus();
  }, [restoreSheetFocus, sheetInert]);

  const stabilizeSpreadsheetFocus = useCallback(() => {
    const attempts = [0, 50, 150, 350, 800];
    const timers = attempts.map((delay) =>
      window.setTimeout(() => {
        if (hasOpenDialog() || busyRef.current) return;
        if (delay === 0) void getCurrentWindow().setFocus().catch(() => undefined);

        const workbook = univerRef.current?.getActiveWorkbook();
        const sheet = workbook?.getActiveSheet();

        runWithoutDirty(() => {
          if (workbook && sheet && !workbook.getActiveRange()) {
            workbook.setActiveRange(sheet.getRange(0, 0));
          }
        });

        restoreSheetFocus();
      }, delay),
    );

    return () => timers.forEach((timer) => window.clearTimeout(timer));
  }, [restoreSheetFocus, runWithoutDirty]);

  const handleSplitSelection = useCallback(() => {
    if (!univerRef.current) {
      return;
    }

    try {
      const range = splitActiveRange(univerRef.current, {
        mode: delimiterMode,
        customDelimiter,
        treatMultipleDelimitersAsOne: mergeDelimiters,
      });
      setStatus(`${range} 범위를 열로 분할했습니다.`);
      setError(null);
      setSplitDialogOpen(false);
      markDirty();
    } catch (err) {
      setError(err instanceof Error ? err.message : "텍스트를 분할하지 못했습니다.");
    }
  }, [customDelimiter, delimiterMode, markDirty, mergeDelimiters]);

  const runUndoRedo = useCallback(async (mode: "undo" | "redo") => {
    const univerAPI = univerRef.current;
    if (!univerAPI) {
      return;
    }

    focusActiveWorkbook();
    const commandId = mode === "redo" ? REDO_COMMAND_ID : UNDO_COMMAND_ID;
    const didRun = univerAPI.syncExecuteCommand<object, boolean>(commandId);
    if (!didRun) {
      await (mode === "redo" ? univerAPI.redo() : univerAPI.undo());
    }
  }, [focusActiveWorkbook]);

  useEffect(() => {
    // Univer 내장 Ctrl+Z/Ctrl+Y 단축키는 document.activeElement가 특정
    // data-u-comp="editor" 속성을 가진 요소일 때만 동작하도록 되어 있는데,
    // Tauri 웹뷰에서는 이 포커스 감지가 불안정해서 되돌리기/다시 실행이
    // 아예 먹통이 되는 경우가 있습니다. 활성 워크북의 undo()/redo()는 이런
    // 포커스 조건 없이 바로 스프레드시트 편집 스택을 실행하므로, 여기서 직접
    // 처리하고 내장 단축키 처리기가 같은 키 입력을 다시 실행하지 않게 막습니다.
    // (이 effect가 setupUniver보다 먼저 등록되어야 캡처 단계에서 먼저 실행됩니다.)
    const isEditableFocus = () => {
      const active = document.activeElement as HTMLElement | null;
      if (!active) {
        return false;
      }

      const tag = active.tagName;
      return (
        tag === "INPUT" ||
        tag === "TEXTAREA" ||
        active.isContentEditable ||
        !!active.closest('input, textarea, [contenteditable="true"]')
      );
    };

    const onUndoRedoKeyDown = (event: KeyboardEvent) => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey) {
        return;
      }
      if (event.isComposing || event.keyCode === 229) {
        return;
      }

      const key = event.key.toLowerCase();
      const isUndo = key === "z" && !event.shiftKey;
      const isRedo = (key === "z" && event.shiftKey) || key === "y";
      if (!isUndo && !isRedo) {
        return;
      }

      // 대화상자 뒤의 시트에 Univer 자체 단축키까지 전달되지 않도록 합니다.
      if (busyRef.current || installingRef.current || hasOpenDialog()) {
        event.stopImmediatePropagation();
        if (!isEditableFocus()) event.preventDefault();
        return;
      }

      // 우리 앱 다이얼로그의 입력창(예: 구분자 직접 입력)에 포커스가 있으면
      // 브라우저 기본 되돌리기 동작을 그대로 둡니다.
      if (isEditableFocus()) {
        return;
      }

      if (!univerRef.current) {
        return;
      }

      event.preventDefault();
      event.stopImmediatePropagation();
      void runUndoRedo(isRedo ? "redo" : "undo");
    };

    window.addEventListener("keydown", onUndoRedoKeyDown, true);
    return () => window.removeEventListener("keydown", onUndoRedoKeyDown, true);
  }, [runUndoRedo]);

  useEffect(() => {
    const container = containerRef.current;
    if (!container) {
      return;
    }

    const onFocusWorkbook = () => {
      focusActiveWorkbook();
    };

    container.addEventListener("focusin", onFocusWorkbook, true);
    container.addEventListener("pointerdown", onFocusWorkbook, true);
    return () => {
      container.removeEventListener("focusin", onFocusWorkbook, true);
      container.removeEventListener("pointerdown", onFocusWorkbook, true);
    };
  }, [focusActiveWorkbook]);

  useEffect(() => {
    if (!containerRef.current) {
      return;
    }

    const app = setupUniver("univer-container", setSizeRequest);
    univerRef.current = app.univerAPI;
    const cancelFocusStabilization = stabilizeSpreadsheetFocus();
    setReady(true);

    return () => {
      cancelFocusStabilization();
      setReady(false);
      app.dispose();
      univerRef.current = null;
    };
  }, [stabilizeSpreadsheetFocus]);

  useEffect(() => announceAutoSaveOwner(autoSaveOwnerIdRef.current), []);

  useEffect(() => {
    if (!ready || !univerRef.current) {
      return;
    }

    let cancelled = false;
    void invoke<string | null>("initial_open_file")
      .then(async (path) => {
        if (cancelled || !univerRef.current) {
          return;
        }

        if (!path) {
          return;
        }

        const state = await runDocumentLoad(() =>
          openPath(univerRef.current!, path),
        );
        if (cancelled) {
          return;
        }
        stabilizeSpreadsheetFocus();
        await applyDocument(state, `열림: ${state.path ?? "알 수 없는 파일"}`);
      })
      .catch((err) => {
        if (!cancelled) {
          setError(
            err instanceof Error ? err.message : "시작 파일을 열지 못했습니다.",
          );
        }
      })
      .finally(() => {
        if (!cancelled) {
          setStartupOpenChecked(true);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [applyDocument, ready, runDocumentLoad, stabilizeSpreadsheetFocus]);

  useEffect(() => {
    if (!ready || !startupOpenChecked) return;
    let cancelled = false;
    recoveryPromptActiveRef.current = true;
    void readRecoveryPoints(docRef.current.path, autoSaveOwnerIdRef.current)
      .then((points) => {
        if (cancelled) return;
        setRecoveryPoints(points);
        if (!points.length) recoveryPromptActiveRef.current = false;
      })
      .catch(() => {
        if (!cancelled) {
          recoveryPromptActiveRef.current = false;
          setError("복구본 목록을 읽지 못했습니다.");
        }
      })
      .finally(() => { if (!cancelled) setStartupComplete(true); });
    return () => { cancelled = true; };
  }, [ready, startupOpenChecked]);

  const handleRecovery = async (action: "restore" | "delete" | "later") => {
    const record = recoveryPoints[0];
    if (busyRef.current || !record || !univerRef.current) return;
    busyRef.current = true;
    setBusy(true);
    try {
      if (action === "restore") {
        await runDocumentLoad(async () => loadWorkbookData(univerRef.current!, record.snapshot, true));
        await applyDocument({ path: record.path, dirty: true }, "복구본을 열었습니다. 내용을 확인한 후 저장해 주세요.");
        await writeAutoSave({
          path: record.path,
          snapshot: record.snapshot,
          savedAt: record.savedAt,
          ownerId: autoSaveOwnerIdRef.current,
        });
        await removeRecoveryPoint(record);
        stabilizeSpreadsheetFocus();
      } else if (action === "delete") {
        await removeRecoveryPoint(record);
      }
    } catch {
      setError("복구본 처리에 실패했습니다. 원래 복구본을 확인해 주세요.");
    } finally {
      busyRef.current = false;
      setBusy(false);
      const remaining = action === "delete" ? recoveryPoints.slice(1) : [];
      setRecoveryPoints(remaining);
      recoveryPromptActiveRef.current = remaining.length > 0;
    }
  };

  useEffect(() => {
    const onOpenTextSplit = () => openSplitDialog();
    window.addEventListener(TEXT_SPLIT_EVENT, onOpenTextSplit);
    return () => window.removeEventListener(TEXT_SPLIT_EVENT, onOpenTextSplit);
  }, [openSplitDialog]);

  useEffect(() => {
    if (!ready || !univerRef.current) {
      return;
    }

    captureCleanFingerprint();

    const disposable = univerRef.current.addEvent(
      univerRef.current.Event.CommandExecuted,
      (event) => {
        // 선택/화살표 이동은 OPERATION이라 여기 안 옴.
        if (event.type !== 2) {
          return;
        }

        // 대형 CSV에서는 행 높이가 수백 행씩 여러 차례 갱신됩니다.
        // 자동 측정값은 비교에서도 제외하므로 문서를 다시 복제할 필요가 없습니다.
        if (event.id === "sheet.mutation.set-worksheet-row-auto-height") return;
        if (SYSTEM_MUTATION_IDS.has(event.id)) {
          if (!docRef.current.dirty && !documentLoadInProgressRef.current) {
            captureCleanFingerprint();
          }
          return;
        }

        markDirty();
      },
    );

    return () => {
      disposable.dispose();
    };
  }, [captureCleanFingerprint, markDirty, ready]);

  useEffect(() => {
    const appWindow = getCurrentWindow();
    const unlistenPromise = appWindow.onCloseRequested((event) => {
      event.preventDefault();
      if (installingRef.current || documentLoadInProgressRef.current) return;
      void runAction(async () => {
        if (!await confirmUnsavedAction()) return;
        await clearRecovery();
        await appWindow.destroy();
      });
    });
    return () => { void unlistenPromise.then((unlisten) => unlisten()); };
  }, [clearRecovery, confirmUnsavedAction, runAction]);

  useEffect(() => {
    if (!doc.dirty || !univerRef.current) {
      return;
    }

    const persistRecoveryPoint = () => {
      if (autoSaveInFlightRef.current || recoveryPromptActiveRef.current) {
        return;
      }

      const workbook = univerRef.current?.getActiveWorkbook();
      if (!workbook || !docRef.current.dirty) {
        return;
      }

      const snapshot = workbook.save();
      const fingerprint = documentFingerprint(snapshot);
      if (fingerprint === cleanDocumentFingerprintRef.current) {
        setDocumentDirty(false);
        return;
      }
      if (fingerprint === lastAutoSaveFingerprintRef.current) {
        lastAutoSaveAtRef.current = Date.now();
        return;
      }

      autoSaveInFlightRef.current = true;
      void writeAutoSave({
        path: docRef.current.path,
        ownerId: autoSaveOwnerIdRef.current,
        savedAt: new Date().toISOString(),
        snapshot,
      })
        .then(() => {
          if (!docRef.current.dirty || workbook.getId() !== univerRef.current?.getActiveWorkbook()?.getId()) return;
          lastAutoSaveFingerprintRef.current = fingerprint;
          lastAutoSaveAtRef.current = Date.now();
          setStatus(`복구본 저장 ${new Date().toLocaleTimeString()}`);
        })
        .catch(() => {
          setError("자동저장을 하지 못했습니다.");
        })
        .finally(() => {
          autoSaveInFlightRef.current = false;
        });
    };

    // Google Sheets식: 입력이 멈춘 뒤 짧게 쉬면 복구 포인트.
    const idleTimer = window.setTimeout(persistRecoveryPoint, AUTOSAVE_IDLE_MS);

    // Excel AutoRecover식: 계속 편집 중이어도 최대 간격마다 한 번은 남김.
    const lastSavedAt = lastAutoSaveAtRef.current;
    const maxWait =
      lastSavedAt === 0
        ? AUTOSAVE_MAX_INTERVAL_MS
        : Math.max(0, AUTOSAVE_MAX_INTERVAL_MS - (Date.now() - lastSavedAt));
    const maxTimer = window.setTimeout(persistRecoveryPoint, maxWait);

    return () => {
      window.clearTimeout(idleTimer);
      window.clearTimeout(maxTimer);
    };
  }, [autoSaveVersion, doc.dirty, setDocumentDirty]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((!event.ctrlKey && !event.metaKey) || event.altKey || event.isComposing) return;
      const key = event.key.toLowerCase();
      if (!["o", "n", "s"].includes(key)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      if (event.repeat || !startupComplete || hasOpenDialog()) return;
      if (key === "o") void handleOpen();
      if (key === "n") void handleNew();
      if (key === "s") void handleSave(event.shiftKey);
    };
    window.addEventListener("keydown", onKeyDown, true);
    return () => window.removeEventListener("keydown", onKeyDown, true);
  }, [handleNew, handleOpen, handleSave, startupComplete]);

  useEffect(() => {
    const unlistenPromise = listen<string>("open-file", (event) => {
      void handleOpen(event.payload);
    });
    return () => { void unlistenPromise.then((unlisten) => unlisten()); };
  }, [handleOpen]);

  useEffect(() => {
    void syncTitle(doc);
  }, [doc, syncTitle]);

  const recovery = recoveryPoints[0];
  const blocked = !startupComplete || busy || !!recovery || splitDialogOpen;
  const fileName = doc.path ? getFileName(doc.path) : "새 통합 문서";

  return (
    <div className="app-shell">
      <header className="app-toolbar">
        <div className="app-brand">
          <span className="app-logo" aria-hidden="true"><AppIcon name="logo" /></span>
          <span>{APP_NAME}</span>
          <span className="app-version" aria-label={`버전 ${APP_VERSION}`}>{APP_VERSION}</span>
        </div>
        <div className="app-document" title={doc.path ?? fileName}>
          <span>{fileName}</span>
          {doc.dirty && <span className="unsaved-label">수정됨</span>}
        </div>
        <div className="app-actions" inert={blocked || installing}>
          <button type="button" className="toolbar-btn" title="새 문서 (Ctrl+N)" onClick={() => void handleNew()}>
            <AppIcon name="new" />새 문서
          </button>
          <RecentFiles
            files={recentFiles}
            expanded={recentMenuOpen}
            setExpanded={toggleRecentMenu}
            onOpen={handleOpen}
            onClear={handleClearRecent}
          />
          <button type="button" className="toolbar-btn" title="다른 이름으로 저장 (Ctrl+Shift+S)"
            onClick={() => void handleSave(true)}>
            <AppIcon name="save-as" />다른 이름으로 저장
          </button>
          <button type="button" className="toolbar-btn primary" title="저장 (Ctrl+S)" onClick={() => void handleSave()}>
            <AppIcon name="save" />저장
          </button>
        </div>
      </header>

      <main className="app-main" ref={containerRef} tabIndex={-1} inert={sheetInert}>
        <div id="univer-container" className="univer-host" />
      </main>
      <footer className="app-status">
        {error ? <span role="alert" className="app-error"><AppIcon name="warning" />{error}</span> :
          <span role="status" className="app-status-message">
            {doc.dirty && <span>저장되지 않음</span>}
            {status}
          </span>}
        <UpdateControl
          dirty={doc.dirty}
          blocked={blocked}
          prepare={prepareUpdate}
          setInstalling={(active) => { installingRef.current = active; setInstalling(active); }}
        />
      </footer>

      {sizeRequest && (
        <SizeDialog
          request={sizeRequest}
          apply={value => univerRef.current!.executeCommand(sizeRequest.command, { value })}
          close={() => {
            setSizeRequest(null);
            focusActiveWorkbook();
          }}
        />
      )}

      {splitDialogOpen && (
        <Dialog
          title="텍스트를 열로 분할"
          onCancel={() => { setSplitDialogOpen(false); setError(null); }}
          actions={<>
            <button type="button" onClick={() => { setSplitDialogOpen(false); setError(null); }}>취소</button>
            <button type="button" className="primary" onClick={handleSplitSelection}>적용</button>
          </>}
        >
          <div className="split-dialog-controls">
            <label>구분자
              <select value={delimiterMode} onChange={(event) => setDelimiterMode(event.target.value as DelimiterMode)}>
                <option value="spaces">공백</option>
                <option value="tab">탭</option>
                <option value="comma">쉼표</option>
                <option value="custom">직접 입력</option>
              </select>
            </label>
            {delimiterMode === "custom" && <label>직접 입력
              <input autoFocus maxLength={8} type="text" value={customDelimiter}
                onChange={(event) => setCustomDelimiter(event.target.value)} />
            </label>}
            <label>
              <input checked={mergeDelimiters} type="checkbox"
                onChange={(event) => setMergeDelimiters(event.target.checked)} />
              연속 구분자 묶기
            </label>
            {error && <p role="alert">{error}</p>}
          </div>
        </Dialog>
      )}

      {recovery && (
        <Dialog
          title="저장하지 못한 문서가 있습니다"
          icon={<AppIcon name="recovery" />}
          onCancel={() => void handleRecovery("later")}
          actions={<>
            <button type="button" disabled={busy} onClick={() => void handleRecovery("delete")}>복구본 삭제</button>
            <button type="button" disabled={busy} onClick={() => void handleRecovery("later")}>나중에</button>
            <button type="button" disabled={busy} data-initial-focus className="primary" onClick={() => void handleRecovery("restore")}>복구</button>
          </>}
        >
          <p>{recovery.path ?? "새 통합 문서"}</p>
          <p>{new Date(recovery.savedAt).toLocaleString("ko-KR")}에 남긴 복구본입니다.</p>
          {recoveryPoints.length > 1 && <p>다른 복구본 {recoveryPoints.length - 1}개는 다음 실행 때 확인할 수 있습니다.</p>}
        </Dialog>
      )}

      {unsavedDialogOpen && (
        <UnsavedChangesDialog
          fileName={fileName} saving={unsavedDialogSaving}
          onSave={() => handleUnsavedChoice("save")}
          onDiscard={() => handleUnsavedChoice("discard")}
          onCancel={() => handleUnsavedChoice("cancel")}
        />
      )}
    </div>
  );
}
