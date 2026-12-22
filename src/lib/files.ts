import type { IWorkbookData } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/facade";
import { invoke } from "@tauri-apps/api/core";
import { BaseDirectory } from "@tauri-apps/api/path";
import { confirm, open, save } from "@tauri-apps/plugin-dialog";
import { exists, readFile, readTextFile, remove, writeTextFile } from "@tauri-apps/plugin-fs";
import { queueRowAutoHeight } from "./row-auto-height";
import { IMPORTED_LAYOUT_CUSTOM_KEY } from "./workbook-constants";
import { exportDelimited, importDelimited } from "./delimited";
import { APP_NAME } from "./version";
import { documentPathKey } from "./document-path";

const OPEN_SPREADSHEET_FILTERS = [
  {
    name: "스프레드시트",
    extensions: ["xlsx", "xls", "csv", "tsv", "txt"],
  },
  {
    name: "Excel",
    extensions: ["xlsx", "xls"],
  },
  {
    name: "CSV",
    extensions: ["csv"],
  },
  {
    name: "탭 구분 텍스트",
    extensions: ["tsv", "txt"],
  },
];

const SAVE_SPREADSHEET_FILTERS = [
  {
    name: "Excel 통합 문서",
    extensions: ["xlsx"],
  },
  {
    name: "CSV",
    extensions: ["csv"],
  },
  {
    name: "탭 구분 텍스트",
    extensions: ["tsv", "txt"],
  },
];

const TEXT_FORMAT_EXTENSIONS = new Set(["csv", "tsv", "txt"]);

export interface DocumentState {
  path: string | null;
  dirty: boolean;
  exportedSheetOnly?: boolean;
}

function getExtension(path: string): string {
  const name = getFileName(path);
  const index = name.lastIndexOf(".");
  return index >= 0 ? name.slice(index + 1).toLowerCase() : "";
}

export function getFileName(path: string): string {
  const normalized = path.replace(/\\/g, "/");
  return normalized.slice(normalized.lastIndexOf("/") + 1);
}

function mimeForExtension(ext: string): string {
  switch (ext) {
    case "csv":
      return "text/csv";
    case "tsv":
    case "txt":
      return "text/plain";
    case "xls":
      return "application/vnd.ms-excel";
    default:
      return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  }
}

async function allowDocumentPath(path: string): Promise<void> {
  // 다이얼로그로 고른 경로는 이미 스코프에 들어가지만,
  // 파일 연결/자동저장 복구처럼 다이얼로그를 거치지 않은 경로는 별도로 허용해야 합니다.
  await invoke("allow_document_path", { path });
}

async function pathToFile(path: string): Promise<File> {
  await allowDocumentPath(path);
  const bytes = await readFile(path);
  const ext = getExtension(path);
  return new File([bytes], getFileName(path), { type: mimeForExtension(ext) });
}

export function loadWorkbookData(
  univerAPI: FUniver,
  workbookData: IWorkbookData,
  fromRecovery = false,
): void {
  const activeWorkbook = univerAPI.getActiveWorkbook();
  const previous = activeWorkbook?.save();
  if (activeWorkbook) {
    univerAPI.disposeUnit(activeWorkbook.getId());
  }

  try {
    const workbook = univerAPI.createWorkbook(workbookData);
    if (!fromRecovery && !workbookData.custom?.[IMPORTED_LAYOUT_CUSTOM_KEY]) {
      // 텍스트 파일의 줄바꿈 높이를 한 번에 예약합니다. 사용자 편집 이력은 비워 둡니다.
      const sheet = workbook.getActiveSheet();
      const range = sheet.getDataRange()?.getRange();
      if (range) queueRowAutoHeight(univerAPI, workbook.getId(), sheet.getSheetId(), [range]);
    }
    univerAPI.getFormula().executeCalculation();
  } catch (error) {
    const partial = univerAPI.getActiveWorkbook();
    if (partial) univerAPI.disposeUnit(partial.getId());
    if (previous) univerAPI.createWorkbook(previous);
    throw error;
  }
}

async function importFile(file: File): Promise<IWorkbookData> {
  const ext = getExtension(file.name);
  if (TEXT_FORMAT_EXTENSIONS.has(ext)) {
    return importDelimited(
      new Uint8Array(await file.arrayBuffer()),
      ext === "csv" ? "," : "\t",
      file.name,
    );
  }
  const { importExcelWithSheetJs } = await import("./xlsx-import");
  return importExcelWithSheetJs(file);
}

function normalizeSavePath(path: string): string {
  return getExtension(path) ? path : `${path}.xlsx`;
}

async function writeSnapshot(
  path: string,
  snapshot: IWorkbookData,
  activeSheetId: string,
): Promise<void> {
  const ext = getExtension(path);
  let bytes: Uint8Array;
  if (TEXT_FORMAT_EXTENSIONS.has(ext)) {
    const sheet = snapshot.sheets[activeSheetId];
    if (!sheet) throw new Error("저장할 시트를 찾을 수 없습니다.");
    const skipped = snapshot.sheetOrder.length - 1;
    const accepted = await confirm(
      `‘${sheet.name}’ 시트의 값만 ${ext.toUpperCase()} 파일로 저장합니다.\n` +
        (skipped > 0 ? `나머지 ${skipped}개 시트는 저장되지 않습니다.\n` : "") +
        "수식과 서식을 유지하려면 취소한 뒤 Excel 통합 문서(.xlsx)로 저장해 주세요.\n\n" +
        "텍스트는 한글을 읽을 수 있도록 UTF-8(BOM)으로 저장합니다.",
      {
        title: "텍스트 형식으로 저장",
        kind: "warning",
        okLabel: "현재 시트만 저장",
        cancelLabel: "취소",
      },
    );
    if (!accepted) throw new Error("cancelled");
    bytes = exportDelimited(snapshot, activeSheetId, ext === "csv" ? "," : "\t");
  } else if (ext === "xlsx") {
    const { exportWorkbookToXlsx } = await import("./xlsx-export");
    bytes = await exportWorkbookToXlsx(snapshot);
  } else {
    throw new Error("지원하지 않는 저장 형식입니다. .xlsx, .csv, .tsv 또는 .txt를 선택해 주세요.");
  }

  await allowDocumentPath(path);
  await invoke("write_document", bytes, {
    headers: { "x-document-path": encodeURIComponent(path) },
  });
}

export async function openSpreadsheet(
  univerAPI: FUniver,
): Promise<DocumentState> {
  const selected = await open({
    multiple: false,
    filters: OPEN_SPREADSHEET_FILTERS,
  });

  if (!selected || Array.isArray(selected)) {
    throw new Error("cancelled");
  }

  const file = await pathToFile(selected);
  const workbookData = await importFile(file);
  loadWorkbookData(univerAPI, workbookData);

  return { path: selected, dirty: false };
}

async function saveDocument(
  univerAPI: FUniver,
  currentPath: string | null,
  saveAs: boolean,
  preparedSnapshot?: IWorkbookData,
): Promise<DocumentState> {
  const workbook = univerAPI.getActiveWorkbook();
  if (!workbook) throw new Error("열린 통합 문서가 없습니다.");

  const activeSheetId = workbook.getActiveSheet().getSheetId();
  const snapshot = preparedSnapshot ?? workbook.save();
  const ext = currentPath ? getExtension(currentPath) : "";
  const warnings = snapshot.custom?.xlsxSaveWarnings;
  const protectOriginal = ext === "xlsx" && Array.isArray(warnings) && warnings.length > 0;
  if (protectOriginal) {
    const accepted = await confirm(
      "이 문서의 일부 요소는 저장할 때 달라지거나 사라질 수 있습니다.\n" +
      warnings.join(", ") + "\n\n원본을 보존하려면 사본으로 저장해 주세요.",
      { title: "원본 보호", kind: "warning", okLabel: "사본 저장", cancelLabel: "취소" },
    );
    if (!accepted) throw new Error("cancelled");
  }
  const suggestXlsx =
    ext === "xls" || (TEXT_FORMAT_EXTENSIONS.has(ext) && snapshot.sheetOrder.length > 1);
  let path = currentPath;

  if (!path || saveAs || suggestXlsx || protectOriginal) {
    const selected = await save({
      filters: SAVE_SPREADSHEET_FILTERS,
      defaultPath: protectOriginal && path
        ? path.replace(/\.xlsx$/i, " - 사본.xlsx")
        : suggestXlsx && path
        ? path.replace(/\.[^.]+$/, ".xlsx")
        : path ?? "새 통합문서.xlsx",
    });
    if (!selected) throw new Error("cancelled");
    path = normalizeSavePath(selected);
    if (protectOriginal && currentPath && documentPathKey(path) === documentPathKey(currentPath)) {
      throw new Error("원본 파일과 다른 이름을 선택해 주세요.");
    }
  }

  await writeSnapshot(path, snapshot, activeSheetId);
  if (TEXT_FORMAT_EXTENSIONS.has(getExtension(path)) && snapshot.sheetOrder.length > 1) {
    return { path, dirty: true, exportedSheetOnly: true };
  }
  // A copy made by this app no longer contains the unsupported original elements.
  if (protectOriginal) {
    const custom = workbook.getCustomMetadata?.();
    if (custom) workbook.setCustomMetadata?.({ ...custom, xlsxSaveWarnings: [] });
  }
  return { path, dirty: false };
}

export function saveSpreadsheet(
  univerAPI: FUniver,
  currentPath: string | null,
  snapshot?: IWorkbookData,
): Promise<DocumentState> {
  return saveDocument(univerAPI, currentPath, false, snapshot);
}

export function saveSpreadsheetAs(
  univerAPI: FUniver,
  currentPath: string | null,
  snapshot?: IWorkbookData,
): Promise<DocumentState> {
  return saveDocument(univerAPI, currentPath, true, snapshot);
}

export async function openPath(
  univerAPI: FUniver,
  path: string,
): Promise<DocumentState> {
  const file = await pathToFile(path);
  const workbookData = await importFile(file);
  loadWorkbookData(univerAPI, workbookData);
  return { path, dirty: false };
}

export function getWindowTitle(path: string | null, dirty: boolean): string {
  const prefix = dirty ? "● " : "";
  if (!path) {
    return `${prefix}${APP_NAME}`;
  }

  return `${prefix}${getFileName(path)} - ${APP_NAME}`;
}

const RECENT_FILES_FILE = "recent-files.json";
const MAX_RECENT_FILES = 10;

const historyDir = { baseDir: BaseDirectory.AppLocalData };

function normalizeHistory(entries: unknown): string[] {
  if (!Array.isArray(entries)) return [];
  const seen = new Set<string>();
  const paths: string[] = [];
  for (const path of entries) {
    if (
      typeof path !== "string" ||
      path.trim() !== path ||
      /[\x00-\x1f]/.test(path) ||
      !OPEN_SPREADSHEET_FILTERS[0].extensions.includes(getExtension(path))
    ) continue;
    const key = documentPathKey(path);
    if (seen.has(key)) continue;
    seen.add(key);
    paths.push(path);
    if (paths.length === MAX_RECENT_FILES) break;
  }
  return paths;
}

async function loadHistory(): Promise<string[]> {
  if (!(await exists(RECENT_FILES_FILE, historyDir))) return [];
  const text = await readTextFile(RECENT_FILES_FILE, historyDir);
  try {
    return normalizeHistory(JSON.parse(text));
  } catch {
    return [];
  }
}

// 최근 문서 파일의 읽기부터 갱신까지를 한 번에 잠근다. Web Locks가 없는 환경은
// 같은 창에서 요청한 순서만 보장한다.
let historyQueue = Promise.resolve();
function queueHistory<T>(action: () => Promise<T>): Promise<T> {
  if (globalThis.navigator?.locks) {
    return navigator.locks.request(RECENT_FILES_FILE, action);
  }
  const pending = historyQueue.then(action);
  historyQueue = pending.then(() => undefined, () => undefined);
  return pending;
}

export function readRecentFiles(): Promise<string[]> {
  return queueHistory(loadHistory).catch(() => []);
}

export function addRecentFile(path: string): Promise<string[]> {
  return queueHistory(async () => {
    const added = normalizeHistory([path]);
    let previous: string[];
    try {
      previous = await loadHistory();
    } catch {
      // 읽을 수 없었던 목록을 새 경로 하나로 덮어쓰지 않습니다.
      return added;
    }
    if (!added.length) return previous;
    const updated = normalizeHistory([path, ...previous]);
    try {
      await writeTextFile(RECENT_FILES_FILE, JSON.stringify(updated), historyDir);
    } catch {
      // 저장에 실패해도 현재 창에서는 방금 연 문서와 기존 목록을 유지합니다.
    }
    return updated;
  });
}

export function clearRecentFiles(): Promise<void> {
  return queueHistory(async () => {
    if (await exists(RECENT_FILES_FILE, historyDir)) {
      await remove(RECENT_FILES_FILE, historyDir);
    }
  });
}
