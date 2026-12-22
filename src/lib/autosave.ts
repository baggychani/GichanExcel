import { BaseDirectory } from "@tauri-apps/api/path";
import {
  exists,
  readDir,
  readTextFile,
  remove,
  rename,
  writeTextFile,
} from "@tauri-apps/plugin-fs";
import type { ICellData, IWorkbookData, IWorksheetData } from "@univerjs/core";
import { documentPathKey } from "./document-path";

const AUTOSAVE_FILE = "autosave.json";
const AUTOSAVE_CHANNEL = "gichan-excel-autosave-owner";
const appData = { baseDir: BaseDirectory.AppLocalData };
export const AUTOSAVE_IDLE_MS = 2_000;
export const AUTOSAVE_MAX_INTERVAL_MS = 60_000;

export interface AutoSaveRecord {
  path: string | null;
  ownerId?: string;
  savedAt: string;
  snapshot: IWorkbookData;
}

export interface RecoveryPoint extends AutoSaveRecord {
  fileName: string;
}

let writeChain: Promise<void> = Promise.resolve();

export function recoveryFileName(ownerId: string): string {
  if (!/^[a-z0-9_-]+$/i.test(ownerId)) throw new Error("잘못된 복구본 식별자입니다.");
  return "autosave." + ownerId + ".json";
}

// 큰 문서를 입력할 때마다 복제·직렬화하지 않고, 입력이 멈췄을 때와 닫기 직전에 대조합니다.
// 복구본은 아직 저장한 기준이 없으므로 직접 저장할 때까지 수정 상태입니다.
export function deferDocumentComparison(clean: string | null): boolean {
  return clean === null || clean.length >= 512 * 1024;
}

export async function writeAutoSave(record: AutoSaveRecord & { ownerId: string }): Promise<void> {
  const payload = JSON.stringify(record);
  const target = recoveryFileName(record.ownerId);
  const temp = target + ".tmp";
  writeChain = writeChain.catch(() => undefined).then(async () => {
    await writeTextFile(temp, payload, appData);
    await rename(temp, target, {
      oldPathBaseDir: BaseDirectory.AppLocalData,
      newPathBaseDir: BaseDirectory.AppLocalData,
    });
  });
  await writeChain;
}

function isRecoveryFile(name: string) {
  return name === AUTOSAVE_FILE || /^autosave\.[a-z0-9_-]+\.json$/i.test(name);
}

async function readRecord(fileName: string): Promise<AutoSaveRecord> {
  const record = JSON.parse(await readTextFile(fileName, appData)) as AutoSaveRecord;
  if (!record?.snapshot?.sheetOrder?.length || !record.snapshot.sheets ||
      !Number.isFinite(Date.parse(record.savedAt)) ||
      (record.path !== null && typeof record.path !== "string")) {
    throw new Error("복구본을 읽을 수 없습니다.");
  }
  return record;
}

export async function readRecoveryPoints(path: string | null, ownerId: string): Promise<RecoveryPoint[]> {
  const entries = await readDir("", appData);
  const candidates = entries.filter(entry => entry.isFile && isRecoveryFile(entry.name));
  const points = await Promise.all(candidates.map(async ({ name }) => {
    try {
      const record = await readRecord(name);
      if (path && (!record.path || documentPathKey(record.path) !== documentPathKey(path))) return null;
      if (record.ownerId && (record.ownerId === ownerId || await isAutoSaveOwnerActive(record.ownerId))) return null;
      return { ...record, fileName: name };
    } catch {
      // Preserve corrupt or locked files. One damaged file must not hide the rest.
      return null;
    }
  }));
  return points.filter((point): point is RecoveryPoint => point !== null)
    .sort((a, b) => Date.parse(b.savedAt) - Date.parse(a.savedAt));
}

export async function removeRecoveryPoint(point: RecoveryPoint): Promise<void> {
  if (!isRecoveryFile(point.fileName)) throw new Error("잘못된 복구본 이름입니다.");
  const latest = await readRecord(point.fileName);
  if (latest.ownerId === point.ownerId && latest.savedAt === point.savedAt && latest.path === point.path) {
    await remove(point.fileName, appData);
  }
}

export async function clearAutoSave(ownerId: string): Promise<void> {
  const target = recoveryFileName(ownerId);
  writeChain = writeChain.catch(() => undefined).then(async () => {
    for (const file of [target, target + ".tmp"]) {
      if (await exists(file, appData)) await remove(file, appData);
    }
  });
  await writeChain;
}

// Univer는 실행 취소 후에도 자동 행 높이, 미사용 스타일, 빈 유효성 검사 목록을
// 남깁니다. 비교에만 제외하고 실제 저장과 복구에는 원래 스냅샷을 사용합니다.
function comparableRows(rows: IWorksheetData["rowData"] = {}) {
  const result: IWorksheetData["rowData"] = {};
  for (const key in rows) {
    const { ah: _measured, ...row } = rows[key] ?? {};
    if (Object.keys(row).length) result[key] = row;
  }
  return result;
}

function comparableResources(resources: IWorkbookData["resources"] = []) {
  return resources.flatMap(resource => {
    if (resource.name !== "SHEET_DATA_VALIDATION_PLUGIN") return [resource];
    try {
      const rules = JSON.parse(resource.data || "{}");
      const entries = Object.entries(rules).filter(([, list]) => !Array.isArray(list) || list.length);
      return entries.length ? [{ ...resource, data: JSON.stringify(Object.fromEntries(entries)) }] : [];
    } catch {
      return [resource];
    }
  });
}

export function documentFingerprint(snapshot: IWorkbookData): string {
  const usedStyles = new Set<string>();
  const rememberStyle = (style: ICellData["s"]) => {
    if (typeof style === "string") usedStyles.add(style);
  };
  rememberStyle(snapshot.defaultStyle);
  const comparableCells = (cells: IWorksheetData["cellData"] = {}) => {
    let result = cells;
    for (const r in cells) {
      const row = cells[r];
      for (const c in row) {
        const cell = row[c];
        rememberStyle(cell?.s);
        // 수식 자체는 비교하되 비동기 재계산으로 갱신되는 값과 타입은 제외합니다.
        if (cell?.f) {
          if (result === cells) result = { ...cells };
          if (result[r] === row) result[r] = { ...row };
          const { v: _value, t: _type, ...formula } = cell;
          result[r][c] = formula;
        }
      }
    }
    return result;
  };
  const sheets = Object.entries(snapshot.sheets ?? {}).map(([sheetId, sheet]) => {
    rememberStyle(sheet.defaultStyle);
    for (const row in sheet.rowData) rememberStyle(sheet.rowData[Number(row)]?.s);
    for (const col in sheet.columnData) rememberStyle(sheet.columnData[Number(col)]?.s);
    return {
      id: sheetId,
      name: sheet.name ?? null,
      hidden: sheet.hidden,
      freeze: sheet.freeze,
      tabColor: sheet.tabColor,
      showGridlines: sheet.showGridlines,
      cellData: comparableCells(sheet.cellData),
      mergeData: sheet.mergeData ?? [],
      rowData: comparableRows(sheet.rowData),
      columnData: sheet.columnData ?? {},
      rowCount: sheet.rowCount ?? null,
      columnCount: sheet.columnCount ?? null,
      defaultColumnWidth: sheet.defaultColumnWidth,
      defaultRowHeight: sheet.defaultRowHeight,
      rightToLeft: sheet.rightToLeft,
      defaultStyle: sheet.defaultStyle ?? null,
    };
  });

  return JSON.stringify({
    sheetOrder: snapshot.sheetOrder ?? [],
    defaultStyle: snapshot.defaultStyle,
    styles: [...usedStyles].sort().map(id => [id, snapshot.styles?.[id]]),
    resources: comparableResources(snapshot.resources),
    sheets,
  });
}

type AutoSaveOwnerMessage =
  | {
      type: "autosave-owner-ping";
      ownerId: string;
      requestId: string;
    }
  | {
      type: "autosave-owner-pong";
      ownerId: string;
      requestId: string;
    };

export function announceAutoSaveOwner(ownerId: string): () => void {
  if (typeof BroadcastChannel === "undefined") {
    return () => undefined;
  }

  const channel = new BroadcastChannel(AUTOSAVE_CHANNEL);
  channel.addEventListener("message", (event: MessageEvent<AutoSaveOwnerMessage>) => {
    const message = event.data;
    if (message?.type !== "autosave-owner-ping" || message.ownerId !== ownerId) {
      return;
    }

    channel.postMessage({
      type: "autosave-owner-pong",
      ownerId,
      requestId: message.requestId,
    } satisfies AutoSaveOwnerMessage);
  });

  return () => channel.close();
}

export function isAutoSaveOwnerActive(
  ownerId: string,
  timeoutMs = 500,
): Promise<boolean> {
  if (typeof BroadcastChannel === "undefined") {
    return Promise.resolve(false);
  }

  return new Promise((resolve) => {
    const channel = new BroadcastChannel(AUTOSAVE_CHANNEL);
    const requestId = crypto.randomUUID();
    const timer = window.setTimeout(() => {
      channel.close();
      resolve(false);
    }, timeoutMs);

    channel.addEventListener("message", (event: MessageEvent<AutoSaveOwnerMessage>) => {
      const message = event.data;
      if (
        message?.type !== "autosave-owner-pong" ||
        message.ownerId !== ownerId ||
        message.requestId !== requestId
      ) {
        return;
      }

      window.clearTimeout(timer);
      channel.close();
      resolve(true);
    });

    channel.postMessage({
      type: "autosave-owner-ping",
      ownerId,
      requestId,
    } satisfies AutoSaveOwnerMessage);
  });
}
