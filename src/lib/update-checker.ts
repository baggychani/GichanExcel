import { invoke } from "@tauri-apps/api/core";
import { check, type Update } from "@tauri-apps/plugin-updater";

const LAST_CHECK = "gichan-excel:last-update-check";
const CHECK_INTERVAL = 12 * 60 * 60 * 1000;

export function shouldCheckNow(now = Date.now()): boolean {
  try {
    const last = Date.parse(localStorage.getItem(LAST_CHECK) ?? "");
    return !Number.isFinite(last) || now < last || now - last >= CHECK_INTERVAL;
  } catch {
    return true;
  }
}

// Only display short, plain-text changes. Older releases contained setup guides
// that were meant for the download page and are irrelevant in the app.
export function releaseNotes(body = ""): string[] {
  const items: string[] = [];
  let skip = false;
  for (const line of body.split(/\r?\n/)) {
    const text = line.trim();
    if (/^#+\s*/.test(text)) {
      skip = /설치|다운로드|install|download/i.test(text);
      continue;
    }
    if (skip || !text || /https?:\/\/|\.exe\b|^---|^</i.test(text)) continue;
    const item = text.replace(/^(?:[-+*]|\d+[.)])\s+/, "").replace(/[*~\x60]/g, "").trim();
    if (item) items.push(item.slice(0, 180));
    if (items.length === 6) break;
  }
  return items;
}

export async function checkForUpdate(): Promise<Update | null | "unconfigured"> {
  if (!await invoke<boolean>("updater_configured")) return "unconfigured";
  const update = await check({ timeout: 12_000 });
  try {
    localStorage.setItem(LAST_CHECK, new Date().toISOString());
  } catch {
    // The application can still update without browser storage.
  }
  return update;
}

export type InstallationStep =
  | { kind: "download"; percent?: number }
  | { kind: "verify" }
  | { kind: "install" };

export async function installUpdate(
  update: Pick<Update, "download" | "install">,
  report: (step: InstallationStep) => void,
  beforeInstall: () => Promise<boolean>,
): Promise<boolean> {
  let downloaded = 0;
  let total = 0;
  let lastPercent = -1;
  report({ kind: "download" });
  await update.download((event) => {
    if (event.event === "Started") total = event.data.contentLength ?? 0;
    if (event.event === "Progress" && total > 0) {
      downloaded += event.data.chunkLength;
      const percent = Math.min(100, Math.floor(downloaded * 100 / total));
      if (percent !== lastPercent) report({ kind: "download", percent });
      lastPercent = percent;
    }
    if (event.event === "Finished") report({ kind: "verify" });
  }, { timeout: 180_000 });

  // On Windows install() exits the app. All document checks must finish first.
  if (!await beforeInstall()) return false;
  report({ kind: "install" });
  await update.install({ restartAfterInstall: true });
  return true;
}
