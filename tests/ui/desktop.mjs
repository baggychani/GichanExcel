import assert from "node:assert/strict";
import { after, before } from "node:test";
import { chromium } from "playwright-core";
import { preview } from "vite";

// Exercise the production renderer, including the spreadsheet's keyboard listeners.
// All Tauri calls stay inside this page. No native file or dialog is touched.
function mockDesktop(history) {
  window.isTauri = true;
  window.removed = [];
  const files = new Map();
  const encode = text => new TextEncoder().encode(text);
  window.setHistoryFromAnotherWindow = entries => {
    files.set("recent-files.json", encode(JSON.stringify(entries)));
  };
  if (history.length) window.setHistoryFromAnotherWindow(history);
  for (const path of history) files.set(path, encode("이름\t금액\r\n식비\t32900"));
  const restart = sessionStorage.getItem("testRecovery");
  if (restart) files.set("autosave.json", encode(restart));
  const io = window.desktop = {
    files, open: null, save: null, failWrite: false, writes: 0, confirmations: [],
    snapshots: () => [...files.keys()].filter(k => /^autosave\..+\.json$/.test(k)),
  };
  window.__TAURI_EVENT_PLUGIN_INTERNALS__ = { unregisterListener() {} };
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "main" }, currentWebview: { label: "main" } },
    transformCallback: () => 1,
    unregisterCallback() {},
    async invoke(command, args, options) {
      switch (command) {
        case "plugin:event|listen": return args.handler;
        case "initial_open_file": return null;
        case "updater_configured": return false;
        case "plugin:dialog|open": return io.open;
        case "plugin:dialog|save": return io.save;
        case "plugin:dialog|message": return io.confirmations.shift();
        case "plugin:fs|read_dir": return [...files.keys()].map(name => ({ name, isFile: true }));
        case "plugin:fs|exists": return files.has(args.path);
        case "plugin:fs|read_text_file":
        case "plugin:fs|read_file":
          if (command === "plugin:fs|read_file") window.opened = args.path;
          if (!files.has(args.path)) throw new Error("파일이 없습니다.");
          return files.get(args.path).slice();
        case "plugin:fs|write_text_file":
          files.set(decodeURIComponent(options.headers.path), args.slice());
          break;
        case "plugin:fs|rename":
          files.set(args.newPath, files.get(args.oldPath));
          files.delete(args.oldPath);
          break;
        case "plugin:fs|remove":
          window.removed.push(args.path);
          files.delete(args.path);
          break;
        case "write_document":
          if (io.failWrite) throw new Error("저장하지 못했습니다.");
          files.set(decodeURIComponent(options.headers["x-document-path"]), args.slice());
          io.writes++;
          break;
      }
    },
  };
}

let server, browser;
before(async () => {
  server = await preview({ configFile: false, preview: { host: "127.0.0.1", port: 0 } });
  browser = await chromium.launch({ channel: "msedge" });
});
after(async () => {
  await browser?.close();
  await server?.close();
});

export async function openDesktop(t, { history = [], deviceScaleFactor = 1 } = {}) {
  const page = await browser.newPage({
    viewport: { width: 1280, height: 860 },
    deviceScaleFactor,
    locale: "ko-KR",
  });
  const errors = [];
  page.on("pageerror", e => errors.push(e.message));
  t.after(async () => {
    await page.close();
    assert.deepEqual(errors, []);
  });
  page.setDefaultTimeout(15000);
  await page.addInitScript(mockDesktop, history);
  await page.goto("http://127.0.0.1:" + server.httpServer.address().port);
  await page.locator(".app-actions:not([inert])").waitFor();
  assert.equal(await page.title(), "GichanExcel");
  return page;
}
