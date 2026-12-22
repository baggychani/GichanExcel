import assert from "node:assert/strict";
import test from "node:test";
import { clearMocks, mockIPC } from "@tauri-apps/api/mocks";
import { addRecentFile, clearRecentFiles, readRecentFiles } from "../src/lib/files.ts";

function mockHistory(t, entries) {
  globalThis.window = {};
  t.after(() => {
    clearMocks();
    delete globalThis.window;
  });
  const disk = { entries, fail: "" };
  mockIPC((command, args) => {
    if (command === "plugin:fs|" + disk.fail) throw new Error("접근 거부");
    if (command === "plugin:fs|write_text_file") {
      disk.entries = JSON.parse(new TextDecoder().decode(args));
      return;
    }
    assert.equal(args.path, "recent-files.json");
    if (command === "plugin:fs|exists") return disk.entries !== null;
    if (command === "plugin:fs|read_text_file") return new TextEncoder().encode(JSON.stringify(disk.entries));
    if (command === "plugin:fs|remove") {
      disk.entries = null;
      return;
    }
    assert.fail(command);
  });
  return disk;
}

test("최근 문서는 경로의 대소문자와 구분자를 무시하고 첫 표기를 유지한다", async (t) => {
  const paths = Array.from({ length: 12 }, (_, i) => "C:\\문서\\" + i + ".xlsx");
  const disk = mockHistory(t, [
    null, {}, 4, "", " ", "bad\0.csv", "문서.exe",
    "C:\\자료\\A.XLS", "c:/자료/a.xls", "\\\\서버\\공유\\B.csv", "//서버/공유/b.CSV",
    ...paths,
  ]);
  assert.deepEqual(await readRecentFiles(), ["C:\\자료\\A.XLS", "\\\\서버\\공유\\B.csv", ...paths.slice(0, 8)]);
  const expected = ["//서버/공유/b.csv", "C:\\자료\\A.XLS", ...paths.slice(0, 8)];
  assert.deepEqual(await addRecentFile("//서버/공유/b.csv"), expected);
  assert.deepEqual(await addRecentFile("  "), expected);
  assert.deepEqual(disk.entries, expected);
});

test("목록 쓰기에 실패해도 기존 경로를 유지하고 삭제 실패를 호출자에게 알린다", async (t) => {
  const disk = mockHistory(t, ["C:/a.xlsx"]);
  disk.fail = "write_text_file";
  assert.deepEqual(await addRecentFile("C:/b.tsv"), ["C:/b.tsv", "C:/a.xlsx"]);
  disk.fail = "remove";
  await assert.rejects(clearRecentFiles(), /접근 거부/);
  assert.deepEqual(await readRecentFiles(), ["C:/a.xlsx"]);
  disk.fail = "";
  await clearRecentFiles();
  assert.deepEqual(await readRecentFiles(), []);
});

test("읽기 실패 시 기존 기록을 덮어쓰지 않고, 연속 추가는 요청 순서대로 처리한다", async (t) => {
  const disk = mockHistory(t, ["C:/a.xlsx"]);
  disk.fail = "read_text_file";
  await addRecentFile("C:/b.txt");
  assert.deepEqual(disk.entries, ["C:/a.xlsx"]);
  disk.fail = "";
  await Promise.all([addRecentFile("C:/b.txt"), addRecentFile("C:/c.xlsx")]);
  assert.deepEqual(await readRecentFiles(), ["C:/c.xlsx", "C:/b.txt", "C:/a.xlsx"]);
});

test("다른 창에서 동시에 기록한 최근 문서가 누락되지 않는다", async (t) => {
  // 두 번째 웹뷰처럼 같은 파일에 접근하되 모듈의 작업 큐는 공유하지 않는다.
  const other = await import("../src/lib/files.ts?second-window");
  const disk = mockHistory(t, ["C:/old.xlsx"]);
  await Promise.all([addRecentFile("C:/one.csv"), other.addRecentFile("C:/two.xlsx")]);
  assert.deepEqual(disk.entries.slice(0, 2).sort(), ["C:/one.csv", "C:/two.xlsx"]);
  assert.equal(disk.entries[2], "C:/old.xlsx");
});
