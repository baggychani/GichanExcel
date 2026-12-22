import assert from "node:assert/strict";
import test from "node:test";
import {
  clearAutoSave, deferDocumentComparison, documentFingerprint, readRecoveryPoints, recoveryFileName, removeRecoveryPoint, writeAutoSave,
} from "../src/lib/autosave.ts";

const snapshot = { sheetOrder: ["a"], sheets: { a: { name: "매출", cellData: {} } } };

test("큰 문서는 입력 중 전체 대조를 미뤄도 유휴 시 마지막 행의 변경과 원복을 판별한다", () => {
  assert.equal(deferDocumentComparison(documentFingerprint(snapshot)), false);
  assert.equal(deferDocumentComparison(null), true);
  const cellData = {};
  for (let row = 0; row <= 50000; row++) cellData[row] = { 0: { v: row } };
  const book = { ...snapshot, sheets: { a: { ...snapshot.sheets.a, cellData } } };
  const clean = documentFingerprint(book);
  assert.equal(deferDocumentComparison(clean), true);
  cellData[50000][0].v = "변경";
  assert.notEqual(documentFingerprint(book), clean);
  cellData[50000][0].v = 50000;
  assert.equal(documentFingerprint(book), clean);
});

test("자동 높이·남은 스타일·빈 유효성 검사 목록과 재계산 결과는 수정으로 보지 않는다", () => {
  const initial = documentFingerprint(snapshot);
  const validation = rules => [{ name: "SHEET_DATA_VALIDATION_PLUGIN", data: JSON.stringify({ a: rules }) }];
  const afterUndo = {
    ...snapshot, styles: { tmp: { bl: 1 } }, resources: validation([]),
    sheets: { a: { ...snapshot.sheets.a, rowData: { 0: { ah: 24 } } } },
  };
  assert.equal(documentFingerprint(afterUndo), initial);
  assert.notEqual(documentFingerprint({ ...afterUndo, resources: validation([{ uid: "rule" }]) }), initial);
  const formula = (value, expression, bold, height) => ({
    ...snapshot, styles: { active: { bl: bold } },
    sheets: { a: { cellData: { 0: { 0: { f: expression, t: 2, v: value, s: "active" } } },
      rowData: { 0: { h: height, ah: 24 } } } },
  });
  const before = formula(2, "=1+1", 1, 40);
  const clean = documentFingerprint(before);
  assert.equal(documentFingerprint(formula(3, "=1+1", 1, 40)), clean);
  assert.notEqual(documentFingerprint(formula(2, "=2", 1, 40)), clean);
  assert.notEqual(documentFingerprint(formula(2, "=1+1", 0, 40)), clean);
  assert.notEqual(documentFingerprint(formula(2, "=1+1", 1, 56)), clean);
  assert.deepEqual(before, formula(2, "=1+1", 1, 40));
});

test("숨김, 틀 고정, 메모 변경도 저장 대상으로 인식한다", () => {
  const clean = documentFingerprint(snapshot);
  for (const change of [{ hidden: 1 }, { freeze: { ySplit: 1 } }]) {
    assert.notEqual(documentFingerprint({ ...snapshot, sheets: { a: { ...snapshot.sheets.a, ...change } } }), clean);
  }
  assert.notEqual(documentFingerprint({ ...snapshot, resources: [{ name: "note", data: "내용" }] }), clean);
  assert.throws(() => recoveryFileName("../out"));
});

test("각 창의 복구본을 격리하고 구버전 복구본과 손상된 파일을 보호한다", async (t) => {
  const record = { path: "C:\\자료\\매출.XLSX", savedAt: "2026-01-01T10:00:00Z", snapshot };
  const files = new Map([
    ["autosave.json", JSON.stringify(record)], ["autosave.bad.json", "{"], ["recent-files.json", "[]"],
  ]);
  const original = globalThis.BroadcastChannel;
  globalThis.BroadcastChannel = undefined;
  t.after(() => { delete globalThis.window; globalThis.BroadcastChannel = original; });
  globalThis.window = { __TAURI_INTERNALS__: {
    async invoke(cmd, args, options) {
      switch (cmd) {
        case "plugin:fs|exists": return files.has(args.path);
        case "plugin:fs|remove": return files.delete(args.path);
        case "plugin:fs|read_dir": return Array.from(files.keys(), name => ({ name, isFile: true }));
        case "plugin:fs|read_text_file": return new TextEncoder().encode(files.get(args.path));
        case "plugin:fs|write_text_file":
          files.set(decodeURIComponent(options.headers.path), new TextDecoder().decode(args));
          break;
        case "plugin:fs|rename":
          files.set(args.newPath, files.get(args.oldPath));
          files.delete(args.oldPath);
          break;
        default: assert.fail(cmd);
      }
    },
  } };
  await Promise.all([
    writeAutoSave({ ...record, ownerId: "window-1" }),
    writeAutoSave({ ...record, path: "보고서.xlsx", ownerId: "window-2" }),
  ]);
  await clearAutoSave("window-1");
  assert.equal(files.has("autosave.window-1.json"), false);
  assert.equal(files.has("autosave.window-2.json"), true);
  const filtered = await readRecoveryPoints(record.path, "new");
  assert.deepEqual(filtered.map(point => point.fileName), ["autosave.json"]);
  assert.deepEqual(await readRecoveryPoints("c:/자료/매출.xlsx", "new"), filtered);
  assert.deepEqual(await readRecoveryPoints("c:/다른 폴더/매출.xlsx", "new"), []);
  assert.equal(filtered[0].path, record.path);
  assert.equal((await readRecoveryPoints(null, "new")).length, 2);
  files.set("autosave.json", JSON.stringify({ ...record, savedAt: "2026-01-02T10:00:00Z" }));
  await removeRecoveryPoint(filtered[0]);
  assert.ok(files.has("autosave.json"));
  await removeRecoveryPoint((await readRecoveryPoints(record.path, "new"))[0]);
  assert.ok(!files.has("autosave.json"));
  assert.ok(files.has("autosave.bad.json"));
  assert.ok(files.has("recent-files.json"));
});
