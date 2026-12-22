import test from "node:test";
import assert from "node:assert/strict";
import { clearMocks, mockIPC } from "@tauri-apps/api/mocks";
import { getWindowTitle, loadWorkbookData, saveSpreadsheet, saveSpreadsheetAs } from "../src/lib/files.ts";
import { createBlankWorkbook, DEFAULT_CELL_STYLE, setNewSheetDefaults } from "../src/lib/sheet-defaults.ts";
import { importDelimited } from "../src/lib/delimited.ts";

test("새 통합 문서와 추가 시트는 생성할 때부터 같은 열 수와 서식을 사용한다", () => {
  let initial;
  createBlankWorkbook({ createWorkbook(data) { initial = data; } }, "GichanExcel");
  const first = initial.sheets[initial.sheetOrder[0]];
  assert.equal(first.name, "Sheet1");
  const added = { columnCount: 20, rowCount: 1000 };
  setNewSheetDefaults(added);
  for (const sheet of [first, added]) {
    assert.equal(sheet.columnCount, 26);
    assert.deepEqual(sheet.defaultStyle, DEFAULT_CELL_STYLE);
  }
  assert.notEqual(first.defaultStyle, added.defaultStyle);
  const custom = { name: "세부 내역", columnCount: 33, defaultStyle: "original" };
  setNewSheetDefaults(custom);
  assert.deepEqual(custom, { name: "세부 내역", columnCount: 33, defaultStyle: "original" });
});

test("새 문서와 기존 파일의 창 제목에 GichanExcel과 수정 여부를 표시한다", () => {
  assert.equal(getWindowTitle(null, false), "GichanExcel");
  assert.equal(getWindowTitle(null, true), "● GichanExcel");
  assert.equal(getWindowTitle("C:\\자료\\정산.xlsx", false), "정산.xlsx - GichanExcel");
  assert.equal(getWindowTitle("C:\\자료\\정산.xlsx", true), "● 정산.xlsx - GichanExcel");
});

test("차트가 있으면 저장과 다른 이름으로 저장 모두 같은 경로를 거부한다", async (t) => {
  const path = "C:\\매출.xlsx";
  const snapshot = { sheetOrder: ["first"], custom: { xlsxSaveWarnings: ["차트"] } };
  const api = { getActiveWorkbook: () => ({
    getActiveSheet: () => ({ getSheetId: () => "first" }), save: () => snapshot,
  }) };
  globalThis.window = {};
  t.after(() => { clearMocks(); delete globalThis.window; });
  let confirmations = 0;
  mockIPC((cmd, args) => {
    if (cmd === "plugin:dialog|message") {
      assert.match(args.message, /차트/);
      confirmations++;
      return args.buttons.OkCancelCustom[0];
    }
    assert.equal(cmd, "plugin:dialog|save");
    assert.equal(args.options.defaultPath, "C:\\매출 - 사본.xlsx");
    return "c:/매출.XLSX";
  });
  for (const action of [saveSpreadsheet, saveSpreadsheetAs]) {
    await assert.rejects(action(api, path), /원본 파일과 다른 이름/);
  }
  assert.equal(confirmations, 2);
});

test("이미 계산한 스냅샷을 저장할 때는 전체 통합 문서를 다시 복제하지 않는다", async (t) => {
  const snapshot = importDelimited(new TextEncoder().encode('번호,금액\n001,1000'), ",", "정산.csv");
  const api = { getActiveWorkbook: () => ({
    getActiveSheet: () => ({ getSheetId: () => snapshot.sheetOrder[0] }),
    save: () => assert.fail("중복 복제"),
  }) };
  globalThis.window = {};
  t.after(() => { clearMocks(); delete globalThis.window; });
  let written;
  mockIPC((cmd, args) => {
    if (cmd === "plugin:dialog|message") return args.buttons.OkCancelCustom[0];
    if (cmd === "write_document") written = new TextDecoder().decode(args);
  });
  await saveSpreadsheet(api, "C:\\자료\\정산.csv", snapshot);
  assert.equal(written, "번호,금액\r\n001,1000");
});

test("불러오다 실패하면 직전 문서 내용을 되살린다", () => {
  const original = { id: "original", name: "2026년 12월" };
  const invalid = { id: "invalid" };
  let current = original;
  const api = {
    getActiveWorkbook: () => current && { getId: () => current.id, save: () => current },
    disposeUnit() { current = null; },
    createWorkbook(next) {
      current = next;
      if (next === invalid) throw new Error("invalid");
    },
  };
  assert.throws(() => loadWorkbookData(api, invalid), /invalid/);
  assert.deepEqual(current, original);
});

test("CSV의 줄바꿈 행은 실행 취소 이력이나 고정 높이 없이 한 번에 계산을 요청한다", () => {
  const data = importDelimited(new TextEncoder().encode('이름,비고\n가,"첫 줄\n둘째 줄"'), ",", "행.csv");
  const [id] = data.sheetOrder;
  assert.equal(data.sheets[id].columnCount, 26);
  assert.deepEqual(data.sheets[id].defaultStyle, DEFAULT_CELL_STYLE);
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
  const calls = [];
  const api = {
    getActiveWorkbook: () => null,
    createWorkbook: () => ({
      getId: () => data.id,
      getActiveSheet: () => ({ getSheetId: () => id, getDataRange: () => ({ getRange: () => range }) }),
    }),
    getFormula: () => ({ executeCalculation() {} }),
    syncExecuteCommand: (...args) => calls.push(args),
  };
  loadWorkbookData(api, data);
  loadWorkbookData(api, data, true);
  assert.equal(calls.length, 1);
  const [[command, params, options]] = calls;
  assert.equal(command, "sheet.operation.mark-dirty-row-auto-height");
  assert.equal(params.unitId, data.id);
  assert.equal(params.subUnitId, id);
  assert.deepEqual(params.ranges, [range]);
  assert.deepEqual(options, { onlyLocal: true });
});
