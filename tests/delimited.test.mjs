import assert from "node:assert/strict";
import test from "node:test";
import { clearMocks, mockIPC } from "@tauri-apps/api/mocks";
import { CellValueType } from "@univerjs/core";
import { exportDelimited, importDelimited } from "../src/lib/delimited.ts";
import { saveSpreadsheet, saveSpreadsheetAs } from "../src/lib/files.ts";

const encode = (text) => new TextEncoder().encode(text);
const decode = (bytes) => new TextDecoder().decode(bytes);

test("한글 CSV에서 전화번호, 따옴표, 줄바꿈, 수식처럼 보이는 텍스트와 빈 열을 보존한다", () => {
  const text =
    '이름,전화번호,메모,코드,\r\n' +
    '김철수,01012345678,"서울, ""본사""\r\n2층",=1+1,\r\n' +
    '이영희,00001234,제주,0012,';
  const data = importDelimited(encode("\uFEFF" + text), ",", "연락처.csv");
  const [id] = data.sheetOrder;
  const { cellData } = data.sheets[id];
  assert.equal(cellData[0][0].v, "이름");
  assert.equal(cellData[1][1].v, "01012345678");
  assert.equal(cellData[1][2].v, '서울, "본사"\r\n2층');
  assert.deepEqual(cellData[1][3], { v: "=1+1", t: CellValueType.STRING });
  assert.deepEqual(exportDelimited(data, id, ","), encode("\uFEFF" + text));
});

test("기존 한국어 인코딩과 UTF-16 텍스트를 읽고 UTF-8 BOM으로 저장한다", () => {
  const legacy = Uint8Array.from([0xc7, 0xd1, 0xb1, 0xdb, 9, 48, 49]); // EUC-KR 한글\t01
  const unicode = Buffer.from("\uFEFF한글\t01", "utf16le");
  for (const bytes of [legacy, unicode, Buffer.from(unicode).swap16(), encode("한글\t01")]) {
    const data = importDelimited(bytes, "\t", "양식.txt");
    assert.deepEqual(exportDelimited(data, data.sheetOrder[0], "\t"), encode("\uFEFF한글\t01"));
  }
});

test("탭 구분과 빈 줄을 유지하고 셀 중간의 큰따옴표는 그대로 읽는다", () => {
  const data = importDelimited(encode('15"\t"가\t나"\n\n12\t34\n'), "\t", "길이.tsv");
  const [id] = data.sheetOrder;
  assert.equal(decode(exportDelimited(data, id, "\t")), '"15"""\t"가\t나"\r\n\t\r\n12\t34');
  const single = importDelimited(encode("1\n\n"), ",", "목록.csv");
  assert.equal(decode(exportDelimited(single, single.sheetOrder[0], ",")), '1\r\n""');
});

test("따옴표 형식이 어긋난 텍스트도 거부하지 않고 글자를 모두 읽는다", () => {
  const read = (text, delimiter) => {
    const data = importDelimited(encode(text), delimiter, "a");
    return Object.values(data.sheets[data.sheetOrder[0]].cellData).map((row) => Object.values(row).map((cell) => cell.v));
  };
  assert.deepEqual(read('"안녕" 하고 말했다\n"가"\t나', "\t"), [["안녕 하고 말했다"], ["가", "나"]]);
  assert.deepEqual(read('"a" ,b\n"c"d"e",f', ","), [["a ", "b"], ['cd"e"', "f"]]);
  assert.deepEqual(read('"" "x",1', ","), [[' "x"', "1"]]);
  assert.deepEqual(read('a,"b\nc,"d,e"', ","), [["a", "b\nc,d", 'e"']]);
  assert.deepEqual(read('a,"b\nc,d', ","), [["a", '"b'], ["c", "d"]]);
  assert.deepEqual(read('a,"', ","), [["a", '"']]);
});

test("깨진 인코딩과 계산되지 않은 수식을 조용히 버리지 않는다", () => {
  assert.throws(() => importDelimited(Uint8Array.from([239, 187, 191, 255]), ",", "a.csv"), /인코딩/);
  const data = { sheets: { a: { cellData: { 0: { 0: { f: "=1+2" } } } } } };
  assert.throws(() => exportDelimited(data, "a", ","), /계산/);
});

const twoSheets = {
  sheetOrder: ["first", "second"],
  sheets: {
    first: { name: "이전", cellData: { 0: { 0: { v: "이전 데이터" } } } },
    second: {
      name: "올해",
      cellData: {
        0: { 1: { p: { body: { dataStream: "가,나\r\n" } } } },
        2: { 0: { v: 0 }, 1: { f: "=2+3", v: 5 } },
      },
    },
  },
};

test("현재 시트의 서식 있는 문자열, 0, 수식 결과를 저장한다", () => {
  assert.equal(decode(exportDelimited(twoSheets, "second", ",")), ',"가,나"\r\n,\r\n0,5');
  assert.throws(() => exportDelimited(twoSheets, "missing", ","), /시트/);
});

function fakeUniver(snapshot) {
  return {
    getActiveWorkbook: () => ({
      getActiveSheet: () => ({ getSheetId: () => "second" }),
      save: () => snapshot,
    }),
  };
}

function mockDesktop(t, handleCommand) {
  globalThis.window = {};
  t.after(() => {
    clearMocks();
    delete globalThis.window;
  });
  mockIPC(handleCommand);
}

test("구형 .xls 및 시트를 추가한 CSV는 Ctrl+S로 원본을 덮어쓰지 않고 .xlsx를 제안한다", async (t) => {
  const suggested = [];
  mockDesktop(t, (cmd, args) => {
    assert.equal(cmd, "plugin:dialog|save");
    suggested.push(args.options.defaultPath);
    return null;
  });
  for (const path of ["C:\\업무.자료\\작년.XLS", "C:\\업무.자료\\올해.csv"]) {
    await assert.rejects(saveSpreadsheet(fakeUniver(twoSheets), path), /cancelled/);
  }
  assert.deepEqual(suggested, ["C:\\업무.자료\\작년.xlsx", "C:\\업무.자료\\올해.xlsx"]);
});

test("Ctrl+S와 다른 이름으로 저장 모두 텍스트 변환을 확인하고 취소하면 쓰지 않는다", async (t) => {
  const messages = [];
  mockDesktop(t, (cmd, args) => {
    if (cmd === "plugin:dialog|save") return "C:\\보고서.csv";
    assert.equal(cmd, "plugin:dialog|message");
    messages.push(args.message);
    return "취소";
  });
  const oneSheet = { ...twoSheets, sheetOrder: ["second"] };
  await assert.rejects(saveSpreadsheet(fakeUniver(oneSheet), "C:\\보고서.csv"), /cancelled/);
  await assert.rejects(saveSpreadsheetAs(fakeUniver(twoSheets), "C:\\보고서.xlsx"), /cancelled/);
  assert.equal(messages.length, 2);
  assert.match(messages[0], /UTF-8/);
  assert.match(messages[1], /올해.*\n나머지 1개 시트/);
});

test("다른 이름으로 저장에서 확인한 현재 시트의 바이트만 앱에 전달한다", async (t) => {
  const writes = [];
  mockDesktop(t, (cmd, args) => {
    if (cmd === "plugin:dialog|save") return "C:\\보고서.csv";
    if (cmd === "plugin:dialog|message") return args.buttons.OkCancelCustom[0];
    if (cmd === "allow_document_path") return;
    assert.equal(cmd, "write_document");
    writes.push(args);
  });
  const state = await saveSpreadsheetAs(fakeUniver(twoSheets), "C:\\보고서.xlsx");
  assert.equal(state.path, "C:\\보고서.csv");
  assert.equal(state.exportedSheetOnly, true);
  assert.equal(state.dirty, true);
  assert.deepEqual(writes, [encode('\uFEFF,"가,나"\r\n,\r\n0,5')]);
});
