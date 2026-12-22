import assert from "node:assert/strict";
import test from "node:test";
import { BooleanNumber, CellValueType, Workbook } from "@univerjs/core";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "@progress/jszip-esm";
import ExcelJS from "exceljs";
import * as XLSX from "xlsx";
import { exportWorkbookToXlsx } from "../src/lib/xlsx-export.ts";
import { importExcelWithSheetJs } from "../src/lib/xlsx-import.ts";
import { DEFAULT_CELL_STYLE } from "../src/lib/sheet-defaults.ts";

globalThis.DOMParser = DOMParser;

test("새 문서 셀은 맑은 고딕 11pt로 저장하고 직접 고른 글꼴은 그대로 둔다", async () => {
  const bytes = await exportWorkbookToXlsx({
    sheetOrder: ["a"],
    sheets: {
      a: {
        name: "매출", defaultStyle: "default",
        cellData: { 0: { 0: { v: "기본값" }, 1: { v: "직접 지정", s: { ff: "Batang", fs: 14 } } } },
      },
    },
    styles: { default: DEFAULT_CELL_STYLE },
  });
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(bytes);
  const sheet = output.getWorksheet("매출");
  assert.equal(sheet.getCell("A1").font.name, "Malgun Gothic");
  assert.equal(sheet.getCell("A1").font.size, 11);
  assert.equal(sheet.getCell("B1").font.name, "Batang");
  assert.equal(sheet.getCell("B1").font.size, 14);
});

test("반복 사용한 셀 서식은 시트마다 다른 기본 글꼴과 인라인 서식을 섞지 않는다", async () => {
  const sheet = (name, ff) => ({
    name, defaultStyle: { ff, fs: 11 },
    cellData: {
      0: { 0: { v: "기본" }, 1: { v: 42, s: "cost" }, 2: { v: 3, s: { ff: "Arial" } } },
      1: { 0: { v: 12 }, 1: { v: 24, s: "cost" }, 2: { v: 4, s: { ff: "Batang" } } },
    },
  });
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await exportWorkbookToXlsx({
    sheetOrder: ["a", "b"],
    sheets: { a: sheet("제품", "Gulim"), b: sheet("서비스", "Malgun Gothic") },
    styles: { cost: { n: { pattern: "#,##0" } } },
  }));
  for (const [name, ff] of [["제품", "Gulim"], ["서비스", "Malgun Gothic"]]) {
    const saved = output.getWorksheet(name);
    for (const ref of ["A1", "A2", "B1", "B2"]) assert.equal(saved.getCell(ref).font.name, ff);
    for (const ref of ["B1", "B2"]) assert.equal(saved.getCell(ref).numFmt, "#,##0");
    assert.equal(saved.getCell("C1").font.name, "Arial");
    assert.equal(saved.getCell("C2").font.name, "Batang");
  }
});

async function editWorkbook(source) {
  const file = new File([await source.xlsx.writeBuffer()], "가계부.xlsx");
  const model = new Workbook(await importExcelWithSheetJs(file), console);
  try {
    model.ensureActiveSheet();
    return model.save();
  } finally {
    model.dispose();
  }
}

async function readOutput(snapshot) {
  return XLSX.read(await exportWorkbookToXlsx(snapshot), {
    type: "array", cellNF: true, cellStyles: true, sheetStubs: true,
  });
}

test("5만 행 시트의 떨어진 셀과 수식, 부분 서식 경고를 읽는다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("Sheet1");
  sheet.getCell("A1").value = { richText: [{ text: "매출", font: { italic: true } }] };
  sheet.getCell("D50001").value = 5;
  sheet.getCell("L50001").value = { formula: "D50001*200", result: 1000 };
  sheet.getCell("L50001").numFmt = "#,##0";
  const snapshot = await editWorkbook(source);
  const last = snapshot.sheets[snapshot.sheetOrder[0]].cellData[50000];
  assert.equal(last[3].v, 5);
  assert.equal(last[11].f, "=D50001*200");
  assert.equal(last[11].v, 1000);
  assert.equal(snapshot.styles[last[11].s].n.pattern, "#,##0");
  assert.ok(snapshot.custom.xlsxSaveWarnings.includes("셀 안의 부분 서식"));
});

test("여러 시트를 열고 다시 저장해도 원본 기본 글꼴과 빈 열 너비, 행 높이, 줄바꿈이 남는다", async () => {
  const source = new ExcelJS.Workbook();
  for (const [name, width] of [["시트1", 21], ["sHeEt2", 34]]) {
    const sheet = source.addWorksheet(name);
    sheet.getCell("A1").value = "기본 글꼴";
    sheet.getCell("A2").value = "명시한 글꼴";
    sheet.getCell("A2").font = { name: "Batang", size: 15 };
    sheet.getCell("A2").alignment = { wrapText: true };
    sheet.getColumn(30).width = width;
    sheet.getRow(2).height = 39;
  }
  const zip = await new JSZip().loadAsync(await source.xlsx.writeBuffer());
  const styles = await zip.file("xl/styles.xml").async("text");
  zip.file("xl/styles.xml", styles.replace('name val="Calibri"', 'name val="Gulim"'));
  const file = new File([await zip.generateAsync({ type: "uint8array" })], "서식.xlsx");
  const snapshot = await importExcelWithSheetJs(file);
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await exportWorkbookToXlsx(snapshot));
  for (const id of snapshot.sheetOrder) {
    const sheet = snapshot.sheets[id];
    assert.equal(sheet.defaultStyle.ff, "Gulim");
    assert.equal(sheet.columnCount, 30);
    const saved = output.getWorksheet(sheet.name);
    assert.equal(saved.getColumn(30).width, source.getWorksheet(sheet.name).getColumn(30).width);
    assert.equal(saved.getRow(2).height, 39);
    assert.equal(saved.getCell("A1").font.name, "Gulim");
    assert.equal(saved.getCell("A2").font.name, "Batang");
    assert.equal(saved.getCell("A2").font.size, 15);
    assert.equal(saved.getCell("A2").alignment.wrapText, true);
  }
});

test("숨긴 시트와 연속 공백을 포함한 시트 참조, 빈 캐시 수식을 보존한다", async () => {
  const source = new ExcelJS.Workbook();
  const details = source.addWorksheet("월별  매출", { state: "hidden" });
  details.getCell("B1").value = "001234";
  source.addWorksheet("단가", { state: "veryHidden" }).getCell("A1").value = 70;
  const summary = source.addWorksheet("요약");
  summary.getCell("A1").value = { formula: "'월별  매출'!B1" };
  summary.getCell("A2").value = { formula: "단가!A1-70", result: 0 };

  const snapshot = await editWorkbook(source);
  assert.deepEqual(snapshot.custom.xlsxSaveWarnings, []);
  const sheets = snapshot.sheetOrder.map((id) => snapshot.sheets[id]);
  assert.deepEqual(sheets.map((s) => s.hidden), [1, 1, 0]);
  const result = await readOutput(snapshot);
  assert.deepEqual(result.SheetNames, ["월별  매출", "단가", "요약"]);
  assert.deepEqual(result.Workbook.Sheets.map((s) => s.Hidden), [1, 2, 0]);
  assert.equal(result.Sheets["월별  매출"].B1.v, "001234");
  assert.equal(result.Sheets["요약"].A1.f, "'월별  매출'!B1");
  assert.equal(result.Sheets["요약"].A2.v, 0);

  sheets[1].hidden = BooleanNumber.FALSE;
  assert.equal((await readOutput(snapshot)).Workbook.Sheets[1].Hidden, 0);
});

test("1900년과 1904년 통합 문서의 날짜, 시간, 경과 시간과 일반 숫자를 구분한다", async () => {
  const date = Date.UTC(2025, 2, 16, 12);
  const expected = (date - Date.UTC(1899, 11, 30)) / 86400000;
  for (const date1904 of [false, true]) {
    const source = new ExcelJS.Workbook();
    source.properties.date1904 = date1904;
    const sheet = source.addWorksheet("일정");
    sheet.getCell("A1").value = new Date(date);
    sheet.getCell("A1").numFmt = "yyyy-mm-dd hh:mm";
    sheet.getCell("B1").value = 0.5;
    sheet.getCell("B1").numFmt = "hh:mm";
    sheet.getCell("C1").value = 3;
    sheet.getCell("C1").numFmt = "[h]:mm:ss";
    sheet.getCell("D1").value = 12000;
    sheet.getCell("E1").value = { formula: "A1+1", result: new Date(date + 86400000) };
    sheet.getCell("E1").numFmt = "yyyy-mm-dd";
    const snapshot = await editWorkbook(source);
    const row = snapshot.sheets[snapshot.sheetOrder[0]].cellData[0];
    assert.deepEqual(Object.values(row).map((c) => c.v), [expected, 0.5, 3, 12000, expected + 1]);
    row[0].v += 1;
    const result = await readOutput(snapshot);
    assert.equal(result.Workbook.WBProps.date1904, date1904);
    assert.equal(result.Sheets["일정"].A1.w, "2025-03-17 12:00");
    assert.equal(result.Sheets["일정"].B1.v, 0.5);
    assert.equal(result.Sheets["일정"].C1.v, 3);
    assert.equal(result.Sheets["일정"].D1.v, 12000);
    assert.equal(result.Sheets["일정"].E1.w, "2025-03-17");
  }
});

test("Excel용 함수 접두어는 원래 수식에만 복원하고 편집된 수식은 그대로 저장한다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("조회");
  const original = '_xlfn.XLOOKUP(A1,D1:D3,E1:E3,"_xlfn.TEST()")';
  sheet.getCell("A1").value = 7;
  sheet.getCell("B1").value = { formula: original, result: 1000 };
  sheet.getCell("B2").value = { formula: original, result: 1000 };
  const snapshot = await editWorkbook(source);
  const cells = snapshot.sheets[snapshot.sheetOrder[0]].cellData;
  assert.equal(cells[0][1].f, '=XLOOKUP(A1,D1:D3,E1:E3,"_xlfn.TEST()")');
  cells[1][1].f = "=A1+3";
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await exportWorkbookToXlsx(snapshot));
  assert.equal(output.getWorksheet("조회").getCell("B1").formula, original);
  assert.equal(output.getWorksheet("조회").getCell("B2").formula, "A1+3");
});

test("참조가 바뀌거나 새로 입력한 최신 함수에도 Excel용 접두어를 붙인다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("조회");
  sheet.getCell("A1").value = 7;
  const formulas = {
    B1: "_xlfn.XLOOKUP(A1,D1:D3,E1:E3)",
    B2: "SUM(_xlfn._xlws.FILTER(D1:D3,E1:E3>_xlfn.IFS(A1>1,2)))",
    B3: "_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)",
  };
  for (const [address, formula] of Object.entries(formulas)) sheet.getCell(address).value = { formula, result: 1 };
  const snapshot = await editWorkbook(source);
  const { cellData } = snapshot.sheets[snapshot.sheetOrder[0]];
  // 행을 삽입하면 Univer는 f의 참조만 바꾸고 xf는 그대로 둡니다.
  for (const row of [0, 1, 2]) cellData[row][1].f = cellData[row][1].f.replace(/([ADE])(\d)/g, (_, c, r) => c + (+r + 1));
  cellData[0][5] = { f: '=xlookup("IFS(",\'DAYS(\'!A1:A3,표[DAYS(일)])+NETWORKDAYS.INTL(A1,A2)', v: 1 };
  cellData[0][6] = { f: "=CONCAT(A1)", si: "fill", v: 1 };
  cellData[1][6] = { si: "fill", v: 1 };
  cellData[2][6] = { f: "=LET(x,1,x)", v: 1 };
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await exportWorkbookToXlsx(snapshot));
  const formula = (address) => output.getWorksheet("조회").getCell(address).formula;
  assert.equal(formula("B1"), "_xlfn.XLOOKUP(A2,D2:D4,E2:E4)");
  assert.equal(formula("B2"), "SUM(_xlfn._xlws.FILTER(D2:D4,E2:E4>_xlfn.IFS(A2>1,2)))");
  assert.equal(formula("B3"), "_xlfn.LET(_xlpm.x,A2,_xlpm.x+1)");
  assert.equal(formula("F1"), '_xlfn.xlookup("IFS(",\'DAYS(\'!A1:A3,표[DAYS(일)])+NETWORKDAYS.INTL(A1,A2)');
  assert.equal(formula("G1"), "_xlfn.CONCAT(A1)");
  assert.equal(formula("G2"), "_xlfn.CONCAT(A2)");
  assert.equal(formula("G3"), "LET(x,1,x)");
});

test("열 너비와 틀 고정을 유지하고 글자색과 배경색을 구분한다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("서식");
  sheet.views = [{ state: "frozen", xSplit: 1, ySplit: 2, showGridLines: false }];
  sheet.getColumn(1).width = 14.88;
  sheet.getColumn(2).width = 34;
  sheet.getColumn(3).hidden = true;
  sheet.getCell("A1").value = "합계";
  sheet.getCell("A1").font = { color: { theme: 4 } };
  sheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { theme: 0 } };
  sheet.getCell("B1").value = 37;
  sheet.getCell("B1").numFmt = "00000";
  sheet.mergeCellsWithoutStyle("A2:C2");
  sheet.getCell("A2").value = "제목";
  sheet.getCell("A2").border = { left: { style: "thin" } };
  sheet.getCell("C2").border = { right: { style: "thick" } };
  const snapshot = await editWorkbook(source);
  assert.deepEqual(snapshot.custom.xlsxSaveWarnings, []);
  assert.deepEqual(snapshot.sheets[snapshot.sheetOrder[0]].freeze, {
    startColumn: 1, startRow: 2, xSplit: 1, ySplit: 2,
  });
  snapshot.sheets[snapshot.sheetOrder[0]].columnData[1].w = 210;
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await exportWorkbookToXlsx(snapshot));
  const result = output.getWorksheet("서식");
  assert.equal(result.views[0].xSplit, 1);
  assert.equal(result.views[0].ySplit, 2);
  assert.equal(result.views[0].showGridLines, false);
  assert.equal(result.getColumn(1).width, 14.88);
  assert.equal(result.getColumn(2).width, 30);
  assert.equal(result.getColumn(3).hidden, true);
  assert.equal(result.getCell("A1").font.color.argb, "FF4F81BD");
  assert.equal(result.getCell("A1").fill.fgColor.argb, "FFFFFFFF");
  assert.equal(result.getCell("B1").numFmt, "00000");
  assert.equal(result.getCell("C2").master.address, "A2");
  assert.equal(result.getCell("C2").border.right.style, "thick");
});

test("공유 수식의 상대·절대 참조, 논리값과 여러 줄 텍스트를 저장한다", async () => {
  const snapshot = {
    sheetOrder: ["a"],
    sheets: { a: { name: "비용", cellData: {
      0: {
        0: { si: "group1", v: 0 },
        1: { t: CellValueType.BOOLEAN, v: "FALSE" },
        2: { p: { body: { dataStream: "첫 줄\r둘째 줄\r\n" } } },
      },
      1: {
        1: { si: "group1", f: '=SUM(C2,$D$2,"A1")', v: 7 },
        2: { t: CellValueType.BOOLEAN, v: 1 },
      },
      2: { 2: { si: "group1", t: CellValueType.BOOLEAN, v: 0 } },
    } } },
  };
  const { Sheets } = await readOutput(snapshot);
  const sheet = Sheets["비용"];
  assert.equal(sheet.A1.f, 'SUM(B1,$D$2,"A1")');
  assert.equal(sheet.A1.v, 0);
  assert.equal(sheet.B1.v, false);
  assert.equal(sheet.C1.v, "첫 줄\n둘째 줄");
  assert.equal(sheet.C2.v, true);
  assert.equal(sheet.C3.f, 'SUM(D3,$D$2,"A1")');
  assert.equal(sheet.C3.v, false);
  delete snapshot.sheets.a.cellData[1][1];
  await assert.rejects(exportWorkbookToXlsx(snapshot), /A1 셀의 원본 수식/);
});

test("같은 모양의 Excel 오류와 일반 문자열을 구분하고 수정된 값도 반영한다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("계산");
  sheet.getCell("A1").value = { error: "#N/A" };
  sheet.getCell("B1").value = "#N/A";
  sheet.getCell("C1").value = { formula: "1/0", result: { error: "#DIV/0!" } };
  sheet.getCell("D1").value = { error: "#N/A" };
  const snapshot = await editWorkbook(source);
  snapshot.sheets[snapshot.sheetOrder[0]].cellData[0][3].v = "수정";
  const result = (await readOutput(snapshot)).Sheets["계산"];
  assert.equal(result.A1.t, "e");
  assert.equal(result.B1.t, "s");
  assert.equal(result.C1.t, "e");
  assert.equal(result.C1.f, "1/0");
  assert.equal(result.D1.v, "수정");
});

test("저장할 수 없는 그림, 표, 메모와 여러 시트의 규칙을 중복 없이 알린다", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("상세");
  const imageId = source.addImage({
    extension: "png",
    base64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
  });
  sheet.addImage(imageId, "C1:D3");
  sheet.addTable({
    name: "PriceTable", ref: "A1", columns: [{ name: "금액" }], rows: [[1000], [2000]],
  });
  sheet.getCell("A2").note = "결제 확인";
  sheet.addConditionalFormatting({
    ref: "A2:A3",
    rules: [{ type: "cellIs", operator: "greaterThan", formulae: [1000], style: { font: { italic: true } } }],
  });
  for (const tab of [sheet, source.addWorksheet("조회")]) {
    tab.getCell("B2").dataValidation = { type: "list", formulae: ['"완료,예정"'] };
  }
  const { custom } = await editWorkbook(source);
  assert.deepEqual(custom.xlsxSaveWarnings.sort(), [
    "그림", "표", "메모 및 댓글", "조건부 서식", "데이터 유효성 검사",
  ].sort());
});
