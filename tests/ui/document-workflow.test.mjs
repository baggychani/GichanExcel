import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import { openDesktop } from "./desktop.mjs";

// The spreadsheet is canvas-rendered. Locate its visible grid, then click
// within the first column using the default header and row dimensions.
async function firstColumn(page, index, text, commit = true) {
  const grid = page.locator('canvas[id^="univer-sheet-main-canvas"]:visible');
  await grid.click({ position: { x: 80, y: 31 + index * 24 } });
  await page.keyboard.type(text);
  if (commit) await page.keyboard.press("Enter");
}

async function readSavedBook(page, count) {
  await page.waitForFunction(n => window.desktop.writes === n, count);
  await page.locator(".app-actions:not([inert])").waitFor();
  const bytes = await page.evaluate(() => Array.from(window.desktop.files.get(window.desktop.save)));
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(Buffer.from(bytes));
  return book;
}

test("셀 입력과 서식 변경을 되돌리면 새 문서에 수정 표시와 불필요한 저장 확인이 남지 않는다", async t => {
  const page = await openDesktop(t);
  await firstColumn(page, 0, "123");
  const dirty = page.locator(".unsaved-label");
  await dirty.waitFor();
  await page.keyboard.press("Control+z");
  await dirty.waitFor({ state: "hidden" });
  await page.keyboard.press("Control+y");
  await dirty.waitFor();
  await page.keyboard.press("Control+z");
  await dirty.waitFor({ state: "hidden" });
  await page.keyboard.press("Control+b");
  await dirty.waitFor();
  await page.keyboard.press("Control+z");
  await dirty.waitFor({ state: "hidden" });
  assert.equal(await page.title(), "GichanExcel");
  await page.keyboard.press("Control+n");
  await page.locator(".app-status-message").filter({ hasText: "준비" }).waitFor();
  assert.equal(await page.locator("dialog[open]").count(), 0);
});

test("수식을 저장하고 실제 XLSX를 다시 열어 다른 이름으로 저장해도 값과 수식이 유지된다", async t => {
  const page = await openDesktop(t);
  await firstColumn(page, 0, "123");
  await firstColumn(page, 1, "321");
  await firstColumn(page, 2, "=SUM(A1:A2)");
  await page.evaluate(() => { desktop.open = desktop.save = "C:/자료/합계.xlsx"; });
  await page.keyboard.press("Control+s");
  const original = await readSavedBook(page, 1);
  assert.deepEqual(original.worksheets[0].getCell("A3").value, { formula: "SUM(A1:A2)", result: 444 });
  await page.keyboard.press("Control+n");
  await page.locator(".app-document").getByText("새 통합 문서").waitFor();
  await page.keyboard.press("Control+o");
  await page.getByText("파일을 열었습니다.", { exact: true }).waitFor();
  assert.equal(await page.title(), "합계.xlsx - GichanExcel");
  await page.evaluate(() => { desktop.save = "C:/자료/복사.xlsx"; });
  await page.keyboard.press("Control+Shift+s");
  const copy = await readSavedBook(page, 2);
  assert.equal(copy.worksheets[0].getCell("A1").value, 123);
  assert.equal(copy.worksheets[0].getCell("A2").value, 321);
  assert.deepEqual(copy.worksheets[0].getCell("A3").value, { formula: "SUM(A1:A2)", result: 444 });
  assert.equal(await page.title(), "복사.xlsx - GichanExcel");
});

test("저장한 뒤 시트를 다시 클릭하지 않아도 이어서 입력할 수 있다", async t => {
  const page = await openDesktop(t);
  await page.evaluate(() => { desktop.save = "C:/자료/이어쓰기.xlsx"; });
  await firstColumn(page, 0, "11");
  await page.keyboard.press("Control+s");
  await readSavedBook(page, 1);
  await page.keyboard.type("22");
  await page.keyboard.press("Enter");
  await page.locator(".unsaved-label").waitFor();
  await page.getByRole("button", { name: "저장", exact: true }).click();
  await readSavedBook(page, 2);
  await page.keyboard.type("33");
  await page.keyboard.press("Enter");
  await page.locator(".unsaved-label").waitFor();
  await page.keyboard.press("Control+s");
  const saved = await readSavedBook(page, 3);
  assert.deepEqual([1, 2, 3].map(row => saved.worksheets[0].getCell(row, 1).value), [11, 22, 33]);
});

test("Alt+Enter로 줄을 바꾼 셀도 구분자를 찾아 열로 분할한다", async t => {
  const page = await openDesktop(t);
  await firstColumn(page, 0, "a b", false);
  await page.keyboard.press("Alt+Enter");
  await page.keyboard.type("c d");
  await page.keyboard.press("Enter");
  await page.keyboard.press("ArrowUp");
  await page.getByRole("tab", { name: "데이터", exact: true }).click();
  await page.getByRole("button", { name: "텍스트를 열로 분할", exact: true }).click();
  await page.getByRole("dialog", { name: "텍스트를 열로 분할" }).getByRole("button", { name: "적용" }).click();
  await page.getByText(/범위를 열로 분할했습니다/).waitFor();
  await page.evaluate(() => { desktop.save = "C:/자료/분할.xlsx"; });
  await page.keyboard.press("Control+s");
  const saved = await readSavedBook(page, 1);
  assert.deepEqual([1, 2, 3].map(column => saved.worksheets[0].getCell(1, column).value), ["a", "b\nc", "d"]);
});

test("편집 중 저장 취소·쓰기 실패와 새 문서 취소 뒤에도 입력한 값을 다시 저장할 수 있다", async t => {
  const page = await openDesktop(t);
  await firstColumn(page, 0, "781", false);
  await page.keyboard.press("Control+s");
  await page.locator(".unsaved-label").waitFor();
  await page.locator(".app-actions:not([inert])").waitFor();
  assert.equal(await page.evaluate(() => desktop.writes), 0);
  await page.evaluate(() => { desktop.save = "C:/자료/저장.xlsx"; desktop.failWrite = true; });
  await page.keyboard.press("Control+s");
  await page.locator(".app-error").filter({ hasText: "저장하지 못했습니다." }).waitFor();
  await page.keyboard.press("Control+n");
  await page.getByRole("alertdialog").getByRole("button", { name: "취소" }).click();
  await page.locator(".app-actions:not([inert])").waitFor();
  assert.equal(await page.locator(".unsaved-label").count(), 1);
  await page.evaluate(() => { desktop.failWrite = false; });
  await page.keyboard.press("Control+s");
  const saved = await readSavedBook(page, 1);
  assert.equal(saved.worksheets[0].getCell("A1").value, 781);
  assert.equal(await page.locator(".app-error, .unsaved-label").count(), 0);
});

test("자동 복구본을 다음 실행에서 복원하고 저장하면 임시 복구본까지 정리된다", async t => {
  const page = await openDesktop(t);
  await firstColumn(page, 0, "945");
  await page.waitForFunction(() => desktop.snapshots().length === 1);
  await page.evaluate(() => {
    const data = desktop.files.get(desktop.snapshots()[0]);
    sessionStorage.setItem("testRecovery", new TextDecoder().decode(data));
  });
  await page.reload();
  const dialog = page.getByRole("dialog", { name: "저장하지 못한 문서가 있습니다" });
  await dialog.getByRole("button", { name: "복구", exact: true }).click();
  await page.locator(".app-actions:not([inert])").waitFor();
  assert.equal(await page.locator(".unsaved-label").count(), 1);
  await page.evaluate(() => { desktop.save = "C:/자료/복구.xlsx"; });
  await page.keyboard.press("Control+s");
  const saved = await readSavedBook(page, 1);
  assert.equal(saved.worksheets[0].getCell("A1").value, 945);
  assert.deepEqual(await page.evaluate(() => [...desktop.files.keys()].filter(k => k.startsWith("autosave."))), []);
});

test("CSV를 열고 분할할 때 줄바꿈과 앞자리 0을 유지하며 오른쪽 데이터는 덮어쓰지 않는다", async t => {
  const page = await openDesktop(t);
  await page.evaluate(() => {
    desktop.open = "C:/자료/분할.csv";
    desktop.save = "C:/자료/분할.xlsx";
    desktop.files.set(desktop.open, new TextEncoder().encode('001 002,유지\n003 004,\n메모,"가\n나"'));
  });
  await page.keyboard.press("Control+o");
  await page.getByText("파일을 열었습니다.", { exact: true }).waitFor();
  const grid = page.locator('canvas[id^="univer-sheet-main-canvas"]:visible');
  await grid.click({ position: { x: 80, y: 31 } });
  await page.keyboard.press("Control+z");
  assert.equal(await page.title(), "분할.csv - GichanExcel");
  await page.getByRole("tab", { name: "데이터", exact: true }).click();
  const split = page.getByRole("button", { name: "텍스트를 열로 분할", exact: true });
  const dialog = page.getByRole("dialog", { name: "텍스트를 열로 분할" });
  await split.click();
  await dialog.getByRole("button", { name: "적용" }).click();
  await dialog.getByText(/오른쪽 셀에 데이터/).waitFor();
  await dialog.getByRole("button", { name: "취소" }).click();
  assert.equal(await page.locator(".unsaved-label").count(), 0);
  await grid.click({ position: { x: 80, y: 55 } });
  await split.click();
  await dialog.getByRole("button", { name: "적용" }).click();
  await page.getByText(/범위를 열로 분할했습니다/).waitFor();
  await page.keyboard.press("Control+Shift+s");
  const saved = await readSavedBook(page, 1);
  const sheet = saved.worksheets[0];
  assert.equal(sheet.getCell("A1").value, "001 002");
  assert.equal(sheet.getCell("B1").value, "유지");
  assert.equal(sheet.getCell("A2").value, "003");
  assert.equal(sheet.getCell("B2").value, "004");
  assert.equal(sheet.getCell("B3").value, "가\n나");
});
