import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { test } from "node:test";
import { openDesktop } from "./desktop.mjs";

function sheetBar(page) {
  const list = page.getByRole("tablist", { name: "Sheet tabs" });
  const tabs = list.getByRole("tab");
  // Univer gives the adjacent sheet list button the same data-u-comp attribute.
  const plus = page.locator('button[data-u-comp="sheet-bar-append-button"]:has(.univerjs-icon-increase-icon)');
  return {
    plus,
    tabs,
    async check(...names) {
      await list.getByRole("tab", { name: names.at(-1), exact: true, selected: true }).waitFor();
      assert.deepEqual(await tabs.allInnerTexts(), names);
      assert.deepEqual(await list.getByRole("tab", { selected: true }).allInnerTexts(), [names.at(-1)]);
    },
  };
}

test("상단에 GichanExcel을 표시하고 탭과 Windows용 PNG에 같은 로고를 사용한다", async t => {
  const page = await openDesktop(t, { deviceScaleFactor: 2 });
  const brand = page.locator(".app-brand");
  await brand.getByText("GichanExcel", { exact: true }).waitFor();
  const logo = brand.locator(".app-logo img");
  await logo.waitFor();
  const src = await logo.evaluate(async image => {
    await image.decode();
    return image.currentSrc;
  });
  assert.equal(src, await page.locator('link[rel="icon"]').evaluate(link => link.href));
  const nativeLogo = await readFile(new URL("../../src-tauri/icons/128x128.png", import.meta.url));
  const response = await page.request.get(src);
  assert.ok(response.ok());
  assert.ok((await response.body()).equals(nativeLogo));
});

test("하단 +는 Sheet1 다음에 Sheet2, Sheet3을 추가하고 한 번씩 실행취소·다시실행한다", async t => {
  const page = await openDesktop(t);
  const { plus, check } = sheetBar(page);
  await check("Sheet1");
  await plus.click();
  await check("Sheet1", "Sheet2");
  await plus.click();
  await check("Sheet1", "Sheet2", "Sheet3");
  await page.keyboard.press("Control+z");
  await check("Sheet1", "Sheet2");
  await page.keyboard.press("Control+y");
  await check("Sheet1", "Sheet2", "Sheet3");
});

test("자기 시트의 대소문자만 바꿀 수 있고 다른 시트와 중복되는 이름은 막는다", async t => {
  const page = await openDesktop(t);
  const { plus, tabs, check } = sheetBar(page);
  await check("Sheet1");
  async function rename(name) {
    await tabs.last().click({ button: "right" });
    await page.getByRole("button", { name: "이름 변경", exact: true }).click();
    const editor = tabs.last().locator('[contenteditable="true"]');
    await editor.fill(name);
    await editor.press("Enter");
  }
  await rename("sheet1");
  await check("sheet1");
  await plus.click();
  await check("sheet1", "Sheet2");
  await rename("SHEET1");
  await page.getByText(/시트 이름이 이미 존재합니다/).waitFor();
});

test("시트 이름 변경과 삭제를 되돌리고 Ctrl+N으로 새 문서를 만들면 Sheet1부터 다시 시작한다", async t => {
  const page = await openDesktop(t);
  const { plus, tabs, check } = sheetBar(page);
  await plus.click();
  await check("Sheet1", "Sheet2");
  await tabs.last().click({ button: "right" });
  await page.getByRole("button", { name: "이름 변경", exact: true }).click();
  const editor = tabs.last().locator('[contenteditable="true"]');
  await editor.fill("정산");
  await editor.press("Enter");
  await check("Sheet1", "정산");
  await page.keyboard.press("Control+z");
  await check("Sheet1", "Sheet2");
  await page.keyboard.press("Control+y");
  await check("Sheet1", "정산");

  await tabs.last().click({ button: "right" });
  await page.getByRole("button", { name: "삭제", exact: true }).click();
  const confirm = page.getByRole("dialog", { name: "시트 삭제" });
  await confirm.getByRole("button", { name: "확인" }).click();
  await check("Sheet1");
  await page.keyboard.press("Control+z");
  await check("Sheet1", "정산");

  await page.keyboard.press("Control+n");
  await page.getByRole("alertdialog").getByRole("button", { name: "저장 안 함" }).click();
  await check("Sheet1");
  await plus.click();
  await check("Sheet1", "Sheet2");
});

test("시트 삭제 확인 중에는 실행취소·다시실행과 Ctrl+N이 뒤의 문서를 건드리지 않는다", async t => {
  const page = await openDesktop(t);
  const { plus, tabs, check } = sheetBar(page);
  await plus.dblclick();
  await check("Sheet1", "Sheet2", "Sheet3");
  // Leave one action on each stack so that both keyboard shortcuts would visibly change the tabs.
  await page.keyboard.press("Control+z");
  await check("Sheet1", "Sheet2");
  await tabs.last().click({ button: "right" });
  await page.getByRole("button", { name: "삭제", exact: true }).click();
  const confirm = page.getByRole("dialog", { name: "시트 삭제" });
  await confirm.waitFor();
  // The modal hides the sheet tabs from the accessibility tree while they remain on screen.
  const backgroundTabs = page.locator('[data-u-comp="slide-tab-item"]');
  for (const key of ["Control+z", "Control+y", "Control+n"]) {
    await page.keyboard.press(key);
    assert.deepEqual(await backgroundTabs.allInnerTexts(), ["Sheet1", "Sheet2"], key);
    assert.equal(await page.getByRole("alertdialog").count(), 0, key);
  }
  await confirm.getByRole("button", { name: "취소" }).click();
  await check("Sheet1", "Sheet2");
  await page.keyboard.press("Control+y");
  await check("Sheet1", "Sheet2", "Sheet3");
});
