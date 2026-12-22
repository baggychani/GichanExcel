import assert from "node:assert/strict";
import { test } from "node:test";
import { openDesktop } from "./desktop.mjs";

const files = [
  "C:\\자료\\정산\\가계부.xlsx",
  "D:\\지난해\\가계부.xlsx",
  "C:\\" + "아주 긴 폴더 이름\\".repeat(10) + "최종 자료\\" + "긴이름".repeat(30) + ".xlsx",
  "\\\\server\\share\\발주 목록.csv",
  "D:\\실적 정산.xls",
  ...Array.from({ length: 4 }, (_, i) => "C:\\자료\\" + (i + 1) + "월 지출.xlsx"),
  "C:\\Downloads\\monthly-transactions-2026-12-06.tsv",
];

for (const count of [0, 1, 2, 10]) {
  test("최근 문서 " + count + "개를 한 열에 표시한다", async t => {
    const page = await openDesktop(t, {
      history: files.slice(0, count),
      deviceScaleFactor: count < 2 ? 1 : 1.5,
    });
    const toggle = page.getByRole("button", { name: "최근 문서", exact: true });
    const menu = page.getByRole("region", { name: "최근 문서" });
    const clear = menu.getByRole("button", { name: "목록 지우기" });
    const entries = menu.locator(".recent-file-item");
    assert.equal(await toggle.locator("svg").count(), 1);
    await toggle.click();
    await menu.waitFor();
    assert.equal(await toggle.getAttribute("aria-expanded"), "true");
    assert.equal(await clear.count(), count ? 1 : 0);
    if (!count) {
      await menu.getByText("최근에 연 문서가 없습니다.").waitFor();
    } else {
      await entries.nth(count - 1).waitFor();
      assert.deepEqual(await entries.evaluateAll(rows => rows.map(r => r.title)), files.slice(0, count));
      assert.equal(await entries.first().locator(".recent-folder").textContent(), "C:\\자료\\정산");
      if (count >= 2) assert.equal(await entries.nth(1).locator(".recent-folder").textContent(), "D:\\지난해");

      for (const [width, height] of [[1280, 860], [960, 640]]) {
        await page.setViewportSize({ width, height });
        const bounds = await menu.boundingBox();
        assert.ok(bounds.x >= 0 && bounds.x + bounds.width <= width && bounds.y + bounds.height <= height);
        const list = menu.locator(".recent-files-menu-list");
        assert.ok(await list.evaluate(el => el.scrollWidth === el.clientWidth && el.scrollHeight === el.clientHeight),
          "모든 항목이 스크롤 없이 보여야 합니다");
        const rows = await entries.evaluateAll(items => items.map(el => el.getBoundingClientRect().toJSON()));
        assert.equal(rows.length, count);
        for (const [i, row] of rows.entries()) {
          assert.equal(row.x, rows[0].x);
          assert.equal(row.width, rows[0].width);
          assert.ok(row.height > 0 && (!i || row.top >= rows[i - 1].bottom));
        }
        assert.equal(await menu.locator(".recent-extension").count(), count);
        assert.ok(await menu.locator(".recent-extension").evaluateAll(exts => exts.every(ext =>
          ext.getBoundingClientRect().right <= ext.closest("button").getBoundingClientRect().right)));
      }
    }

    await page.locator(".app-brand").click();
    await menu.waitFor({ state: "hidden" });
    if (count === 1) {
      await page.evaluate(entries => window.setHistoryFromAnotherWindow(entries), [files[1], files[0]]);
      await toggle.click();
      await entries.nth(1).waitFor();
      assert.deepEqual(await entries.evaluateAll(rows => rows.map(row => row.title)), [files[1], files[0]]);
    }
    if (count === 10) {
      // A short viewport may scroll vertically, but even the last row must fit horizontally.
      await page.setViewportSize({ width: 960, height: 480 });
      await toggle.press("ArrowDown");
      await entries.first().and(page.locator(":focus")).waitFor();
      // Simulate the editor's delayed focus request without relying on its startup timing.
      await page.locator('[data-u-comp="editor"][contenteditable="true"]').first().focus();
      assert.ok(await entries.first().evaluate(el => el === document.activeElement));
      for (const [key, index] of [["ArrowUp", 9], ["ArrowDown", 0], ["End", 9], ["Home", 0]]) {
        await page.keyboard.press(key);
        assert.ok(await entries.nth(index).evaluate(el => {
          const row = el.getBoundingClientRect();
          const list = el.parentElement.getBoundingClientRect();
          return el === document.activeElement && row.top >= list.top && row.bottom <= list.bottom
            && el.parentElement.scrollWidth === el.parentElement.clientWidth;
        }), key);
      }
      await page.keyboard.press("Escape");
      await menu.waitFor({ state: "hidden" });
      assert.ok(await toggle.evaluate(el => el === document.activeElement));
      await toggle.press("ArrowUp");
      await entries.last().and(page.locator(":focus")).waitFor();
      await page.keyboard.press("Enter");
      await page.locator(".app-document").getByText("monthly-transactions-2026-12-06.tsv").waitFor();
      assert.equal(await page.evaluate(() => window.opened), files.at(-1));
      await toggle.click();
      assert.equal(await entries.first().getAttribute("title"), files.at(-1));
      await clear.click();
      await menu.waitFor({ state: "hidden" });
      assert.deepEqual(await page.evaluate(() => window.removed), ["recent-files.json"]);
      await toggle.click();
      await menu.getByText("최근에 연 문서가 없습니다.").waitFor();
    }
  });
}
