import assert from "node:assert/strict";
import { test } from "node:test";
import { openDesktop } from "./desktop.mjs";

async function openCellMenu(t, x = 90) {
  const page = await openDesktop(t);
  const grid = page.locator('canvas[id^="univer-sheet-main-canvas"]:visible');
  await grid.click({ button: "right", position: { x, y: 77 } });
  const panel = page.locator('[data-u-context-menu="contextMenu.mainArea"]');
  await panel.waitFor();
  const item = name => panel.getByRole("button", { name, exact: true });
  const submenu = page.locator("[data-u-context-menu-submenu]");
  return { page, panel, item, submenu };
}

test("우클릭 메뉴에서 삽입·삭제·고정·정렬을 오가도 같은 단계의 하위 메뉴가 겹치지 않는다", async t => {
  const { page, panel, item, submenu } = await openCellMenu(t);
  // These commands all have one level of children. Catch even a transient overlap
  // rather than waiting until a stale submenu has already disappeared.
  await page.evaluate(() => {
    window.maxSubmenus = 0;
    new MutationObserver(() => {
      const count = document.querySelectorAll("[data-u-context-menu-submenu]").length;
      window.maxSubmenus = Math.max(count, window.maxSubmenus);
    }).observe(document.body, { childList: true });
  });
  for (const name of ["삽입", "삭제", "고정", "정렬", "삭제"]) {
    const trigger = item(name);
    await trigger.hover();
    await trigger.and(page.locator('[aria-expanded="true"]')).waitFor();
    await submenu.waitFor();
    assert.equal(await panel.locator('[aria-expanded="true"]').count(), 1);
  }
  assert.equal(await page.evaluate(() => window.maxSubmenus), 1);
  await item("삭제").click();
  await submenu.getByRole("button", { name: /열 삭제/ }).waitFor();
  await item("노트 추가").hover();
  await submenu.waitFor({ state: "detached" });
  await item("고정").hover();
  await submenu.waitFor();
  await page.mouse.click(850, 330);
  await panel.waitFor({ state: "detached" });
  assert.equal(await submenu.count(), 0);
});

test("화면 오른쪽에서 왼쪽 하위 메뉴의 마지막 항목까지 대각선으로 이동할 수 있다", async t => {
  const { page, item, submenu } = await openCellMenu(t, 1170);
  const trigger = item("삭제");
  await trigger.hover();
  const entry = submenu.getByRole("button").last();
  await entry.waitFor();
  const label = await entry.innerText();
  const child = await entry.boundingBox();
  const parent = await trigger.boundingBox();
  assert.ok(child.x >= 0 && child.x + child.width <= parent.x);
  await page.mouse.move(child.x + child.width / 2, child.y + child.height / 2, { steps: 10 });
  assert.equal(await trigger.getAttribute("aria-expanded"), "true");
  assert.equal(await entry.innerText(), label);
  assert.ok(await entry.evaluate(el => el.matches(":hover")));
  await page.mouse.move(80, 90);
  await submenu.waitFor({ state: "detached" });
});

test("방향키로 하위 메뉴를 탐색하고 Esc로 닫으면 시트에 키보드 포커스가 돌아온다", async t => {
  const { page, panel, item, submenu } = await openCellMenu(t);
  await panel.and(page.locator(":focus")).waitFor();
  await page.keyboard.press("End");
  await item("정렬").and(page.locator(":focus")).waitFor();
  await page.keyboard.press("ArrowRight");
  const options = submenu.getByRole("button", { disabled: false });
  await options.first().and(page.locator(":focus")).waitFor();
  await page.keyboard.press("ArrowDown");
  await options.nth(1).and(page.locator(":focus")).waitFor();
  await page.keyboard.press("ArrowLeft");
  await submenu.waitFor({ state: "detached" });
  await item("정렬").and(page.locator(":focus")).waitFor();
  await page.keyboard.press("Enter");
  await options.first().and(page.locator(":focus")).waitFor();
  await page.keyboard.press("Escape");
  await panel.waitFor({ state: "detached" });
  assert.equal(await submenu.count(), 0);
  await page.locator('[data-u-comp="editor"]:focus').waitFor({ state: "attached" });
});
