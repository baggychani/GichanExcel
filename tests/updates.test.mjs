import assert from "node:assert/strict";
import test from "node:test";
import { installUpdate, releaseNotes, shouldCheckNow } from "../src/lib/update-checker.ts";

test("릴리스의 설치 방법과 다운로드 링크는 사용자 변경 목록에 나타나지 않는다", () => {
  assert.deepEqual(releaseNotes([
    "## 변경 내용", "- 날짜를 고쳤습니다.", "* **저장** 안정성 개선",
    "### 설치 방법", "1. 설치 파일을 받습니다.", "2. GichanExcel_setup.exe",
    "## 다운로드", "https://github.com/", "설치 마법사를 진행하세요.",
  ].join("\n")), ["날짜를 고쳤습니다.", "저장 안정성 개선"]);
});

test("자동 확인은 12시간을 기다리며 저장소 오류나 시스템 시계 변경에 갇히지 않는다", (t) => {
  const last = Date.UTC(2026, 0, 1);
  const old = Object.getOwnPropertyDescriptor(globalThis, "localStorage");
  t.after(() => {
    if (old) Object.defineProperty(globalThis, "localStorage", old);
    else delete globalThis.localStorage;
  });
  Object.defineProperty(globalThis, "localStorage", { configurable: true, value: {
    getItem: () => new Date(last).toISOString(),
  } });
  assert.equal(shouldCheckNow(last + 1), false);
  assert.equal(shouldCheckNow(last + 12 * 3600000), true);
  assert.equal(shouldCheckNow(last - 1), true);
  Object.defineProperty(globalThis, "localStorage", { get() { throw new Error(); } });
  assert.equal(shouldCheckNow(last), true);
});

test("다운로드, 검증, 마지막 저장 확인을 통과한 뒤 한 번만 설치한다", async () => {
  const events = [];
  const update = {
    async download(send) {
      send({ event: "Started", data: { contentLength: 25 } });
      send({ event: "Progress", data: { chunkLength: 5 } });
      send({ event: "Progress", data: { chunkLength: 20 } });
      send({ event: "Finished" });
    },
    async install(options) {
      assert.deepEqual(options, { restartAfterInstall: true });
      events.push("restart");
    },
  };
  assert.equal(await installUpdate(update, step => events.push(step.percent ?? step.kind),
    async () => { events.push("saved"); return true; }), true);
  assert.deepEqual(events, ["download", 20, 100, "verify", "saved", "install", "restart"]);
});

test("다운로드 오류, 서명 거부, 저장 취소 시 설치를 호출하지 않는다", async () => {
  let installs = 0;
  const update = { async download() {}, async install() { installs++; } };
  assert.equal(await installUpdate(update, () => {}, async () => false), false);
  for (const message of ["offline", "signature mismatch"]) {
    await assert.rejects(installUpdate({
      ...update, async download() { throw new Error(message); },
    }, () => {}, async () => true), new RegExp(message));
  }
  assert.equal(installs, 0);
});
