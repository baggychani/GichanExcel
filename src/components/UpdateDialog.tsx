import { useCallback, useEffect, useRef, useState } from "react";
import type { Update } from "@tauri-apps/plugin-updater";
import {
  checkForUpdate, installUpdate, releaseNotes, shouldCheckNow, type InstallationStep,
} from "../lib/update-checker";
import { APP_NAME, APP_VERSION } from "../lib/version";
import { Dialog } from "./Dialog";
import { AppIcon } from "./icons";

type Phase = InstallationStep | { kind: "available" | "saving" | "failed" | "checking" | "current" | "offline" | "unconfigured" };

const titles: Record<Phase["kind"], string> = {
  available: `${APP_NAME} 업데이트`,
  checking: "업데이트 확인 중…",
  current: "최신 버전입니다",
  unconfigured: "업데이트를 사용할 수 없습니다",
  offline: "업데이트를 확인할 수 없습니다",
  saving: "문서를 저장하는 중입니다",
  download: "업데이트를 받는 중입니다",
  verify: "설치 파일을 확인하는 중입니다",
  install: "업데이트를 설치하는 중입니다",
  failed: "업데이트를 완료하지 못했습니다",
};

interface UpdateControlProps {
  dirty: boolean;
  blocked: boolean;
  prepare: () => Promise<boolean>;
  setInstalling: (active: boolean) => void;
}

export function UpdateControl({ dirty, blocked, prepare, setInstalling }: UpdateControlProps) {
  const [phase, setPhase] = useState<Phase | null>(null);
  const [visible, setVisible] = useState(false);
  const [update, setUpdate] = useState<Update | null>(null);
  const checking = useRef(false);
  const installing = useRef(false);
  const mounted = useRef(false);
  const interacted = useRef(false);

  const check = useCallback(async (manual: boolean) => {
    if (checking.current || installing.current || (!manual && !shouldCheckNow())) return;
    checking.current = true;
    if (manual) {
      setPhase({ kind: "checking" });
      setVisible(true);
    }
    try {
      const result = await checkForUpdate();
      if (result && result !== "unconfigured") {
        if (!mounted.current) {
          await result.close();
          return;
        }
        setUpdate(result);
        setPhase({ kind: "available" });
        // Only interrupt an idle startup. Otherwise keep the update in the toolbar.
        setVisible(manual || (!interacted.current && !document.querySelector("dialog[open]") && document.hasFocus()));
      } else if (manual) {
        setPhase({ kind: result === null ? "current" : "unconfigured" });
      }
    } catch {
      if (manual) setPhase({ kind: "offline" });
    } finally {
      checking.current = false;
    }
  }, []);

  useEffect(() => {
    mounted.current = true;
    const noteActivity = () => { interacted.current = true; };
    window.addEventListener("keydown", noteActivity, { capture: true, once: true });
    window.addEventListener("pointerdown", noteActivity, { capture: true, once: true });
    const timer = window.setTimeout(() => void check(false), 3000);
    return () => {
      mounted.current = false;
      window.removeEventListener("keydown", noteActivity, true);
      window.removeEventListener("pointerdown", noteActivity, true);
      window.clearTimeout(timer);
    };
  }, [check]);

  useEffect(() => () => { void update?.close().catch(() => {}); }, [update]);

  const dismiss = () => {
    if (installing.current) return;
    setVisible(false);
    if (phase?.kind !== "available") {
      setUpdate(null);
      setPhase(null);
    }
  };

  const install = async () => {
    if (!update || installing.current) return;
    installing.current = true;
    setInstalling(true);
    try {
      setPhase({ kind: "saving" });
      if (!await prepare()) {
        setPhase({ kind: "available" });
        setVisible(false);
        return;
      }
      if (!await installUpdate(update, setPhase, prepare)) {
        setPhase({ kind: "available" });
        setVisible(false);
      }
    } catch {
      setPhase({ kind: "failed" });
    } finally {
      installing.current = false;
      setInstalling(false);
    }
  };

  const kind = phase?.kind;
  const busy = kind === "checking" || kind === "saving" || kind === "download" || kind === "verify" || kind === "install";
  const notes = kind === "available" ? releaseNotes(update?.body) : [];
  return (
    <>
      <button
        type="button" className="update-check"
        disabled={blocked || busy}
        onClick={() => update ? setVisible(true) : void check(true)}
      >
        <AppIcon name="update" />{update ? "업데이트 가능" : "업데이트 확인"}
      </button>
      {phase && visible && !blocked && (
        <Dialog
          title={titles[phase.kind]}
          icon={<AppIcon name="update" />}
          onCancel={busy ? undefined : dismiss}
          actions={!busy && <>
            <button type="button" onClick={dismiss}>
              {update ? "나중에" : "닫기"}
            </button>
            {update && <button type="button" className="primary" onClick={() => void install()}>
              {kind === "failed" ? "다시 시도" : dirty ? "저장 후 업데이트" : "지금 업데이트"}
            </button>}
            {kind === "offline" && <button type="button" className="primary" onClick={() => void check(true)}>다시 시도</button>}
          </>}
        >
          <p className="version-change">
            현재 {APP_VERSION}{update ? "  →  새 버전 " + update.version : ""}
          </p>
          {kind === "available" && <>
            {notes.length > 0 && <ul>{notes.map((note, i) => <li key={i}>{note}</li>)}</ul>}
            <p>{dirty ? "문서를 먼저 저장합니다. " : ""}설치가 끝나면 {APP_NAME}이 다시 열립니다.</p>
          </>}
          {kind === "unconfigured" && <p>이 개발용 버전에서는 자동 업데이트가 꺼져 있습니다.</p>}
          {kind === "offline" && <p>인터넷 연결을 확인하거나 잠시 후 다시 시도해 주세요.</p>}
          {kind === "failed" && <p>설치 파일을 받거나 확인하지 못했습니다. 현재 버전을 계속 사용할 수 있습니다.</p>}
          {busy && <div className="update-progress">
            <progress aria-label={titles[phase.kind]} max={100} value={phase.kind === "download" ? phase.percent : undefined} />
            {phase.kind === "download" && phase.percent !== undefined && <span>{phase.percent}%</span>}
          </div>}
        </Dialog>
      )}
    </>
  );
}
