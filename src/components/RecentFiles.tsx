import { useLayoutEffect, useRef, type KeyboardEvent } from "react";
import { getFileName } from "../lib/files";
import { AppIcon } from "./icons";

interface RecentFilesProps {
  files: string[];
  expanded: boolean;
  setExpanded: (value: boolean) => void;
  onOpen: (path?: string) => void;
  onClear: () => void;
}

function FileLabel({ path }: { path: string }) {
  const name = getFileName(path);
  const folder = path.slice(0, path.length - name.length);
  const parent = folder.length <= 3 ? folder : folder.replace(/[\\/]$/, "");
  const dot = name.lastIndexOf(".");
  return (
    <>
      <span className="recent-name">
        <span>{dot > 0 ? name.slice(0, dot) : name}</span>
        {dot > 0 && <span className="recent-extension">{name.slice(dot)}</span>}
      </span>
      {parent && <span className="recent-folder"><bdi dir="ltr">{parent}</bdi></span>}
    </>
  );
}

export function RecentFiles({ files, expanded, setExpanded, onOpen, onClear }: RecentFilesProps) {
  const root = useRef<HTMLDivElement>(null);
  const arrow = useRef<HTMLButtonElement>(null);
  const list = useRef<HTMLDivElement>(null);
  const focusAfterOpen = useRef<"first" | "last" | null>(null);

  useLayoutEffect(() => {
    if (!expanded) return;
    const focus = focusAfterOpen.current;
    focusAfterOpen.current = null;
    if (focus) {
      const entries = list.current?.querySelectorAll("button");
      if (entries?.length) entries[focus === "first" ? 0 : entries.length - 1].focus();
    }
    let selection = document.activeElement;
    const dismissOutside = (event: PointerEvent | FocusEvent) => {
      if (root.current?.contains(event.target as Node)) {
        if (event.type === "focusin") selection = document.activeElement;
        return;
      }
      // Univer focuses its hidden editor asynchronously when a sheet finishes loading.
      // Keep the current menu selection. Real clicks dismiss on pointerdown first.
      if (event.type === "focusin" && event.target instanceof Element &&
          event.target.matches('[data-u-comp="editor"]')) {
        const target = selection instanceof HTMLElement && root.current?.contains(selection)
          ? selection : arrow.current;
        target?.focus({ preventScroll: true });
        return;
      }
      setExpanded(false);
    };
    const close = () => setExpanded(false);
    document.addEventListener("pointerdown", dismissOutside, true);
    document.addEventListener("focusin", dismissOutside, true);
    window.addEventListener("blur", close);
    return () => {
      document.removeEventListener("pointerdown", dismissOutside, true);
      document.removeEventListener("focusin", dismissOutside, true);
      window.removeEventListener("blur", close);
    };
  }, [expanded, setExpanded]);

  function navigate(event: KeyboardEvent<HTMLDivElement>) {
    const key = event.key;
    if (expanded && event.target === arrow.current && key === "Tab" && !event.shiftKey) {
      const first = list.current?.querySelector("button");
      if (first) {
        event.preventDefault();
        first.focus();
      }
      return;
    }
    if (!expanded && event.target !== arrow.current) return;
    if (expanded && key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      setExpanded(false);
      arrow.current?.focus();
      return;
    }
    if (key !== "ArrowDown" && key !== "ArrowUp" &&
        !(expanded && (key === "Home" || key === "End"))) return;
    event.preventDefault();
    event.stopPropagation();
    if (!expanded) {
      focusAfterOpen.current = key === "ArrowDown" ? "first" : "last";
      setExpanded(true);
      return;
    }
    const entries = Array.from(list.current?.querySelectorAll("button") ?? []);
    if (!entries.length) return;
    const index = entries.findIndex(button => button === event.target);
    const last = entries.length - 1;
    let next = key === "ArrowDown" ? index + 1 : index - 1;
    if (key === "Home" || next > last) next = 0;
    if (key === "End" || next < 0) next = last;
    entries[next].focus();
  }

  return (
    <div ref={root} onKeyDown={navigate} className="open-documents">
      <div className="split-btn-group">
        <button type="button" className="toolbar-btn open-file" title="열기 (Ctrl+O)"
          onClick={() => onOpen()}>
          <AppIcon name="open" />열기
        </button>
        <button type="button" className="toolbar-btn split-btn-arrow" ref={arrow}
          title="최근 문서" aria-label="최근 문서" aria-expanded={expanded}
          aria-controls={expanded ? "recent-files" : undefined}
          onClick={() => setExpanded(!expanded)}>
          <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
            <path d="m2.5 4.25 3.5 3.5 3.5-3.5" stroke="currentColor" strokeWidth="1.5"
              strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>
      </div>
      {expanded && (
        <section id="recent-files" className="recent-files-menu" aria-label="최근 문서">
          <div className="recent-header">
            <span>최근 문서</span>
            {files.length > 0 && (
              <button className="clear-list" type="button" title="파일은 그대로 두고 최근 문서 목록만 지웁니다."
                onClick={() => { arrow.current?.focus(); onClear(); }}>목록 지우기</button>
            )}
          </div>
          {files.length === 0 ? <p className="recent-empty">최근에 연 문서가 없습니다.</p> : (
            <div ref={list} className="recent-files-menu-list">
              {files.map(path => (
                <button key={path} type="button" className="recent-file-item" title={path}
                  aria-label={path} onClick={() => onOpen(path)}>
                  <FileLabel path={path} />
                </button>
              ))}
            </div>
          )}
        </section>
      )}
    </div>
  );
}
