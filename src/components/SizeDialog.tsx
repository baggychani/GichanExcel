import { useState } from "react";
import type { SizeRequest } from "../plugins/context-menu";
import { Dialog } from "./Dialog";

interface Props {
  request: SizeRequest;
  apply: (value: number) => Promise<boolean>;
  close: () => void;
}

export function SizeDialog({ request, apply, close }: Props) {
  const [text, setText] = useState(String(Math.round(request.value)));
  const [error, setError] = useState(false);
  const [saving, setSaving] = useState(false);
  const value = Number(text);
  const valid = /^\d+$/.test(text.trim()) && value >= 2 && value <= 1000;

  async function submit() {
    if (!valid || saving) return;
    setSaving(true);
    try {
      if (await apply(value)) {
        close();
        return;
      }
    } catch {
      // Keep the dialog available for correction or cancellation.
    }
    setError(true);
    setSaving(false);
  }

  return (
    <Dialog
      title={request.title}
      onCancel={saving ? undefined : close}
      actions={<>
        <button type="button" disabled={saving} onClick={close}>취소</button>
        <button type="submit" form="size-form" className="primary" disabled={!valid || saving}>적용</button>
      </>}
    >
      <form id="size-form" className="split-dialog-controls" onSubmit={event => {
        event.preventDefault();
        void submit();
      }}>
        <label>
          크기 (px)
          <input type="text" inputMode="numeric" data-initial-focus value={text}
            aria-invalid={!valid} aria-describedby="size-hint"
            onFocus={event => event.currentTarget.select()}
            onChange={event => { setText(event.target.value); setError(false); }} />
        </label>
        <p id="size-hint">2~1,000 사이의 정수를 입력하세요.</p>
        {error && <p role="alert">선택한 범위의 크기를 변경할 수 없습니다.</p>}
      </form>
    </Dialog>
  );
}
