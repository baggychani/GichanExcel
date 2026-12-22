import { Dialog } from "./Dialog";
import { AppIcon } from "./icons";

interface UnsavedChangesDialogProps {
  fileName: string | null;
  saving: boolean;
  onSave: () => void;
  onDiscard: () => void;
  onCancel: () => void;
}

export function UnsavedChangesDialog({
  fileName, saving, onSave, onDiscard, onCancel,
}: UnsavedChangesDialogProps) {
  return (
    <Dialog
      alert
      title="변경 내용을 저장할까요?"
      icon={<AppIcon name="warning" />}
      onCancel={saving ? undefined : onCancel}
      actions={<>
        <button type="button" disabled={saving} onClick={onDiscard}>저장 안 함</button>
        <button type="button" disabled={saving} onClick={onCancel}>취소</button>
        <button type="button" data-initial-focus className="primary" disabled={saving} onClick={onSave}>
          {saving ? "저장 중…" : "저장"}
        </button>
      </>}
    >
      <p>‘{fileName ?? "새 통합 문서"}’에 저장하지 않은 변경 내용이 있습니다.</p>
      <p>저장하지 않으면 변경 내용이 사라집니다.</p>
    </Dialog>
  );
}
