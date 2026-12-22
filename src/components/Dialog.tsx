import { useLayoutEffect, useRef, type ReactNode } from "react";

interface DialogProps {
  title: string;
  icon?: ReactNode;
  children: ReactNode;
  actions: ReactNode;
  onCancel?: () => void;
  alert?: boolean;
}

export function Dialog({ title, icon, children, actions, onCancel, alert }: DialogProps) {
  const ref = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector<HTMLElement>("[data-initial-focus]")?.focus();
    return () => dialog.close();
  }, []);

  return (
    <dialog
      ref={ref}
      className="app-dialog"
      aria-labelledby="app-dialog-title"
      aria-describedby="app-dialog-message"
      role={alert ? "alertdialog" : "dialog"}
      onCancel={(event) => {
        event.preventDefault();
        onCancel?.();
      }}
      onKeyDown={(event) => event.stopPropagation()}
    >
      <div className="app-dialog-content">
        {icon && <span className="app-dialog-icon" aria-hidden="true">{icon}</span>}
        <div>
          <h2 id="app-dialog-title">{title}</h2>
          <div id="app-dialog-message">{children}</div>
        </div>
      </div>
      <footer className="app-dialog-actions">{actions}</footer>
    </dialog>
  );
}
