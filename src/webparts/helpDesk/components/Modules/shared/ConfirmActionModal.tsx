import * as React from 'react';

export type ConfirmModalTone = 'approve' | 'reject' | 'primary';

export interface IConfirmActionModalProps {
  open: boolean;
  title: string;
  message: string;
  confirmLabel: string;
  cancelLabel?: string;
  tone?: ConfirmModalTone;
  isBusy?: boolean;
  busyLabel?: string;
  onConfirm: () => void | Promise<void>;
  onCancel: () => void;
}

/**
 * Shared confirmation popup matching the Reporting Manager Expense confirmation dialog.
 * Wraps existing role action handlers without changing any workflow logic, fields, or validations.
 */
export const ConfirmActionModal: React.FC<IConfirmActionModalProps> = ({
  open,
  title,
  message,
  confirmLabel,
  cancelLabel = 'Cancel',
  tone = 'approve',
  isBusy = false,
  busyLabel = 'Saving...',
  onConfirm,
  onCancel
}) => {
  React.useEffect(() => {
    if (!open) return undefined;
    const handleKeyDown = (e: KeyboardEvent): void => {
      if (e.key === 'Escape' && !isBusy) {
        onCancel();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [open, isBusy, onCancel]);

  if (!open) return null;

  const confirmBg =
    tone === 'reject' ? '#dc2626' : tone === 'primary' ? '#2563eb' : '#16a34a';

  return (
    <div
      style={{
        position: 'fixed',
        inset: 0,
        backgroundColor: 'rgba(15, 23, 42, 0.6)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: 10000,
        padding: '16px'
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label={title}
        style={{
          backgroundColor: '#ffffff',
          borderRadius: '10px',
          border: '1px solid #cbd5e1',
          width: '100%',
          maxWidth: '460px',
          padding: '22px',
          boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.15)'
        }}
      >
        <h3 style={{ margin: '0 0 8px 0', fontSize: '17px', fontWeight: 700, color: '#0f172a' }}>
          {title}
        </h3>
        <p style={{ margin: '0 0 18px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
          {message}
        </p>
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
          <button
            type="button"
            disabled={isBusy}
            onClick={onCancel}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1px solid #cbd5e1',
              padding: '8px 14px',
              borderRadius: '6px',
              fontSize: '13px',
              fontWeight: 600,
              cursor: isBusy ? 'not-allowed' : 'pointer'
            }}
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            disabled={isBusy}
            onClick={() => {
              void onConfirm();
            }}
            style={{
              backgroundColor: confirmBg,
              color: '#ffffff',
              border: 'none',
              padding: '8px 16px',
              borderRadius: '6px',
              fontSize: '13px',
              fontWeight: 600,
              cursor: isBusy ? 'wait' : 'pointer',
              opacity: isBusy ? 0.7 : 1
            }}
          >
            {isBusy ? busyLabel : confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
};
