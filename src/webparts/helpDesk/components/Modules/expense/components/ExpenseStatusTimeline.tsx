import * as React from 'react';
import { EXPENSE_STATUS, formatDateTimeShort, getExpenseStatusBadgeStyle } from '../types/expenseTypes';
import { IAuditEntry } from '../../../../services/AuditTrailHelper';

export interface IExpenseStatusTimelineProps {
  status: string;
  entryCount: number;
  auditEntries: IAuditEntry[];
  isLegacyStatus?: boolean;
}

const STAGES: Array<{ key: string; title: string; desc: string }> = [
  { key: 'Submitted', title: 'Claim Submitted', desc: 'Submitted with entries & supporting bills' },
  { key: EXPENSE_STATUS.PENDING_TRAVEL_DESK, title: 'Travel Desk Review', desc: 'Verify bills by Expense Type & Approve to Finance' },
  { key: EXPENSE_STATUS.PENDING_FINANCE, title: 'Finance Manager', desc: 'Verify bills & net payable amount' },
  { key: EXPENSE_STATUS.PENDING_REPORTING_MANAGER, title: 'Reporting Manager', desc: 'Manager review & approval' },
  { key: EXPENSE_STATUS.PENDING_PURCHASE_ADMIN, title: 'Purchase Admin', desc: 'Final review & approval' },
  { key: EXPENSE_STATUS.APPROVED, title: 'Approved', desc: 'Approved by Purchase Admin' },
  { key: EXPENSE_STATUS.SETTLED, title: 'Settlement', desc: 'Finance Team settlement & payout' }
];

const STAGE_ORDER: Record<string, number> = {
  [EXPENSE_STATUS.PENDING_TRAVEL_DESK]: 1,
  [EXPENSE_STATUS.PENDING_FINANCE]: 2,
  [EXPENSE_STATUS.PENDING_REPORTING_MANAGER]: 3,
  [EXPENSE_STATUS.PENDING_PURCHASE_ADMIN]: 4,
  [EXPENSE_STATUS.APPROVED]: 5,
  [EXPENSE_STATUS.SETTLED]: 6
};

export const ExpenseStatusTimeline: React.FC<IExpenseStatusTimelineProps> = ({
  status,
  entryCount,
  auditEntries,
  isLegacyStatus
}) => {
  const badge = getExpenseStatusBadgeStyle(status);
  const isRejected = status === EXPENSE_STATUS.REJECTED;
  const currentIdx = STAGE_ORDER[status] !== undefined ? STAGE_ORDER[status] : -1;

  return (
    <div
      style={{
        backgroundColor: '#ffffff',
        borderRadius: '10px',
        border: '1px solid #e2e8f0',
        padding: '20px',
        boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)'
      }}
    >
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          gap: '8px',
          marginBottom: '16px',
          paddingBottom: '10px',
          borderBottom: '1px solid #e2e8f0',
          flexWrap: 'wrap'
        }}
      >
        <strong style={{ fontSize: '14px', color: '#0f172a' }}>Expense Status Timeline</strong>
        <span
          style={{
            display: 'inline-block',
            padding: '3px 10px',
            borderRadius: '12px',
            fontSize: '11px',
            fontWeight: 700,
            backgroundColor: badge.bg,
            color: badge.color,
            border: `1px solid ${badge.border}`
          }}
        >
          {status || 'Unknown'}
        </span>
      </div>

      {isLegacyStatus && (
        <div
          style={{
            backgroundColor: '#fffbeb',
            border: '1px solid #fde68a',
            color: '#92400e',
            borderRadius: '6px',
            padding: '8px 10px',
            fontSize: '11.5px',
            marginBottom: '14px'
          }}
        >
          Legacy status detected: <strong>{status}</strong>. Not modified automatically.
        </div>
      )}

      {isRejected && (
        <div
          style={{
            backgroundColor: '#fee2e2',
            border: '1px solid #fecaca',
            color: '#991b1b',
            borderRadius: '6px',
            padding: '10px 12px',
            fontSize: '12px',
            marginBottom: '14px',
            fontWeight: 600
          }}
        >
          This expense claim has been rejected.
        </div>
      )}

      <div style={{ position: 'relative', paddingLeft: '28px' }}>
        {STAGES.map((stage, idx) => {
          const isSettledStage = stage.key === EXPENSE_STATUS.SETTLED;
          const isDone =
            !isRejected &&
            currentIdx !== -1 &&
            (idx === 0 ||
              idx < currentIdx ||
              (status === EXPENSE_STATUS.APPROVED && stage.key === EXPENSE_STATUS.APPROVED) ||
              (status === EXPENSE_STATUS.SETTLED && stage.key === EXPENSE_STATUS.SETTLED));
          const isCurrent =
            !isRejected &&
            !isDone &&
            (idx === currentIdx ||
              (status === EXPENSE_STATUS.APPROVED && isSettledStage));
          const isLast = idx === STAGES.length - 1;

          const matchedAudit = auditEntries.find(
            a =>
              (idx === 0 && /submit|created/i.test(a.action)) ||
              (stage.key === EXPENSE_STATUS.APPROVED
                ? a.toStatus === EXPENSE_STATUS.APPROVED
                : stage.key === EXPENSE_STATUS.SETTLED
                ? a.toStatus === EXPENSE_STATUS.SETTLED || /recorded settlement|settled/i.test(a.action)
                : idx > 0 && a.fromStatus === stage.key)
          );

          const doneColor = isSettledStage ? '#0d9488' : '#16a34a';
          const currentColor = '#2563eb';
          const currentRing = '#bfdbfe';
          const dotBg = isDone ? doneColor : isCurrent ? currentColor : '#e2e8f0';
          const dotColor = isDone || isCurrent ? '#ffffff' : '#64748b';
          const lineBg = isDone ? doneColor : '#e2e8f0';

          const displayTitle = isSettledStage
            ? (isDone ? 'Expense Claim Settled' : isCurrent ? 'Pending Settlement' : 'Settlement')
            : stage.title;
          const displayDesc = idx === 0
            ? `${entryCount} ${entryCount === 1 ? 'entry' : 'entries'} with bills`
            : isSettledStage
            ? (isDone ? 'Settled by Finance Team' : isCurrent ? 'Awaiting settlement by Finance Team' : stage.desc)
            : stage.desc;

          return (
            <div key={stage.key} style={{ position: 'relative', paddingBottom: isLast ? 0 : '18px' }}>
              {!isLast && (
                <div
                  style={{
                    position: 'absolute',
                    left: '-19px',
                    top: '20px',
                    bottom: 0,
                    width: '2px',
                    backgroundColor: lineBg
                  }}
                />
              )}
              <div
                style={{
                  position: 'absolute',
                  left: '-28px',
                  top: '2px',
                  width: '20px',
                  height: '20px',
                  borderRadius: '50%',
                  backgroundColor: dotBg,
                  color: dotColor,
                  border: '2px solid #ffffff',
                  boxShadow: isCurrent ? `0 0 0 3px ${currentRing}` : isDone ? `0 0 0 1.5px ${doneColor}` : '0 0 0 1.5px #cbd5e1',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  fontSize: '10px',
                  fontWeight: 800
                }}
              >
                {isDone ? '✓' : isCurrent ? '●' : ''}
              </div>
              <div style={{ fontSize: '13px', fontWeight: isDone || isCurrent ? 700 : 600, color: isDone && isSettledStage ? '#0f766e' : isDone || isCurrent ? '#0f172a' : '#64748b' }}>
                {displayTitle}
              </div>
              <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                {displayDesc}
              </div>
              {isDone && matchedAudit && (
                <div style={{ fontSize: '10.5px', color: doneColor, fontWeight: 600, marginTop: '2px' }}>
                  {formatDateTimeShort(matchedAudit.timestamp)} — {matchedAudit.actorName}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};
