import * as React from 'react';
import { IAuditEntry } from '../../../../services/AuditTrailHelper';
import { formatDateTimeShort } from '../types/expenseTypes';

export interface IExpenseAuditTrailProps {
  entries: IAuditEntry[];
}

export const ExpenseAuditTrail: React.FC<IExpenseAuditTrailProps> = ({ entries }) => {
  return (
    <div style={{ marginTop: '16px' }}>
      <strong style={{ fontSize: '12.5px', color: '#0f172a', display: 'block', marginBottom: '8px' }}>
        Audit Trail ({entries.length})
      </strong>
      {entries.length === 0 ? (
        <div style={{ fontSize: '12px', color: '#64748b', fontStyle: 'italic' }}>
          No audit entries recorded yet.
        </div>
      ) : (
        <div style={{ borderLeft: '2px solid #cbd5e1', paddingLeft: '12px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
          {entries.map((entry, idx) => (
            <div key={`${entry.timestamp}-${idx}`} style={{ fontSize: '12px' }}>
              <div style={{ fontWeight: 700, color: '#0f172a' }}>
                {entry.action}
                {entry.fromStatus && entry.toStatus && entry.fromStatus !== entry.toStatus
                  ? ` (${entry.fromStatus} → ${entry.toStatus})`
                  : entry.toStatus
                  ? ` (${entry.toStatus})`
                  : ''}
              </div>
              {entry.comment && (
                <div style={{ color: '#334155', marginTop: '2px' }}>{entry.comment}</div>
              )}
              <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                {entry.actorName || 'User'} ({entry.actorRole || 'Role'}) • {formatDateTimeShort(entry.timestamp)}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
