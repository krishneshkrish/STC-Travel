import * as React from 'react';
import { ITravelAuditEntry, ITravelTransactionItem, parseAuditTrail } from '../types/travelTypes';

export interface ITravelAuditTrailProps {
  auditTrailRaw?: string;
  transactions: ITravelTransactionItem[];
}

export const TravelAuditTrail: React.FC<ITravelAuditTrailProps> = ({
  auditTrailRaw,
  transactions
}) => {
  const combinedEntries: ITravelAuditEntry[] = React.useMemo(() => {
    const parsedAudit = parseAuditTrail(auditTrailRaw);
    const txEntries: ITravelAuditEntry[] = transactions.map(tx => ({
      time: tx.created || '',
      actor: tx.author,
      text: tx.comments && tx.comments !== tx.status ? `${tx.status}: ${tx.comments}` : tx.status
    }));

    const merged: ITravelAuditEntry[] = [...parsedAudit];
    for (let i = 0; i < txEntries.length; i++) {
      const candidate = txEntries[i];
      const dup = merged.some(
        e => e.text.trim().toLowerCase() === candidate.text.trim().toLowerCase()
      );
      if (!dup) {
        merged.push(candidate);
      }
    }
    return merged;
  }, [auditTrailRaw, transactions]);

  if (combinedEntries.length === 0) {
    return (
      <div style={{ fontSize: '12px', color: '#94a3b8', marginTop: '6px' }}>
        No audit entries recorded yet.
      </div>
    );
  }

  return (
    <div style={{ fontSize: '12px', borderLeft: '2px solid #cbd5e1', paddingLeft: '12px', marginTop: '8px' }}>
      {combinedEntries.map((entry, idx) => (
        <div key={idx} style={{ marginBottom: idx === combinedEntries.length - 1 ? 0 : '10px' }}>
          <div style={{ color: '#1e293b', fontWeight: 500 }}>{entry.text}</div>
          <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
            {entry.actor ? `${entry.actor}` : ''}
            {entry.actor && entry.time ? ' • ' : ''}
            {entry.time}
          </div>
        </div>
      ))}
    </div>
  );
};
