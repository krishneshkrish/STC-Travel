import * as React from 'react';
import { IAuditEntry } from '../../../services/AuditTrailHelper';
import styles from './travel.module.scss';

export interface IAuditTrailViewProps {
  audit: IAuditEntry[];
}

export const AuditTrailView: React.FC<IAuditTrailViewProps> = ({ audit }) => {
  if (!audit || audit.length === 0) {
    return (
      <div style={{ fontSize: '12px', color: '#64748b', marginTop: '8px' }}>
        No audit entries recorded yet.
      </div>
    );
  }

  return (
    <div className={styles.auditLog}>
      {audit.map((entry, idx) => (
        <div key={`${entry.timestamp}-${idx}`} className={styles.auditItem}>
          <div>
            <strong>{entry.actorName || entry.actorRole}</strong> ({entry.actorRole}) &mdash;{' '}
            {entry.action}
            {entry.fromStatus && entry.toStatus && (
              <span style={{ color: '#475569' }}>
                {' '}
                [{entry.fromStatus} &rarr; {entry.toStatus}]
              </span>
            )}
          </div>
          {entry.comment && (
            <div style={{ color: '#334155', marginTop: '2px' }}>Note: {entry.comment}</div>
          )}
          <div className={styles.auditTime}>{new Date(entry.timestamp).toLocaleString()}</div>
        </div>
      ))}
    </div>
  );
};
