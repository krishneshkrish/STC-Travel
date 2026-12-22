import * as React from 'react';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  ITravelTransactionItem,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  isHrRequiredForTravel,
  isRejectedOrCancelledStatus,
  parseAuditTrail
} from '../types/travelTypes';

export interface ITravelStatusTimelineProps {
  travel: ITravelRequest;
  transactions: ITravelTransactionItem[];
  isLoading?: boolean;
}

interface ITimelineStage {
  key: string;
  role: string;
  description: string;
  matchKeywords: string[];
}

const getStageIndexFromStatus = (status: string, hrRequired: boolean): number => {
  const s = (status || '').trim().toLowerCase();

  if (!s || s === 'request submitted' || s.indexOf('pending reporting manager') !== -1) {
    return 1;
  }
  if (s.indexOf('pending hr') !== -1) {
    return hrRequired ? 2 : 1;
  }
  if (
    s.indexOf('rep.manager approved') !== -1 ||
    s.indexOf('reporting manager approved') !== -1 ||
    s.indexOf('manager approved') !== -1
  ) {
    return 2;
  }
  if (s.indexOf('pending finance') !== -1) {
    return hrRequired ? 3 : 2;
  }
  if (s.indexOf('finance approved') !== -1 || s.indexOf('pending purchase admin') !== -1) {
    return hrRequired ? 4 : 3;
  }
  if (
    s === 'admin approved' ||
    s === 'admin_approved' ||
    s === 'pending md approval' ||
    s.indexOf('pending md') !== -1
  ) {
    return hrRequired ? 5 : 4;
  }
  if (
    s === 'approved' ||
    s === 'md approved' ||
    s === 'md_approved' ||
    s.indexOf('booked') !== -1 ||
    s.indexOf('completed') !== -1
  ) {
    return hrRequired ? 6 : 5;
  }

  return 1;
};

export const TravelStatusTimeline: React.FC<ITravelStatusTimelineProps> = ({
  travel,
  transactions,
  isLoading
}) => {
  const hrRequired = isHrRequiredForTravel(travel);
  const travelType = getEffectiveTypeOfTravel(travel);
  const statusBadge = getTravelStatusBadgeStyle(travel.status);
  const isTerminated = isRejectedOrCancelledStatus(travel.status);

  const stages: ITimelineStage[] = React.useMemo(() => {
    const base: ITimelineStage[] = [
      {
        key: 'created',
        role: `Ticket Created (${travel.requestedBy || travel.employeeName || 'End User'})`,
        description: `Trip: ${travel.tripType || 'Domestic'} • Type: ${travelType}`,
        matchKeywords: ['request submitted', 'created']
      },
      {
        key: 'rm',
        role: 'Reporting Manager',
        description: 'Verify / Edit Cost & Advance, then Approve',
        matchKeywords: ['reporting manager', 'rep.manager', 'manager approved', 'pending hr', 'pending finance']
      }
    ];

    if (hrRequired) {
      base.push({
        key: 'hr',
        role: 'Travel Desk View + HR Docs',
        description: 'Visible in Travel Desk; HR uploads supporting docs',
        matchKeywords: ['hr', 'pending finance review']
      });
    }

    base.push(
      {
        key: 'finance',
        role: 'Finance Team',
        description: hrRequired
          ? 'Review HR Docs & Cost'
          : 'Visible in Travel Desk; Finance reviews Cost (HR skipped)',
        matchKeywords: ['finance', 'pending purchase admin']
      },
      {
        key: 'pa',
        role: 'Purchase Admin (Admin Approval)',
        description: 'Admin Head Approval',
        matchKeywords: ['purchase admin', 'admin approved']
      },
      {
        key: 'md',
        role: 'Travel Desk: MD Approval',
        description: 'Pending MD Approval — Travel Person sets status to Approved',
        matchKeywords: ['pending md', 'md approved', 'approved']
      },
      {
        key: 'approved',
        role: 'Approved (Final)',
        description: 'Ready for End User Expense Claim',
        matchKeywords: ['approved', 'md approved', 'booked', 'completed']
      }
    );

    return base;
  }, [travel.requestedBy, travel.employeeName, travel.tripType, travelType, hrRequired]);

  const auditEntries = React.useMemo(
    () => parseAuditTrail(travel.auditTrail),
    [travel.auditTrail]
  );

  const curIdx = getStageIndexFromStatus(travel.status, hrRequired);

  const isFinalApproved =
    !isTerminated &&
    (
      (travel.status || '').trim().toLowerCase() === 'approved' ||
      (travel.status || '').trim().toLowerCase() === 'md approved' ||
      (travel.status || '').trim().toLowerCase().indexOf('booked') !== -1 ||
      (travel.status || '').trim().toLowerCase().indexOf('completed') !== -1
    );

  const findTimeForStage = (stage: ITimelineStage, idx: number): string => {
    if (idx === 0) {
      return travel.created || '';
    }

    for (let i = 0; i < transactions.length; i++) {
      const tx = transactions[i];
      const st = (tx.status || '').toLowerCase();
      const cm = (tx.comments || '').toLowerCase();

      for (let k = 0; k < stage.matchKeywords.length; k++) {
        if (
          st.indexOf(stage.matchKeywords[k]) !== -1 ||
          cm.indexOf(stage.matchKeywords[k]) !== -1
        ) {
          return tx.created || '';
        }
      }
    }

    if (auditEntries[idx]) {
      return auditEntries[idx].time || '';
    }

    return '';
  };

  const terminationTx = React.useMemo(() => {
    if (!isTerminated) return null;

    for (let i = 0; i < transactions.length; i++) {
      const s = (transactions[i].status || '').toLowerCase();

      if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
        return transactions[i];
      }
    }

    return null;
  }, [isTerminated, transactions]);

  // Identify the workflow stage responsible for rejection/cancellation.
  const terminationStageIndex = React.useMemo(() => {
    if (!isTerminated) return -1;

    const terminationAudit = auditEntries.find(entry =>
      /reject|cancel/i.test(entry.text || '')
    );

    const terminationText = [
      terminationAudit?.text || '',
      terminationTx?.comments || '',
      terminationTx?.status || ''
    ].join(' ').toLowerCase();

    if (terminationText.includes('finance')) {
      return stages.findIndex(stage => stage.key === 'finance');
    }

    if (terminationText.includes('purchase admin')) {
      return stages.findIndex(stage => stage.key === 'pa');
    }

    if (
      terminationText.includes('reporting manager') ||
      terminationText.includes('manager')
    ) {
      return stages.findIndex(stage => stage.key === 'rm');
    }

    if (terminationText.includes('hr')) {
      return stages.findIndex(stage => stage.key === 'hr');
    }

    if (
      terminationText.includes('travel desk') ||
      terminationText.includes('md')
    ) {
      return stages.findIndex(stage => stage.key === 'md');
    }

    // If the rejecting role is unknown, show the initial workflow stages.
    return Math.min(1, stages.length - 1);
  }, [isTerminated, auditEntries, terminationTx, stages]);

  const visibleStages = isTerminated
    ? stages.slice(0, terminationStageIndex + 1)
    : stages;

  return (
    <div
      style={{
        backgroundColor: '#ffffff',
        borderRadius: '10px',
        border: '1px solid #e2e8f0',
        boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
        padding: '20px'
      }}
    >
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          gap: '8px',
          marginBottom: '14px',
          paddingBottom: '10px',
          borderBottom: '1px solid #e2e8f0',
          flexWrap: 'wrap'
        }}
      >
        <strong style={{ fontSize: '14px', color: '#0f172a' }}>
          📦 Status Timeline
        </strong>
        <span
          style={{
            display: 'inline-block',
            padding: '3px 10px',
            borderRadius: '12px',
            fontSize: '11px',
            fontWeight: 700,
            backgroundColor: statusBadge.bg,
            color: statusBadge.color,
            border: `1px solid ${statusBadge.border}`
          }}
        >
          {travel.status}
        </span>
      </div>

      {!hrRequired && (
        <div
          style={{
            backgroundColor: '#f8fafc',
            border: '1px solid #e2e8f0',
            borderRadius: '6px',
            padding: '8px 10px',
            fontSize: '11.5px',
            color: '#475569',
            marginBottom: '14px'
          }}
        >
          <strong>Conditional HR Rule:</strong> Domestic + Business travel skips HR approval and routes directly from Reporting Manager to Finance.
        </div>
      )}

      {isLoading ? (
        <div style={{ fontSize: '12px', color: '#64748b' }}>
          Loading timeline...
        </div>
      ) : (
        <div style={{ position: 'relative', paddingLeft: '28px', marginTop: '8px' }}>
          {/* Background vertical line */}
          <div
            style={{
              position: 'absolute',
              left: '9px',
              top: '10px',
              bottom: '10px',
              width: '2px',
              backgroundColor: '#e2e8f0',
              zIndex: 0
            }}
          />

          {visibleStages.map((st, idx) => {
            const isDone = isTerminated
              ? idx <= terminationStageIndex
              : (idx === 0 || idx < curIdx || isFinalApproved);

            const isCurrent = !isTerminated && !isDone && idx === curIdx;
            const timeLabel = isDone || isCurrent ? findTimeForStage(st, idx) : '';
            const isLast = idx === visibleStages.length - 1;

            return (
              <div
                key={st.key}
                style={{
                  position: 'relative',
                  paddingBottom: isLast ? 0 : '18px'
                }}
              >
                {isDone && !isLast && (
                  <div
                    style={{
                      position: 'absolute',
                      left: '-19px',
                      top: '20px',
                      bottom: '-2px',
                      width: '2px',
                      backgroundColor: '#16a34a',
                      zIndex: 1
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
                    backgroundColor: isDone ? '#16a34a' : isCurrent ? '#2563eb' : '#e2e8f0',
                    border: '2px solid #ffffff',
                    boxShadow: isDone
                      ? '0 0 0 1.5px #16a34a'
                      : isCurrent
                        ? '0 0 0 3px #bfdbfe'
                        : '0 0 0 1.5px #cbd5e1',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    fontSize: '10px',
                    fontWeight: 800,
                    color: isDone || isCurrent ? '#ffffff' : '#64748b',
                    zIndex: 2
                  }}
                >
                  {isDone ? '✓' : isCurrent ? '●' : ''}
                </div>

                <div
                  style={{
                    fontSize: '13px',
                    fontWeight: isDone || isCurrent ? 700 : 600,
                    color: isDone || isCurrent ? '#0f172a' : '#64748b'
                  }}
                >
                  {st.role}
                </div>

                <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                  {st.description}
                </div>

                {timeLabel && (
                  <div
                    style={{
                      fontSize: '10.5px',
                      color: isDone ? '#16a34a' : '#2563eb',
                      fontWeight: 600,
                      marginTop: '2px'
                    }}
                  >
                    {timeLabel}
                  </div>
                )}
              </div>
            );
          })}

          {isTerminated && (
            <div style={{ position: 'relative', paddingBottom: 0 }}>
              <div
                style={{
                  position: 'absolute',
                  left: '-28px',
                  top: '2px',
                  width: '20px',
                  height: '20px',
                  borderRadius: '50%',
                  backgroundColor: '#dc2626',
                  border: '2px solid #ffffff',
                  boxShadow: '0 0 0 3px #fecaca',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  fontSize: '10px',
                  fontWeight: 800,
                  color: '#ffffff',
                  zIndex: 2
                }}
              >
                ✕
              </div>

              <div style={{ fontSize: '13px', fontWeight: 700, color: '#991b1b' }}>
                {travel.status}
              </div>

              <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                {terminationTx?.comments || 'Workflow terminated.'}
              </div>

              {(terminationTx?.created || travel.updated) && (
                <div style={{ fontSize: '10.5px', color: '#dc2626', fontWeight: 600, marginTop: '2px' }}>
                  {terminationTx?.author ? `${terminationTx.author} • ` : ''}
                  {terminationTx?.created || travel.updated}
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
