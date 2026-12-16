import * as React from 'react';
import { IAuditEntry } from '../../../services/AuditTrailHelper';
import {
  isHrRequired,
  TRAVEL_STATUS,
  wasReportingManagerStepSkipped
} from '../../../constants/travelStatuses';
import styles from './travel.module.scss';

export interface IStatusTimelineProps {
  status: string;
  tripType: string;
  typeOfTravel: string;
  audit: IAuditEntry[];
  kind?: 'travel' | 'expense';
}

interface ITimelineStep {
  key: string;
  title: string;
  desc: string;
  state: 'done' | 'current' | 'pending' | 'skipped' | 'rejected';
  timestamp?: string;
}

function findAuditTime(audit: IAuditEntry[], matchText: string): string | undefined {
  const found = audit.find(
    (entry) =>
      entry.toStatus === matchText ||
      entry.action.toLowerCase().indexOf(matchText.toLowerCase()) !== -1
  );
  return found ? new Date(found.timestamp).toLocaleString() : undefined;
}

export const StatusTimeline: React.FC<IStatusTimelineProps> = ({
  status,
  tripType,
  typeOfTravel,
  audit,
  kind = 'travel'
}) => {
  if (kind === 'expense') {
    // Generic fallback for Expense module reuse
    return (
      <div className={styles.vTimeline}>
        <div className={`${styles.vStep} ${styles.vStepCurrent}`}>
          <div className={styles.vDot}>●</div>
          <div className={styles.vStepTitle}>{status}</div>
          <div className={styles.vStepDesc}>Current Expense stage</div>
        </div>
      </div>
    );
  }

  const hrRequired = isHrRequired(tripType, typeOfTravel);
  const rmSkipped = wasReportingManagerStepSkipped(audit);
  const isRejected = status === TRAVEL_STATUS.Rejected;
  const isCancelled = status === TRAVEL_STATUS.Cancelled;

  const orderMap: { [status: string]: number } = {
    [TRAVEL_STATUS.PendingReportingManager]: 1,
    [TRAVEL_STATUS.PendingHRReview]: 2,
    [TRAVEL_STATUS.PendingFinanceReview]: 3,
    [TRAVEL_STATUS.PendingPurchaseAdmin]: 4,
    [TRAVEL_STATUS.AdminApproved]: 5,
    [TRAVEL_STATUS.Approved]: 6
  };

  const currentIdx = orderMap[status] !== undefined ? orderMap[status] : 1;

  const resolveState = (stepIdx: number): 'done' | 'current' | 'pending' => {
    if (status === TRAVEL_STATUS.Approved) return 'done';
    if (isRejected || isCancelled) {
      return stepIdx < currentIdx ? 'done' : 'pending';
    }
    if (stepIdx < currentIdx) return 'done';
    if (stepIdx === currentIdx) return 'current';
    return 'pending';
  };

  const steps: ITimelineStep[] = [
    {
      key: 'created',
      title: 'Request Created',
      desc: `Trip: ${tripType || 'Domestic'} | Type: ${typeOfTravel || 'Business'}`,
      state: 'done',
      timestamp: audit.length > 0 ? new Date(audit[0].timestamp).toLocaleString() : undefined
    },
    ...(!rmSkipped
      ? [
          {
            key: TRAVEL_STATUS.PendingReportingManager,
            title: 'Reporting Manager',
            desc: 'Verify / edit Anticipated Cost & Travel Advance Cost',
            state: resolveState(1),
            timestamp:
              findAuditTime(audit, TRAVEL_STATUS.PendingHRReview) ||
              findAuditTime(audit, TRAVEL_STATUS.PendingFinanceReview)
          }
        ]
      : []),
    ...(hrRequired
      ? [
          {
            key: TRAVEL_STATUS.PendingHRReview,
            title: 'Travel Desk + HR Review',
            desc: 'Visible in Travel Desk; HR uploads supporting documents',
            state: resolveState(2),
            timestamp: findAuditTime(audit, TRAVEL_STATUS.PendingFinanceReview)
          }
        ]
      : []),
    {
      key: TRAVEL_STATUS.PendingFinanceReview,
      title: 'Finance Team',
      desc: hrRequired
        ? 'Verify cost, advance & HR documents'
        : 'Visible in Travel Desk; Finance verifies cost & advance',
      state: resolveState(3),
      timestamp: findAuditTime(audit, TRAVEL_STATUS.PendingPurchaseAdmin)
    },
    {
      key: TRAVEL_STATUS.PendingPurchaseAdmin,
      title: 'Purchase Admin',
      desc: 'Admin Head approval',
      state: resolveState(4),
      timestamp: findAuditTime(audit, TRAVEL_STATUS.AdminApproved)
    },
    {
      key: TRAVEL_STATUS.AdminApproved,
      title: 'Travel Desk: MD Approval',
      desc: 'Travel Desk sets status to MD Approval',
      state: resolveState(5),
      timestamp: findAuditTime(audit, TRAVEL_STATUS.Approved)
    },
    {
      key: TRAVEL_STATUS.Approved,
      title: 'Approved (Final)',
      desc: 'Ready for Expense Claim',
      state: status === TRAVEL_STATUS.Approved ? 'done' : 'pending',
      timestamp: findAuditTime(audit, TRAVEL_STATUS.Approved)
    }
  ];

  if (isRejected) {
    steps.push({
      key: TRAVEL_STATUS.Rejected,
      title: 'Rejected',
      desc: 'Request was rejected during approval',
      state: 'rejected',
      timestamp: findAuditTime(audit, TRAVEL_STATUS.Rejected)
    });
  }

  if (isCancelled) {
    steps.push({
      key: TRAVEL_STATUS.Cancelled,
      title: 'Cancelled',
      desc: 'Request was cancelled',
      state: 'rejected',
      timestamp: findAuditTime(audit, TRAVEL_STATUS.Cancelled)
    });
  }

  const stateClassMap: { [key: string]: string } = {
    done: styles.vStepDone,
    current: styles.vStepCurrent,
    pending: styles.vStepPending,
    skipped: styles.vStepSkipped,
    rejected: styles.vStepRejected
  };

  const dotSymbolMap: { [key: string]: string } = {
    done: '✓',
    current: '●',
    pending: '',
    skipped: '–',
    rejected: '✕'
  };

  return (
    <div className={styles.vTimeline}>
      {steps.map((step) => (
        <div key={step.key} className={`${styles.vStep} ${stateClassMap[step.state]}`}>
          <div className={styles.vDot}>{dotSymbolMap[step.state]}</div>
          <div className={styles.vStepTitle}>{step.title}</div>
          <div className={styles.vStepDesc}>{step.desc}</div>
          {step.timestamp && <div className={styles.vStepTime}>{step.timestamp}</div>}
        </div>
      ))}
    </div>
  );
};
