import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ITravelRoleActionProps } from './TravelRoleActionRegistry';
import {
  isHrRequired,
  RM_REJECT_REQUIRES_REASON,
  TRAVEL_STATUS
} from '../../../constants/travelStatuses';
import { UserRole } from '../../../services/RoleHelper';
import { ReportingManagerService } from '../../../services/travel/ReportingManagerService';
import { ConfirmActionModal } from '../shared/ConfirmActionModal';
import styles from './travel.module.scss';

export interface IReportingManagerPanelProps extends ITravelRoleActionProps {
  context: WebPartContext;
}

export const ReportingManagerPanel: React.FC<IReportingManagerPanelProps> = ({
  request,
  currentUser,
  context,
  onChanged
}) => {
  const [anticipatedCost, setAnticipatedCost] = React.useState<string>(
    String(request.anticipatedCost || 0)
  );
  const [advanceAmount, setAdvanceAmount] = React.useState<string>(
    String(request.advanceAmount || 0)
  );
  const [rejectReason, setRejectReason] = React.useState<string>('');
  const [showRejectBox, setShowRejectBox] = React.useState<boolean>(false);
  const [submitting, setSubmitting] = React.useState<boolean>(false);
  const [errorMsg, setErrorMsg] = React.useState<string | null>(null);
  const [confirmApproveOpen, setConfirmApproveOpen] = React.useState<boolean>(false);

  React.useEffect(() => {
    setAnticipatedCost(String(request.anticipatedCost || 0));
    setAdvanceAmount(String(request.advanceAmount || 0));
    setErrorMsg(null);
    setShowRejectBox(false);
    setRejectReason('');
  }, [request.id, request.anticipatedCost, request.advanceAmount]);

  if (currentUser.role !== UserRole.ReportingManager) {
    return null;
  }

  if (request.status !== TRAVEL_STATUS.PendingReportingManager) {
    return (
      <div className={`${styles.alert} ${styles.alertInfo}`}>
        This request is currently in <strong>{request.status}</strong>. No Reporting Manager
        action is required.
      </div>
    );
  }

  const hrNeeded = isHrRequired(
    request.tripType,
    request.typeOfTravel || request.travelType || 'Business'
  );
  const approveLabel = hrNeeded
    ? 'Approve \u2192 Travel + HR'
    : 'Approve \u2192 Travel + Finance Manager';
  const routeHint = hrNeeded
    ? 'Routes to Travel Desk + HR.'
    : 'Domestic + Business: HR approval is skipped (routes to Travel Desk + Finance Manager).';

  const handleApprove = async (): Promise<void> => {
    if (submitting) return;
    setErrorMsg(null);
    setSubmitting(true);
    try {
      const service = new ReportingManagerService(context);
      await service.approveTravelAsReportingManager(
        request.id,
        {
          anticipatedCost: parseFloat(anticipatedCost),
          advanceAmount: parseFloat(advanceAmount)
        },
        currentUser
      );
      onChanged();
    } catch (err) {
      setErrorMsg((err as Error).message || 'Failed to approve request.');
    } finally {
      setSubmitting(false);
    }
  };

  const handleReject = async (): Promise<void> => {
    if (submitting) return;
    if (RM_REJECT_REQUIRES_REASON && !rejectReason.trim()) {
      setErrorMsg('Please enter a rejection reason.');
      return;
    }
    setErrorMsg(null);
    setSubmitting(true);
    try {
      const service = new ReportingManagerService(context);
      await service.rejectTravelAsReportingManager(request.id, rejectReason, currentUser);
      onChanged();
    } catch (err) {
      setErrorMsg((err as Error).message || 'Failed to reject request.');
    } finally {
      setSubmitting(false);
    }
  };

  const isInternational = (request.tripType || '').trim().toLowerCase() === 'international';
  const advCurrency = isInternational ? request.forexExchange || request.currency || 'INR' : 'INR';

  return (
    <div>
      <div className={`${styles.alert} ${styles.alertWarn}`}>
        <strong>Reporting Manager Action:</strong> Verify Anticipated Travel Cost (INR) &amp;{' '}
        {isInternational ? `Travel Forex Advance (${advCurrency})` : 'Travel Advance Cost (INR)'}.
        Edit if needed before approving.
        <div style={{ fontSize: '11px', marginTop: '4px' }}>{routeHint}</div>
      </div>

      {errorMsg && <div className={`${styles.alert} ${styles.alertError}`}>{errorMsg}</div>}

      <div className={styles.formGrid2}>
        <div>
          <label className={styles.formLabel}>Anticipated Travel Cost (INR)</label>
          <input
            type="number"
            className={styles.formControl}
            placeholder="Enter anticipated cost"
            value={anticipatedCost}
            onChange={(e) => setAnticipatedCost(e.target.value)}
            disabled={submitting}
          />
        </div>
        <div>
          <label className={styles.formLabel}>
            {isInternational ? `Travel Forex Advance (${advCurrency})` : 'Travel Advance Cost (INR)'}
          </label>
          <input
            type="number"
            className={styles.formControl}
            placeholder={
              isInternational
                ? `Enter forex advance amount in ${advCurrency}`
                : 'Enter advance amount'
            }
            value={advanceAmount}
            onChange={(e) => setAdvanceAmount(e.target.value)}
            disabled={submitting}
          />
        </div>
      </div>

      {showRejectBox && (
        <div style={{ marginBottom: '12px' }}>
          <label className={styles.formLabel}>
            Rejection Reason {RM_REJECT_REQUIRES_REASON ? '*' : '(Optional)'}
          </label>
          <textarea
            rows={2}
            className={styles.formControl}
            placeholder="Enter reason for rejecting this Travel Request..."
            value={rejectReason}
            onChange={(e) => setRejectReason(e.target.value)}
            disabled={submitting}
          />
        </div>
      )}

      <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
        <button
          type="button"
          className={styles.btnSuccess}
          onClick={() => {
            setErrorMsg(null);
            setConfirmApproveOpen(true);
          }}
          disabled={submitting}
        >
          {submitting ? 'Processing...' : approveLabel}
        </button>

        {!showRejectBox ? (
          <button
            type="button"
            className={styles.btnDanger}
            onClick={() => setShowRejectBox(true)}
            disabled={submitting}
          >
            Reject
          </button>
        ) : (
          <>
            <button
              type="button"
              className={styles.btnDanger}
              onClick={handleReject}
              disabled={submitting}
            >
              Confirm Reject
            </button>
            <button
              type="button"
              className={styles.btnSecondary}
              onClick={() => {
                setShowRejectBox(false);
                setErrorMsg(null);
              }}
              disabled={submitting}
            >
              Cancel
            </button>
          </>
        )}
      </div>
      <ConfirmActionModal
        open={confirmApproveOpen}
        title="Confirm Travel Approval"
        message={`Approve Travel Request ${request.travelNumber || request.title} and forward (${hrNeeded ? 'Travel Desk + HR' : 'Travel Desk + Finance Manager'})?`}
        confirmLabel="Confirm Approve"
        tone="approve"
        isBusy={submitting}
        busyLabel="Processing..."
        onCancel={() => setConfirmApproveOpen(false)}
        onConfirm={async () => {
          setConfirmApproveOpen(false);
          await handleApprove();
        }}
      />
    </div>
  );
};
