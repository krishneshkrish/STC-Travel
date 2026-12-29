import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { parseAuditTrail } from '../../../../services/AuditTrailHelper';
import { DownloadClaimFormModal } from '../../DownloadClaimFormModal';
import { ExpenseFinanceService } from '../services/ExpenseFinanceService';
import { ExpenseBillPreviewPanel } from '../components/ExpenseBillPreviewPanel';
import { ExpenseStatusTimeline } from '../components/ExpenseStatusTimeline';
import {
  canRoleDownloadBill,
  isFinalApprovedExpenseStatus,
  isPendingFinanceExpenseStatus
} from '../types/expenseTypes';
import { ConfirmActionModal } from '../../shared/ConfirmActionModal';

export interface IFinanceExpenseDetailViewProps {
  user: IUserInfo;
  claim: IExpensePayload;
  linkedTravel: ITravelRequest | null;
  financeService: ExpenseFinanceService;
  isRefreshing: boolean;
  isSubmittingAction: boolean;
  onRefresh: () => void;
  onBack: () => void;
  onApprove: (remarks: string) => Promise<void>;
  onReject: (reason: string) => Promise<void>;
  onSettle: (settlementReference: string, remarks: string) => Promise<void>;
}

export const FinanceExpenseDetailView: React.FC<IFinanceExpenseDetailViewProps> = ({
  user,
  claim,
  linkedTravel,
  financeService,
  isRefreshing,
  isSubmittingAction,
  onRefresh,
  onBack,
  onApprove,
  onReject,
  onSettle
}) => {
  const [remarks, setRemarks] = React.useState<string>('');
  const [confirmAction, setConfirmAction] = React.useState<'approve' | 'reject' | 'settle' | null>(null);
  const [settlementRef, setSettlementRef] = React.useState<string>('');
  const [actionError, setActionError] = React.useState<string | null>(null);
  const [showDownloadModal, setShowDownloadModal] = React.useState<boolean>(false);

  React.useEffect(() => {
    setRemarks('');
    setSettlementRef('');
    setActionError(null);
  }, [claim.claimReference, claim.id]);

  const canActAsFinanceManager =
    ((user.role === UserRole.PurchasePerson || user.role === UserRole.SuperAdmin) &&
      isPendingFinanceExpenseStatus(claim.status)) ||
    ((user.role === UserRole.ReportingManager || user.role === UserRole.SuperAdmin) &&
      claim.status === 'Pending Reporting Manager') ||
    ((user.role === UserRole.PurchaseAdmin || user.role === UserRole.SuperAdmin) &&
      claim.status === 'Pending Purchase Admin');

  const canSettleAsFinanceTeam =
    (user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) &&
    isFinalApprovedExpenseStatus(claim.status) &&
    claim.settlementStatus !== 'Settled';

  const currency = claim.financials?.currency || claim.linkedTravel?.currency || 'INR';
  const totalClaim = claim.financials?.totalClaim || 0;
  const advanceDeducted = claim.financials?.advanceDeducted || 0;
  const netPayable = claim.financials?.netPayable !== undefined
    ? claim.financials.netPayable
    : Math.max(0, totalClaim - advanceDeducted);

  const auditEntries = React.useMemo(
    () => parseAuditTrail((claim as any).auditTrail),
    [claim]
  );

  const handleApproveClick = async (): Promise<void> => {
    setActionError(null);
    try {
      await onApprove(remarks);
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to approve expense claim.');
    }
  };

  const handleRejectClick = async (): Promise<void> => {
    setActionError(null);
    let reasonToUse = remarks.trim();
    if (!reasonToUse) {
      const prompted = window.prompt(
        `Enter rejection reason for ${claim.claimReference}:`,
        ''
      );
      if (prompted === null) return;
      reasonToUse = prompted.trim();
    }
    if (!reasonToUse) {
      setActionError('Please enter a rejection reason in Remarks before rejecting.');
      return;
    }
    try {
      await onReject(reasonToUse);
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to reject expense claim.');
    }
  };

  const handleSettleClick = async (): Promise<void> => {
    setActionError(null);
    if (!settlementRef.trim()) {
      setActionError('Please enter a Settlement Reference / Transaction ID.');
      return;
    }
    try {
      await onSettle(settlementRef.trim(), remarks);
      setSettlementRef('');
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to record settlement.');
    }
  };

  return (
    <div style={{ padding: '4px', width: '100%', boxSizing: 'border-box', fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif' }}>
      {/* Header */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 700, color: '#0f172a' }}>
            💳 Expense Claim: {claim.claimReference}
          </h2>
          <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
            Linked Travel: <strong>{claim.linkedTravel?.travelReference || claim.travelNumber || '-'}</strong> ({claim.linkedTravel?.destination || '-'}) • Employee: <strong>{claim.claimant?.name || claim.requestedBy || '-'}</strong>
          </p>
        </div>

        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
          <button
            type="button"
            onClick={() => setShowDownloadModal(true)}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1.5px solid #cbd5e1',
              padding: '8px 14px',
              borderRadius: '6px',
              cursor: 'pointer',
              fontWeight: 600,
              fontSize: '13px'
            }}
          >
            📥 Download Claim Form
          </button>
          <button
            type="button"
            onClick={onRefresh}
            disabled={isRefreshing}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1.5px solid #cbd5e1',
              padding: '8px 14px',
              borderRadius: '6px',
              cursor: isRefreshing ? 'wait' : 'pointer',
              fontWeight: 600,
              fontSize: '13px'
            }}
          >
            🔄 {isRefreshing ? 'Refreshing...' : 'Refresh'}
          </button>
          <button
            type="button"
            onClick={onBack}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1.5px solid #cbd5e1',
              padding: '8px 16px',
              borderRadius: '6px',
              cursor: 'pointer',
              fontWeight: 600,
              fontSize: '13px'
            }}
          >
            ← Back to List
          </button>
        </div>
      </div>

      {/* Main 2-column Detail Layout */}
      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', alignItems: 'flex-start' }}>
        {/* Left Main Column */}
        <div style={{ flex: '1.45 1 560px', minWidth: 0, display: 'flex', flexDirection: 'column', gap: '18px' }}>
          {/* Financial Summary Card */}
          <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '18px 20px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(170px, 1fr))', gap: '14px' }}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Total Claim</div>
              <div style={{ fontSize: '20px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>
                {currency} {totalClaim.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Advance Deducted</div>
              <div style={{ fontSize: '20px', fontWeight: 700, color: '#d97706', marginTop: '4px' }}>
                {currency} {advanceDeducted.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Net Payable</div>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#059669', marginTop: '4px' }}>
                {currency} {netPayable.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </div>
            </div>
          </div>

          {/* Separate Bill Preview Panel */}
          <ExpenseBillPreviewPanel
            claim={claim}
            financeService={financeService}
            allowDownload={canRoleDownloadBill(user.role)}
          />

          {/* Role Action Card (Finance Manager Approval vs Finance Team Settlement) */}
          <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '20px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
            <strong style={{ fontSize: '14px', color: '#0f172a', display: 'block', marginBottom: '12px' }}>
              {user.role === UserRole.FinanceTeam
                ? 'Settlement Processing (Finance Team)'
                : user.role === UserRole.PurchaseAdmin
                ? 'Role Action (Purchase Admin)'
                : 'Role Action (Finance Manager — PurchasePerson)'}
            </strong>

            {canActAsFinanceManager ? (
              <div>
                <div style={{ backgroundColor: '#eff6ff', border: '1px solid #bfdbfe', color: '#1e40af', padding: '10px 14px', borderRadius: '8px', fontSize: '12.5px', marginBottom: '14px' }}>
                  {user.role === UserRole.PurchaseAdmin ? (
                    <>
                      <strong>Purchase Admin Action:</strong> Review the claim, supporting bills, and approval history, then give final approval (to <strong>Finance Team</strong> for settlement) or reject.
                    </>
                  ) : (
                    <>
                      <strong>Finance Manager Action:</strong> Verify all bills grouped by Expense Type and the net payable amount, then forward to <strong>Reporting Manager</strong> or reject.
                    </>
                  )}
                </div>

                {actionError && (
                  <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', color: '#991b1b', padding: '10px 14px', borderRadius: '8px', fontSize: '12.5px', fontWeight: 600, marginBottom: '14px' }}>
                    ⚠️ {actionError}
                  </div>
                )}

                <div style={{ marginBottom: '14px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    {user.role === UserRole.PurchaseAdmin
                      ? 'Purchase Admin Remarks (required if rejecting)'
                      : 'Finance Remarks (required if rejecting)'}
                  </label>
                  <textarea
                    rows={2}
                    value={remarks}
                    onChange={e => setRemarks(e.target.value)}
                    disabled={isSubmittingAction}
                    placeholder={
                      user.role === UserRole.PurchaseAdmin
                        ? 'Optional approval notes, or mandatory reason if rejecting...'
                        : 'Optional verification notes for Reporting Manager, or mandatory reason if rejecting...'
                    }
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px 10px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', fontFamily: 'inherit', resize: 'vertical' }}
                  />
                </div>

                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    disabled={isSubmittingAction}
                    onClick={() => {
                      setActionError(null);
                      setConfirmAction('approve');
                    }}
                    style={{
                      backgroundColor: '#16a34a',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 16px',
                      borderRadius: '6px',
                      fontSize: '13px',
                      fontWeight: 700,
                      cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                      opacity: isSubmittingAction ? 0.7 : 1
                    }}
                  >
                    {isSubmittingAction
                      ? 'Submitting...'
                      : user.role === UserRole.PurchaseAdmin
                      ? '✓ Approve'
                      : '✓ Approve → Reporting Manager'}
                  </button>

                  <button
                    type="button"
                    disabled={isSubmittingAction}
                    onClick={() => {
                      setActionError(null);
                      setConfirmAction('reject');
                    }}
                    style={{
                      backgroundColor: '#dc2626',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 16px',
                      borderRadius: '6px',
                      fontSize: '13px',
                      fontWeight: 700,
                      cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                      opacity: isSubmittingAction ? 0.7 : 1
                    }}
                  >
                    ✕ Reject
                  </button>
                </div>
              </div>
            ) : canSettleAsFinanceTeam ? (
              <div>
                <div style={{ backgroundColor: '#f0fdf4', border: '1px solid #86efac', color: '#166534', padding: '10px 14px', borderRadius: '8px', fontSize: '12.5px', marginBottom: '14px' }}>
                  <strong>Approved for Settlement:</strong> All approval stages are complete. Record the settlement reference and details below (Approval Status remains <strong>Approved</strong>).
                </div>

                {actionError && (
                  <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', color: '#991b1b', padding: '10px 14px', borderRadius: '8px', fontSize: '12.5px', fontWeight: 600, marginBottom: '14px' }}>
                    ⚠️ {actionError}
                  </div>
                )}

                <div style={{ marginBottom: '12px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Settlement Reference / UTR *
                  </label>
                  <input
                    type="text"
                    value={settlementRef}
                    onChange={e => setSettlementRef(e.target.value)}
                    disabled={isSubmittingAction}
                    placeholder="e.g., UTR-2026-88412"
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px 10px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>

                <div style={{ marginBottom: '14px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Settlement Remarks (Optional)
                  </label>
                  <textarea
                    rows={2}
                    value={remarks}
                    onChange={e => setRemarks(e.target.value)}
                    disabled={isSubmittingAction}
                    placeholder="Optional payout or bank transfer notes..."
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px 10px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', fontFamily: 'inherit', resize: 'vertical' }}
                  />
                </div>

                <button
                  type="button"
                  disabled={isSubmittingAction}
                  onClick={() => {
                    setActionError(null);
                    if (!settlementRef.trim()) {
                      setActionError('Please enter a Settlement Reference / Transaction ID.');
                      return;
                    }
                    setConfirmAction('settle');
                  }}
                  style={{
                    backgroundColor: '#059669',
                    color: '#ffffff',
                    border: 'none',
                    padding: '9px 16px',
                    borderRadius: '6px',
                    fontSize: '13px',
                    fontWeight: 700,
                    cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                    opacity: isSubmittingAction ? 0.7 : 1
                  }}
                >
                  {isSubmittingAction ? 'Recording...' : '✓ Mark as Settled'}
                </button>
              </div>
            ) : (
              <div style={{ backgroundColor: '#f8fafc', border: '1px solid #e2e8f0', color: '#475569', padding: '10px 14px', borderRadius: '8px', fontSize: '12.5px' }}>
                {claim.settlementStatus === 'Settled' ? (
                  <span>
                    <strong>Settled:</strong> Settlement Reference <strong>{claim.settlementDetails?.reference || 'Recorded'}</strong>.
                  </span>
                ) : user.role === UserRole.FinanceTeam ? (
                  <span>
                    Read-only view as <strong>Finance Team</strong>. Settlement is available once all approval stages complete (Status: <strong>{claim.status}</strong>).
                  </span>
                ) : (
                  <span>
                    Read-only view as <strong>Finance Manager (PurchasePerson)</strong>. Actions are available when status is <strong>Pending Finance Manager</strong> (Current stage: <strong>{claim.status}</strong>).
                  </span>
                )}
              </div>
            )}

            {/* Expense Audit Trail */}
            <div style={{ marginTop: '18px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
              <strong style={{ fontSize: '12.5px', color: '#0f172a', display: 'block', marginBottom: '6px' }}>
                Expense Audit Trail
              </strong>
              {auditEntries.length === 0 ? (
                <div style={{ fontSize: '12px', color: '#94a3b8' }}>No structured audit entries recorded yet.</div>
              ) : (
                <div style={{ fontSize: '12px', borderLeft: '2px solid #cbd5e1', paddingLeft: '12px' }}>
                  {auditEntries.map((entry, idx) => (
                    <div key={idx} style={{ marginBottom: idx === auditEntries.length - 1 ? 0 : '8px' }}>
                      <div style={{ color: '#1e293b', fontWeight: 500 }}>
                        <strong>{entry.actorName || entry.actorRole}</strong> ({entry.actorRole}) — {entry.action}
                      </div>
                      {entry.comment && <div style={{ color: '#475569', marginTop: '2px' }}>Note: {entry.comment}</div>}
                      <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                        {new Date(entry.timestamp).toLocaleString('en-GB')}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Right Column: Vertical Status Timeline */}
        <div style={{ flex: '0.95 1 310px', maxWidth: '420px', minWidth: '280px' }}>
          <ExpenseStatusTimeline
            status={claim.status}
            entryCount={(claim.expenses || []).length}
            auditEntries={auditEntries}
          />
        </div>
      </div>

      {showDownloadModal && (
        <DownloadClaimFormModal
          claim={claim}
          linkedTravel={linkedTravel}
          onClose={() => setShowDownloadModal(false)}
        />
      )}

      <ConfirmActionModal
        open={confirmAction !== null}
        title={
          confirmAction === 'approve'
            ? (user.role === UserRole.PurchaseAdmin
              ? 'Confirm Final Approval'
              : 'Confirm Approval → Reporting Manager')
            : confirmAction === 'settle'
            ? 'Confirm Settlement'
            : 'Confirm Rejection'
        }
        message={
          confirmAction === 'approve'
            ? (user.role === UserRole.PurchaseAdmin
              ? `Approve expense claim ${claim.claimReference}? This is the final approval stage.`
              : `Approve expense claim ${claim.claimReference} and forward it to the next stage?`)
            : confirmAction === 'settle'
            ? `Mark claim ${claim.claimReference} as settled with reference '${settlementRef.trim()}'?`
            : `Reject expense claim ${claim.claimReference}?`
        }
        confirmLabel={
          confirmAction === 'approve'
            ? 'Confirm Approve'
            : confirmAction === 'settle'
            ? 'Confirm Settle'
            : 'Confirm Reject'
        }
        tone={confirmAction === 'reject' ? 'reject' : 'approve'}
        isBusy={isSubmittingAction}
        busyLabel="Saving..."
        onCancel={() => setConfirmAction(null)}
        onConfirm={async () => {
          const action = confirmAction;
          setConfirmAction(null);
          if (action === 'approve') {
            await handleApproveClick();
          } else if (action === 'reject') {
            await handleRejectClick();
          } else if (action === 'settle') {
            await handleSettleClick();
          }
        }}
      />
    </div>
  );
};
