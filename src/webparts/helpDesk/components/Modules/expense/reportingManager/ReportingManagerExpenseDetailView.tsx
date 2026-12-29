import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import {
  EXPENSE_STATUS,
  IExpenseClaimGroup,
  IExpenseEntryRow,
  formatDateShort,
  formatINR,
  getExpenseStatusBadgeStyle,
  isPendingReportingManager
} from '../types/expenseTypes';
import { ReportingManagerExpenseService } from '../services/ReportingManagerExpenseService';
import { ExpenseStatusTimeline } from '../components/ExpenseStatusTimeline';
import { ExpenseAuditTrail } from '../components/ExpenseAuditTrail';
import { InAppDocumentViewerModal } from '../components/InAppDocumentViewerModal';

export interface IReportingManagerExpenseDetailViewProps {
  user: IUserInfo;
  claim: IExpenseClaimGroup;
  service: ReportingManagerExpenseService;
  onBack: () => void;
  onReload: (claimNumber: string) => Promise<void>;
}

type ConfirmAction = 'approve' | 'reject' | null;

export const ReportingManagerExpenseDetailView: React.FC<IReportingManagerExpenseDetailViewProps> = ({
  user,
  claim,
  service,
  onBack,
  onReload
}) => {
  const [selectedEntryId, setSelectedEntryId] = React.useState<number>(
    claim.entries[0]?.itemId || 0
  );
  const [viewerOpen, setViewerOpen] = React.useState<boolean>(false);
  const [viewerIndex, setViewerIndex] = React.useState<number>(0);

  const [confirmAction, setConfirmAction] = React.useState<ConfirmAction>(null);
  const [actionComment, setActionComment] = React.useState<string>('');
  const [commentError, setCommentError] = React.useState<string | null>(null);
  const [isSaving, setIsSaving] = React.useState<boolean>(false);
  const [feedback, setFeedback] = React.useState<{ type: 'success' | 'error'; message: string } | null>(null);

  React.useEffect(() => {
    if (claim.entries.length > 0 && !claim.entries.some(e => e.itemId === selectedEntryId)) {
      setSelectedEntryId(claim.entries[0].itemId);
    }
  }, [claim.entries, selectedEntryId]);

  // Group entries by Expense Type preserving order
  const groupedEntries = React.useMemo(() => {
    const map: Record<string, IExpenseEntryRow[]> = {};
    const order: string[] = [];
    claim.entries.forEach(entry => {
      const key = entry.expenseType || 'Other Expenses';
      if (!map[key]) {
        map[key] = [];
        order.push(key);
      }
      map[key].push(entry);
    });
    return order.map(type => {
      const items = map[type];
      const subtotal = items.reduce((sum, item) => sum + (Number(item.amount) || 0), 0);
      return { type, items, subtotal };
    });
  }, [claim.entries]);

  const selectedEntry =
    claim.entries.find(e => e.itemId === selectedEntryId) || claim.entries[0] || null;

  const canAct =
    claim.raisedMode !== 'OnBehalf' &&
    isPendingReportingManager(claim.claimStatus) &&
    !claim.hasMixedStatuses;

  const statusBadge = getExpenseStatusBadgeStyle(claim.claimStatus);

  const handleDownloadClaimForm = (): void => {
    try {
      const html = service.generateClaimFormHtml(claim);
      const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      const safeName = (claim.claimNumber || 'claim').replace(/[^a-zA-Z0-9_-]/g, '_');
      link.href = url;
      link.download = `Helpdesk_Expense_Claim_${safeName}.html`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (err: any) {
      setFeedback({
        type: 'error',
        message: err?.message || 'Unable to generate the Expense Claim Form.'
      });
    }
  };

  const openConfirmModal = (action: ConfirmAction): void => {
    setConfirmAction(action);
    setActionComment('');
    setCommentError(null);
    setFeedback(null);
  };

  const handleConfirmSubmit = async (): Promise<void> => {
    if (!confirmAction || isSaving) return;

    const trimmed = actionComment.trim();
    if (confirmAction === 'reject' && !trimmed) {
      setCommentError('A rejection comment is required.');
      return;
    }

    setIsSaving(true);
    setCommentError(null);
    setFeedback(null);

    try {
      if (confirmAction === 'approve') {
        await service.approveClaim(user, claim.claimNumber, trimmed || undefined);
        setConfirmAction(null);
        setFeedback({
          type: 'success',
          message: `Claim ${claim.claimNumber} approved and moved to '${EXPENSE_STATUS.PENDING_PURCHASE_ADMIN}'.`
        });
      } else {
        await service.rejectClaim(user, claim.claimNumber, trimmed);
        setConfirmAction(null);
        setFeedback({
          type: 'success',
          message: `Claim ${claim.claimNumber} has been rejected.`
        });
      }
      await onReload(claim.claimNumber);
    } catch (err: any) {
      const msg = err?.message || 'Failed to update claim status.';
      setConfirmAction(null);
      setFeedback({ type: 'error', message: msg });
      // Reload live state from SharePoint in case another user updated the claim
      await onReload(claim.claimNumber).catch(() => undefined);
    } finally {
      setIsSaving(false);
    }
  };

  const entryDate = (entry: IExpenseEntryRow): string => {
    if (entry.checkInDate && entry.checkOutDate) {
      return `${formatDateShort(entry.checkInDate)} – ${formatDateShort(entry.checkOutDate)}`;
    }
    if (entry.startDate && entry.endDate) {
      return `${formatDateShort(entry.startDate)} – ${formatDateShort(entry.endDate)}`;
    }
    return formatDateShort(entry.expenseDate || entry.checkInDate || entry.startDate);
  };

  return (
    <div>
      {/* Header */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: '12px',
          marginBottom: '20px'
        }}
      >
        <div>
          <h2 style={{ fontSize: '22px', fontWeight: 700, color: '#0f172a', margin: 0 }}>
            Expense Claim: {claim.claimNumber}
          </h2>
          <p style={{ fontSize: '13px', color: '#64748b', margin: '4px 0 0 0' }}>
            Linked Travel: <strong>{claim.travelNumber || '-'}</strong> &bull; Employee:{' '}
            <strong>{claim.employeeName || claim.employeeEmail}</strong> &bull; Read-only view
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
          <button
            type="button"
            onClick={handleDownloadClaimForm}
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
            Download Claim Form
          </button>
          <button
            type="button"
            onClick={onBack}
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
            ← Back to List
          </button>
        </div>
      </div>

      {feedback && (
        <div
          style={{
            backgroundColor: feedback.type === 'success' ? '#f0fdf4' : '#fef2f2',
            border: `1px solid ${feedback.type === 'success' ? '#86efac' : '#fca5a5'}`,
            color: feedback.type === 'success' ? '#166534' : '#991b1b',
            padding: '12px 14px',
            borderRadius: '8px',
            fontSize: '13px',
            marginBottom: '16px',
            fontWeight: 600
          }}
        >
          {feedback.message}
        </div>
      )}

      {claim.hasMixedStatuses && (
        <div
          style={{
            backgroundColor: '#fffbeb',
            border: '1px solid #fde68a',
            color: '#92400e',
            padding: '12px 14px',
            borderRadius: '8px',
            fontSize: '12.5px',
            marginBottom: '16px'
          }}
        >
          Warning: Entries in this claim have inconsistent statuses in SharePoint. Actions are disabled until resolved.
        </div>
      )}

      {/* Main 2-column layout (container-responsive via ExpenseResponsiveStyles) */}
      <div className="hd-exp-detail-layout">
        {/* Left column: Grouped entries + isolated bill preview + actions */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px', minWidth: 0 }}>
          {/* Financial Summary Strip */}
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '16px 20px',
              display: 'grid',
              gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))',
              gap: '12px'
            }}
          >
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>
                Total Claim
              </div>
              <div style={{ fontSize: '18px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>
                {formatINR(claim.totalAmount, claim.currency)}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>
                Advance Deducted
              </div>
              <div style={{ fontSize: '18px', fontWeight: 700, color: '#475569', marginTop: '2px' }}>
                {formatINR(claim.advanceAmount, claim.currency)}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase' }}>
                Net Payable
              </div>
              <div style={{ fontSize: '18px', fontWeight: 700, color: '#1d4ed8', marginTop: '2px' }}>
                {formatINR(claim.netPayable, claim.currency)}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>
                Status
              </div>
              <span
                style={{
                  display: 'inline-block',
                  marginTop: '4px',
                  padding: '3px 10px',
                  borderRadius: '12px',
                  fontSize: '11px',
                  fontWeight: 700,
                  backgroundColor: statusBadge.bg,
                  color: statusBadge.color,
                  border: `1px solid ${statusBadge.border}`
                }}
              >
                {claim.claimStatus}
              </span>
            </div>
          </div>

          {/* Grouped Entries & Selected Entry Bill Panel */}
          <div
            className="hd-exp-bill-card"
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '20px',
              boxShadow: '0 1px 3px rgba(0,0,0,0.05)'
            }}
          >
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                marginBottom: '14px',
                flexWrap: 'wrap',
                gap: '8px'
              }}
            >
              <strong style={{ fontSize: '14px', color: '#0f172a' }}>
                Entries by Expense Type &amp; Bill Preview
              </strong>
              <span style={{ fontSize: '12px', color: '#64748b' }}>
                Select an entry to view only its bill
              </span>
            </div>

            <div className="hd-exp-bill-layout">
              {/* Left: Grouped Entries */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', minWidth: 0 }}>
                {groupedEntries.map(group => (
                  <div
                    key={group.type}
                    style={{
                      border: '1px solid #e2e8f0',
                      borderRadius: '8px',
                      overflow: 'hidden'
                    }}
                  >
                    <div
                      style={{
                        backgroundColor: '#f8fafc',
                        padding: '8px 12px',
                        fontSize: '12px',
                        fontWeight: 700,
                        color: '#1e293b',
                        display: 'flex',
                        justifyContent: 'space-between',
                        gap: '8px',
                        borderBottom: '1px solid #e2e8f0'
                      }}
                    >
                      <span style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        {group.type} ({group.items.length})
                      </span>
                      <span style={{ whiteSpace: 'nowrap', flexShrink: 0 }}>{formatINR(group.subtotal, claim.currency)}</span>
                    </div>
                    {group.items.map(item => {
                      const isSelected = selectedEntry && item.itemId === selectedEntry.itemId;
                      return (
                        <button
                          key={item.itemId}
                          type="button"
                          onClick={() => setSelectedEntryId(item.itemId)}
                          style={{
                            width: '100%',
                            textAlign: 'left',
                            padding: '10px 12px',
                            border: 'none',
                            borderBottom: '1px solid #f1f5f9',
                            borderLeft: isSelected ? '3px solid #2563eb' : '3px solid transparent',
                            backgroundColor: isSelected ? '#eff6ff' : '#ffffff',
                            cursor: 'pointer',
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            gap: '8px'
                          }}
                        >
                          <div style={{ minWidth: 0 }}>
                            <div style={{ fontSize: '12.5px', fontWeight: 600, color: '#0f172a' }}>
                              {item.merchant || item.hotelName || item.fromLocation || item.expenseType || `Entry #${item.itemId}`}
                            </div>
                            <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                              {entryDate(item)} &bull; {item.bills.length}{' '}
                              {item.bills.length === 1 ? 'bill' : 'bills'}
                            </div>
                          </div>
                          <strong style={{ fontSize: '12.5px', color: '#0f172a', whiteSpace: 'nowrap', flexShrink: 0 }}>
                            {formatINR(item.amount, claim.currency)}
                          </strong>
                        </button>
                      );
                    })}
                  </div>
                ))}
              </div>

              {/* Right: Read-only Entry Details + Isolated Bill Preview */}
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  borderRadius: '8px',
                  border: '1px solid #e2e8f0',
                  padding: '14px',
                  minWidth: 0
                }}
              >
                {selectedEntry ? (
                  <>
                    <div
                      style={{
                        fontSize: '11px',
                        fontWeight: 700,
                        color: '#2563eb',
                        textTransform: 'uppercase',
                        marginBottom: '10px'
                      }}
                    >
                      Selected Entry (Read-Only)
                    </div>
                    <div
                      className="hd-exp-fields-2col"
                      style={{
                        fontSize: '12px',
                        marginBottom: '14px'
                      }}
                    >
                      <div>
                        <div style={{ color: '#64748b', fontSize: '11px' }}>Expense Type</div>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{selectedEntry.expenseType || '-'}</div>
                      </div>
                      <div>
                        <div style={{ color: '#64748b', fontSize: '11px' }}>Amount</div>
                        <div style={{ fontWeight: 700, color: '#0f172a' }}>
                          {formatINR(selectedEntry.amount, claim.currency)}
                        </div>
                      </div>
                      <div>
                        <div style={{ color: '#64748b', fontSize: '11px' }}>Merchant / Hotel</div>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>
                          {selectedEntry.merchant || selectedEntry.hotelName || '-'}
                        </div>
                      </div>
                      <div>
                        <div style={{ color: '#64748b', fontSize: '11px' }}>Invoice #</div>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{selectedEntry.invoiceNumber || '-'}</div>
                      </div>
                      <div>
                        <div style={{ color: '#64748b', fontSize: '11px' }}>Date</div>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{entryDate(selectedEntry)}</div>
                      </div>
                      {(selectedEntry.fromLocation || selectedEntry.toLocation) && (
                        <div>
                          <div style={{ color: '#64748b', fontSize: '11px' }}>Route</div>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>
                            {selectedEntry.fromLocation || '-'} → {selectedEntry.toLocation || '-'}
                          </div>
                        </div>
                      )}
                      {selectedEntry.expenseNotes && (
                        <div style={{ gridColumn: '1 / -1' }}>
                          <div style={{ color: '#64748b', fontSize: '11px' }}>Notes</div>
                          <div style={{ color: '#334155' }}>{selectedEntry.expenseNotes}</div>
                        </div>
                      )}
                    </div>

                    <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: '12px' }}>
                      <div style={{ fontSize: '12px', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
                        Entry Bill(s) ({selectedEntry.bills.length})
                      </div>
                      {selectedEntry.bills.length === 0 ? (
                        <div style={{ fontSize: '12px', color: '#64748b', fontStyle: 'italic' }}>
                          {selectedEntry.hasMissingBill
                            ? `Mapped bill not found: ${selectedEntry.missingBillNames.join(', ')}`
                            : 'No bill attached to this entry.'}
                        </div>
                      ) : (
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                          {selectedEntry.bills.map((bill, idx) => (
                            <div
                              key={bill.serverRelativeUrl}
                              style={{
                                backgroundColor: '#ffffff',
                                border: '1px solid #cbd5e1',
                                borderRadius: '6px',
                                padding: '8px 10px',
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                gap: '8px'
                              }}
                            >
                              <span
                                style={{
                                  fontSize: '12px',
                                  color: '#0f172a',
                                  fontWeight: 500,
                                  wordBreak: 'break-word'
                                }}
                              >
                                {bill.name}
                              </span>
                              <button
                                type="button"
                                onClick={() => {
                                  setViewerIndex(idx);
                                  setViewerOpen(true);
                                }}
                                style={{
                                  backgroundColor: '#2563eb',
                                  color: '#ffffff',
                                  border: 'none',
                                  padding: '5px 10px',
                                  borderRadius: '5px',
                                  fontSize: '11.5px',
                                  fontWeight: 600,
                                  cursor: 'pointer',
                                  whiteSpace: 'nowrap'
                                }}
                              >
                                Preview Bill
                              </button>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </>
                ) : (
                  <div style={{ fontSize: '12px', color: '#64748b' }}>No entries available.</div>
                )}
              </div>
            </div>
          </div>

          {/* Action Panel + Audit Trail */}
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '20px',
              boxShadow: '0 1px 3px rgba(0,0,0,0.05)'
            }}
          >
            <strong style={{ fontSize: '14px', color: '#0f172a', display: 'block', marginBottom: '10px' }}>
              Reporting Manager Action
            </strong>

            {canAct ? (
              <div>
                <div
                  style={{
                    backgroundColor: '#fffbeb',
                    border: '1px solid #fde68a',
                    color: '#92400e',
                    padding: '10px 12px',
                    borderRadius: '6px',
                    fontSize: '12.5px',
                    marginBottom: '12px'
                  }}
                >
                  This claim is awaiting your approval. Approving moves it one stage to{' '}
                  <strong>{EXPENSE_STATUS.PENDING_PURCHASE_ADMIN}</strong>. Rejecting requires a comment and is final.
                </div>
                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    disabled={isSaving}
                    onClick={() => openConfirmModal('approve')}
                    style={{
                      backgroundColor: '#16a34a',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 16px',
                      borderRadius: '6px',
                      fontWeight: 600,
                      fontSize: '13px',
                      cursor: isSaving ? 'not-allowed' : 'pointer',
                      opacity: isSaving ? 0.6 : 1
                    }}
                  >
                    Approve → Purchase Admin
                  </button>
                  <button
                    type="button"
                    disabled={isSaving}
                    onClick={() => openConfirmModal('reject')}
                    style={{
                      backgroundColor: '#dc2626',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 16px',
                      borderRadius: '6px',
                      fontWeight: 600,
                      fontSize: '13px',
                      cursor: isSaving ? 'not-allowed' : 'pointer',
                      opacity: isSaving ? 0.6 : 1
                    }}
                  >
                    Reject
                  </button>
                </div>
              </div>
            ) : (
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  color: '#475569',
                  padding: '10px 12px',
                  borderRadius: '6px',
                  fontSize: '12.5px'
                }}
              >
                No actions available. Status is currently <strong>{claim.claimStatus}</strong>.
              </div>
            )}

            <ExpenseAuditTrail entries={claim.auditEntries} />
          </div>
        </div>

        {/* Right column: Vertical Status Timeline */}
        <div>
          <ExpenseStatusTimeline
            status={claim.claimStatus}
            entryCount={claim.entryCount}
            auditEntries={claim.auditEntries}
            isLegacyStatus={claim.isLegacyStatus}
          />
        </div>
      </div>

      {/* Confirmation Modal */}
      {confirmAction && (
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
            <h3 style={{ margin: '0 0 8px 0', fontSize: '17px', color: '#0f172a' }}>
              {confirmAction === 'approve'
                ? 'Confirm Approval → Purchase Admin'
                : 'Confirm Rejection'}
            </h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: '#475569' }}>
              {confirmAction === 'approve'
                ? `Move claim ${claim.claimNumber} from '${EXPENSE_STATUS.PENDING_REPORTING_MANAGER}' to '${EXPENSE_STATUS.PENDING_PURCHASE_ADMIN}'?`
                : `Reject claim ${claim.claimNumber}? Rejected claims cannot be edited or resubmitted.`}
            </p>
            <label
              style={{
                display: 'block',
                fontSize: '12px',
                fontWeight: 600,
                color: '#334155',
                marginBottom: '6px'
              }}
            >
              Comment {confirmAction === 'reject' ? '(Required)' : '(Optional)'}
            </label>
            <textarea
              rows={3}
              value={actionComment}
              onChange={e => {
                setActionComment(e.target.value);
                if (commentError) setCommentError(null);
              }}
              placeholder={
                confirmAction === 'reject'
                  ? 'Enter reason for rejection (stored in AuditTrail)...'
                  : 'Optional note for Purchase Admin...'
              }
              disabled={isSaving}
              style={{
                width: '100%',
                padding: '8px 10px',
                borderRadius: '6px',
                border: `1px solid ${commentError ? '#dc2626' : '#cbd5e1'}`,
                fontSize: '13px',
                fontFamily: 'inherit',
                boxSizing: 'border-box'
              }}
            />
            {commentError && (
              <div style={{ color: '#dc2626', fontSize: '12px', marginTop: '6px', fontWeight: 600 }}>
                {commentError}
              </div>
            )}
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '16px' }}>
              <button
                type="button"
                disabled={isSaving}
                onClick={() => setConfirmAction(null)}
                style={{
                  backgroundColor: '#ffffff',
                  color: '#0f172a',
                  border: '1px solid #cbd5e1',
                  padding: '8px 14px',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: isSaving ? 'not-allowed' : 'pointer'
                }}
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={isSaving}
                onClick={() => {
                  void handleConfirmSubmit();
                }}
                style={{
                  backgroundColor: confirmAction === 'approve' ? '#16a34a' : '#dc2626',
                  color: '#ffffff',
                  border: 'none',
                  padding: '8px 16px',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: isSaving ? 'wait' : 'pointer',
                  opacity: isSaving ? 0.7 : 1
                }}
              >
                {isSaving
                  ? 'Saving...'
                  : confirmAction === 'approve'
                  ? 'Confirm Approve'
                  : 'Confirm Reject'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* In-App Document Viewer Modal (isolated to selected entry's bill(s)) */}
      {viewerOpen && selectedEntry && selectedEntry.bills.length > 0 && (
        <InAppDocumentViewerModal
          docs={selectedEntry.bills}
          initialIndex={viewerIndex}
          service={service}
          onClose={() => setViewerOpen(false)}
        />
      )}
    </div>
  );
};
