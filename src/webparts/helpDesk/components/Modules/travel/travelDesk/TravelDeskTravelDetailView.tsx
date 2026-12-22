import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { IExpensePayload } from '../../../../services/ExpenseService';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem,
  TravelWorkflowStatus,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  isRejectedOrCancelledStatus,
  parseHrDocuments
} from '../types/travelTypes';
import {
  isOwnTravelRequest,
  isTravelApprovedForExpense
} from '../services/TravelDeskService';
import { TravelStatusTimeline } from '../components/TravelStatusTimeline';
import { TravelAuditTrail } from '../components/TravelAuditTrail';
import { GroupEmployeesDetail } from '../components/GroupEmployeesDetail';
import { TravelFormsDownloadPanel } from './TravelFormsDownloadPanel';
import styles from '../../../wireframe.module.scss';

export interface ITravelDeskTravelDetailViewProps {
  context: WebPartContext;
  user: IUserInfo;
  travel: ITravelRequest;
  attachments: ITravelAttachment[];
  transactions: ITravelTransactionItem[];
  conversations: ITravelConversationItem[];
  linkedExpense: IExpensePayload | null;
  expenseCheckError: string | null;
  isLoadingExtra: boolean;
  isRefreshing: boolean;
  isSubmittingAction: boolean;
  onRefresh: () => void;
  onBack: () => void;
  onSetMdApproval: () => Promise<void>;
  onCancelRequest: (reason: string, isOwnEndUserCancel: boolean) => Promise<void>;
  onAddExpense: (travel: ITravelRequest) => void;
  onAddComment: (comment: string) => Promise<void>;
}

const cardStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  borderRadius: '10px',
  border: '1px solid #e2e8f0',
  padding: '20px',
  boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)'
};

const secondaryButtonStyle: React.CSSProperties = {
  padding: '8px 14px',
  borderRadius: '7px',
  border: '1px solid #cbd5e1',
  backgroundColor: '#ffffff',
  color: '#0f172a',
  fontWeight: 600,
  fontSize: '13px',
  cursor: 'pointer'
};

export const TravelDeskTravelDetailView: React.FC<ITravelDeskTravelDetailViewProps> = ({
  context,
  user,
  travel,
  attachments,
  transactions,
  conversations,
  linkedExpense,
  expenseCheckError,
  isLoadingExtra,
  isRefreshing,
  isSubmittingAction,
  onRefresh,
  onBack,
  onSetMdApproval,
  onCancelRequest,
  onAddExpense,
  onAddComment
}) => {
  const [actionError, setActionError] = React.useState<string | null>(null);
  const [showCancelModal, setShowCancelModal] = React.useState<boolean>(false);
  const [cancelReason, setCancelReason] = React.useState<string>('');
  const [newComment, setNewComment] = React.useState<string>('');
  const [isPostingComment, setIsPostingComment] = React.useState<boolean>(false);

  React.useEffect(() => {
    setActionError(null);
    setShowCancelModal(false);
    setCancelReason('');
  }, [travel.id]);

  const statusBadge = getTravelStatusBadgeStyle(travel.status);
  const effectiveType = getEffectiveTypeOfTravel(travel);
  const hrDocNames = React.useMemo(() => parseHrDocuments(travel.hrDocuments), [travel.hrDocuments]);
  const currency =
    travel.tripType === 'International' && travel.forexExchange
      ? travel.forexExchange
      : travel.currency || 'INR';
  const cost = Number(travel.anticipatedCost || travel.estimatedCost || 0);
  const advance = Number(travel.advanceAmount || 0);
  const isInternational = (travel.tripType || '').trim().toLowerCase() === 'international';

  const isOwnRequest = isOwnTravelRequest(travel, user);
  const isTerminal = isRejectedOrCancelledStatus(travel.status);
  const isAdminApproved =
    (travel.status || '').trim().toLowerCase() === TravelWorkflowStatus.PendingMDApproval.toLowerCase();
  const isFinalApproved = isTravelApprovedForExpense(travel.status);

  // Travel Desk can cancel when status is Approved; for own requests, also throughout the workflow before expense creation
  const canShowCancelButton = isFinalApproved || (isOwnRequest && !isTerminal);
  const isCancelBlockedByExpense = Boolean(linkedExpense || expenseCheckError);

  const handleMdApprovalClick = async (): Promise<void> => {
    setActionError(null);
    try {
      await onSetMdApproval();
    } catch (err: any) {
      setActionError(err?.message || 'Failed to set status to MD Approval.');
    }
  };

  const handleConfirmCancelClick = async (): Promise<void> => {
    setActionError(null);
    const trimmed = cancelReason.trim();
    if (!trimmed) {
      setActionError('Please provide a reason for cancelling this travel request.');
      return;
    }
    try {
      // If status is Approved, treat as Travel Desk cancellation unless own pre-approval request
      const asOwnEndUser = isOwnRequest && !isFinalApproved;
      await onCancelRequest(trimmed, asOwnEndUser);
      setShowCancelModal(false);
      setCancelReason('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to cancel travel request.');
    }
  };

  const handlePostComment = async (): Promise<void> => {
    const clean = newComment.trim();
    if (!clean) return;
    setIsPostingComment(true);
    try {
      await onAddComment(clean);
      setNewComment('');
    } finally {
      setIsPostingComment(false);
    }
  };

  return (
    <div>
      {/* Cancel Confirmation Modal */}
      {showCancelModal && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.55)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000,
            padding: '16px'
          }}
          onClick={() => !isSubmittingAction && setShowCancelModal(false)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '1px solid #cbd5e1',
              boxShadow: '0 20px 50px rgba(15, 23, 42, 0.25)',
              padding: '24px',
              maxWidth: '460px',
              width: '100%'
            }}
            onClick={e => e.stopPropagation()}
          >
            <h3 style={{ margin: '0 0 8px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
              Confirm Travel Request Cancellation
            </h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
              Cancel travel request <strong>{travel.travelNumber}</strong> ({travel.destination})? Its
              status will change to <strong>Cancelled</strong> and be recorded in the audit trail.
            </p>
            <div style={{ marginBottom: '14px' }}>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                Cancellation Reason <span style={{ color: '#dc2626' }}>*</span>
              </label>
              <textarea
                value={cancelReason}
                onChange={e => setCancelReason(e.target.value)}
                rows={3}
                placeholder="Provide reason for cancelling this travel request..."
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '8px 10px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '13px',
                  resize: 'vertical'
                }}
              />
            </div>
            {actionError && (
              <div style={{ color: '#b91c1c', fontSize: '12px', fontWeight: 600, marginBottom: '12px' }}>
                {actionError}
              </div>
            )}
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              <button
                type="button"
                disabled={isSubmittingAction}
                onClick={() => setShowCancelModal(false)}
                style={secondaryButtonStyle}
              >
                Keep Request
              </button>
              <button
                type="button"
                disabled={isSubmittingAction}
                onClick={() => {
                  void handleConfirmCancelClick();
                }}
                style={{
                  padding: '8px 16px',
                  borderRadius: '7px',
                  border: 'none',
                  backgroundColor: '#dc2626',
                  color: '#ffffff',
                  fontWeight: 700,
                  fontSize: '13px',
                  cursor: isSubmittingAction ? 'not-allowed' : 'pointer'
                }}
              >
                {isSubmittingAction ? 'Cancelling...' : 'Confirm Cancellation'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Top Bar */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: '12px',
          marginBottom: '18px'
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
          <h2 style={{ margin: 0, fontSize: '21px', fontWeight: 800, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <span>{'\u2708'}</span>
            <span>Travel Request: {travel.travelNumber}</span>
          </h2>
          <span
            style={{
              padding: '4px 10px',
              borderRadius: '999px',
              fontSize: '11.5px',
              fontWeight: 700,
              backgroundColor: statusBadge.bg,
              color: statusBadge.color,
              border: `1px solid ${statusBadge.border}`
            }}
          >
            {travel.status}
          </span>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
          {isOwnRequest && isFinalApproved && (
            <button
              type="button"
              onClick={() => onAddExpense(travel)}
              style={{
                backgroundColor: '#16a34a',
                color: '#ffffff',
                border: 'none',
                borderRadius: '7px',
                padding: '8px 16px',
                fontSize: '13px',
                fontWeight: 700,
                cursor: 'pointer'
              }}
            >
              + Add Expense
            </button>
          )}
          <button
            type="button"
            onClick={onRefresh}
            disabled={isRefreshing}
            style={{ ...secondaryButtonStyle, backgroundColor: '#f8fafc', cursor: isRefreshing ? 'wait' : 'pointer' }}
          >
            {isRefreshing ? 'Refreshing...' : '\u21BB Refresh'}
          </button>
          <button type="button" onClick={onBack} style={secondaryButtonStyle}>
            {'\u2190'} Back to List
          </button>
        </div>
      </div>

      {/* Two-Column Wireframe Layout */}
      <div className={styles.travelDetailLayout}>
        {/* LEFT COLUMN (wide): Travel Requisition Details + Role Action (Travel Desk) */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '18px', minWidth: 0 }}>
          {/* Travel Requisition Details */}
          <div style={cardStyle}>
            <h3 style={{ margin: '0 0 14px 0', fontSize: '15.5px', fontWeight: 700, color: '#0f172a' }}>
              Travel Requisition Details
            </h3>

            <div
              style={{
                backgroundColor: '#f8fafc',
                border: '1px solid #f1f5f9',
                borderRadius: '8px',
                padding: '16px'
              }}
            >
              <div
                className={styles.travelReqDetailsGrid}
                style={{ fontSize: '13px', color: '#475569', lineHeight: 1.5 }}
              >
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Requested By:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.requestedBy || travel.employeeName || '—'}
                  </strong>
                  {travel.raisedMode && travel.raisedMode.toLowerCase() === 'onbehalf' && (
                    <span
                      style={{
                        marginLeft: '6px',
                        fontSize: '11px',
                        fontWeight: 700,
                        color: '#0369a1',
                        backgroundColor: '#e0f2fe',
                        padding: '1px 6px',
                        borderRadius: '4px'
                      }}
                    >
                      On-Behalf
                    </span>
                  )}
                </div>
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Dept / DU / BU:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {[travel.department || '—', travel.du || '—', travel.businessUnit || '—'].join(' / ')}
                  </strong>
                </div>

                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Trip Type: <strong style={{ color: '#0f172a' }}>{travel.tripType || 'Domestic'}</strong>
                </div>
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Type of Travel: <strong style={{ color: '#0f172a' }}>{effectiveType}</strong>
                </div>

                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Route:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.origin ? `${travel.origin} \u2192 ${travel.destination}` : travel.destination || '—'}
                  </strong>
                </div>
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Mode: <strong style={{ color: '#0f172a' }}>{travel.modeOfTransport || '—'}</strong>
                </div>

                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Dates:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.departureDate || '—'} to {travel.returnDate || '—'}
                  </strong>
                </div>
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Project:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.projectName || '—'}
                    {travel.projectCode ? ` (${travel.projectCode})` : ''}
                  </strong>
                </div>

                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Anticipated Cost:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {currency} {cost.toLocaleString('en-IN')}
                  </strong>
                </div>
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Travel Advance Cost:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    INR {advance.toLocaleString('en-IN')}
                  </strong>
                </div>

                {isInternational && travel.totalCost !== undefined && (
                  <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                    Total Cost (Intl):{' '}
                    <strong style={{ color: '#0f172a' }}>
                      {currency} {Number(travel.totalCost).toLocaleString('en-IN')}
                    </strong>
                  </div>
                )}
                <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                  Reporting Manager:{' '}
                  <strong style={{ color: '#0f172a' }}>{travel.reportingManager || '—'}</strong>
                </div>

                <div style={{ gridColumn: '1 / -1', minWidth: 0, overflowWrap: 'anywhere' }}>
                  Arrangements:{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {[
                      travel.travelArrangedByCompany ? 'Co. Travel' : null,
                      travel.accommodationArrangedByCompany ? 'Co. Accom' : null
                    ]
                      .filter(Boolean)
                      .join(' / ') || 'Self Arranged'}
                  </strong>
                </div>

                <div style={{ gridColumn: '1 / -1', minWidth: 0, overflowWrap: 'anywhere' }}>
                  Purpose: <span style={{ color: '#1e293b' }}>{travel.purpose || '—'}</span>
                </div>

                <GroupEmployeesDetail
                  raisedMode={travel.raisedMode}
                  onBehalfEmployee={travel.onBehalfEmployee}
                  groupEmployees={travel.groupEmployees}
                  style={{ gridColumn: '1 / -1', marginTop: '4px', paddingTop: '10px', borderTop: '1px solid #e2e8f0' }}
                />

                {(hrDocNames.length > 0 || attachments.length > 0) && (
                  <div style={{ gridColumn: '1 / -1', minWidth: 0, overflowWrap: 'anywhere' }}>
                    HR Supporting Docs:{' '}
                    {attachments.length > 0 ? (
                      <span style={{ display: 'inline-flex', flexWrap: 'wrap', gap: '8px', marginLeft: '4px' }}>
                        {attachments.map(att => (
                          <a
                            key={att.ServerRelativeUrl}
                            href={att.ServerRelativeUrl}
                            target="_blank"
                            rel="noopener noreferrer"
                            style={{ color: '#1d4ed8', fontWeight: 700, textDecoration: 'underline' }}
                          >
                            {att.FileName}
                          </a>
                        ))}
                      </span>
                    ) : (
                      <strong style={{ color: '#0f172a' }}>{hrDocNames.join(', ')}</strong>
                    )}
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Role Action (Travel Desk) */}
          <div style={cardStyle}>
            <h3 style={{ margin: '0 0 14px 0', fontSize: '15.5px', fontWeight: 700, color: '#0f172a' }}>
              Role Action (Travel Desk)
            </h3>

            {travel.visibleInTravelDesk ? (
              <div
                style={{
                  backgroundColor: '#f0fdf4',
                  border: '1px solid #bbf7d0',
                  borderRadius: '8px',
                  padding: '12px 14px',
                  fontSize: '13px',
                  color: '#166534',
                  marginBottom: '16px',
                  lineHeight: 1.5
                }}
              >
                <strong>Visible in Travel Desk:</strong> Approved by Reporting Manager (Current stage:{' '}
                <strong>{travel.status}</strong>).
              </div>
            ) : (
              <div
                style={{
                  backgroundColor: '#eff6ff',
                  border: '1px solid #bfdbfe',
                  borderRadius: '8px',
                  padding: '12px 14px',
                  fontSize: '13px',
                  color: '#1e3a8a',
                  marginBottom: '16px',
                  lineHeight: 1.5
                }}
              >
                Viewing as <strong>Travel Desk</strong>
                {isOwnRequest ? ' (Your Own Request)' : ' (On-Behalf Request)'}. Current stage:{' '}
                <strong>{travel.status}</strong>.
              </div>
            )}

            {actionError && !showCancelModal && (
              <div
                role="alert"
                style={{
                  backgroundColor: '#fef2f2',
                  border: '1px solid #fca5a5',
                  color: '#991b1b',
                  borderRadius: '8px',
                  padding: '10px 14px',
                  fontSize: '12.5px',
                  fontWeight: 600,
                  marginBottom: '14px'
                }}
              >
                {actionError}
              </div>
            )}

            {linkedExpense && (
              <div
                style={{
                  backgroundColor: '#fff7ed',
                  border: '1px solid #fed7aa',
                  color: '#9a3412',
                  borderRadius: '8px',
                  padding: '10px 14px',
                  fontSize: '12.5px',
                  fontWeight: 600,
                  marginBottom: '14px'
                }}
              >
                Linked expense claim ({linkedExpense.claimReference || 'Claim'}) exists — cancellation is disabled.
              </div>
            )}

            {expenseCheckError && !linkedExpense && (
              <div
                style={{
                  backgroundColor: '#fffbeb',
                  border: '1px solid #fde68a',
                  color: '#92400e',
                  borderRadius: '8px',
                  padding: '10px 14px',
                  fontSize: '12.5px',
                  fontWeight: 600,
                  marginBottom: '14px'
                }}
              >
                {expenseCheckError}
              </div>
            )}

            {/* Action Buttons */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap', marginBottom: '20px' }}>
              {isAdminApproved && (
                <button
                  type="button"
                  disabled={isSubmittingAction}
                  onClick={() => {
                    void handleMdApprovalClick();
                  }}
                  style={{
                    backgroundColor: '#2563eb',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: '7px',
                    padding: '9px 18px',
                    fontSize: '13px',
                    fontWeight: 700,
                    cursor: isSubmittingAction ? 'wait' : 'pointer'
                  }}
                >
                  {isSubmittingAction ? 'Updating...' : 'Set status to MD Approval'}
                </button>
              )}

              {canShowCancelButton && (
                <>
                  <button
                    type="button"
                    disabled={isSubmittingAction || isCancelBlockedByExpense}
                    onClick={() => {
                      setActionError(null);
                      setShowCancelModal(true);
                    }}
                    style={{
                      backgroundColor: isCancelBlockedByExpense ? '#f1f5f9' : '#dc2626',
                      color: isCancelBlockedByExpense ? '#94a3b8' : '#ffffff',
                      border: 'none',
                      borderRadius: '7px',
                      padding: '9px 16px',
                      fontSize: '13px',
                      fontWeight: 700,
                      cursor: isSubmittingAction || isCancelBlockedByExpense ? 'not-allowed' : 'pointer'
                    }}
                  >
                    {'\u2715'} Cancel Request
                  </button>
                  <span style={{ fontSize: '12px', color: '#64748b' }}>
                    {isFinalApproved
                      ? '(Available for Travel Desk after MD Approval, before expense creation)'
                      : '(Available on your own request before expense creation)'}
                  </span>
                </>
              )}

              {!isAdminApproved && !canShowCancelButton && (
                <span style={{ fontSize: '12.5px', color: '#64748b' }}>
                  Read-only monitoring view. &ldquo;Set status to MD Approval&rdquo; unlocks at{' '}
                  <strong>Pending MD Approval</strong>; &ldquo;Cancel Request&rdquo; unlocks at{' '}
                  <strong>Approved</strong> (if no expense claim exists).
                </span>
              )}
            </div>

            {/* Travel Desk Word Form Downloads (browser-only, eligible from Pending MD Approval onward) */}
            <TravelFormsDownloadPanel context={context} travel={travel} />

            {/* Dynamic UI Audit Trail */}
            <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: '14px' }}>
              <div style={{ fontSize: '13px', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
                Audit Trail
              </div>
              <TravelAuditTrail auditTrailRaw={travel.auditTrail} transactions={transactions} />
            </div>
          </div>
        </div>

        {/* RIGHT COLUMN (narrower): Status Timeline + Coordination Comments */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '18px', minWidth: 0 }}>
          <TravelStatusTimeline
            travel={travel}
            transactions={transactions}
            isLoading={isLoadingExtra}
          />

          <div style={cardStyle}>
            <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
              {'\uD83D\uDCAC'} Coordination Comments
            </h4>
            <div
              style={{
                maxHeight: '220px',
                overflowY: 'auto',
                display: 'flex',
                flexDirection: 'column',
                gap: '10px',
                marginBottom: '12px'
              }}
            >
              {conversations.length === 0 ? (
                <div style={{ fontSize: '12px', color: '#94a3b8' }}>No comments yet.</div>
              ) : (
                conversations.map(c => (
                  <div
                    key={c.id}
                    style={{
                      backgroundColor: '#f8fafc',
                      padding: '8px 12px',
                      borderRadius: '6px',
                      fontSize: '12px'
                    }}
                  >
                    <div style={{ fontWeight: 600, color: '#1e293b' }}>{c.author}</div>
                    <div style={{ color: '#334155', marginTop: '2px' }}>{c.comment}</div>
                    <div style={{ color: '#94a3b8', fontSize: '10px', marginTop: '4px' }}>{c.created}</div>
                  </div>
                ))
              )}
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <textarea
                value={newComment}
                onChange={e => setNewComment(e.target.value)}
                rows={2}
                placeholder="Add a comment or query..."
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '8px 10px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '12.5px',
                  resize: 'vertical'
                }}
              />
              <button
                type="button"
                disabled={isPostingComment || !newComment.trim()}
                onClick={() => {
                  void handlePostComment();
                }}
                style={{
                  alignSelf: 'flex-end',
                  padding: '7px 14px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: '#0f172a',
                  color: '#ffffff',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: isPostingComment || !newComment.trim() ? 'not-allowed' : 'pointer'
                }}
              >
                {isPostingComment ? 'Posting...' : 'Post Comment'}
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
