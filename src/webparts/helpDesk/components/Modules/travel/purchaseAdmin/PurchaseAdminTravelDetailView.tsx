import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { UserRole } from '../../../../services/RoleHelper';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem,
  TravelWorkflowStatus,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  parseHrDocuments
} from '../types/travelTypes';
import { TravelStatusTimeline } from '../components/TravelStatusTimeline';
import { TravelAuditTrail } from '../components/TravelAuditTrail';
import { GroupEmployeesDetail } from '../components/GroupEmployeesDetail';
import { ConfirmActionModal } from '../../shared/ConfirmActionModal';

export interface IPurchaseAdminTravelDetailViewProps {
  user: IUserInfo;
  travel: ITravelRequest;
  attachments: ITravelAttachment[];
  transactions: ITravelTransactionItem[];
  conversations: ITravelConversationItem[];
  isLoadingExtra: boolean;
  isRefreshing: boolean;
  isSubmittingAction: boolean;
  onRefresh: () => void;
  onBack: () => void;
  onApprove: (remarks: string) => Promise<void>;
  onReject: (reason: string) => Promise<void>;
  onAddComment: (comment: string) => Promise<void>;
}

const cardStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  borderRadius: '10px',
  border: '1px solid #e2e8f0',
  padding: '24px',
  boxShadow: '0 1px 3px rgba(0,0,0,0.05)'
};

const sideCardStyle: React.CSSProperties = { ...cardStyle, padding: '18px' };

const fieldLabelStyle: React.CSSProperties = {
  fontSize: '11px',
  fontWeight: 700,
  color: '#64748b',
  textTransform: 'uppercase'
};

const fieldValueStyle: React.CSSProperties = {
  fontSize: '14px',
  fontWeight: 600,
  color: '#0f172a',
  marginTop: '2px'
};

const fieldSubStyle: React.CSSProperties = { fontSize: '12px', color: '#64748b' };

const secondaryButtonStyle: React.CSSProperties = {
  padding: '8px 14px',
  borderRadius: '6px',
  border: '1px solid #cbd5e1',
  backgroundColor: '#ffffff',
  color: '#334155',
  fontWeight: 600,
  fontSize: '13px',
  cursor: 'pointer'
};

const formLabelStyle: React.CSSProperties = {
  display: 'block',
  fontSize: '12px',
  fontWeight: 600,
  color: '#334155',
  marginBottom: '6px'
};

const textareaStyle: React.CSSProperties = {
  width: '100%',
  boxSizing: 'border-box',
  padding: '8px 10px',
  borderRadius: '6px',
  border: '1px solid #cbd5e1',
  fontSize: '12.5px',
  fontFamily: 'inherit',
  resize: 'vertical'
};

const errorBannerStyle: React.CSSProperties = {
  backgroundColor: '#fef2f2',
  border: '1px solid #fca5a5',
  borderRadius: '8px',
  padding: '12px 14px',
  marginBottom: '14px',
  fontSize: '12.5px',
  color: '#991b1b',
  fontWeight: 600
};

const infoBannerStyle: React.CSSProperties = {
  backgroundColor: '#eff6ff',
  border: '1px solid #bfdbfe',
  borderRadius: '8px',
  padding: '12px 14px',
  marginBottom: '14px',
  fontSize: '12.5px',
  color: '#1e3a8a'
};

const attachmentChipStyle: React.CSSProperties = {
  display: 'inline-flex',
  alignItems: 'center',
  gap: '6px',
  padding: '6px 12px',
  borderRadius: '6px',
  backgroundColor: '#f1f5f9',
  border: '1px solid #cbd5e1',
  color: '#2563eb',
  fontSize: '12px',
  fontWeight: 600,
  textDecoration: 'none'
};

export const PurchaseAdminTravelDetailView: React.FC<IPurchaseAdminTravelDetailViewProps> = ({
  user,
  travel,
  attachments,
  transactions,
  conversations,
  isLoadingExtra,
  isRefreshing,
  isSubmittingAction,
  onRefresh,
  onBack,
  onApprove,
  onReject,
  onAddComment
}) => {
  const [remarks, setRemarks] = React.useState<string>('');
  const [confirmAction, setConfirmAction] = React.useState<'approve' | 'reject' | null>(null);
  const [actionError, setActionError] = React.useState<string | null>(null);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isPostingComment, setIsPostingComment] = React.useState<boolean>(false);

  React.useEffect(() => {
    setRemarks('');
    setActionError(null);
    setNewComment('');
  }, [travel.id]);

  // Strict RBAC: Only Purchase Admin can see Approve/Reject, and only at "Pending Purchase Admin"
  const canActAsPurchaseAdmin =
    user.role === UserRole.PurchaseAdmin &&
    (travel.status || '').trim() === TravelWorkflowStatus.PendingPurchaseAdmin;

  const travelType = getEffectiveTypeOfTravel(travel);
  const statusBadge = getTravelStatusBadgeStyle(travel.status);
  const hrDocNames = React.useMemo(() => parseHrDocuments(travel.hrDocuments), [travel.hrDocuments]);
  const currency = travel.forexExchange || travel.currency || 'INR';
  const cost = Number(travel.anticipatedCost || travel.estimatedCost || 0);
  const advance = Number(travel.advanceAmount || 0);
  const isInternational = (travel.tripType || '').trim().toLowerCase() === 'international';

  const handleApproveClick = async (): Promise<void> => {
    setActionError(null);
    try {
      await onApprove(remarks.trim());
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to approve travel request.');
    }
  };

  const handleRejectClick = async (): Promise<void> => {
    setActionError(null);
    const reason = remarks.trim();
    if (!reason) {
      setActionError('Please enter a rejection reason in the remarks box before rejecting.');
      return;
    }
    try {
      await onReject(reason);
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to reject travel request.');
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

  const actionCard = (
    <div style={cardStyle}>
      <h4 style={{ margin: '0 0 14px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
        Role Action (Purchase Admin / Admin Head)
      </h4>

      {canActAsPurchaseAdmin ? (
        <div>
          <div style={infoBannerStyle}>
            <strong>Purchase Admin Approval:</strong> Approving sets the status to{' '}
            <strong>Admin Approved</strong>. Once status reaches <strong>Pending MD Approval</strong>,
            the request reaches Travel Desk to approve to <strong>Approved</strong>. Rejecting sets
            the status to <strong>Rejected</strong>.
          </div>

          {actionError && (
            <div role="alert" style={errorBannerStyle}>
              {actionError}
            </div>
          )}

          <div style={{ marginBottom: '14px' }}>
            <label style={{ ...formLabelStyle, marginBottom: '4px' }}>
              Remarks (optional for Approve, <strong>required</strong> for Reject)
            </label>
            <textarea
              rows={3}
              value={remarks}
              onChange={e => setRemarks(e.target.value)}
              disabled={isSubmittingAction}
              placeholder="Add approval notes, or enter the mandatory rejection reason..."
              style={{ ...textareaStyle, fontSize: '13px' }}
            />
          </div>

          <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
            <button
              type="button"
              disabled={isSubmittingAction}
              onClick={() => {
                setConfirmAction('approve');
              }}
              style={{
                padding: '9px 16px',
                borderRadius: '6px',
                border: 'none',
                backgroundColor: '#16a34a',
                color: '#ffffff',
                fontWeight: 700,
                fontSize: '13px',
                cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                opacity: isSubmittingAction ? 0.7 : 1,
                boxShadow: '0 2px 4px rgba(22, 163, 74, 0.25)'
              }}
            >
              {isSubmittingAction ? 'Saving...' : 'Approve (Admin Approved)'}
            </button>

            <button
              type="button"
              disabled={isSubmittingAction}
              onClick={() => {
                setConfirmAction('reject');
              }}
              style={{
                padding: '9px 16px',
                borderRadius: '6px',
                border: '1.5px solid #dc2626',
                backgroundColor: '#fef2f2',
                color: '#b91c1c',
                fontWeight: 700,
                fontSize: '13px',
                cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                opacity: isSubmittingAction ? 0.7 : 1
              }}
            >
              {isSubmittingAction ? 'Saving...' : 'Reject'}
            </button>
          </div>
        </div>
      ) : (
        <div
          style={{
            fontSize: '12px',
            color: '#64748b',
            backgroundColor: '#f8fafc',
            border: '1px dashed #cbd5e1',
            padding: '10px 14px',
            borderRadius: '6px',
            lineHeight: 1.5
          }}
        >
          {actionError && (
            <div role="alert" style={{ ...errorBannerStyle, marginBottom: '10px' }}>
              {actionError}
            </div>
          )}
          Read-only view. Purchase Admin actions are only available when the request status is{' '}
          <strong>{TravelWorkflowStatus.PendingPurchaseAdmin}</strong>. Current status:{' '}
          <strong>{travel.status}</strong>.
        </div>
      )}
    </div>
  );

  return (
    <div>
      {/* Top Bar */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          marginBottom: '16px',
          flexWrap: 'wrap',
          gap: '10px'
        }}
      >
        <button type="button" onClick={onBack} style={secondaryButtonStyle}>
          ← Back to List
        </button>
        <button
          type="button"
          onClick={onRefresh}
          disabled={isRefreshing || isSubmittingAction}
          style={{
            ...secondaryButtonStyle,
            backgroundColor: '#f8fafc',
            cursor: isRefreshing ? 'wait' : 'pointer'
          }}
        >
          {isRefreshing ? 'Refreshing...' : '↻ Refresh'}
        </button>
      </div>

      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', alignItems: 'flex-start' }}>
        {/* LEFT COLUMN: Request Details + Role Action + Audit Trail */}
        <div style={{ flex: '1 1 520px', minWidth: 0, display: 'flex', flexDirection: 'column', gap: '16px' }}>
          {canActAsPurchaseAdmin && actionCard}

          <div style={cardStyle}>
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'flex-start',
                borderBottom: '1px solid #f1f5f9',
                paddingBottom: '16px',
                marginBottom: '18px',
                flexWrap: 'wrap',
                gap: '12px'
              }}
            >
              <div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                  <h3 style={{ margin: 0, fontSize: '20px', fontWeight: 800, color: '#0f172a' }}>
                    {travel.travelNumber}
                  </h3>
                  <span
                    style={{
                      padding: '4px 12px',
                      borderRadius: '999px',
                      fontSize: '12px',
                      fontWeight: 700,
                      backgroundColor: statusBadge.bg,
                      color: statusBadge.color,
                      border: `1px solid ${statusBadge.border}`
                    }}
                  >
                    {travel.status}
                  </span>
                </div>
                <div style={{ fontSize: '13px', color: '#64748b', marginTop: '4px' }}>
                  Requested by <strong>{travel.requestedBy || travel.employeeName}</strong> on{' '}
                  {travel.created}
                </div>
              </div>
            </div>

            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))',
                gap: '16px'
              }}
            >
              <div>
                <div style={fieldLabelStyle}>Type of Travel</div>
                <div style={{ ...fieldValueStyle, fontWeight: 700 }}>{travelType}</div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Trip Type &amp; Mode</div>
                <div style={fieldValueStyle}>
                  {travel.tripType || 'Domestic'} • {travel.modeOfTransport || 'N/A'}
                  {travel.travelClass ? ` (${travel.travelClass})` : ''}
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Route</div>
                <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
                  {travel.origin ? `${travel.origin} → ${travel.destination}` : travel.destination}
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Travel Dates</div>
                <div style={fieldValueStyle}>
                  {travel.departureDate || '-'} to {travel.returnDate || '-'}
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Department &amp; Units</div>
                <div style={fieldValueStyle}>{travel.department || 'N/A'}</div>
                <div style={fieldSubStyle}>
                  DU: {travel.du || 'N/A'} • BU: {travel.businessUnit || 'N/A'}
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Project</div>
                <div style={fieldValueStyle}>
                  {travel.projectName || travel.project || 'Internal'}
                </div>
                <div style={fieldSubStyle}>
                  Code: {travel.projectCode || 'N/A'}
                  {travel.subproject ? ` • ${travel.subproject}` : ''}
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Reporting Manager</div>
                <div style={fieldValueStyle}>{travel.reportingManager || 'N/A'}</div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Arrangements</div>
                <div style={{ fontSize: '13px', color: '#0f172a', marginTop: '2px' }}>
                  Travel by Co.: <strong>{travel.travelArrangedByCompany ? 'Yes' : 'No'}</strong>
                </div>
                <div style={{ fontSize: '13px', color: '#0f172a' }}>
                  Accommodation:{' '}
                  <strong>{travel.accommodationArrangedByCompany ? 'Yes' : 'No'}</strong>
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Anticipated Cost (Read-only)</div>
                <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
                  INR {cost.toLocaleString('en-IN')}
                </div>
                {travel.originalAnticipatedCost !== undefined &&
                  travel.originalAnticipatedCost !== cost && (
                    <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                      INR {Number(travel.originalAnticipatedCost).toLocaleString('en-IN')}
                    </div>
                  )}
              </div>
              <div>
                <div style={fieldLabelStyle}>
                  {isInternational ? 'Travel Forex Advance (Read-only)' : 'Travel Advance (Read-only)'}
                </div>
                <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
                  {isInternational ? currency : 'INR'} {advance.toLocaleString('en-IN')}
                </div>
                {travel.originalAdvanceAmount !== undefined &&
                  travel.originalAdvanceAmount !== advance && (
                    <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                      {isInternational ? currency : 'INR'} {Number(travel.originalAdvanceAmount).toLocaleString('en-IN')}
                    </div>
                  )}
              </div>
            </div>

            {travel.purpose && (
              <div
                style={{
                  marginTop: '18px',
                  paddingTop: '14px',
                  borderTop: '1px solid #f1f5f9'
                }}
              >
                <div style={fieldLabelStyle}>Purpose of Travel</div>
                <div style={{ fontSize: '13.5px', color: '#334155', marginTop: '4px', lineHeight: 1.5 }}>
                  {travel.purpose}
                </div>
              </div>
            )}

            <GroupEmployeesDetail
              raisedMode={travel.raisedMode}
              onBehalfEmployee={travel.onBehalfEmployee}
              groupEmployees={travel.groupEmployees}
              style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px solid #f1f5f9' }}
            />

            {/* HR Supporting Documents & Attachments */}
            {(hrDocNames.length > 0 || attachments.length > 0) && (
              <div
                style={{
                  marginTop: '18px',
                  paddingTop: '14px',
                  borderTop: '1px solid #f1f5f9'
                }}
              >
                <div style={{ ...fieldLabelStyle, marginBottom: '8px' }}>
                  HR Supporting Documents &amp; Attachments
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                  {attachments.map((att, idx) => (
                    <a
                      key={`att-${idx}`}
                      href={att.ServerRelativeUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      style={attachmentChipStyle}
                    >
                      📎 {att.FileName}
                    </a>
                  ))}
                  {hrDocNames
                    .filter(
                      name =>
                        !attachments.some(
                          a => a.FileName.toLowerCase() === name.toLowerCase()
                        )
                    )
                    .map((doc, idx) => (
                      <span
                        key={`hr-${idx}`}
                        style={{ ...attachmentChipStyle, color: '#334155', cursor: 'default' }}
                      >
                        📄 {doc}
                      </span>
                    ))}
                </div>
              </div>
            )}
          </div>

          {!canActAsPurchaseAdmin && actionCard}

          {/* Audit Trail Card */}
          <div style={cardStyle}>
            <h4 style={{ margin: '0 0 8px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
              Audit Trail
            </h4>
            <TravelAuditTrail
              auditTrailRaw={travel.auditTrail}
              transactions={transactions}
            />
          </div>

          {/* Comments Card */}
          <div style={cardStyle}>
            <h4 style={{ margin: '0 0 10px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
              Comments
            </h4>
            {conversations.length === 0 ? (
              <div style={{ fontSize: '12px', color: '#94a3b8', marginBottom: '10px' }}>
                No comments yet.
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '12px' }}>
                {conversations.map(c => (
                  <div
                    key={c.id}
                    style={{
                      backgroundColor: '#f8fafc',
                      border: '1px solid #e2e8f0',
                      borderRadius: '6px',
                      padding: '8px 12px',
                      fontSize: '12.5px'
                    }}
                  >
                    <div style={{ color: '#0f172a' }}>{c.comment}</div>
                    <div style={{ fontSize: '11px', color: '#64748b', marginTop: '3px' }}>
                      {c.author} • {c.created}
                    </div>
                  </div>
                ))}
              </div>
            )}
            <div style={{ display: 'flex', gap: '8px', alignItems: 'flex-start' }}>
              <textarea
                rows={2}
                value={newComment}
                onChange={e => setNewComment(e.target.value)}
                disabled={isPostingComment}
                placeholder="Add a comment..."
                style={{ ...textareaStyle, flex: 1 }}
              />
              <button
                type="button"
                disabled={isPostingComment || !newComment.trim()}
                onClick={() => {
                  void handlePostComment();
                }}
                style={{
                  ...secondaryButtonStyle,
                  backgroundColor: '#2563eb',
                  color: '#ffffff',
                  border: 'none',
                  opacity: isPostingComment || !newComment.trim() ? 0.6 : 1,
                  cursor: isPostingComment || !newComment.trim() ? 'not-allowed' : 'pointer'
                }}
              >
                {isPostingComment ? 'Posting...' : 'Post'}
              </button>
            </div>
          </div>
        </div>

        {/* RIGHT COLUMN: Vertical Status Timeline */}
        <div style={{ ...sideCardStyle, flex: '0 0 340px', maxWidth: '100%' }}>
          <TravelStatusTimeline
            travel={travel}
            transactions={transactions}
            isLoading={isLoadingExtra}
          />
        </div>
      </div>
      <ConfirmActionModal
        open={confirmAction !== null}
        title={confirmAction === 'approve' ? 'Confirm Admin Approval' : 'Confirm Rejection'}
        message={
          confirmAction === 'approve'
            ? `Approve Travel Request ${travel.travelNumber || travel.title} (Admin Approved)?`
            : `Reject Travel Request ${travel.travelNumber || travel.title}?`
        }
        confirmLabel={confirmAction === 'approve' ? 'Confirm Approve' : 'Confirm Reject'}
        tone={confirmAction === 'approve' ? 'approve' : 'reject'}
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
          }
        }}
      />
    </div>
  );
};
