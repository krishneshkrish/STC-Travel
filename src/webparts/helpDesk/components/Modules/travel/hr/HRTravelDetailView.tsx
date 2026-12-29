import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { UserRole } from '../../../../services/RoleHelper';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  isHrRequiredForTravel,
  isPendingHrReviewStatus,
  parseHrDocuments
} from '../types/travelTypes';
import { TravelStatusTimeline } from '../components/TravelStatusTimeline';
import { TravelAuditTrail } from '../components/TravelAuditTrail';
import { formatGroupEmployeesText } from '../components/GroupEmployeesDetail';
import { ConfirmActionModal } from '../../shared/ConfirmActionModal';

export interface IHRTravelDetailViewProps {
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
  onUploadDocsOnly: (files: File[]) => Promise<void>;
  onApproveAndForward: (files: File[], remarks: string) => Promise<void>;
  onReject: (reason: string) => Promise<void>;
  onAddComment: (comment: string) => Promise<void>;
}

/* ---- Shared look & feel (mirrors the end-user Travel module) ---- */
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

export const HRTravelDetailView: React.FC<IHRTravelDetailViewProps> = ({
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
  onUploadDocsOnly,
  onApproveAndForward,
  onReject,
  onAddComment
}) => {
  const [queuedFiles, setQueuedFiles] = React.useState<File[]>([]);
  const [remarks, setRemarks] = React.useState<string>('');
  const [confirmAction, setConfirmAction] = React.useState<'approve' | 'reject' | null>(null);
  const [actionError, setActionError] = React.useState<string | null>(null);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isPostingComment, setIsPostingComment] = React.useState<boolean>(false);
  const fileInputRef = React.useRef<HTMLInputElement | null>(null);

  React.useEffect(() => {
    setQueuedFiles([]);
    setRemarks('');
    setActionError(null);
  }, [travel.id]);

  const canActAsHr =
    (user.role === UserRole.HR || user.role === UserRole.SuperAdmin) &&
    isPendingHrReviewStatus(travel.status);

  const hrRequired = isHrRequiredForTravel(travel);
  const travelType = getEffectiveTypeOfTravel(travel);
  const statusBadge = getTravelStatusBadgeStyle(travel.status);
  const hrDocNames = React.useMemo(() => parseHrDocuments(travel.hrDocuments), [travel.hrDocuments]);
  const currency = travel.forexExchange || travel.currency || 'INR';
  const cost = travel.anticipatedCost || travel.estimatedCost || 0;
  const advance = travel.advanceAmount || 0;
  const isInternational = (travel.tripType || '').trim().toLowerCase() === 'international';

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    setActionError(null);
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) return;

    const added: File[] = [];
    for (let i = 0; i < fileList.length; i++) {
      const f = fileList[i];
      const alreadyQueued = queuedFiles.some(q => q.name === f.name && q.size === f.size);
      if (!alreadyQueued) {
        added.push(f);
      }
    }
    if (added.length > 0) {
      setQueuedFiles(prev => [...prev, ...added]);
    }
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const handleRemoveQueuedFile = (index: number): void => {
    setQueuedFiles(prev => prev.filter((_, idx) => idx !== index));
  };

  const handleUploadOnlyClick = async (): Promise<void> => {
    setActionError(null);
    if (queuedFiles.length === 0) {
      setActionError('Please select at least one supporting document to upload.');
      return;
    }
    try {
      await onUploadDocsOnly(queuedFiles);
      setQueuedFiles([]);
    } catch (err: any) {
      setActionError(err?.message || 'Failed to upload supporting document(s).');
    }
  };

  const handleApproveClick = async (): Promise<void> => {
    setActionError(null);
    if (queuedFiles.length === 0 && hrDocNames.length === 0 && attachments.length === 0) {
      setActionError('Please attach at least one supporting document before forwarding to Finance Manager.');
      return;
    }
    try {
      await onApproveAndForward(queuedFiles, remarks);
      setQueuedFiles([]);
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to forward travel request to Finance Manager.');
    }
  };

  const handleRejectClick = async (): Promise<void> => {
    setActionError(null);
    let reasonToUse = remarks.trim();
    if (!reasonToUse) {
      const prompted = window.prompt(
        `Enter rejection reason for ${travel.travelNumber || travel.id}:`,
        ''
      );
      if (prompted === null) return;
      reasonToUse = prompted.trim();
    }
    if (!reasonToUse) {
      setActionError('Please enter a rejection reason in HR Remarks or the prompt before rejecting.');
      return;
    }
    try {
      await onReject(reasonToUse);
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
        Role Action (HR)
      </h4>

      {canActAsHr ? (
        <div>
          <div style={infoBannerStyle}>
            <strong>HR Action Required:</strong> Upload supporting document(s) for this{' '}
            <strong>{travel.tripType} / {travelType}</strong> request, then approve to forward to Finance Manager or reject with a reason.
          </div>

          {actionError && (
            <div role="alert" style={errorBannerStyle}>
              {actionError}
            </div>
          )}

          <div style={{ marginBottom: '14px' }}>
            <label style={formLabelStyle}>
              Upload HR Supporting Document(s) {(attachments.length === 0 && hrDocNames.length === 0) ? '*' : '(Optional if already attached)'}
            </label>
            <div
              style={{
                border: '1px dashed #cbd5e1',
                borderRadius: '8px',
                padding: '14px',
                backgroundColor: '#f8fafc',
                display: 'flex',
                flexDirection: 'column',
                gap: '10px'
              }}
            >
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept=".pdf,.doc,.docx,.png,.jpg,.jpeg,.xlsx"
                onChange={handleFileChange}
                disabled={isSubmittingAction}
                style={{ fontSize: '12.5px' }}
              />

              {queuedFiles.length > 0 && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                    {queuedFiles.map((file, idx) => (
                      <span
                        key={`${file.name}-${idx}`}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '6px',
                          backgroundColor: '#f1f5f9',
                          border: '1px solid #cbd5e1',
                          borderRadius: '6px',
                          padding: '4px 10px',
                          fontSize: '12px'
                        }}
                      >
                        📎 {file.name} ({Math.max(1, Math.round(file.size / 1024))} KB)
                        <button
                          type="button"
                          onClick={() => handleRemoveQueuedFile(idx)}
                          disabled={isSubmittingAction}
                          aria-label={`Remove ${file.name}`}
                          style={{ border: 'none', background: 'none', color: '#dc2626', cursor: 'pointer', fontWeight: 700 }}
                        >
                          ✕
                        </button>
                      </span>
                    ))}
                  </div>
                  <div>
                    <button
                      type="button"
                      onClick={() => { void handleUploadOnlyClick(); }}
                      disabled={isSubmittingAction}
                      style={{
                        padding: '5px 10px',
                        borderRadius: '5px',
                        border: '1px solid #cbd5e1',
                        backgroundColor: '#ffffff',
                        color: '#0f172a',
                        fontSize: '12px',
                        fontWeight: 600,
                        cursor: isSubmittingAction ? 'not-allowed' : 'pointer'
                      }}
                    >
                      Upload Selected Doc(s) Now
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>

          <div style={{ marginBottom: '14px' }}>
            <label style={{ ...formLabelStyle, marginBottom: '4px' }}>
              HR Remarks (required if rejecting)
            </label>
            <textarea
              rows={2}
              value={remarks}
              onChange={e => setRemarks(e.target.value)}
              disabled={isSubmittingAction}
              placeholder="Optional notes for Finance Manager, or mandatory reason if rejecting..."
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
                backgroundColor: '#10b981',
                color: '#ffffff',
                fontWeight: 700,
                fontSize: '13px',
                cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
                opacity: isSubmittingAction ? 0.7 : 1,
                boxShadow: '0 2px 4px rgba(16, 185, 129, 0.25)'
              }}
            >
              {isSubmittingAction
                ? 'Submitting...'
                : queuedFiles.length > 0
                  ? 'Upload Doc & Forward to Finance Manager'
                  : 'Approve & Forward to Finance Manager'}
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
              Reject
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
          {!hrRequired ? (
            <span>
              This is a <strong>Domestic + Business</strong> request, so HR approval is skipped per policy. Current status: <strong>{travel.status}</strong>.
            </span>
          ) : (
            <span>
              Read-only view as <strong>HR</strong>. Actions are available when status is <strong>Pending HR Review</strong> (Current stage: <strong>{travel.status}</strong>).
            </span>
          )}
        </div>
      )}

    </div>
  );

  return (
    <div>
      {/* Top bar */}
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
          ← Back to Travel Requests
        </button>
        <button
          type="button"
          onClick={onRefresh}
          disabled={isRefreshing}
          style={{ ...secondaryButtonStyle, backgroundColor: '#f8fafc', cursor: isRefreshing ? 'wait' : 'pointer' }}
        >
          {isRefreshing ? 'Refreshing...' : '↻ Refresh'}
        </button>
      </div>

      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', alignItems: 'flex-start' }}>
        {/* LEFT: Travel Request Details + role action */}
        <div style={{ flex: '1 1 520px', minWidth: 0, display: 'flex', flexDirection: 'column', gap: '16px' }}>
          {canActAsHr && actionCard}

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
                  Requested by <strong>{travel.requestedBy || travel.employeeName}</strong> on {travel.created}
                </div>
              </div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: '16px' }}>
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
                <div style={fieldValueStyle}>{travel.projectName || travel.project || 'Internal'}</div>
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
                  Accommodation: <strong>{travel.accommodationArrangedByCompany ? 'Yes' : 'No'}</strong>
                </div>
              </div>
              <div>
                <div style={fieldLabelStyle}>Anticipated Cost</div>
                <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
                  INR {cost.toLocaleString('en-IN')}
                </div>
                {travel.originalAnticipatedCost !== undefined && travel.originalAnticipatedCost !== cost && (
                  <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                    INR {travel.originalAnticipatedCost.toLocaleString('en-IN')}
                  </div>
                )}
              </div>
              <div>
                <div style={fieldLabelStyle}>{isInternational ? 'Travel Forex Advance' : 'Travel Advance'}</div>
                <div style={fieldValueStyle}>{isInternational ? currency : 'INR'} {advance.toLocaleString('en-IN')}</div>
                {travel.originalAdvanceAmount !== undefined && travel.originalAdvanceAmount !== advance && (
                  <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                    {isInternational ? currency : 'INR'} {travel.originalAdvanceAmount.toLocaleString('en-IN')}
                  </div>
                )}
              </div>
              {travel.raisedMode && (
                <div>
                  <div style={fieldLabelStyle}>Raised Mode</div>
                  <div style={fieldValueStyle}>{travel.raisedMode}</div>
                  {(travel.onBehalfEmployee || travel.groupEmployees) && (
                    <div style={fieldSubStyle}>
                      {[travel.onBehalfEmployee, formatGroupEmployeesText(travel.groupEmployees)].filter(Boolean).join(' • ')}
                    </div>
                  )}
                </div>
              )}
            </div>

            <div style={{ marginTop: '18px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
              <div style={{ ...fieldLabelStyle, marginBottom: '4px' }}>Purpose of Travel</div>
              <div style={{ fontSize: '13.5px', color: '#1e293b', lineHeight: 1.5 }}>
                {travel.purpose || 'N/A'}
              </div>
            </div>

            <div style={{ marginTop: '16px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
              <div style={{ ...fieldLabelStyle, marginBottom: '8px' }}>Attachments</div>
              {isLoadingExtra ? (
                <div style={{ fontSize: '12px', color: '#64748b' }}>Loading attachments...</div>
              ) : attachments.length === 0 && hrDocNames.length === 0 ? (
                <div style={{ fontSize: '12px', color: '#94a3b8' }}>No documents uploaded yet.</div>
              ) : (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                  {attachments.map((att, idx) => (
                    <a
                      key={`att-${idx}`}
                      href={att.ServerRelativeUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      style={attachmentChipStyle}
                    >
                      📄 {att.FileName}
                    </a>
                  ))}
                  {hrDocNames
                    .filter(docName => !attachments.some(a => a.FileName.toLowerCase() === docName.toLowerCase()))
                    .map((docName, idx) => (
                      <span
                        key={`hrdoc-${idx}`}
                        style={{
                          ...attachmentChipStyle,
                          backgroundColor: '#e0f2fe',
                          border: '1px solid #bae6fd',
                          color: '#075985'
                        }}
                      >
                        📄 {docName}
                      </span>
                    ))}
                </div>
              )}
            </div>
          </div>


          {!canActAsHr && actionCard}
        </div>

        {/* RIGHT SIDEBAR: Status Timeline & Coordination Comments */}
        <div style={{ flex: '1 1 320px', maxWidth: '420px', minWidth: '280px', display: 'flex', flexDirection: 'column', gap: '16px' }}>
          <TravelStatusTimeline
            travel={travel}
            transactions={transactions}
            isLoading={isLoadingExtra}
          />

          <div style={sideCardStyle}>
            <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
              Audit Trail
            </h4>
            <TravelAuditTrail auditTrailRaw={travel.auditTrail} transactions={transactions} />
          </div>

          <div style={sideCardStyle}>
            <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
              💬 Coordination Comments
            </h4>
            <div style={{ maxHeight: '220px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '10px', marginBottom: '12px' }}>
              {conversations.length === 0 ? (
                <div style={{ fontSize: '12px', color: '#94a3b8' }}>No comments yet.</div>
              ) : (
                conversations.map(c => (
                  <div key={c.id} style={{ backgroundColor: '#f8fafc', padding: '8px 12px', borderRadius: '6px', fontSize: '12px' }}>
                    <div style={{ fontWeight: 600, color: '#1e293b' }}>{c.author}</div>
                    <div style={{ color: '#334155', marginTop: '2px' }}>{c.comment}</div>
                    <div style={{ color: '#94a3b8', fontSize: '10px', marginTop: '4px' }}>{c.created}</div>
                  </div>
                ))
              )}
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <textarea
                rows={2}
                value={newComment}
                onChange={e => setNewComment(e.target.value)}
                placeholder="Add a comment or query..."
                style={textareaStyle}
              />
              <button
                type="button"
                disabled={isPostingComment || !newComment.trim()}
                onClick={() => { void handlePostComment(); }}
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
      <ConfirmActionModal
        open={confirmAction !== null}
        title={confirmAction === 'approve' ? 'Confirm Forward → Finance Manager' : 'Confirm Rejection'}
        message={
          confirmAction === 'approve'
            ? `Forward Travel Request ${travel.travelNumber || travel.title} to Finance Manager${queuedFiles.length > 0 ? ` with ${queuedFiles.length} supporting document(s)` : ''}?`
            : `Reject Travel Request ${travel.travelNumber || travel.title}?`
        }
        confirmLabel={confirmAction === 'approve' ? 'Confirm Approve' : 'Confirm Reject'}
        tone={confirmAction === 'approve' ? 'approve' : 'reject'}
        isBusy={isSubmittingAction}
        busyLabel="Submitting..."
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
