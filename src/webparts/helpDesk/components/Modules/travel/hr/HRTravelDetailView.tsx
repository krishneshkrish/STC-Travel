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
import styles from '../../../wireframe.module.scss';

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
      setActionError('Please attach at least one supporting document before forwarding to Finance.');
      return;
    }
    try {
      await onApproveAndForward(queuedFiles, remarks);
      setQueuedFiles([]);
      setRemarks('');
    } catch (err: any) {
      setActionError(err?.message || 'Failed to forward travel request to Finance.');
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

  return (
    <div style={{ padding: '4px', width: '100%', boxSizing: 'border-box', fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif' }}>
      {/* Header */}
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
            <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 700, color: '#0f172a' }}>
              ✈️ Travel Request: {travel.travelNumber}
            </h2>
            <span
              style={{
                display: 'inline-block',
                padding: '4px 12px',
                borderRadius: '12px',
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
          <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
            Requested by <strong>{travel.requestedBy || travel.employeeName}</strong> on {travel.created}
          </p>
        </div>

        <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
          <button
            type="button"
            className={styles.button}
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
            className={styles.button}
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
        <div style={{ flex: '1 1 560px', minWidth: 0, display: 'flex', flexDirection: 'column', gap: '18px' }}>
          {/* Requisition Details Card */}
          <div className={styles.card} style={{ padding: '20px' }}>
            <strong style={{ fontSize: '15px', color: '#0f172a', display: 'block', marginBottom: '12px' }}>
              Travel Requisition Details
            </strong>

            <div style={{ backgroundColor: '#f8fafc', padding: '14px', borderRadius: '8px', border: '1px solid #e2e8f0', fontSize: '12.5px' }}>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '10px' }}>
                <div>
                  <span style={{ color: '#64748b' }}>Requested By:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>{travel.requestedBy || travel.employeeName}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Reporting Manager:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>{travel.reportingManager || 'N/A'}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Dept / DU / BU:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.department || 'N/A'} / {travel.du || 'N/A'} / {travel.businessUnit || 'N/A'}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Trip Type:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>{travel.tripType || 'Domestic'}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Type of Travel:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>{travelType}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Mode of Transport:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>{travel.modeOfTransport || 'N/A'}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Route:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.origin ? `${travel.origin} → ${travel.destination}` : travel.destination}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Travel Dates:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.departureDate} to {travel.returnDate}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Project:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.projectName || travel.project || 'Internal'}
                    {travel.projectCode ? ` (${travel.projectCode})` : ''}
                    {travel.subproject ? ` • ${travel.subproject}` : ''}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Anticipated Cost:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {currency} {cost.toLocaleString('en-IN')}
                  </strong>
                  {travel.originalAnticipatedCost !== undefined && travel.originalAnticipatedCost !== cost && (
                    <span style={{ marginLeft: '6px', fontSize: '11px', color: '#64748b', textDecoration: 'line-through' }}>
                      {currency} {travel.originalAnticipatedCost.toLocaleString('en-IN')}
                    </span>
                  )}
                </div>
                {isInternational && (
                  <div>
                    <span style={{ color: '#64748b' }}>Total Cost (Intl):</span>{' '}
                    <strong style={{ color: '#0f172a' }}>
                      {travel.totalCost !== undefined ? `${currency} ${Number(travel.totalCost).toLocaleString('en-IN')}` : 'Not specified'}
                    </strong>
                  </div>
                )}
                <div>
                  <span style={{ color: '#64748b' }}>Travel Advance Cost:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    INR {(travel.advanceAmount || 0).toLocaleString('en-IN')}
                  </strong>
                  {travel.originalAdvanceAmount !== undefined && travel.originalAdvanceAmount !== (travel.advanceAmount || 0) && (
                    <span style={{ marginLeft: '6px', fontSize: '11px', color: '#64748b', textDecoration: 'line-through' }}>
                      INR {travel.originalAdvanceAmount.toLocaleString('en-IN')}
                    </span>
                  )}
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Company Arrangements:</span>{' '}
                  <strong style={{ color: '#0f172a' }}>
                    {travel.travelArrangedByCompany ? 'Co. Travel' : 'Self'} / {travel.accommodationArrangedByCompany ? 'Co. Accom' : 'Self'}
                  </strong>
                </div>
                {travel.raisedMode && (
                  <div>
                    <span style={{ color: '#64748b' }}>Raised Mode:</span>{' '}
                    <strong style={{ color: '#0f172a' }}>{travel.raisedMode}</strong>
                    {travel.onBehalfEmployee ? ` (${travel.onBehalfEmployee})` : ''}
                    {travel.groupEmployees ? ` (${travel.groupEmployees})` : ''}
                  </div>
                )}
              </div>

              <div style={{ marginTop: '10px', paddingTop: '10px', borderTop: '1px dashed #cbd5e1' }}>
                <span style={{ color: '#64748b' }}>Purpose:</span>{' '}
                <span style={{ color: '#1e293b' }}>{travel.purpose || 'N/A'}</span>
              </div>
            </div>

            {/* Existing Supporting Documents & SharePoint Attachments */}
            <div style={{ marginTop: '16px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, color: '#334155', marginBottom: '8px' }}>
                📎 Supporting Documents &amp; SharePoint Attachments
              </div>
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
                      style={{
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
                      }}
                    >
                      <span>📄</span>
                      <span>{att.FileName}</span>
                    </a>
                  ))}
                  {hrDocNames
                    .filter(docName => !attachments.some(a => a.FileName.toLowerCase() === docName.toLowerCase()))
                    .map((docName, idx) => (
                      <span
                        key={`hrdoc-${idx}`}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '6px',
                          padding: '6px 12px',
                          borderRadius: '6px',
                          backgroundColor: '#e0f2fe',
                          border: '1px solid #bae6fd',
                          color: '#075985',
                          fontSize: '12px',
                          fontWeight: 600
                        }}
                      >
                        <span>📄</span>
                        <span>{docName}</span>
                      </span>
                    ))}
                </div>
              )}
            </div>
          </div>

          {/* HR Action Card */}
          <div className={styles.card} style={{ padding: '20px' }}>
            <strong style={{ fontSize: '14px', color: '#0f172a', display: 'block', marginBottom: '12px' }}>
              Role Action (HR)
            </strong>

            {canActAsHr ? (
              <div>
                <div
                  style={{
                    backgroundColor: '#eff6ff',
                    border: '1px solid #bfdbfe',
                    color: '#1e40af',
                    padding: '10px 14px',
                    borderRadius: '8px',
                    fontSize: '12.5px',
                    marginBottom: '14px'
                  }}
                >
                  <strong>HR Action Required:</strong> Upload supporting document(s) for this{' '}
                  <strong>{travel.tripType} / {travelType}</strong> request, then approve to forward to Finance or reject with a reason.
                </div>

                {actionError && (
                  <div
                    style={{
                      backgroundColor: '#fef2f2',
                      border: '1px solid #fca5a5',
                      color: '#991b1b',
                      padding: '10px 14px',
                      borderRadius: '8px',
                      fontSize: '12.5px',
                      fontWeight: 600,
                      marginBottom: '14px'
                    }}
                  >
                    ⚠️ {actionError}
                  </div>
                )}

                {/* Document Upload Box */}
                <div style={{ marginBottom: '14px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Upload HR Supporting Document(s) {(attachments.length === 0 && hrDocNames.length === 0) ? '*' : '(Optional if already attached)'}
                  </label>
                  <div
                    style={{
                      border: '1.5px dashed #94a3b8',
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
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        {queuedFiles.map((file, idx) => (
                          <div
                            key={`${file.name}-${idx}`}
                            style={{
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'space-between',
                              backgroundColor: '#ffffff',
                              border: '1px solid #cbd5e1',
                              borderRadius: '6px',
                              padding: '6px 10px',
                              fontSize: '12px'
                            }}
                          >
                            <span style={{ color: '#0f172a', fontWeight: 600 }}>
                              📄 {file.name} ({Math.max(1, Math.round(file.size / 1024))} KB)
                            </span>
                            <button
                              type="button"
                              onClick={() => handleRemoveQueuedFile(idx)}
                              disabled={isSubmittingAction}
                              style={{
                                background: 'none',
                                border: 'none',
                                color: '#dc2626',
                                fontWeight: 700,
                                cursor: 'pointer',
                                fontSize: '12px'
                              }}
                            >
                              Remove
                            </button>
                          </div>
                        ))}

                        <div>
                          <button
                            type="button"
                            onClick={() => { void handleUploadOnlyClick(); }}
                            disabled={isSubmittingAction}
                            style={{
                              backgroundColor: '#ffffff',
                              color: '#0369a1',
                              border: '1px solid #7dd3fc',
                              padding: '6px 12px',
                              borderRadius: '6px',
                              fontSize: '12px',
                              fontWeight: 600,
                              cursor: isSubmittingAction ? 'not-allowed' : 'pointer'
                            }}
                          >
                            ⬆️ Upload Selected Doc(s) Now
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                </div>

                {/* Remarks / Rejection Reason */}
                <div style={{ marginBottom: '14px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    HR Remarks (required if rejecting)
                  </label>
                  <textarea
                    className={styles.input}
                    rows={2}
                    value={remarks}
                    onChange={e => setRemarks(e.target.value)}
                    disabled={isSubmittingAction}
                    placeholder="Optional notes for Finance, or mandatory reason if rejecting..."
                    style={{
                      width: '100%',
                      boxSizing: 'border-box',
                      padding: '8px 10px',
                      borderRadius: '6px',
                      border: '1px solid #cbd5e1',
                      fontSize: '13px',
                      fontFamily: 'inherit',
                      resize: 'vertical'
                    }}
                  />
                </div>

                {/* Action Buttons */}
                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    className={styles.primaryButton}
                    disabled={isSubmittingAction}
                    onClick={() => { void handleApproveClick(); }}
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
                      : queuedFiles.length > 0
                        ? '✓ Upload Doc & Forward to Finance'
                        : '✓ Approve & Forward to Finance'}
                  </button>

                  <button
                    type="button"
                    className={styles.button}
                    disabled={isSubmittingAction}
                    onClick={() => { void handleRejectClick(); }}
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
            ) : (
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  color: '#475569',
                  padding: '10px 14px',
                  borderRadius: '8px',
                  fontSize: '12.5px'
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

            {/* Dynamic Audit Trail */}
            <div style={{ marginTop: '18px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
              <strong style={{ fontSize: '12.5px', color: '#0f172a', display: 'block', marginBottom: '4px' }}>
                Dynamic Audit Trail
              </strong>
              <TravelAuditTrail auditTrailRaw={travel.auditTrail} transactions={transactions} />
            </div>
          </div>

          {/* Coordination Comments */}
          <div className={styles.card} style={{ padding: '20px' }}>
            <strong style={{ fontSize: '14px', color: '#0f172a', display: 'block', marginBottom: '12px' }}>
              💬 Coordination Comments
            </strong>

            <div style={{ maxHeight: '220px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '12px' }}>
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
                className={styles.input}
                rows={2}
                value={newComment}
                onChange={e => setNewComment(e.target.value)}
                placeholder="Post a coordination note or query..."
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '8px 10px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '12.5px',
                  fontFamily: 'inherit',
                  resize: 'vertical'
                }}
              />
              <button
                type="button"
                className={styles.primaryButton}
                disabled={isPostingComment || !newComment.trim()}
                onClick={() => { void handlePostComment(); }}
                style={{
                  alignSelf: 'flex-end',
                  backgroundColor: '#0f172a',
                  color: '#ffffff',
                  border: 'none',
                  padding: '6px 14px',
                  borderRadius: '6px',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: isPostingComment || !newComment.trim() ? 'not-allowed' : 'pointer',
                  opacity: isPostingComment || !newComment.trim() ? 0.6 : 1
                }}
              >
                {isPostingComment ? 'Posting...' : 'Post Comment'}
              </button>
            </div>
          </div>
        </div>

        {/* Right Side Column: Flipkart-Style Vertical Status Timeline */}
        <div style={{ flex: '1 1 320px', maxWidth: '420px', minWidth: '280px' }}>
          <TravelStatusTimeline
            travel={travel}
            transactions={transactions}
            isLoading={isLoadingExtra}
          />
        </div>
      </div>
    </div>
  );
};
