import * as React from 'react';
import styles from '../../../wireframe.module.scss';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { UserRole } from '../../../../services/RoleHelper';
import {
    ITravelAttachment,
    ITravelConversationItem,
    ITravelTransactionItem,
    getEffectiveTypeOfTravel,
    getTravelStatusBadgeStyle,
    parseHrDocuments
} from '../types/travelTypes';
import { TravelStatusTimeline } from '../components/TravelStatusTimeline';
import { TravelAuditTrail } from '../components/TravelAuditTrail';

export interface IFinanceTravelDetailViewProps {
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

export const FinanceTravelDetailView: React.FC<IFinanceTravelDetailViewProps> = ({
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
    const [actionError, setActionError] = React.useState<string | null>(null);
    const [newComment, setNewComment] = React.useState<string>('');
    const [isPostingComment, setIsPostingComment] = React.useState<boolean>(false);

    React.useEffect(() => {
        setRemarks('');
        setActionError(null);
        setNewComment('');
    }, [travel.id]);

    const canActAsFinance =
        (user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) &&
        travel.status === 'Pending Finance Review';

    const travelType = getEffectiveTypeOfTravel(travel);
    const statusBadge = getTravelStatusBadgeStyle(travel.status);
    const hrDocNames = React.useMemo(
        () => parseHrDocuments(travel.hrDocuments),
        [travel.hrDocuments]
    );

    const currency = travel.forexExchange || travel.currency || 'INR';
    const anticipatedCost = Number(travel.anticipatedCost || travel.estimatedCost || 0);
    const advanceAmount = Number(travel.advanceAmount || 0);
    const isInternational =
        (travel.tripType || '').trim().toLowerCase() === 'international';

    const handleApprove = async (): Promise<void> => {
        setActionError(null);

        try {
            await onApprove(remarks.trim());
            setRemarks('');
        } catch (err: any) {
            setActionError(err?.message || 'Failed to approve travel request.');
        }
    };

    const handleReject = async (): Promise<void> => {
        setActionError(null);

        let reason = remarks.trim();

        if (!reason) {
            const prompted = window.prompt(
                `Enter rejection reason for ${travel.travelNumber || travel.id}:`,
                ''
            );

            if (prompted === null) return;
            reason = prompted.trim();
        }

        if (!reason) {
            setActionError('Please enter a rejection reason before rejecting.');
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

    const detailCardStyle: React.CSSProperties = {
        backgroundColor: '#ffffff',
        borderRadius: '10px',
        border: '1px solid #e2e8f0',
        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
        padding: '20px'
    };

    const buttonStyle: React.CSSProperties = {
        border: 'none',
        padding: '9px 16px',
        borderRadius: '6px',
        fontSize: '13px',
        fontWeight: 700,
        color: '#ffffff',
        cursor: isSubmittingAction ? 'not-allowed' : 'pointer',
        opacity: isSubmittingAction ? 0.7 : 1
    };

    return (
        <div
            style={{
                padding: '4px',
                width: '100%',
                boxSizing: 'border-box',
                fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif'
            }}
        >
            {/* Header */}
            <div
                className={styles.pageHeader}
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
                    <div
                        style={{
                            display: 'flex',
                            alignItems: 'center',
                            gap: '10px',
                            flexWrap: 'wrap'
                        }}
                    >
                        <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 700, color: '#0f172a' }}>
                            Finance Review: {travel.travelNumber}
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
                        Requested by <strong>{travel.requestedBy || travel.employeeName}</strong>
                        {' '}on {travel.created}
                    </p>
                </div>

                <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
                    <button
                        className={styles.button}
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
                        {isRefreshing ? 'Refreshing...' : 'Refresh'}
                    </button>

                    <button
                        className={styles.button}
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
                        Back to List
                    </button>
                </div>
            </div>

            {/* Main Detail Layout */}
            <div
                style={{
                    display: 'flex',
                    flexWrap: 'wrap',
                    gap: '20px',
                    alignItems: 'flex-start'
                }}
            >
                {/* Left Column */}
                <div
                    style={{
                        flex: '1 1 560px',
                        minWidth: 0,
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '18px'
                    }}
                >
                    {/* Requisition Details */}
                    <div className={styles.card} style={detailCardStyle}>
                        <strong
                            style={{
                                fontSize: '15px',
                                color: '#0f172a',
                                display: 'block',
                                marginBottom: '12px'
                            }}
                        >
                            Travel Requisition Details
                        </strong>

                        <div
                            style={{
                                backgroundColor: '#f8fafc',
                                padding: '14px',
                                borderRadius: '8px',
                                border: '1px solid #e2e8f0',
                                fontSize: '12.5px'
                            }}
                        >
                            <div
                                style={{
                                    display: 'grid',
                                    gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
                                    gap: '10px'
                                }}
                            >
                                <div>
                                    <span style={{ color: '#64748b' }}>Requested By:</span>{' '}
                                    <strong style={{ color: '#0f172a' }}>
                                        {travel.requestedBy || travel.employeeName || 'N/A'}
                                    </strong>
                                </div>

                                <div>
                                    <span style={{ color: '#64748b' }}>Reporting Manager:</span>{' '}
                                    <strong style={{ color: '#0f172a' }}>
                                        {travel.reportingManager || 'N/A'}
                                    </strong>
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
                                    <strong style={{ color: '#0f172a' }}>
                                        {travel.modeOfTransport || 'N/A'}
                                    </strong>
                                </div>

                                <div>
                                    <span style={{ color: '#64748b' }}>Route:</span>{' '}
                                    <strong style={{ color: '#0f172a' }}>
                                        {travel.origin
                                            ? `${travel.origin} → ${travel.destination}`
                                            : travel.destination}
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
                                        {currency} {anticipatedCost.toLocaleString('en-IN')}
                                    </strong>
                                    {travel.originalAnticipatedCost !== undefined &&
                                        travel.originalAnticipatedCost !== anticipatedCost && (
                                            <span
                                                style={{
                                                    marginLeft: '6px',
                                                    fontSize: '11px',
                                                    color: '#64748b',
                                                    textDecoration: 'line-through'
                                                }}
                                            >
                                                {currency} {travel.originalAnticipatedCost.toLocaleString('en-IN')}
                                            </span>
                                        )}
                                </div>

                                {isInternational && (
                                    <div>
                                        <span style={{ color: '#64748b' }}>Total Cost (Intl):</span>{' '}
                                        <strong style={{ color: '#0f172a' }}>
                                            {travel.totalCost !== undefined
                                                ? `${currency} ${Number(travel.totalCost).toLocaleString('en-IN')}`
                                                : 'Not specified'}
                                        </strong>
                                    </div>
                                )}

                                <div>
                                    <span style={{ color: '#64748b' }}>Travel Advance Cost:</span>{' '}
                                    <strong style={{ color: '#0f172a' }}>
                                        INR {advanceAmount.toLocaleString('en-IN')}
                                    </strong>
                                    {travel.originalAdvanceAmount !== undefined &&
                                        travel.originalAdvanceAmount !== advanceAmount && (
                                            <span
                                                style={{
                                                    marginLeft: '6px',
                                                    fontSize: '11px',
                                                    color: '#64748b',
                                                    textDecoration: 'line-through'
                                                }}
                                            >
                                                INR {travel.originalAdvanceAmount.toLocaleString('en-IN')}
                                            </span>
                                        )}
                                </div>

                                <div>
                                    <span style={{ color: '#64748b' }}>Company Arrangements:</span>{' '}
                                    <strong style={{ color: '#0f172a' }}>
                                        {travel.travelArrangedByCompany ? 'Co. Travel' : 'Self'} /{' '}
                                        {travel.accommodationArrangedByCompany ? 'Co. Accom' : 'Self'}
                                    </strong>
                                </div>

                                {travel.raisedMode && (
                                    <div>
                                        <span style={{ color: '#64748b' }}>Raised Mode:</span>{' '}
                                        <strong style={{ color: '#0f172a' }}>
                                            {travel.raisedMode}
                                        </strong>
                                        {travel.onBehalfEmployee ? ` (${travel.onBehalfEmployee})` : ''}
                                        {travel.groupEmployees ? ` (${travel.groupEmployees})` : ''}
                                    </div>
                                )}
                            </div>

                            <div
                                style={{
                                    marginTop: '10px',
                                    paddingTop: '10px',
                                    borderTop: '1px dashed #cbd5e1'
                                }}
                            >
                                <span style={{ color: '#64748b' }}>Purpose:</span>{' '}
                                <span style={{ color: '#1e293b' }}>{travel.purpose || 'N/A'}</span>
                            </div>
                        </div>

                        {/* Supporting Documents */}
                        <div
                            style={{
                                marginTop: '16px',
                                paddingTop: '14px',
                                borderTop: '1px solid #f1f5f9'
                            }}
                        >
                            <div
                                style={{
                                    fontSize: '12px',
                                    fontWeight: 700,
                                    color: '#334155',
                                    marginBottom: '8px'
                                }}
                            >
                                Supporting Documents & SharePoint Attachments
                            </div>

                            {isLoadingExtra ? (
                                <div style={{ fontSize: '12px', color: '#64748b' }}>
                                    Loading attachments...
                                </div>
                            ) : attachments.length === 0 && hrDocNames.length === 0 ? (
                                <div style={{ fontSize: '12px', color: '#94a3b8' }}>
                                    No documents uploaded yet.
                                </div>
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
                                            {att.FileName}
                                        </a>
                                    ))}

                                    {hrDocNames
                                        .filter(docName =>
                                            !attachments.some(
                                                a => a.FileName.toLowerCase() === docName.toLowerCase()
                                            )
                                        )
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
                                                {docName}
                                            </span>
                                        ))}
                                </div>
                            )}
                        </div>
                    </div>

                    {/* Finance Action Card */}
                    <div className={styles.card} style={detailCardStyle}>
                        <strong
                            style={{
                                fontSize: '14px',
                                color: '#0f172a',
                                display: 'block',
                                marginBottom: '12px'
                            }}
                        >
                            Role Action (Finance)
                        </strong>

                        {canActAsFinance ? (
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
                                    <strong>Finance Review Required:</strong> Verify the anticipated
                                    cost, travel advance and supporting documents. Approve to forward
                                    the request to Purchase Admin, or reject with a reason.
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
                                        {actionError}
                                    </div>
                                )}

                                {/* Verification Checklist */}
                                <div
                                    style={{
                                        backgroundColor: '#f8fafc',
                                        border: '1px solid #e2e8f0',
                                        borderRadius: '8px',
                                        padding: '12px',
                                        marginBottom: '14px',
                                        fontSize: '12.5px',
                                        color: '#334155'
                                    }}
                                >
                                    <strong style={{ display: 'block', marginBottom: '8px' }}>
                                        Finance Verification Checklist
                                    </strong>
                                    <div style={{ marginBottom: '5px' }}>
                                        • Verify anticipated travel cost.
                                    </div>
                                    <div style={{ marginBottom: '5px' }}>
                                        • Verify requested travel advance.
                                    </div>
                                    <div>
                                        • Review HR supporting documents and attachments.
                                    </div>
                                </div>

                                <div style={{ marginBottom: '14px' }}>
                                    <label
                                        style={{
                                            display: 'block',
                                            fontSize: '12px',
                                            fontWeight: 600,
                                            color: '#334155',
                                            marginBottom: '4px'
                                        }}
                                    >
                                        Finance Remarks (required if rejecting)
                                    </label>
                                    <textarea
                                        className={styles.input}
                                        rows={3}
                                        value={remarks}
                                        onChange={e => setRemarks(e.target.value)}
                                        disabled={isSubmittingAction}
                                        placeholder="Add verification notes, or enter the mandatory rejection reason..."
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

                                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                                    <button
                                        className={`${styles.button} ${styles.primaryButton}`}
                                        type="button"
                                        disabled={isSubmittingAction}
                                        onClick={() => { void handleApprove(); }}
                                        style={{
                                            ...buttonStyle,
                                            backgroundColor: '#16a34a'
                                        }}
                                    >
                                        {isSubmittingAction ? 'Submitting...' : 'Approve & Forward to Purchase Admin'}
                                    </button>

                                    <button
                                        className={styles.button}
                                        type="button"
                                        disabled={isSubmittingAction}
                                        onClick={() => { void handleReject(); }}
                                        style={{
                                            ...buttonStyle,
                                            backgroundColor: '#dc2626'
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
                                    padding: '10px 14px',
                                    borderRadius: '8px',
                                    fontSize: '12.5px'
                                }}
                            >
                                Read-only view. Finance actions are available to Finance Team
                                members when the request is in <strong>Pending Finance Review</strong>.
                                Current status: <strong>{travel.status}</strong>.
                            </div>
                        )}

                        {/* Audit Trail */}
                        <div
                            style={{
                                marginTop: '18px',
                                paddingTop: '14px',
                                borderTop: '1px solid #f1f5f9'
                            }}
                        >
                            <strong
                                style={{
                                    fontSize: '12.5px',
                                    color: '#0f172a',
                                    display: 'block',
                                    marginBottom: '4px'
                                }}
                            >
                                Dynamic Audit Trail
                            </strong>
                            <TravelAuditTrail
                                auditTrailRaw={travel.auditTrail}
                                transactions={transactions}
                            />
                        </div>
                    </div>

                    {/* Coordination Comments */}
                    <div className={styles.card} style={detailCardStyle}>
                        <strong
                            style={{
                                fontSize: '14px',
                                color: '#0f172a',
                                display: 'block',
                                marginBottom: '12px'
                            }}
                        >
                            Coordination Comments
                        </strong>

                        <div
                            style={{
                                maxHeight: '220px',
                                overflowY: 'auto',
                                display: 'flex',
                                flexDirection: 'column',
                                gap: '8px',
                                marginBottom: '12px'
                            }}
                        >
                            {conversations.length === 0 ? (
                                <div style={{ fontSize: '12px', color: '#94a3b8' }}>
                                    No comments yet.
                                </div>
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
                                        <div style={{ fontWeight: 600, color: '#1e293b' }}>
                                            {c.author}
                                        </div>
                                        <div style={{ color: '#334155', marginTop: '2px' }}>
                                            {c.comment}
                                        </div>
                                        <div
                                            style={{
                                                color: '#94a3b8',
                                                fontSize: '10px',
                                                marginTop: '4px'
                                            }}
                                        >
                                            {c.created}
                                        </div>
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
                                    cursor: isPostingComment || !newComment.trim()
                                        ? 'not-allowed'
                                        : 'pointer',
                                    opacity: isPostingComment || !newComment.trim() ? 0.6 : 1
                                }}
                            >
                                {isPostingComment ? 'Posting...' : 'Post Comment'}
                            </button>
                        </div>
                    </div>
                </div>

                {/* Right Column: Status Timeline */}
                <div
                    style={{
                        flex: '1 1 320px',
                        maxWidth: '420px',
                        minWidth: '280px'
                    }}
                >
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
