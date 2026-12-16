import * as React from 'react';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
    TravelWorkflowStatus,
    getEffectiveTypeOfTravel,
    getTravelStatusBadgeStyle
} from '../types/travelTypes';
import styles from '../../../wireframe.module.scss';

export interface IFinanceTravelListViewProps {
    requests: ITravelRequest[];
    isLoading: boolean;
    isRefreshing: boolean;
    onRefresh: () => void;
    onSelectTravel: (travel: ITravelRequest) => void;
}

export const FinanceTravelListView: React.FC<IFinanceTravelListViewProps> = ({
    requests,
    isLoading,
    isRefreshing,
    onRefresh,
    onSelectTravel
}) => {
    const [searchQuery, setSearchQuery] = React.useState<string>('');
    const [statusFilter, setStatusFilter] = React.useState<string>('All');
    const [financeScopeFilter, setFinanceScopeFilter] = React.useState<'all' | 'actionable'>('all');
    const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

    const counts = React.useMemo(() => {
        const normalize = (s?: string): string => (s || '').trim().toLowerCase();

        return {
            total: requests.length,
            finance: requests.filter(r => normalize(r.status) === 'pending finance review').length,
            pa: requests.filter(r => {
                const s = normalize(r.status);
                return s.indexOf('pending purchase admin') !== -1 || s === 'admin approved';
            }).length,
            adminApproved: requests.filter(r => normalize(r.status) === 'admin approved').length,
            approved: requests.filter(r => {
                const s = normalize(r.status);
                return s === 'approved' || s === 'md approved' ||
                    s.indexOf('booked') !== -1 || s.indexOf('completed') !== -1;
            }).length,
            rejected: requests.filter(r => normalize(r.status).indexOf('reject') !== -1).length
        };
    }, [requests]);

    const filteredRequests = React.useMemo(() => {
        const q = searchQuery.trim().toLowerCase();
        const sf = statusFilter.trim().toLowerCase();

        return requests
            .filter(r => {
                const rs = (r.status || '').trim().toLowerCase();

                if (financeScopeFilter === 'actionable' && rs !== 'pending finance review') {
                    return false;
                }

                if (statusFilter !== 'All') {
                    if (sf === 'pending reporting manager') {
                        if (rs !== 'pending reporting manager' && rs !== 'request submitted') return false;
                    } else if (sf === 'pending hr review') {
                        if (rs !== 'pending hr review') return false;
                    } else if (sf === 'pending finance review') {
                        if (rs !== 'pending finance review') return false;
                    } else if (sf === 'pending purchase admin') {
                        if (rs.indexOf('pending purchase admin') === -1) return false;
                    } else if (sf === 'admin approved') {
                        if (rs !== 'admin approved') return false;
                    } else if (sf === 'approved') {
                        if (rs !== 'approved' && rs !== 'md approved' &&
                            rs.indexOf('booked') === -1 && rs.indexOf('completed') === -1) return false;
                    } else if (sf === 'rejected') {
                        if (rs.indexOf('reject') === -1) return false;
                    } else if (sf === 'cancelled') {
                        if (rs.indexOf('cancel') === -1) return false;
                    } else if (rs !== sf) {
                        return false;
                    }
                }

                if (q) {
                    const matchNum = (r.travelNumber || '').toLowerCase().indexOf(q) !== -1;
                    const matchReq = (r.requestedBy || r.employeeName || '').toLowerCase().indexOf(q) !== -1;
                    const matchDest = (r.destination || '').toLowerCase().indexOf(q) !== -1;
                    const matchProj = (r.projectName || r.projectCode || '').toLowerCase().indexOf(q) !== -1;

                    if (!matchNum && !matchReq && !matchDest && !matchProj) return false;
                }

                return true;
            })
            .sort((a, b) => {
                const aId = Number(a.id) || 0;
                const bId = Number(b.id) || 0;
                return sortOrder === 'newest' ? bId - aId : aId - bId;
            });
    }, [requests, searchQuery, statusFilter, financeScopeFilter, sortOrder]);

    return (
        <div style={{ padding: '4px', width: '100%', boxSizing: 'border-box', fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif' }}>
            {/* Header */}
            <div className={styles.pageHeader} style={{ flexWrap: "wrap", gap: "12px", marginBottom: "20px" }}>
                <div>
                    <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 700, color: '#0f172a' }}>
                        ✈️ Travel Requests — Finance Review
                    </h2>
                    <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
                        Verify anticipated costs, travel advances and supporting documents, then forward approved requests to Purchase Admin.
                    </p>
                </div>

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
                        fontSize: '13px',
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: '6px',
                        boxShadow: '0 1px 2px rgba(0,0,0,0.05)'
                    }}
                    title="Refresh travel requests from SharePoint"
                >
                    <span>🔄</span>
                    <span>{isRefreshing ? 'Refreshing...' : 'Refresh'}</span>
                </button>
            </div>

            {/* KPI Stats Cards */}
            <div className={styles.grid} style={{ marginBottom: "20px" }}>
                <div
                    className={styles.card}
                    onClick={() => { setStatusFilter("All"); setFinanceScopeFilter("all"); }}
                    style={{
                        backgroundColor: '#ffffff',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${statusFilter === 'All' && financeScopeFilter === 'all' ? '#0f172a' : '#e2e8f0'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Total Travel</div>
                    <div style={{ fontSize: '24px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>{counts.total}</div>
                </div>

                <div
                    className={styles.card}
                    onClick={() => { setFinanceScopeFilter("actionable"); setStatusFilter("All"); }}
                    style={{
                        backgroundColor: '#f0f9ff',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${financeScopeFilter === 'actionable' ? '#0284c7' : '#bae6fd'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                    title="Click to filter requests awaiting Finance review"
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#0369a1', textTransform: 'uppercase' }}>Pending Finance Review ⏳</div>
                    <div style={{ fontSize: '24px', fontWeight: 800, color: '#0284c7', marginTop: '4px' }}>{counts.finance}</div>
                </div>

                <div
                    className={styles.card}
                    onClick={() => { setFinanceScopeFilter("all"); setStatusFilter(TravelWorkflowStatus.PendingPurchaseAdmin); }}
                    style={{
                        backgroundColor: '#ffffff',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${statusFilter === TravelWorkflowStatus.PendingPurchaseAdmin ? '#9333ea' : '#e2e8f0'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#9333ea', textTransform: 'uppercase' }}>Pending Purchase Admin</div>
                    <div style={{ fontSize: '24px', fontWeight: 700, color: '#9333ea', marginTop: '4px' }}>{counts.pa}</div>
                </div>

                <div
                    className={styles.card}
                    onClick={() => { setFinanceScopeFilter("all"); setStatusFilter(TravelWorkflowStatus.AdminApproved); }}
                    style={{
                        backgroundColor: '#ffffff',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${statusFilter === TravelWorkflowStatus.AdminApproved ? '#d97706' : '#e2e8f0'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#d97706', textTransform: 'uppercase' }}>Admin Approved</div>
                    <div style={{ fontSize: '24px', fontWeight: 700, color: '#d97706', marginTop: '4px' }}>{counts.adminApproved}</div>
                </div>

                <div
                    className={styles.card}
                    onClick={() => { setFinanceScopeFilter("all"); setStatusFilter(TravelWorkflowStatus.Approved); }}
                    style={{
                        backgroundColor: '#f0fdf4',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${statusFilter === TravelWorkflowStatus.Approved ? '#16a34a' : '#86efac'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#166534', textTransform: 'uppercase' }}>Approved</div>
                    <div style={{ fontSize: '24px', fontWeight: 700, color: '#15803d', marginTop: '4px' }}>{counts.approved}</div>
                </div>

                <div
                    className={styles.card}
                    onClick={() => { setFinanceScopeFilter("all"); setStatusFilter(TravelWorkflowStatus.Rejected); }}
                    style={{
                        backgroundColor: '#fff1f2',
                        padding: '16px',
                        borderRadius: '10px',
                        border: `1.5px solid ${statusFilter === TravelWorkflowStatus.Rejected ? '#e11d48' : '#fecdd3'}`,
                        boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                        cursor: 'pointer'
                    }}
                >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#be123c', textTransform: 'uppercase' }}>Rejected</div>
                    <div style={{ fontSize: '24px', fontWeight: 700, color: '#be123c', marginTop: '4px' }}>{counts.rejected}</div>
                </div>
            </div>

            {/* Filter Toolbar */}
            <div
                className={styles.toolbar}
                style={{
                    backgroundColor: '#ffffff',
                    padding: '16px',
                    borderRadius: '10px',
                    border: '1px solid #e2e8f0',
                    marginBottom: '16px',
                    display: 'flex',
                    flexWrap: 'wrap',
                    gap: '12px',
                    alignItems: 'center',
                    justifyContent: 'space-between'
                }}
            >
                <input
                    type="text"
                    value={searchQuery}
                    onChange={e => setSearchQuery(e.target.value)}
                    placeholder="Search by Request #, Employee, Destination, Project..."
                    style={{
                        flex: 1,
                        minWidth: '260px',
                        padding: '8px 12px',
                        borderRadius: '6px',
                        border: '1px solid #cbd5e1',
                        fontSize: '13px',
                        outline: 'none'
                    }}
                />

                <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
                    <select
                        value={financeScopeFilter}
                        onChange={e => setFinanceScopeFilter(e.target.value as 'all' | 'actionable')}
                        style={{
                            padding: '8px 12px',
                            borderRadius: '6px',
                            border: '1px solid #cbd5e1',
                            fontSize: '13px',
                            backgroundColor: '#fff',
                            color: '#334155',
                            fontWeight: 500
                        }}
                    >
                        <option value="all">All Requests</option>
                        <option value="actionable">Pending My Finance Action ({counts.finance})</option>
                    </select>

                    <select
                        value={statusFilter}
                        onChange={e => setStatusFilter(e.target.value)}
                        style={{
                            padding: '8px 12px',
                            borderRadius: '6px',
                            border: '1px solid #cbd5e1',
                            fontSize: '13px',
                            backgroundColor: '#fff',
                            color: '#334155',
                            fontWeight: 500
                        }}
                    >
                        <option value="All">All Statuses</option>
                        <option value={TravelWorkflowStatus.PendingReportingManager}>Pending Reporting Manager</option>
                        <option value={TravelWorkflowStatus.PendingHRReview}>Pending HR Review</option>
                        <option value={TravelWorkflowStatus.PendingFinanceReview}>Pending Finance Review</option>
                        <option value={TravelWorkflowStatus.PendingPurchaseAdmin}>Pending Purchase Admin</option>
                        <option value={TravelWorkflowStatus.AdminApproved}>Admin Approved (Pending MD)</option>
                        <option value={TravelWorkflowStatus.Approved}>Approved</option>
                        <option value={TravelWorkflowStatus.Rejected}>Rejected</option>
                        <option value={TravelWorkflowStatus.Cancelled}>Cancelled</option>
                    </select>

                    <select
                        value={sortOrder}
                        onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
                        style={{
                            padding: '8px 12px',
                            borderRadius: '6px',
                            border: '1px solid #cbd5e1',
                            fontSize: '13px',
                            backgroundColor: '#fff',
                            color: '#334155'
                        }}
                    >
                        <option value="newest">Newest First</option>
                        <option value="oldest">Oldest First</option>
                    </select>
                </div>
            </div>

            {/* Table Card */}
            <div className={styles.tableContainer} style={{ overflow: "hidden" }}>
                {isLoading ? (
                    <div style={{ padding: '40px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
                        Loading travel requests from SharePoint...
                    </div>
                ) : filteredRequests.length === 0 ? (
                    <div style={{ padding: '50px 20px', textAlign: 'center' }}>
                        <div style={{ fontSize: '40px', marginBottom: '10px' }}>✈️</div>
                        <h4 style={{ margin: '0 0 6px 0', fontSize: '16px', color: '#0f172a' }}>No matching travel requests</h4>
                        <p style={{ margin: 0, color: '#64748b', fontSize: '13px' }}>
                            Try clearing your search or status filter.
                        </p>
                    </div>
                ) : (
                    <div style={{ overflowX: "auto" }}>
                        <table className={styles.table}>
                            <thead>
                                <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569', fontWeight: 600 }}>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Request #</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Requested By</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Trip / Type of Travel / Transport</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Destination &amp; Dates</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Anticipated Cost</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px' }}>Status</th>
                                    <th style={{ padding: '12px 16px', fontSize: '12px', textAlign: 'right' }}>Actions</th>
                                </tr>
                            </thead>

                            <tbody>
                                {filteredRequests.map(r => {
                                    const badge = getTravelStatusBadgeStyle(r.status);
                                    const travelType = getEffectiveTypeOfTravel(r);
                                    const isDeputation = travelType.toLowerCase() === 'deputation';
                                    const isPendingFinance = (r.status || '').trim().toLowerCase() === 'pending finance review';
                                    const cost = r.anticipatedCost || r.estimatedCost || 0;
                                    const origCost = r.originalAnticipatedCost;
                                    const curr = r.forexExchange || r.currency || 'INR';

                                    return (
                                        <tr
                                            key={r.id}
                                            onClick={() => onSelectTravel(r)}
                                            style={{ borderBottom: '1px solid #f1f5f9', cursor: 'pointer' }}
                                            onMouseEnter={e => { e.currentTarget.style.backgroundColor = '#f8fafc'; }}
                                            onMouseLeave={e => { e.currentTarget.style.backgroundColor = 'transparent'; }}
                                        >
                                            <td style={{ padding: '14px 16px', fontWeight: 600, color: '#0f172a', verticalAlign: 'middle' }}>
                                                {r.travelNumber}
                                            </td>

                                            <td style={{ padding: '14px 16px', verticalAlign: 'middle' }}>
                                                <div style={{ fontWeight: 600, color: '#1e293b' }}>{r.requestedBy || r.employeeName}</div>
                                                <div style={{ fontSize: '11px', color: '#64748b' }}>
                                                    {r.department || 'IT'} • {r.du || r.businessUnit || 'NeST'}
                                                </div>
                                            </td>

                                            <td style={{ padding: '14px 16px', verticalAlign: 'middle' }}>
                                                <div style={{ fontWeight: 500, color: '#334155' }}>
                                                    {r.tripType} • {r.modeOfTransport}
                                                </div>
                                                <span
                                                    style={{
                                                        display: 'inline-block',
                                                        padding: '2px 7px',
                                                        borderRadius: '6px',
                                                        fontSize: '10.5px',
                                                        fontWeight: 700,
                                                        marginTop: '3px',
                                                        backgroundColor: isDeputation ? '#fff7ed' : '#eef2ff',
                                                        color: isDeputation ? '#9a3412' : '#3730a3',
                                                        border: `1px solid ${isDeputation ? '#fed7aa' : '#c7d2fe'}`
                                                    }}
                                                >
                                                    {travelType}
                                                </span>
                                                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '3px' }}>
                                                    🏢 {r.projectName || r.project || 'Project'}
                                                    {r.projectCode ? ` (${r.projectCode})` : ''}
                                                </div>
                                            </td>

                                            <td style={{ padding: '14px 16px', verticalAlign: 'middle' }}>
                                                <div style={{ fontWeight: 600, color: '#0f172a' }}>
                                                    📍 {r.origin ? `${r.origin} → ${r.destination}` : r.destination}
                                                </div>
                                                <div style={{ fontSize: '11px', color: '#64748b' }}>
                                                    📅 {r.departureDate}{r.returnDate ? ` to ${r.returnDate}` : ''}
                                                </div>
                                            </td>

                                            <td style={{ padding: '14px 16px', fontWeight: 600, color: '#0f172a', verticalAlign: 'middle' }}>
                                                {curr} {cost.toLocaleString('en-IN')}
                                                {origCost !== undefined && origCost !== cost && (
                                                    <div style={{ fontSize: '10.5px', color: '#64748b', textDecoration: 'line-through' }}>
                                                        {curr} {origCost.toLocaleString('en-IN')}
                                                    </div>
                                                )}
                                            </td>

                                            <td style={{ padding: '14px 16px', verticalAlign: 'middle' }}>
                                                <span
                                                    style={{
                                                        display: 'inline-block',
                                                        padding: '3px 10px',
                                                        borderRadius: '12px',
                                                        fontSize: '11px',
                                                        fontWeight: 700,
                                                        backgroundColor: badge.bg,
                                                        color: badge.color,
                                                        border: `1px solid ${badge.border}`,
                                                        whiteSpace: 'nowrap'
                                                    }}
                                                >
                                                    {r.status}
                                                </span>

                                                {r.visibleInTravelDesk && (
                                                    <div style={{ fontSize: '10px', color: '#15803d', fontWeight: 700, marginTop: '3px' }}>
                                                        ✓ Visible in Travel Desk
                                                    </div>
                                                )}
                                            </td>

                                            <td
                                                style={{ padding: '14px 16px', textAlign: 'right', verticalAlign: 'middle' }}
                                                onClick={e => e.stopPropagation()}
                                            >
                                                <button
                                                    type="button"
                                                    onClick={() => onSelectTravel(r)}
                                                    style={{
                                                        backgroundColor: isPendingFinance ? '#0284c7' : '#f1f5f9',
                                                        color: isPendingFinance ? '#ffffff' : '#334155',
                                                        border: isPendingFinance ? 'none' : '1px solid #cbd5e1',
                                                        padding: '6px 12px',
                                                        borderRadius: '6px',
                                                        fontWeight: 600,
                                                        fontSize: '12px',
                                                        cursor: 'pointer',
                                                        display: 'inline-flex',
                                                        alignItems: 'center',
                                                        gap: '4px'
                                                    }}
                                                >
                                                    <span>{isPendingFinance ? '📄' : '👁'}</span>
                                                    <span>{isPendingFinance ? 'Review Request' : 'View Details'}</span>
                                                </button>
                                            </td>
                                        </tr>
                                    );
                                })}
                            </tbody>
                        </table>
                    </div>
                )}
            </div>
        </div>
    );
};
