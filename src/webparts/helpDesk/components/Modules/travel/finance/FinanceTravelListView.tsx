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

/* ---- Shared look & feel (mirrors the end-user Travel module) ---- */
const controlStyle: React.CSSProperties = {
    padding: '9px 12px',
    borderRadius: '6px',
    border: '1px solid #cbd5e1',
    fontSize: '13px',
    backgroundColor: '#ffffff'
};

const stateBoxStyle: React.CSSProperties = {
    padding: '48px 24px',
    textAlign: 'center',
    backgroundColor: '#ffffff',
    borderRadius: '10px',
    border: '1px solid #e2e8f0'
};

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

    const renderStatCard = (
        label: string,
        value: number,
        hint: string,
        accent: string,
        isActive: boolean,
        onClick: () => void,
        valueColor?: string,
        tooltip?: string
    ): JSX.Element => (
        <div
            className={styles.card}
            role="button"
            tabIndex={0}
            title={tooltip}
            onClick={onClick}
            onKeyDown={e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); onClick(); } }}
            style={{
                padding: '18px',
                cursor: 'pointer',
                border: isActive ? `1.5px solid ${accent}` : undefined
            }}
        >
            <h3>{label}</h3>
            <div className={styles.value} style={valueColor ? { color: valueColor } : undefined}>{value}</div>
            <p>{hint}</p>
        </div>
    );

    return (
        <div>
            {/* Header */}
            <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
                <div>
                    <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
                        ✈️ Travel Requests — Finance Review
                    </div>
                    <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
                        Verify anticipated costs, travel advances and supporting documents, then forward approved requests to Purchase Admin
                    </div>
                </div>
            </div>

            {/* Stat Cards (click to filter) */}
            <div className={styles.grid} style={{ marginBottom: '22px' }}>
                {renderStatCard(
                    'Total Travel', counts.total, 'All travel requests', '#0f172a',
                    statusFilter === 'All' && financeScopeFilter === 'all',
                    () => { setStatusFilter('All'); setFinanceScopeFilter('all'); }
                )}
                {renderStatCard(
                    'Pending Finance Review', counts.finance, 'Awaiting your action', '#0284c7',
                    financeScopeFilter === 'actionable',
                    () => { setFinanceScopeFilter('actionable'); setStatusFilter('All'); },
                    '#0284c7',
                    'Click to filter requests awaiting Finance review'
                )}
                {renderStatCard(
                    'Pending Purchase Admin', counts.pa, 'With Purchase Admin', '#9333ea',
                    statusFilter === TravelWorkflowStatus.PendingPurchaseAdmin,
                    () => { setFinanceScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.PendingPurchaseAdmin); },
                    '#9333ea'
                )}
                {renderStatCard(
                    'Admin Approved', counts.adminApproved, 'Awaiting MD approval', '#d97706',
                    statusFilter === TravelWorkflowStatus.AdminApproved,
                    () => { setFinanceScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.AdminApproved); },
                    '#d97706'
                )}
                {renderStatCard(
                    'Approved', counts.approved, 'Ready for travel', '#16a34a',
                    statusFilter === TravelWorkflowStatus.Approved,
                    () => { setFinanceScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.Approved); },
                    '#15803d'
                )}
                {renderStatCard(
                    'Rejected', counts.rejected, 'Closed without trip', '#e11d48',
                    statusFilter === TravelWorkflowStatus.Rejected,
                    () => { setFinanceScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.Rejected); },
                    '#b91c1c'
                )}
            </div>

            {/* Search & Filters */}
            <div
                className={styles.toolbar}
                style={{
                    flexWrap: 'wrap',
                    alignItems: 'center',
                    borderRadius: '10px',
                    border: '1px solid #cbd5e1',
                    marginBottom: '20px'
                }}
            >
                <input
                    type="text"
                    value={searchQuery}
                    onChange={e => setSearchQuery(e.target.value)}
                    placeholder="Search by Request #, Employee, Destination, or Project..."
                    style={{ ...controlStyle, flex: '1 1 260px' }}
                />
                <select
                    value={financeScopeFilter}
                    onChange={e => setFinanceScopeFilter(e.target.value as 'all' | 'actionable')}
                    style={controlStyle}
                >
                    <option value="all">All Requests</option>
                    <option value="actionable">Pending My Finance Action ({counts.finance})</option>
                </select>
                <select
                    value={statusFilter}
                    onChange={e => setStatusFilter(e.target.value)}
                    style={controlStyle}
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
                    style={controlStyle}
                >
                    <option value="newest">Newest First</option>
                    <option value="oldest">Oldest First</option>
                </select>
                <button
                    type="button"
                    onClick={onRefresh}
                    disabled={isRefreshing}
                    title="Refresh travel requests from SharePoint"
                    style={{
                        padding: '9px 14px',
                        borderRadius: '6px',
                        border: '1px solid #cbd5e1',
                        backgroundColor: '#f8fafc',
                        color: '#334155',
                        fontSize: '13px',
                        fontWeight: 600,
                        cursor: isRefreshing ? 'wait' : 'pointer'
                    }}
                >
                    {isRefreshing ? 'Refreshing...' : '↻ Refresh'}
                </button>
            </div>

            {/* Content States */}
            {isLoading ? (
                <div style={{ ...stateBoxStyle, padding: '48px 20px' }}>
                    <div style={{ fontSize: '14px', fontWeight: 600, color: '#475569' }}>Loading travel requests from SharePoint...</div>
                </div>
            ) : filteredRequests.length === 0 ? (
                <div style={stateBoxStyle}>
                    <div style={{ fontSize: '40px', marginBottom: '12px' }}>✈️</div>
                    <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', color: '#0f172a' }}>No travel requests found</h3>
                    <p style={{ margin: 0, fontSize: '13px', color: '#64748b' }}>
                        Try adjusting your search query or status filter.
                    </p>
                </div>
            ) : (
                <div className={styles.tableContainer} style={{ overflowX: 'auto' }}>
                    <table className={styles.table}>
                        <thead>
                            <tr>
                                <th>Request #</th>
                                <th>Requested By</th>
                                <th>Type &amp; Trip</th>
                                <th>Route</th>
                                <th>Dates</th>
                                <th>Anticipated Cost</th>
                                <th>Status</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody>
                            {filteredRequests.map(r => {
                                const badge = getTravelStatusBadgeStyle(r.status);
                                const travelType = getEffectiveTypeOfTravel(r);
                                const isPendingFinance = (r.status || '').trim().toLowerCase() === 'pending finance review';
                                const cost = r.anticipatedCost || r.estimatedCost || 0;
                                const origCost = r.originalAnticipatedCost;
                                const curr = r.forexExchange || r.currency || 'INR';

                                return (
                                    <tr key={r.id} onClick={() => onSelectTravel(r)} style={{ cursor: 'pointer' }}>
                                        <td style={{ fontWeight: 700, color: '#1e3a8a', whiteSpace: 'nowrap' }}>
                                            {r.travelNumber}
                                        </td>
                                        <td>
                                            <div style={{ fontWeight: 600, color: '#0f172a', fontSize: '13px' }}>
                                                {r.requestedBy || r.employeeName}
                                            </div>
                                            <div style={{ fontSize: '11px', color: '#64748b' }}>
                                                {r.department || 'IT'} • {r.du || r.businessUnit || 'NeST'}
                                            </div>
                                        </td>
                                        <td>
                                            <div style={{ fontWeight: 600, color: '#0f172a', fontSize: '13px' }}>
                                                {travelType}
                                            </div>
                                            <div style={{ fontSize: '11px', color: '#64748b' }}>
                                                {r.tripType} • {r.modeOfTransport}
                                            </div>
                                        </td>
                                        <td>
                                            <div style={{ fontSize: '13px', color: '#0f172a', fontWeight: 600 }}>
                                                {r.origin ? `${r.origin} → ${r.destination}` : r.destination}
                                            </div>
                                            {(r.projectName || r.project) && (
                                                <div style={{ fontSize: '11px', color: '#64748b' }}>
                                                    {r.projectName || r.project}
                                                    {r.projectCode ? ` (${r.projectCode})` : ''}
                                                </div>
                                            )}
                                        </td>
                                        <td style={{ fontSize: '12px', color: '#334155', whiteSpace: 'nowrap' }}>
                                            <div>{r.departureDate || '-'}</div>
                                            <div style={{ color: '#64748b' }}>to {r.returnDate || '-'}</div>
                                        </td>
                                        <td style={{ fontSize: '13px', fontWeight: 600, color: '#0f172a', whiteSpace: 'nowrap' }}>
                                            {curr} {cost.toLocaleString('en-IN')}
                                            {origCost !== undefined && origCost !== cost && (
                                                <div style={{ fontSize: '11px', fontWeight: 400, color: '#64748b', textDecoration: 'line-through' }}>
                                                    {curr} {origCost.toLocaleString('en-IN')}
                                                </div>
                                            )}
                                        </td>
                                        <td>
                                            <span
                                                style={{
                                                    display: 'inline-block',
                                                    padding: '4px 10px',
                                                    borderRadius: '999px',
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
                                                <div style={{ fontSize: '11px', color: '#15803d', fontWeight: 700, marginTop: '3px' }}>
                                                    ✓ Visible in Travel Desk
                                                </div>
                                            )}
                                        </td>
                                        <td onClick={e => e.stopPropagation()}>
                                            <button
                                                type="button"
                                                onClick={() => onSelectTravel(r)}
                                                style={
                                                    isPendingFinance
                                                        ? {
                                                            padding: '5px 10px',
                                                            borderRadius: '5px',
                                                            border: 'none',
                                                            backgroundColor: '#0f172a',
                                                            color: '#ffffff',
                                                            fontSize: '12px',
                                                            fontWeight: 700,
                                                            cursor: 'pointer',
                                                            whiteSpace: 'nowrap'
                                                        }
                                                        : {
                                                            padding: '5px 10px',
                                                            borderRadius: '5px',
                                                            border: '1px solid #cbd5e1',
                                                            backgroundColor: '#ffffff',
                                                            color: '#0f172a',
                                                            fontSize: '12px',
                                                            fontWeight: 600,
                                                            cursor: 'pointer',
                                                            whiteSpace: 'nowrap'
                                                        }
                                                }
                                            >
                                                {isPendingFinance ? 'Review Request' : 'View Details'}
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
    );
};
