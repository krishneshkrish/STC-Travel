import * as React from 'react';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  TravelWorkflowStatus,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  isHrRequiredForTravel,
  isPendingHrReviewStatus
} from '../types/travelTypes';
import styles from '../../../wireframe.module.scss';

export interface IHRTravelListViewProps {
  requests: ITravelRequest[];
  isLoading: boolean;
  isRefreshing: boolean;
  onRefresh: () => void;
  onSelectTravel: (travel: ITravelRequest) => void;
}

export const HRTravelListView: React.FC<IHRTravelListViewProps> = ({
  requests,
  isLoading,
  isRefreshing,
  onRefresh,
  onSelectTravel
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [hrScopeFilter, setHrScopeFilter] = React.useState<'all' | 'actionable' | 'hr_required'>('all');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  const counts = React.useMemo(() => {
    const normalize = (s?: string): string => (s || '').trim().toLowerCase();
    return {
      total: requests.length,
      rm: requests.filter(r => {
        const s = normalize(r.status);
        return s === 'pending reporting manager' || s === 'request submitted';
      }).length,
      hr: requests.filter(r => isPendingHrReviewStatus(r.status)).length,
      fin: requests.filter(r => normalize(r.status).indexOf('pending finance') !== -1).length,
      pa: requests.filter(r => normalize(r.status).indexOf('pending purchase admin') !== -1 || normalize(r.status) === 'admin approved').length,
      ok: requests.filter(r => {
        const s = normalize(r.status);
        return s === 'approved' || s === 'md approved' || s.indexOf('booked') !== -1 || s.indexOf('completed') !== -1;
      }).length
    };
  }, [requests]);

  const filteredRequests = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const sf = statusFilter.trim().toLowerCase();

    return requests
      .filter(r => {
        if (hrScopeFilter === 'actionable' && !isPendingHrReviewStatus(r.status)) {
          return false;
        }
        if (hrScopeFilter === 'hr_required' && !isHrRequiredForTravel(r)) {
          return false;
        }

        if (statusFilter !== 'All') {
          const rs = (r.status || '').trim().toLowerCase();
          if (sf === 'pending reporting manager') {
            if (rs !== 'pending reporting manager' && rs !== 'request submitted') return false;
          } else if (sf === 'pending hr review') {
            if (!isPendingHrReviewStatus(r.status)) return false;
          } else if (sf === 'pending finance review') {
            if (rs.indexOf('pending finance') === -1 && rs !== 'finance approved') return false;
          } else if (sf === 'pending purchase admin') {
            if (rs.indexOf('pending purchase admin') === -1) return false;
          } else if (sf === 'admin approved') {
            if (rs !== 'admin approved') return false;
          } else if (sf === 'approved') {
            if (rs !== 'approved' && rs !== 'md approved' && rs.indexOf('booked') === -1 && rs.indexOf('completed') === -1) return false;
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
  }, [requests, searchQuery, statusFilter, hrScopeFilter, sortOrder]);

  return (
    <div style={{ width: '100%', boxSizing: 'border-box' }}>
      {/* Header */}
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <h2 style={{ margin: 0 }}>
            ✈️ Travel Requests — HR Review
          </h2>
          <p style={{ margin: '4px 0 0 0' }}>
            Review International &amp; Deputation travel requests, upload supporting documents, and forward to Finance (Domestic + Business skips HR).
          </p>
        </div>

        <button
          type="button"
          onClick={onRefresh}
          disabled={isRefreshing}
          className={styles.button}
          style={{ fontSize: '13px', padding: '9px 16px', cursor: isRefreshing ? 'wait' : 'pointer' }}
          title="Refresh travel requests from SharePoint"
        >
          <span>🔄</span>
          <span>{isRefreshing ? 'Refreshing...' : 'Refresh'}</span>
        </button>
      </div>

      {/* KPI Stats Cards (clickable filters matching wireframe) */}
      <div className={styles.grid} style={{ marginBottom: '22px' }}>
        <div
          onClick={() => { setStatusFilter('All'); setHrScopeFilter('all'); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === 'All' && hrScopeFilter === 'all' ? '#0f172a' : '#e2e8f0'}` }}
        >
          <h3>Total Travel</h3>
          <div className={styles.value}>{counts.total}</div>
        </div>

        <div
          onClick={() => { setHrScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.PendingReportingManager); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === TravelWorkflowStatus.PendingReportingManager ? '#d97706' : '#e2e8f0'}` }}
        >
          <h3>Pending Rep. Manager</h3>
          <div className={styles.value} style={{ color: '#d97706' }}>{counts.rm}</div>
        </div>

        <div
          onClick={() => { setHrScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.PendingHRReview); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === TravelWorkflowStatus.PendingHRReview ? '#0284c7' : '#bae6fd'}` }}
          title="Click to filter requests awaiting HR review & supporting docs"
        >
          <h3>Pending HR Review ⏳</h3>
          <div className={styles.value} style={{ color: '#0284c7' }}>{counts.hr}</div>
        </div>

        <div
          onClick={() => { setHrScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.PendingFinanceReview); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === TravelWorkflowStatus.PendingFinanceReview ? '#4f46e5' : '#e2e8f0'}` }}
        >
          <h3>Pending Finance</h3>
          <div className={styles.value} style={{ color: '#4f46e5' }}>{counts.fin}</div>
        </div>

        <div
          onClick={() => { setHrScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.PendingPurchaseAdmin); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === TravelWorkflowStatus.PendingPurchaseAdmin ? '#9333ea' : '#e2e8f0'}` }}
        >
          <h3>Pending Purchase Admin</h3>
          <div className={styles.value} style={{ color: '#9333ea' }}>{counts.pa}</div>
        </div>

        <div
          onClick={() => { setHrScopeFilter('all'); setStatusFilter(TravelWorkflowStatus.Approved); }}
          className={styles.card} style={{ cursor: 'pointer', border: `1.5px solid ${statusFilter === TravelWorkflowStatus.Approved ? '#16a34a' : '#86efac'}` }}
        >
          <h3>Approved</h3>
          <div className={styles.value} style={{ color: '#15803d' }}>{counts.ok}</div>
        </div>
      </div>

      {/* Filter Toolbar */}
      <div className={styles.toolbar} style={{ flexWrap: 'wrap', alignItems: 'center', marginBottom: '20px' }}>
        <input
          type="text"
          value={searchQuery}
          onChange={e => setSearchQuery(e.target.value)}
          placeholder="Search by Request #, Employee, Destination, Project..."
          className={styles.input}
          style={{ flex: '1 1 260px' }}
        />

        <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
          <select
            value={hrScopeFilter}
            onChange={e => setHrScopeFilter(e.target.value as 'all' | 'actionable' | 'hr_required')}
            className={styles.input}
          >
            <option value="all">All Requests</option>
            <option value="actionable">Pending My HR Action ({counts.hr})</option>
            <option value="hr_required">HR Workflow Only (Intl / Deputation)</option>
          </select>

          <select
            value={statusFilter}
            onChange={e => setStatusFilter(e.target.value)}
            className={styles.input}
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
            className={styles.input}
          >
            <option value="newest">Newest First</option>
            <option value="oldest">Oldest First</option>
          </select>
        </div>
      </div>

      {/* Table Card */}
      <div className={styles.tableContainer}>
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
          <div style={{ overflowX: 'auto' }}>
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
                  const hrRequired = isHrRequiredForTravel(r);
                  const isPendingHr = isPendingHrReviewStatus(r.status);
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
                        {!hrRequired && (
                          <div style={{ fontSize: '10px', color: '#64748b', marginTop: '4px' }}>
                            HR Skipped (Domestic + Business)
                          </div>
                        )}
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
                          className={isPendingHr ? styles.primaryButton : styles.button}
                          style={{ fontSize: '12px', padding: '6px 12px' }}
                        >
                          <span>{isPendingHr ? '📄' : '👁'}</span>
                          <span>{isPendingHr ? 'Review & Upload Docs' : 'View Details'}</span>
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
