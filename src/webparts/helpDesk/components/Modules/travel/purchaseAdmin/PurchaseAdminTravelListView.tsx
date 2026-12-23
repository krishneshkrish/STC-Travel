import * as React from 'react';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  TravelWorkflowStatus,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle
} from '../types/travelTypes';
import styles from '../../../wireframe.module.scss';

export interface IPurchaseAdminTravelListViewProps {
  requests: ITravelRequest[];
  isLoading: boolean;
  isRefreshing: boolean;
  onRefresh: () => void;
  onSelectTravel: (travel: ITravelRequest) => void;
}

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

export const PurchaseAdminTravelListView: React.FC<IPurchaseAdminTravelListViewProps> = ({
  requests,
  isLoading,
  isRefreshing,
  onRefresh,
  onSelectTravel
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [scopeFilter, setScopeFilter] = React.useState<'all' | 'actionable'>('all');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  const counts = React.useMemo(() => {
    const normalize = (s?: string): string => (s || '').trim().toLowerCase();

    return {
      total: requests.length,
      pendingAdmin: requests.filter(
        r => normalize(r.status) === 'pending purchase admin'
      ).length,
      adminApproved: requests.filter(
        r => normalize(r.status) === 'admin approved'
      ).length,
      finance: requests.filter(
        r => normalize(r.status) === 'pending finance review'
      ).length,
      approved: requests.filter(r => {
        const s = normalize(r.status);
        return (
          s === 'approved' ||
          s === 'md approved' ||
          s.indexOf('booked') !== -1 ||
          s.indexOf('completed') !== -1
        );
      }).length,
      rejected: requests.filter(
        r => normalize(r.status).indexOf('reject') !== -1
      ).length
    };
  }, [requests]);

  const filteredRequests = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const sf = statusFilter.trim().toLowerCase();

    return requests
      .filter(r => {
        const rs = (r.status || '').trim().toLowerCase();

        if (scopeFilter === 'actionable' && rs !== 'pending purchase admin') {
          return false;
        }

        if (statusFilter !== 'All') {
          if (sf === 'pending reporting manager') {
            if (rs !== 'pending reporting manager' && rs !== 'request submitted') return false;
          } else if (sf === 'approved') {
            if (
              rs !== 'approved' &&
              rs !== 'md approved' &&
              rs.indexOf('booked') === -1 &&
              rs.indexOf('completed') === -1
            ) {
              return false;
            }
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
  }, [requests, searchQuery, statusFilter, scopeFilter, sortOrder]);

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
      onKeyDown={e => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          onClick();
        }
      }}
      style={{
        padding: '18px',
        cursor: 'pointer',
        border: isActive ? `1.5px solid ${accent}` : undefined
      }}
    >
      <h3>{label}</h3>
      <div className={styles.value} style={valueColor ? { color: valueColor } : undefined}>
        {value}
      </div>
      <p>{hint}</p>
    </div>
  );

  return (
    <div>
      {/* Header */}
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
            ✈️ Travel Requests — Purchase Admin Review
          </div>
          <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
            Review Finance Manager-approved travel requests and approve (Admin Approved) for Travel Desk MD Approval, or reject with a reason
          </div>
        </div>
      </div>

      {/* KPI Stat Cards */}
      <div className={styles.grid} style={{ marginBottom: '22px' }}>
        {renderStatCard(
          'Total Travel',
          counts.total,
          'All travel requests',
          '#0f172a',
          statusFilter === 'All' && scopeFilter === 'all',
          () => {
            setStatusFilter('All');
            setScopeFilter('all');
          }
        )}
        {renderStatCard(
          'Pending Purchase Admin',
          counts.pendingAdmin,
          'Awaiting your action',
          '#9333ea',
          scopeFilter === 'actionable',
          () => {
            setScopeFilter('actionable');
            setStatusFilter('All');
          },
          '#9333ea',
          'Click to filter requests awaiting Purchase Admin approval'
        )}
        {renderStatCard(
          'Admin Approved',
          counts.adminApproved,
          'Ready for Travel Desk MD Approval',
          '#d97706',
          statusFilter === TravelWorkflowStatus.AdminApproved,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.AdminApproved);
          },
          '#d97706'
        )}
        {renderStatCard(
          'Pending Finance Review',
          counts.finance,
          'With Finance Manager',
          '#4f46e5',
          statusFilter === TravelWorkflowStatus.PendingFinanceReview,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingFinanceReview);
          },
          '#4f46e5'
        )}
        {renderStatCard(
          'Approved',
          counts.approved,
          'MD Approved / Final',
          '#16a34a',
          statusFilter === TravelWorkflowStatus.Approved,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.Approved);
          },
          '#15803d'
        )}
        {renderStatCard(
          'Rejected',
          counts.rejected,
          'Closed without trip',
          '#e11d48',
          statusFilter === TravelWorkflowStatus.Rejected,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.Rejected);
          },
          '#b91c1c'
        )}
      </div>

      {/* Search & Filter Toolbar */}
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
          value={scopeFilter}
          onChange={e => setScopeFilter(e.target.value as 'all' | 'actionable')}
          style={controlStyle}
        >
          <option value="all">All Requests</option>
          <option value="actionable">Pending My Admin Action ({counts.pendingAdmin})</option>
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
          <div style={{ fontSize: '14px', fontWeight: 600, color: '#475569' }}>
            Loading travel requests from SharePoint...
          </div>
        </div>
      ) : filteredRequests.length === 0 ? (
        <div style={stateBoxStyle}>
          <div style={{ fontSize: '40px', marginBottom: '12px' }}>✈️</div>
          <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', color: '#0f172a' }}>
            No travel requests found
          </h3>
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
                <th>Trip / Type / Transport</th>
                <th>Destination &amp; Dates</th>
                <th>Anticipated Cost</th>
                <th>Status</th>
                <th style={{ textAlign: 'right' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {filteredRequests.map(r => {
                const badge = getTravelStatusBadgeStyle(r.status);
                const travelType = getEffectiveTypeOfTravel(r);
                const isBusiness = travelType.toLowerCase() === 'business';
                const cost = Number(r.anticipatedCost || r.estimatedCost || 0);
                const origCost = r.originalAnticipatedCost;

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
                        {r.department || 'N/A'} • {r.du || r.businessUnit || 'N/A'}
                      </div>
                    </td>
                    <td>
                      <div style={{ fontWeight: 500, color: '#334155', fontSize: '12.5px' }}>
                        {r.tripType || 'Domestic'} • {r.modeOfTransport || 'N/A'}
                      </div>
                      <span
                        style={{
                          display: 'inline-block',
                          padding: '2px 7px',
                          borderRadius: '6px',
                          fontSize: '10.5px',
                          fontWeight: 700,
                          marginTop: '3px',
                          backgroundColor: isBusiness ? '#eef2ff' : '#fff7ed',
                          color: isBusiness ? '#3730a3' : '#9a3412',
                          border: `1px solid ${isBusiness ? '#c7d2fe' : '#fed7aa'}`
                        }}
                      >
                        {travelType}
                      </span>
                      <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                        {r.projectName || r.project || 'Internal'} ({r.projectCode || 'N/A'})
                      </div>
                    </td>
                    <td>
                      <div style={{ fontWeight: 600, color: '#0f172a', fontSize: '12.5px' }}>
                        {r.origin ? `${r.origin} → ${r.destination}` : r.destination || 'N/A'}
                      </div>
                      <div style={{ fontSize: '11px', color: '#64748b' }}>
                        {r.departureDate || '-'} to {r.returnDate || '-'}
                      </div>
                    </td>
                    <td style={{ fontWeight: 600, color: '#0f172a', whiteSpace: 'nowrap' }}>
                      INR {cost.toLocaleString('en-IN')}
                      {origCost !== undefined && origCost !== cost && (
                        <div style={{ fontSize: '10px', color: '#64748b', textDecoration: 'line-through' }}>
                          INR {Number(origCost).toLocaleString('en-IN')}
                        </div>
                      )}
                    </td>
                    <td>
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
                    </td>
                    <td style={{ textAlign: 'right' }} onClick={e => e.stopPropagation()}>
                      <button
                        type="button"
                        onClick={() => onSelectTravel(r)}
                        style={
                          (r.status || '').trim().toLowerCase() === 'pending purchase admin'
                            ? {
                                padding: '5px 10px',
                                borderRadius: '6px',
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
                                borderRadius: '6px',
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
                        {(r.status || '').trim().toLowerCase() === 'pending purchase admin' ? 'Review & Approve' : 'View Details'}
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
