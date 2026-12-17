import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { ITravelRequestExt } from '../../../types/travel';
import { TRAVEL_STATUS } from '../../../constants/travelStatuses';
import { TravelRequestForm } from './TravelRequestForm';
import styles from './travel.module.scss';

export interface IReportingManagerQueueProps {
  user: IUserInfo;
  context: WebPartContext;
  requests: ITravelRequestExt[];
  loading: boolean;
  onSelectRequest: (request: ITravelRequestExt) => void;
  onRefresh: () => void;
}

export function getStatusPillClass(status: string): string {
  if (status === TRAVEL_STATUS.PendingReportingManager) return styles.stRm;
  if (status === TRAVEL_STATUS.PendingHRReview) return styles.stHr;
  if (status === TRAVEL_STATUS.PendingFinanceReview) return styles.stFin;
  if (status === TRAVEL_STATUS.PendingPurchaseAdmin || status === TRAVEL_STATUS.AdminApproved) {
    return styles.stPa;
  }
  if (status === TRAVEL_STATUS.Approved) return styles.stOk;
  return styles.stRej;
}

export const ReportingManagerQueue: React.FC<IReportingManagerQueueProps> = ({
  user,
  context,
  requests,
  loading,
  onSelectRequest,
  onRefresh
}) => {
  const [showCreateForm, setShowCreateForm] = React.useState<boolean>(false);
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>(
    TRAVEL_STATUS.PendingReportingManager
  );

  const filtered = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return requests.filter((req) => {
      const matchesStatus = statusFilter === 'All' || req.status === statusFilter;
      const matchesQuery =
        !q ||
        (req.travelNumber || '').toLowerCase().indexOf(q) !== -1 ||
        (req.requestedBy || '').toLowerCase().indexOf(q) !== -1 ||
        (req.destination || '').toLowerCase().indexOf(q) !== -1 ||
        (req.projectCode || '').toLowerCase().indexOf(q) !== -1;
      return matchesStatus && matchesQuery;
    });
  }, [requests, searchQuery, statusFilter]);

  const pendingCount = requests.filter(
    (r) => r.status === TRAVEL_STATUS.PendingReportingManager
  ).length;
  const hrCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingHRReview).length;
  const finCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingFinanceReview).length;
  const paCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingPurchaseAdmin).length;
  const approvedCount = requests.filter((r) => r.status === TRAVEL_STATUS.Approved).length;

  return (
    <div>
      <div className={styles.pageHeader}>
        <div>
          <h2 className={styles.pageTitle}>Travel Requests &mdash; Reporting Manager Queue</h2>
          <p className={styles.pageSub}>
            Review and verify Anticipated Travel Cost and Travel Advance Cost before approving.
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
          <button
            type="button"
            className={styles.btnPrimary}
            onClick={() => setShowCreateForm(true)}
          >
            + New Travel Request
          </button>
          <button type="button" className={styles.btnSecondary} onClick={onRefresh}>
            Refresh
          </button>
        </div>
      </div>

      <div className={styles.statsGrid}>
        <div className={styles.statCard}>
          <div className={styles.statLabel} style={{ color: '#64748b' }}>Total Travel</div>
          <div className={styles.statValue} style={{ color: '#0f172a' }}>{requests.length}</div>
        </div>
        <div className={styles.statCard}>
          <div className={styles.statLabel} style={{ color: '#d97706' }}>
            Pending Rep. Manager
          </div>
          <div className={styles.statValue} style={{ color: '#d97706' }}>
            {pendingCount}
          </div>
        </div>
        <div className={styles.statCard}>
          <div className={styles.statLabel} style={{ color: '#0284c7' }}>
            Pending HR Review
          </div>
          <div className={styles.statValue} style={{ color: '#0284c7' }}>
            {hrCount}
          </div>
        </div>
        <div className={styles.statCard}>
          <div className={styles.statLabel} style={{ color: '#4f46e5' }}>
            Pending Finance
          </div>
          <div className={styles.statValue} style={{ color: '#4f46e5' }}>
            {finCount}
          </div>
        </div>
        <div className={styles.statCard}>
          <div className={styles.statLabel} style={{ color: '#9333ea' }}>
            Pending Purchase Admin
          </div>
          <div className={styles.statValue} style={{ color: '#9333ea' }}>
            {paCount}
          </div>
        </div>
        <div
          className={styles.statCard}
          style={{ backgroundColor: '#f0fdf4', border: '1.5px solid #86efac' }}
        >
          <div className={styles.statLabel} style={{ color: '#166534' }}>
            Approved ✨
          </div>
          <div className={styles.statValue} style={{ color: '#15803d' }}>
            {approvedCount}
          </div>
        </div>
      </div>

      <div className={styles.filterBar}>
        <input
          type="text"
          className={styles.searchInput}
          placeholder="Search by Request #, Employee, Destination, Project..."
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
        />
        <select
          className={styles.filterSelect}
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value)}
        >
          <option value="All">All Statuses</option>
          <option value={TRAVEL_STATUS.PendingReportingManager}>
            {TRAVEL_STATUS.PendingReportingManager}
          </option>
          <option value={TRAVEL_STATUS.PendingHRReview}>{TRAVEL_STATUS.PendingHRReview}</option>
          <option value={TRAVEL_STATUS.PendingFinanceReview}>
            {TRAVEL_STATUS.PendingFinanceReview}
          </option>
          <option value={TRAVEL_STATUS.PendingPurchaseAdmin}>
            {TRAVEL_STATUS.PendingPurchaseAdmin}
          </option>
          <option value={TRAVEL_STATUS.AdminApproved}>{TRAVEL_STATUS.AdminApproved}</option>
          <option value={TRAVEL_STATUS.Approved}>{TRAVEL_STATUS.Approved}</option>
          <option value={TRAVEL_STATUS.Rejected}>{TRAVEL_STATUS.Rejected}</option>
          <option value={TRAVEL_STATUS.Cancelled}>{TRAVEL_STATUS.Cancelled}</option>
        </select>
      </div>

      <div className={styles.card}>
        {loading ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>
            Loading Reporting Manager queue...
          </div>
        ) : filtered.length === 0 ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>
            No Travel Requests match the current filter.
          </div>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>Request #</th>
                  <th>Requested By</th>
                  <th>Trip / Type of Travel / Transport</th>
                  <th>Destination &amp; Dates</th>
                  <th>Anticipated Cost</th>
                  <th>Status</th>
                  <th style={{ textAlign: 'right' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((req) => {
                  const typeOfTravel = req.typeOfTravel || req.travelType || 'Business';
                  const isBus = typeOfTravel.toLowerCase() === 'business';
                  const currency = req.currency || 'INR';
                  const hasCostChanged =
                    req.originalAnticipatedCost !== undefined &&
                    req.originalAnticipatedCost !== req.anticipatedCost;

                  return (
                    <tr key={req.id} onClick={() => onSelectRequest(req)}>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>
                        {req.travelNumber || req.title}
                      </td>
                      <td>
                        <div style={{ fontWeight: 600, color: '#1e293b' }}>{req.requestedBy}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          {req.department} &bull; {req.du || '-'}
                        </div>
                      </td>
                      <td>
                        <div style={{ fontWeight: 500, color: '#334155' }}>
                          {req.tripType} &bull; {req.modeOfTransport}
                        </div>
                        <span
                          className={`${styles.typeTag} ${isBus ? styles.typeBus : styles.typeDep}`}
                        >
                          {typeOfTravel}
                        </span>
                        {req.projectName && (
                          <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                            {req.projectName} ({req.projectCode})
                          </div>
                        )}
                      </td>
                      <td>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{req.destination}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          {req.departureDate} to {req.returnDate}
                        </div>
                      </td>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>
                        {currency} {Number(req.anticipatedCost || 0).toLocaleString('en-IN')}
                        {hasCostChanged && (
                          <div
                            style={{
                              fontSize: '10px',
                              color: '#64748b',
                              textDecoration: 'line-through'
                            }}
                          >
                            {currency}{' '}
                            {Number(req.originalAnticipatedCost).toLocaleString('en-IN')}
                          </div>
                        )}
                      </td>
                      <td>
                        <span className={`${styles.statusPill} ${getStatusPillClass(req.status)}`}>
                          {req.status}
                        </span>
                      </td>
                      <td
                        style={{ textAlign: 'right' }}
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          className={styles.btnView}
                          onClick={() => onSelectRequest(req)}
                        >
                          View Details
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

      {showCreateForm && (
        <TravelRequestForm
          mode="self"
          user={user}
          context={context}
          onCancel={() => setShowCreateForm(false)}
          onCreated={() => {
            setShowCreateForm(false);
            onRefresh();
          }}
        />
      )}
    </div>
  );
};
