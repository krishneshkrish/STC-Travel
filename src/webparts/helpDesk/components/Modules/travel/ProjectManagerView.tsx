import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { UserRole } from '../../../services/RoleHelper';
import { TRAVEL_STATUS } from '../../../constants/travelStatuses';
import { ITravelRequestExt } from '../../../types/travel';
import { getStatusPillClass } from './ReportingManagerQueue';
import { TravelCreateModal } from './TravelCreateModal';
import { TravelRequestForm } from './TravelRequestForm';
import styles from './travel.module.scss';

export interface IProjectManagerViewProps {
  user: IUserInfo;
  context: WebPartContext;
  requests: ITravelRequestExt[];
  loading: boolean;
  onSelectRequest: (request: ITravelRequestExt) => void;
  onCreated: () => void;
}

export const ProjectManagerView: React.FC<IProjectManagerViewProps> = ({
  user,
  context,
  requests,
  loading,
  onSelectRequest,
  onCreated
}) => {
  const [createMode, setCreateMode] = React.useState<'self' | 'group' | null>(null);
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');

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

  const rmCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingReportingManager).length;
  const hrCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingHRReview).length;
  const finCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingFinanceReview).length;
  const paCount = requests.filter((r) => r.status === TRAVEL_STATUS.PendingPurchaseAdmin).length;
  const approvedCount = requests.filter((r) => r.status === TRAVEL_STATUS.Approved).length;

  return (
    <div>
      <div className={styles.pageHeader}>
        <div>
          <h2 className={styles.pageTitle}>Travel Requests &mdash; Project Manager</h2>
          <p className={styles.pageSub}>
            Read-only project-level visibility, self Travel Requests, and Group Travel Request creation.
          </p>
        </div>
        {user.role === UserRole.ProjectManager && (
          <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
            <button
              type="button"
              className={styles.btnPrimary}
              style={{ backgroundColor: '#4f46e5' }}
              onClick={() => setCreateMode('group')}
            >
              + Group Travel Request
            </button>
            <button
              type="button"
              className={styles.btnPrimary}
              onClick={() => setCreateMode('self')}
            >
              + New Travel Request
            </button>
          </div>
        )}
      </div>

      <div className={styles.statsGrid}>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter('All')}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter('All'); }}
          style={{
            cursor: 'pointer',
            outline: statusFilter === 'All' ? '2px solid #0f172a' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#64748b' }}>Total Travel</div>
          <div className={styles.statValue} style={{ color: '#0f172a' }}>{requests.length}</div>
        </div>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter(statusFilter === TRAVEL_STATUS.PendingReportingManager ? 'All' : TRAVEL_STATUS.PendingReportingManager)}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter(statusFilter === TRAVEL_STATUS.PendingReportingManager ? 'All' : TRAVEL_STATUS.PendingReportingManager); }}
          style={{
            cursor: 'pointer',
            outline: statusFilter === TRAVEL_STATUS.PendingReportingManager ? '2px solid #d97706' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#d97706' }}>Pending Rep. Manager</div>
          <div className={styles.statValue} style={{ color: '#d97706' }}>{rmCount}</div>
        </div>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter(statusFilter === TRAVEL_STATUS.PendingHRReview ? 'All' : TRAVEL_STATUS.PendingHRReview)}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter(statusFilter === TRAVEL_STATUS.PendingHRReview ? 'All' : TRAVEL_STATUS.PendingHRReview); }}
          style={{
            cursor: 'pointer',
            outline: statusFilter === TRAVEL_STATUS.PendingHRReview ? '2px solid #0284c7' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#0284c7' }}>Pending HR Review</div>
          <div className={styles.statValue} style={{ color: '#0284c7' }}>{hrCount}</div>
        </div>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter(statusFilter === TRAVEL_STATUS.PendingFinanceReview ? 'All' : TRAVEL_STATUS.PendingFinanceReview)}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter(statusFilter === TRAVEL_STATUS.PendingFinanceReview ? 'All' : TRAVEL_STATUS.PendingFinanceReview); }}
          style={{
            cursor: 'pointer',
            outline: statusFilter === TRAVEL_STATUS.PendingFinanceReview ? '2px solid #4f46e5' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#4f46e5' }}>Pending Finance Manager</div>
          <div className={styles.statValue} style={{ color: '#4f46e5' }}>{finCount}</div>
        </div>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter(statusFilter === TRAVEL_STATUS.PendingPurchaseAdmin ? 'All' : TRAVEL_STATUS.PendingPurchaseAdmin)}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter(statusFilter === TRAVEL_STATUS.PendingPurchaseAdmin ? 'All' : TRAVEL_STATUS.PendingPurchaseAdmin); }}
          style={{
            cursor: 'pointer',
            outline: statusFilter === TRAVEL_STATUS.PendingPurchaseAdmin ? '2px solid #9333ea' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#9333ea' }}>Pending Purchase Admin</div>
          <div className={styles.statValue} style={{ color: '#9333ea' }}>{paCount}</div>
        </div>
        <div
          className={styles.statCard}
          role="button"
          tabIndex={0}
          onClick={() => setStatusFilter(statusFilter === TRAVEL_STATUS.Approved ? 'All' : TRAVEL_STATUS.Approved)}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') setStatusFilter(statusFilter === TRAVEL_STATUS.Approved ? 'All' : TRAVEL_STATUS.Approved); }}
          style={{
            backgroundColor: '#f0fdf4',
            border: '1.5px solid #86efac',
            cursor: 'pointer',
            outline: statusFilter === TRAVEL_STATUS.Approved ? '2px solid #15803d' : 'none',
            outlineOffset: '-2px'
          }}
        >
          <div className={styles.statLabel} style={{ color: '#166534' }}>Approved ✨</div>
          <div className={styles.statValue} style={{ color: '#15803d' }}>{approvedCount}</div>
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
            Loading project travel requests...
          </div>
        ) : filtered.length === 0 ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>
            No Travel Requests found for your projects.
          </div>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>Request #</th>
                  <th>Requested By / Group</th>
                  <th>Trip / Type of Travel</th>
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
                  return (
                    <tr key={req.id} onClick={() => onSelectRequest(req)}>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>
                        {req.travelNumber || req.title}
                      </td>
                      <td>
                        <div style={{ fontWeight: 600, color: '#1e293b' }}>{req.requestedBy}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          Mode: {req.raisedMode || 'Self'}
                        </div>
                      </td>
                      <td>
                        <div>
                          {req.tripType} &bull; {req.modeOfTransport}
                        </div>
                        <span
                          className={`${styles.typeTag} ${isBus ? styles.typeBus : styles.typeDep}`}
                        >
                          {typeOfTravel}
                        </span>
                      </td>
                      <td>
                        <div style={{ fontWeight: 600 }}>{req.destination}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          {req.departureDate} to {req.returnDate}
                        </div>
                      </td>
                      <td style={{ fontWeight: 600 }}>
                        {req.currency || 'INR'}{' '}
                        {Number(req.anticipatedCost || 0).toLocaleString('en-IN')}
                      </td>
                      <td>
                        <span className={`${styles.statusPill} ${getStatusPillClass(req.status)}`}>
                          {req.status}
                        </span>
                      </td>
                      <td style={{ textAlign: 'right' }} onClick={(e) => e.stopPropagation()}>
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

      {createMode === 'self' && (
        <TravelRequestForm
          mode="self"
          user={user}
          context={context}
          onCancel={() => setCreateMode(null)}
          onCreated={() => {
            setCreateMode(null);
            onCreated();
          }}
        />
      )}

      {createMode === 'group' && (
        <TravelCreateModal
          mode="group"
          user={user}
          context={context}
          onClose={() => setCreateMode(null)}
          onCreated={() => {
            setCreateMode(null);
            onCreated();
          }}
        />
      )}
    </div>
  );
};
