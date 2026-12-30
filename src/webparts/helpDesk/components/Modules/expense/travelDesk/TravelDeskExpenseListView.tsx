import * as React from 'react';
import {
  ALL_EXPENSE_STATUSES,
  EXPENSE_STATUS,
  IExpenseClaimGroup,
  formatDateShort,
  formatINR,
  getExpenseStatusBadgeStyle,
  isPendingTravelDesk
} from '../types/expenseTypes';
import { ExpenseResponsiveStyles } from '../components/ExpenseResponsiveStyles';

export interface ITravelDeskExpenseListViewProps {
  claims: IExpenseClaimGroup[];
  isLoading: boolean;
  error: string | null;
  onRefresh: () => void;
  onSelectClaim: (claim: IExpenseClaimGroup) => void;
  onOpenOnBehalfCreate: () => void;
}

const PAGE_SIZE = 20;

export const TravelDeskExpenseListView: React.FC<ITravelDeskExpenseListViewProps> = ({
  claims,
  isLoading,
  error,
  onRefresh,
  onSelectClaim,
  onOpenOnBehalfCreate
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [page, setPage] = React.useState<number>(1);

  const counts = React.useMemo(() => {
    const map = {
      total: claims.length,
      pendingTravel: 0,
      pendingFinance: 0,
      pendingRM: 0,
      pendingPA: 0,
      approved: 0,
      rejected: 0
    };
    claims.forEach(c => {
      switch (c.claimStatus) {
        case EXPENSE_STATUS.PENDING_TRAVEL_DESK:
          map.pendingTravel++;
          break;
        case EXPENSE_STATUS.PENDING_FINANCE:
          map.pendingFinance++;
          break;
        case EXPENSE_STATUS.PENDING_REPORTING_MANAGER:
          map.pendingRM++;
          break;
        case EXPENSE_STATUS.PENDING_PURCHASE_ADMIN:
          map.pendingPA++;
          break;
        case EXPENSE_STATUS.APPROVED:
          map.approved++;
          break;
        case EXPENSE_STATUS.REJECTED:
          map.rejected++;
          break;
        default:
          break;
      }
    });
    return map;
  }, [claims]);

  const filteredClaims = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return claims.filter(c => {
      const matchStatus = statusFilter === 'All' || c.claimStatus === statusFilter;
      if (!matchStatus) return false;
      if (!q) return true;
      return (
        c.claimNumber.toLowerCase().indexOf(q) !== -1 ||
        c.travelNumber.toLowerCase().indexOf(q) !== -1 ||
        c.employeeName.toLowerCase().indexOf(q) !== -1 ||
        c.employeeEmail.toLowerCase().indexOf(q) !== -1 ||
        c.onBehalfEmployee.toLowerCase().indexOf(q) !== -1
      );
    });
  }, [claims, searchQuery, statusFilter]);

  React.useEffect(() => {
    setPage(1);
  }, [searchQuery, statusFilter, claims.length]);

  const totalPages = Math.max(1, Math.ceil(filteredClaims.length / PAGE_SIZE));
  const pagedClaims = filteredClaims.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  return (
    <div>
      <ExpenseResponsiveStyles />
      {/* Header */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          marginBottom: '20px',
          flexWrap: 'wrap',
          gap: '12px'
        }}
      >
        <div>
          <h2 style={{ fontSize: '22px', fontWeight: 700, color: '#0f172a', margin: 0 }}>
            Expense Claims
          </h2>
          <p style={{ fontSize: '13px', color: '#64748b', margin: '2px 0 0 0' }}>
            Travel Desk queue: Review bills by Expense Type &amp; approve to Finance
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
          <button
            type="button"
            onClick={onRefresh}
            disabled={isLoading}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1.5px solid #cbd5e1',
              padding: '8px 14px',
              borderRadius: '6px',
              cursor: isLoading ? 'not-allowed' : 'pointer',
              fontWeight: 600,
              fontSize: '13px'
            }}
          >
            ↻ {isLoading ? 'Refreshing...' : 'Refresh'}
          </button>
          <button
            type="button"
            onClick={onOpenOnBehalfCreate}
            style={{
              backgroundColor: '#0284c7',
              color: '#ffffff',
              border: 'none',
              padding: '9px 16px',
              borderRadius: '6px',
              cursor: 'pointer',
              fontWeight: 600,
              fontSize: '13px'
            }}
          >
            + On-Behalf Expense Claim
          </button>
        </div>
      </div>

      {/* KPI Status Cards (clickable to filter) */}
      <div className="hd-exp-stats-grid" role="group" aria-label="Filter claims by status">
        <StatCard
          label="Total Claims"
          value={counts.total}
          color="#0f172a"
          active={statusFilter === 'All'}
          onClick={() => setStatusFilter('All')}
        />
        <StatCard
          label="Pending Travel Desk"
          value={counts.pendingTravel}
          color="#0284c7"
          active={statusFilter === EXPENSE_STATUS.PENDING_TRAVEL_DESK}
          onClick={() => setStatusFilter(EXPENSE_STATUS.PENDING_TRAVEL_DESK)}
        />
        <StatCard
          label="Pending Finance Manager"
          value={counts.pendingFinance}
          color="#4f46e5"
          active={statusFilter === EXPENSE_STATUS.PENDING_FINANCE}
          onClick={() => setStatusFilter(EXPENSE_STATUS.PENDING_FINANCE)}
        />
        <StatCard
          label="Pending Rep. Manager"
          value={counts.pendingRM}
          color="#d97706"
          active={statusFilter === EXPENSE_STATUS.PENDING_REPORTING_MANAGER}
          onClick={() => setStatusFilter(EXPENSE_STATUS.PENDING_REPORTING_MANAGER)}
        />
        <StatCard
          label="Pending Purchase Admin"
          value={counts.pendingPA}
          color="#9333ea"
          active={statusFilter === EXPENSE_STATUS.PENDING_PURCHASE_ADMIN}
          onClick={() => setStatusFilter(EXPENSE_STATUS.PENDING_PURCHASE_ADMIN)}
        />
        <StatCard
          label="Approved"
          value={counts.approved}
          color="#15803d"
          highlight
          active={statusFilter === EXPENSE_STATUS.APPROVED}
          onClick={() => setStatusFilter(EXPENSE_STATUS.APPROVED)}
        />
      </div>

      {/* Filter Bar */}
      <div
        style={{
          backgroundColor: '#ffffff',
          padding: '14px 16px',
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
          placeholder="Search by Claim #, Travel #, Employee..."
          style={{
            flex: '1 1 260px',
            padding: '8px 12px',
            borderRadius: '6px',
            border: '1px solid #cbd5e1',
            fontSize: '13px',
            outline: 'none'
          }}
        />
        <select
          value={statusFilter}
          onChange={e => setStatusFilter(e.target.value)}
          style={{
            padding: '8px 12px',
            borderRadius: '6px',
            border: '1px solid #cbd5e1',
            fontSize: '13px',
            backgroundColor: '#ffffff',
            color: '#334155',
            fontWeight: 500
          }}
        >
          <option value="All">All Statuses</option>
          {ALL_EXPENSE_STATUSES.map(st => (
            <option key={st} value={st}>
              {st}
            </option>
          ))}
        </select>
      </div>

      {/* Error State */}
      {error && (
        <div
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            color: '#991b1b',
            borderRadius: '8px',
            padding: '14px 18px',
            marginBottom: '16px',
            fontSize: '13px',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: '12px',
            flexWrap: 'wrap'
          }}
        >
          <span>
            <strong>Error loading claims:</strong> {error}
          </span>
          <button
            type="button"
            onClick={onRefresh}
            style={{
              padding: '6px 12px',
              borderRadius: '6px',
              border: '1px solid #dc2626',
              backgroundColor: '#ffffff',
              color: '#dc2626',
              fontWeight: 600,
              cursor: 'pointer',
              fontSize: '12px'
            }}
          >
            Retry
          </button>
        </div>
      )}

      {/* Table Card */}
      <div
        style={{
          backgroundColor: '#ffffff',
          borderRadius: '10px',
          border: '1px solid #e2e8f0',
          boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
          overflow: 'hidden'
        }}
      >
        {isLoading ? (
          <div style={{ padding: '44px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
            Loading expense claims from SharePoint...
          </div>
        ) : filteredClaims.length === 0 ? (
          <div style={{ padding: '44px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
            {claims.length === 0
              ? 'No expense claims found in SharePoint.'
              : 'No expense claims match your current search or status filter.'}
          </div>
        ) : (
          <>
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569' }}>
                    <th style={thStyle}>Claim #</th>
                    <th style={thStyle}>Linked Travel #</th>
                    <th style={thStyle}>Employee</th>
                    <th style={thStyle}>Expense Types (Entries)</th>
                    <th style={thStyle}>Net Claim</th>
                    <th style={thStyle}>Status</th>
                    <th style={{ ...thStyle, textAlign: 'right' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedClaims.map(claim => {
                    const badge = getExpenseStatusBadgeStyle(claim.claimStatus);
                    return (
                      <tr
                        key={claim.claimNumber}
                        onClick={() => onSelectClaim(claim)}
                        style={{ borderBottom: '1px solid #f1f5f9', cursor: 'pointer' }}
                      >
                        <td style={tdStyle}>
                          <strong style={{ color: '#0f172a' }}>{claim.claimNumber}</strong>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>{formatDateShort(claim.created)}</div>
                          {claim.raisedMode === 'OnBehalf' && (
                            <span
                              style={{
                                display: 'inline-block',
                                marginTop: '3px',
                                fontSize: '10px',
                                fontWeight: 700,
                                padding: '1px 6px',
                                borderRadius: '4px',
                                backgroundColor: '#e0f2fe',
                                color: '#0369a1'
                              }}
                            >
                              On-Behalf
                            </span>
                          )}
                        </td>
                        <td style={tdStyle}>
                          <strong>{claim.travelNumber || '-'}</strong>
                        </td>
                        <td style={tdStyle}>
                          <div style={{ fontWeight: 600, color: '#1e293b' }}>{claim.employeeName}</div>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>{claim.employeeEmail}</div>
                        </td>
                        <td style={tdStyle}>
                          <div style={{ fontWeight: 600, color: '#334155' }}>
                            {claim.entryCount} {claim.entryCount === 1 ? 'entry' : 'entries'}
                          </div>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>
                            {claim.expenseTypes.join(', ')}
                          </div>
                        </td>
                        <td style={tdStyle}>
                          <strong>{formatINR(claim.netPayable, claim.currency)}</strong>
                          {claim.advanceAmount > 0 && (
                            <div style={{ fontSize: '11px', color: '#64748b' }}>
                              Adv: −{formatINR(claim.advanceAmount, claim.currency)}
                            </div>
                          )}
                        </td>
                        <td style={tdStyle}>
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
                            {claim.claimStatus || 'Unknown'}
                          </span>
                          {claim.hasMixedStatuses && (
                            <div style={{ fontSize: '10px', color: '#b45309', fontWeight: 700, marginTop: '3px' }}>
                              Mixed row statuses
                            </div>
                          )}
                        </td>
                        <td
                          style={{ ...tdStyle, textAlign: 'right' }}
                          onClick={e => e.stopPropagation()}
                        >
                          {(() => {
                            const isMyTurn =
                              isPendingTravelDesk(claim.claimStatus) && !claim.hasMixedStatuses;
                            return (
                              <button
                                type="button"
                                onClick={() => onSelectClaim(claim)}
                                style={{
                                  backgroundColor: isMyTurn ? '#0f172a' : '#f1f5f9',
                                  color: isMyTurn ? '#ffffff' : '#334155',
                                  border: isMyTurn ? '1px solid #0f172a' : '1px solid #cbd5e1',
                                  padding: '6px 12px',
                                  borderRadius: '6px',
                                  fontWeight: 600,
                                  fontSize: '12px',
                                  cursor: 'pointer',
                                  whiteSpace: 'nowrap'
                                }}
                              >
                                {isMyTurn ? 'Review & Approve' : 'View Details'}
                              </button>
                            );
                          })()}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Paging Footer */}
            {filteredClaims.length > PAGE_SIZE && (
              <div
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  padding: '12px 16px',
                  borderTop: '1px solid #e2e8f0',
                  backgroundColor: '#f8fafc',
                  fontSize: '12px',
                  color: '#475569'
                }}
              >
                <span>
                  Showing {(page - 1) * PAGE_SIZE + 1}–{Math.min(page * PAGE_SIZE, filteredClaims.length)} of{' '}
                  {filteredClaims.length} claims
                </span>
                <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                  <button
                    type="button"
                    disabled={page <= 1}
                    onClick={() => setPage(p => Math.max(1, p - 1))}
                    style={pageBtnStyle(page <= 1)}
                  >
                    ‹ Previous
                  </button>
                  <span>
                    Page {page} of {totalPages}
                  </span>
                  <button
                    type="button"
                    disabled={page >= totalPages}
                    onClick={() => setPage(p => Math.min(totalPages, p + 1))}
                    style={pageBtnStyle(page >= totalPages)}
                  >
                    Next ›
                  </button>
                </div>
              </div>
            )}
          </>
        )}
      </div>
    </div>
  );
};

const StatCard: React.FC<{
  label: string;
  value: number;
  color: string;
  highlight?: boolean;
  active?: boolean;
  onClick: () => void;
}> = ({ label, value, color, highlight, active, onClick }) => (
  <button
    type="button"
    onClick={onClick}
    aria-pressed={Boolean(active)}
    title={`Show ${label}`}
    className={`hd-exp-stat-card${highlight ? ' hd-exp-stat-approved' : ''}${active ? ' hd-exp-stat-active' : ''}`}
  >
    <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: highlight ? '#166534' : '#64748b', lineHeight: 1.3 }}>
      {label}
    </div>
    <div style={{ fontSize: '24px', fontWeight: 700, marginTop: '8px', color }}>{value}</div>
  </button>
);

const thStyle: React.CSSProperties = {
  padding: '12px 16px',
  fontSize: '12px',
  fontWeight: 600
};

const tdStyle: React.CSSProperties = {
  padding: '14px 16px',
  verticalAlign: 'middle'
};

function pageBtnStyle(disabled: boolean): React.CSSProperties {
  return {
    padding: '5px 10px',
    borderRadius: '5px',
    border: '1px solid #cbd5e1',
    backgroundColor: disabled ? '#f1f5f9' : '#ffffff',
    color: disabled ? '#94a3b8' : '#0f172a',
    cursor: disabled ? 'not-allowed' : 'pointer',
    fontWeight: 600,
    fontSize: '12px'
  };
}
