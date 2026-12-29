import * as React from 'react';
import {
  ALL_EXPENSE_STATUSES,
  EXPENSE_STATUS,
  IExpenseClaimGroup,
  formatINR,
  getExpenseStatusBadgeStyle
} from '../types/expenseTypes';
import { IUnresolvedManagerWarning } from '../services/ReportingManagerExpenseService';

const isLocalDev =
  typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';

export interface IReportingManagerExpenseListViewProps {
  claims: IExpenseClaimGroup[];
  unresolvedWarnings: IUnresolvedManagerWarning[];
  isLoading: boolean;
  error: string | null;
  onRefresh: () => void;
  onSelectClaim: (claim: IExpenseClaimGroup) => void;
}

export const ReportingManagerExpenseListView: React.FC<IReportingManagerExpenseListViewProps> = ({
  claims,
  unresolvedWarnings,
  isLoading,
  error,
  onRefresh,
  onSelectClaim
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');

  // Defense-in-depth: never render On-Behalf claims in list, counts, or search
  const visibleClaims = React.useMemo(
    () => claims.filter(c => c.raisedMode !== 'OnBehalf'),
    [claims]
  );

  const pendingMyApprovalCount = React.useMemo(
    () => visibleClaims.filter(c => c.claimStatus === EXPENSE_STATUS.PENDING_REPORTING_MANAGER).length,
    [visibleClaims]
  );

  const approvedCount = React.useMemo(
    () => visibleClaims.filter(c => c.claimStatus === EXPENSE_STATUS.APPROVED).length,
    [visibleClaims]
  );

  const rejectedCount = React.useMemo(
    () => visibleClaims.filter(c => c.claimStatus === EXPENSE_STATUS.REJECTED).length,
    [visibleClaims]
  );

  const filteredClaims = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return visibleClaims.filter(c => {
      const matchStatus = statusFilter === 'All' || c.claimStatus === statusFilter;
      if (!matchStatus) return false;
      if (!q) return true;
      return (
        c.claimNumber.toLowerCase().includes(q) ||
        (c.travelNumber || '').toLowerCase().includes(q) ||
        (c.employeeName || '').toLowerCase().includes(q) ||
        (c.employeeEmail || '').toLowerCase().includes(q) ||
        c.expenseTypes.some(t => t.toLowerCase().includes(q))
      );
    });
  }, [visibleClaims, searchQuery, statusFilter]);

  return (
    <div>
      <div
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
          <h2 style={{ fontSize: '22px', fontWeight: 700, color: '#0f172a', margin: 0 }}>
            Expense Claims — Reporting Manager
          </h2>
          <p style={{ fontSize: '13px', color: '#64748b', margin: '4px 0 0 0' }}>
            Review team expense claims, inspect individual bills, and approve to Purchase Admin or reject.
          </p>
        </div>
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
            cursor: isLoading ? 'wait' : 'pointer',
            fontWeight: 600,
            fontSize: '13px'
          }}
        >
          {isLoading ? 'Refreshing...' : '↻ Refresh'}
        </button>
      </div>

      {/* Clickable KPI Summary Cards */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))',
          gap: '12px',
          marginBottom: '20px'
        }}
      >
        <button
          type="button"
          onClick={() =>
            setStatusFilter(prev =>
              prev === EXPENSE_STATUS.PENDING_REPORTING_MANAGER
                ? 'All'
                : EXPENSE_STATUS.PENDING_REPORTING_MANAGER
            )
          }
          className={`hd-exp-stat-card${
            statusFilter === EXPENSE_STATUS.PENDING_REPORTING_MANAGER ? ' hd-exp-stat-active' : ''
          }`}
          style={{
            backgroundColor: '#fffbeb',
            border:
              statusFilter === EXPENSE_STATUS.PENDING_REPORTING_MANAGER
                ? '1.5px solid #d97706'
                : '1.5px solid #fcd34d'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: '#92400e' }}>
            Pending my approval
          </div>
          <div style={{ fontSize: '26px', fontWeight: 700, marginTop: '4px', color: '#b45309' }}>
            {pendingMyApprovalCount}
          </div>
        </button>

        <button
          type="button"
          onClick={() => setStatusFilter('All')}
          className={`hd-exp-stat-card${statusFilter === 'All' ? ' hd-exp-stat-active' : ''}`}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: '#64748b' }}>
            Total Team Claims
          </div>
          <div style={{ fontSize: '26px', fontWeight: 700, marginTop: '4px', color: '#0f172a' }}>
            {visibleClaims.length}
          </div>
        </button>

        <button
          type="button"
          onClick={() =>
            setStatusFilter(prev =>
              prev === EXPENSE_STATUS.APPROVED ? 'All' : EXPENSE_STATUS.APPROVED
            )
          }
          className={`hd-exp-stat-card hd-exp-stat-approved${
            statusFilter === EXPENSE_STATUS.APPROVED ? ' hd-exp-stat-active' : ''
          }`}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: '#166534' }}>
            Approved
          </div>
          <div style={{ fontSize: '26px', fontWeight: 700, marginTop: '4px', color: '#15803d' }}>
            {approvedCount}
          </div>
        </button>

        <button
          type="button"
          onClick={() =>
            setStatusFilter(prev =>
              prev === EXPENSE_STATUS.REJECTED ? 'All' : EXPENSE_STATUS.REJECTED
            )
          }
          className={`hd-exp-stat-card${
            statusFilter === EXPENSE_STATUS.REJECTED ? ' hd-exp-stat-active' : ''
          }`}
          style={{
            backgroundColor: '#fef2f2',
            border:
              statusFilter === EXPENSE_STATUS.REJECTED
                ? '1.5px solid #dc2626'
                : '1px solid #fecaca'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: '#991b1b' }}>
            Rejected
          </div>
          <div style={{ fontSize: '26px', fontWeight: 700, marginTop: '4px', color: '#b91c1c' }}>
            {rejectedCount}
          </div>
        </button>
      </div>

      {error && (
        <div
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            color: '#991b1b',
            padding: '12px 14px',
            borderRadius: '8px',
            fontSize: '13px',
            marginBottom: '16px'
          }}
        >
          <strong>Error loading claims:</strong> {error}
        </div>
      )}

      {isLocalDev && unresolvedWarnings.length > 0 && (
        <div
          style={{
            backgroundColor: '#fffbeb',
            border: '1px solid #fde68a',
            color: '#92400e',
            padding: '12px 14px',
            borderRadius: '8px',
            fontSize: '12.5px',
            marginBottom: '16px'
          }}
        >
          <strong>DEV — Manager Resolution Warning ({unresolvedWarnings.length}):</strong> Some claims could not be matched to a reporting manager email and are hidden from all Reporting Managers.
          <ul style={{ margin: '6px 0 0 18px', padding: 0 }}>
            {unresolvedWarnings.slice(0, 5).map(w => (
              <li key={w.claimNumber}>
                <strong>{w.claimNumber}</strong> ({w.employeeEmail || 'unknown email'}): {w.reason}
              </li>
            ))}
          </ul>
        </div>
      )}

      {/* Search & Filter Toolbar */}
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
          placeholder="Search by Claim #, Travel #, Employee, or Expense Type..."
          style={{
            flex: 1,
            minWidth: '240px',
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
          aria-label="Filter by status"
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
          {ALL_EXPENSE_STATUSES.map(status => (
            <option key={status} value={status}>
              {status}
            </option>
          ))}
        </select>
      </div>

      {/* Claims Table */}
      <div
        style={{
          backgroundColor: '#ffffff',
          borderRadius: '10px',
          border: '1px solid #e2e8f0',
          boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
          overflow: 'hidden'
        }}
      >
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
            <thead>
              <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569' }}>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Claim #</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Linked Travel #</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Employee</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Expense Types (Entries)</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Net Claim</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600 }}>Status</th>
                <th style={{ padding: '12px 16px', fontSize: '12px', fontWeight: 600, textAlign: 'right' }}>Action</th>
              </tr>
            </thead>
            <tbody>
              {isLoading && (
                <tr>
                  <td colSpan={7} style={{ padding: '28px', textAlign: 'center', color: '#64748b' }}>
                    Loading expense claims from SharePoint...
                  </td>
                </tr>
              )}
              {!isLoading && filteredClaims.length === 0 && (
                <tr>
                  <td colSpan={7} style={{ padding: '28px', textAlign: 'center', color: '#64748b' }}>
                    No matching expense claims found for your team.
                  </td>
                </tr>
              )}
              {!isLoading &&
                filteredClaims.map(claim => {
                  const badge = getExpenseStatusBadgeStyle(claim.claimStatus);
                  const typesLabel = claim.expenseTypes.length > 0 ? claim.expenseTypes.join(', ') : '-';
                  return (
                    <tr
                      key={claim.claimNumber}
                      onClick={() => onSelectClaim(claim)}
                      style={{
                        borderBottom: '1px solid #f1f5f9',
                        cursor: 'pointer'
                      }}
                    >
                      <td style={{ padding: '14px 16px', fontWeight: 700, color: '#0f172a' }}>
                        {claim.claimNumber}
                      </td>
                      <td style={{ padding: '14px 16px', color: '#334155', fontWeight: 500 }}>
                        {claim.travelNumber || '-'}
                      </td>
                      <td style={{ padding: '14px 16px' }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{claim.employeeName || '-'}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>{claim.employeeEmail || ''}</div>
                      </td>
                      <td style={{ padding: '14px 16px' }}>
                        <div style={{ fontWeight: 600, color: '#1e293b' }}>
                          {claim.entryCount} {claim.entryCount === 1 ? 'entry' : 'entries'}
                        </div>
                        <div style={{ fontSize: '11px', color: '#64748b', maxWidth: '240px' }}>{typesLabel}</div>
                      </td>
                      <td style={{ padding: '14px 16px', fontWeight: 700, color: '#0f172a' }}>
                        {formatINR(claim.netPayable, claim.currency)}
                      </td>
                      <td style={{ padding: '14px 16px' }}>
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
                      </td>
                      <td
                        style={{ padding: '14px 16px', textAlign: 'right' }}
                        onClick={e => e.stopPropagation()}
                      >
                        {(() => {
                          const isMyTurn =
                            claim.claimStatus === EXPENSE_STATUS.PENDING_REPORTING_MANAGER;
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
      </div>
    </div>
  );
};
