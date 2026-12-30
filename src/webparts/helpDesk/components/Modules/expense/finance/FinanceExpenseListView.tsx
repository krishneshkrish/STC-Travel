import * as React from 'react';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { UserRole } from '../../../../services/RoleHelper';
import {
  ExpenseWorkflowStatus,
  getExpenseStatusBadgeStyle,
  isFinalApprovedExpenseStatus,
  isPendingFinanceExpenseStatus,
  isPendingPurchaseAdminExpenseStatus,
  isPendingReportingManagerExpenseStatus,
  isPendingTravelDeskExpenseStatus,
  isSettledExpenseStatus
} from '../types/expenseTypes';

export interface IFinanceExpenseListViewProps {
  userRole: UserRole;
  claims: IExpensePayload[];
  isLoading: boolean;
  isRefreshing: boolean;
  onRefresh: () => void;
  onSelectClaim: (claim: IExpensePayload) => void;
}

export const FinanceExpenseListView: React.FC<IFinanceExpenseListViewProps> = ({
  userRole,
  claims,
  isLoading,
  isRefreshing,
  onRefresh,
  onSelectClaim
}) => {
  const isSettlementOnly = userRole === UserRole.FinanceTeam;
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [scopeFilter, setScopeFilter] = React.useState<'all' | 'actionable'>('all');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  const counts = React.useMemo(() => ({
    total: claims.length,
    travel: claims.filter(c => isPendingTravelDeskExpenseStatus(c.status)).length,
    finance: claims.filter(c => isPendingFinanceExpenseStatus(c.status)).length,
    rm: claims.filter(c => isPendingReportingManagerExpenseStatus(c.status)).length,
    pa: claims.filter(c => isPendingPurchaseAdminExpenseStatus(c.status)).length,
    approved: claims.filter(c => isFinalApprovedExpenseStatus(c.status)).length,
    settled: claims.filter(c => isSettledExpenseStatus(c.status)).length
  }), [claims]);

  const filteredClaims = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return claims
      .filter(c => {
        if (scopeFilter === 'actionable') {
          if (isSettlementOnly && !isFinalApprovedExpenseStatus(c.status)) return false;
          if (!isSettlementOnly && !isPendingFinanceExpenseStatus(c.status)) return false;
        }

        if (statusFilter !== 'All') {
          if (statusFilter === ExpenseWorkflowStatus.PendingTravelDesk && !isPendingTravelDeskExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.PendingFinance && !isPendingFinanceExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.PendingReportingManager && !isPendingReportingManagerExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.PendingPurchaseAdmin && !isPendingPurchaseAdminExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.Approved && !isFinalApprovedExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.Settled && !isSettledExpenseStatus(c.status)) return false;
          else if (statusFilter === ExpenseWorkflowStatus.Rejected && (c.status || '').toLowerCase().indexOf('reject') === -1) return false;
        }

        if (q) {
          const matchRef = (c.claimReference || '').toLowerCase().indexOf(q) !== -1;
          const matchTravel = (c.linkedTravel?.travelReference || c.travelNumber || '').toLowerCase().indexOf(q) !== -1;
          const matchEmp = (c.claimant?.name || c.requestedBy || '').toLowerCase().indexOf(q) !== -1;
          if (!matchRef && !matchTravel && !matchEmp) return false;
        }

        return true;
      })
      .sort((a, b) => {
        const aId = Number(a.id) || 0;
        const bId = Number(b.id) || 0;
        return sortOrder === 'newest' ? bId - aId : aId - bId;
      });
  }, [claims, searchQuery, statusFilter, scopeFilter, sortOrder]);

  return (
    <div style={{ padding: '4px', width: '100%', boxSizing: 'border-box', fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 700, color: '#0f172a' }}>
            {isSettlementOnly
              ? '💳 Expense Claims — Finance Team Settlement'
              : '💳 Expense Claims — Finance Manager Review'}
          </h2>
          <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
            {isSettlementOnly
              ? 'View approved expense claims, inspect supporting bills, and record settlement details.'
              : 'Verify separate bills & net payable amounts, then forward to Reporting Manager or reject.'}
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
            fontSize: '13px'
          }}
        >
          🔄 {isRefreshing ? 'Refreshing...' : 'Refresh'}
        </button>
      </div>

      {/* KPI Cards */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: '12px', marginBottom: '20px' }}>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter('All'); }}
          style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === 'All' && scopeFilter === 'all' ? '#0f172a' : '#e2e8f0'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Total Claims</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>{counts.total}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.PendingTravelDesk); }}
          style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.PendingTravelDesk ? '#0284c7' : '#e2e8f0'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#0284c7', textTransform: 'uppercase' }}>Pending Travel Desk</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#0284c7', marginTop: '4px' }}>{counts.travel}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.PendingFinance); }}
          style={{ backgroundColor: '#f5f3ff', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.PendingFinance ? '#4f46e5' : '#ddd6fe'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#4f46e5', textTransform: 'uppercase' }}>Pending Finance Manager ⏳</div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#4f46e5', marginTop: '4px' }}>{counts.finance}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.PendingReportingManager); }}
          style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.PendingReportingManager ? '#d97706' : '#e2e8f0'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#d97706', textTransform: 'uppercase' }}>Pending Rep. Manager</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#d97706', marginTop: '4px' }}>{counts.rm}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.PendingPurchaseAdmin); }}
          style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.PendingPurchaseAdmin ? '#9333ea' : '#e2e8f0'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#9333ea', textTransform: 'uppercase' }}>Pending Purchase Admin</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#9333ea', marginTop: '4px' }}>{counts.pa}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.Approved); }}
          style={{ backgroundColor: '#f0fdf4', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.Approved ? '#16a34a' : '#86efac'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#166534', textTransform: 'uppercase' }}>Approved</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#15803d', marginTop: '4px' }}>{counts.approved}</div>
        </div>
        <div
          onClick={() => { setScopeFilter('all'); setStatusFilter(ExpenseWorkflowStatus.Settled); }}
          style={{ backgroundColor: '#f0fdfa', padding: '16px', borderRadius: '10px', border: `1.5px solid ${statusFilter === ExpenseWorkflowStatus.Settled ? '#0d9488' : '#5eead4'}`, cursor: 'pointer' }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#0f766e', textTransform: 'uppercase' }}>Settled</div>
          <div style={{ fontSize: '24px', fontWeight: 700, color: '#0d9488', marginTop: '4px' }}>{counts.settled}</div>
        </div>
      </div>

      {/* Filter Toolbar */}
      <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', marginBottom: '16px', display: 'flex', flexWrap: 'wrap', gap: '12px', alignItems: 'center', justifyContent: 'space-between' }}>
        <input
          type="text"
          value={searchQuery}
          onChange={e => setSearchQuery(e.target.value)}
          placeholder="Search by Claim #, Travel #, Employee..."
          style={{ flex: 1, minWidth: '250px', padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', outline: 'none' }}
        />

        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
          <select
            value={scopeFilter}
            onChange={e => setScopeFilter(e.target.value as 'all' | 'actionable')}
            style={{ padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#fff' }}
          >
            <option value="all">All Claims</option>
            <option value="actionable">
              {isSettlementOnly
                ? `Pending Settlement (${counts.approved})`
                : `Pending Finance Manager Action (${counts.finance})`}
            </option>
          </select>

          <select
            value={statusFilter}
            onChange={e => setStatusFilter(e.target.value)}
            style={{ padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#fff' }}
          >
            <option value="All">All Statuses</option>
            <option value={ExpenseWorkflowStatus.PendingTravelDesk}>Pending Travel Desk</option>
            <option value={ExpenseWorkflowStatus.PendingFinance}>Pending Finance Manager</option>
            <option value={ExpenseWorkflowStatus.PendingReportingManager}>Pending Reporting Manager</option>
            <option value={ExpenseWorkflowStatus.PendingPurchaseAdmin}>Pending Purchase Admin</option>
            <option value={ExpenseWorkflowStatus.Approved}>Approved</option>
            <option value={ExpenseWorkflowStatus.Settled}>Settled</option>
            <option value={ExpenseWorkflowStatus.Rejected}>Rejected</option>
          </select>

          <select
            value={sortOrder}
            onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
            style={{ padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#fff' }}
          >
            <option value="newest">Newest First</option>
            <option value="oldest">Oldest First</option>
          </select>
        </div>
      </div>

      {/* Table */}
      <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', overflow: 'hidden' }}>
        {isLoading ? (
          <div style={{ padding: '40px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
            Loading expense claims from SharePoint...
          </div>
        ) : filteredClaims.length === 0 ? (
          <div style={{ padding: '48px 20px', textAlign: 'center', color: '#64748b', fontSize: '13px' }}>
            No matching expense claims found.
          </div>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
              <thead>
                <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569', fontWeight: 600 }}>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Claim #</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Linked Travel #</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Employee</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Expense Types (Entries)</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Net Claim</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px' }}>Status</th>
                  <th style={{ padding: '12px 16px', fontSize: '12px', textAlign: 'right' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {filteredClaims.map(c => {
                  const badge = getExpenseStatusBadgeStyle(c.status);
                  const isFinancePending = isPendingFinanceExpenseStatus(c.status);
                  const curr = c.financials?.currency || c.linkedTravel?.currency || 'INR';
                  const net = c.financials?.netPayable !== undefined
                    ? c.financials.netPayable
                    : Number(c.totalAmount || 0);
                  const entries = c.expenses || [];
                  const uniqueTypes: string[] = [];
                  entries.forEach(e => {
                    if (e.category && uniqueTypes.indexOf(e.category) === -1) {
                      uniqueTypes.push(e.category);
                    }
                  });

                  return (
                    <tr
                      key={c.claimReference || String(c.id)}
                      onClick={() => onSelectClaim(c)}
                      style={{ borderBottom: '1px solid #f1f5f9', cursor: 'pointer' }}
                    >
                      <td style={{ padding: '14px 16px', fontWeight: 700, color: '#0f172a' }}>{c.claimReference}</td>
                      <td style={{ padding: '14px 16px' }}>
                        <div style={{ fontWeight: 600, color: '#1e293b' }}>{c.linkedTravel?.travelReference || c.travelNumber || '-'}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>{c.linkedTravel?.destination || '-'}</div>
                      </td>
                      <td style={{ padding: '14px 16px', fontWeight: 600, color: '#1e293b' }}>
                        {c.claimant?.name || c.requestedBy || 'Employee'}
                      </td>
                      <td style={{ padding: '14px 16px' }}>
                        <div style={{ fontSize: '12px', fontWeight: 600 }}>{entries.length} {entries.length === 1 ? 'entry' : 'entries'}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>{uniqueTypes.join(', ') || c.expenseType || '-'}</div>
                      </td>
                      <td style={{ padding: '14px 16px', fontWeight: 700, color: '#0f172a' }}>
                        {curr} {net.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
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
                          {c.status}
                        </span>
                      </td>
                      <td style={{ padding: '14px 16px', textAlign: 'right' }} onClick={e => e.stopPropagation()}>
                        {(() => {
                          const isSettled = isSettledExpenseStatus(c.status) || c.settlementStatus === 'Settled';
                          const canSettle = isSettlementOnly && isFinalApprovedExpenseStatus(c.status) && !isSettled;
                          const canReview = !isSettlementOnly && isFinancePending;
                          const isPrimary = canReview || canSettle;
                          return (
                            <button
                              type="button"
                              onClick={() => onSelectClaim(c)}
                              style={{
                                backgroundColor: canReview ? '#0f172a' : canSettle ? '#059669' : '#f1f5f9',
                                color: isPrimary ? '#ffffff' : '#334155',
                                border: isPrimary ? 'none' : '1px solid #cbd5e1',
                                padding: '6px 12px',
                                borderRadius: '6px',
                                fontWeight: 600,
                                fontSize: '12px',
                                cursor: 'pointer',
                                whiteSpace: 'nowrap'
                              }}
                            >
                              {isSettlementOnly
                                ? (isSettled ? 'View Settled' : canSettle ? 'Process Settlement' : 'View Details')
                                : (canReview ? 'Review & Approve' : 'View Details')}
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
        )}
      </div>
    </div>
  );
};
