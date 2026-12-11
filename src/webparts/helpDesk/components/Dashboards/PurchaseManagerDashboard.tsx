import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService } from '../../services/SPService';
import { IPurchaseRequest } from '../Modules/PurchaseRequestsModule';
import { UserRole } from '../../services/RoleHelper';
import { CurrencyHelper } from '../../services/CurrencyHelper';

export interface IPurchaseManagerDashboardProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (module: string) => void;
}

export const PurchaseManagerDashboard: React.FC<IPurchaseManagerDashboardProps> = ({ user, context, onNavigate }) => {
  const [prs, setPrs] = React.useState<IPurchaseRequest[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  // Detail view states
  const [selectedPR, setSelectedPR] = React.useState<IPurchaseRequest | null>(null);
  const [prTransactions, setPrTransactions] = React.useState<any[]>([]);
  const [isLoadingTransactions, setIsLoadingTransactions] = React.useState<boolean>(false);
  const [attachments, setAttachments] = React.useState<Array<{ FileName: string; ServerRelativeUrl: string }>>([]);
  const [isLoadingAttachments, setIsLoadingAttachments] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isSubmittingComment, setIsSubmittingComment] = React.useState<boolean>(false);
  const [showAllPrs, setShowAllPrs] = React.useState<boolean>(false);
  const [prConversations, setPrConversations] = React.useState<any[]>([]);
  const [isLoadingConversations, setIsLoadingConversations] = React.useState<boolean>(false);

  // Budget management states
  const [budget, setBudget] = React.useState<number>(() => {
    const saved = localStorage.getItem('yearlyBudgetAllocation');
    return saved ? Number(saved) : 5000000; // Default to 50 Lakhs (5,000,000 INR)
  });
  const [actualSpend, setActualSpend] = React.useState<number>(0);
  const [balance, setBalance] = React.useState<number>(5000000);
  const [isEditingBudget, setIsEditingBudget] = React.useState<boolean>(false);
  const [tempBudget, setTempBudget] = React.useState<string>('');



  const spService = React.useMemo(() => new SPService(context), [context]);

  const loadDashboardData = async (): Promise<void> => {
    setIsLoading(true);
    try {
      const [rawPrs, budgetDetails] = await Promise.all([
        spService.getPurchaseRequests(),
        spService.getBudgetData().catch(err => {
          console.warn("Failed to fetch yearly budget details from list, using default:", err);
          const saved = localStorage.getItem('yearlyBudgetAllocation');
          const budgetVal = saved ? Number(saved) : 5000000;
          return { budget: budgetVal, actualSpend: 0, balance: budgetVal };
        })
      ]);
      setPrs(rawPrs);
      setBudget(budgetDetails.budget);
      setActualSpend(budgetDetails.actualSpend);
      setBalance(budgetDetails.balance);
    } catch (err) {
      console.error("Failed to load Purchase Manager dashboard data:", err);
    } finally {
      setIsLoading(false);
    }
  };

  React.useEffect(() => {
    loadDashboardData().catch(err => console.error("Unhandled error in purchase manager dashboard:", err));
  }, [context]);

  React.useEffect(() => {
    const handlePrUpdated = (): void => {
      loadDashboardData().catch(console.warn);
    };
    if (typeof window !== 'undefined') {
      window.addEventListener('nest_pr_updated', handlePrUpdated);
    }
    const intervalId = setInterval(() => {
      if (!selectedPR && !isEditingBudget) {
        spService.getPurchaseRequests().then(setPrs).catch(console.warn);
      }
    }, 15000);
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('nest_pr_updated', handlePrUpdated);
      }
      clearInterval(intervalId);
    };
  }, [context, spService, selectedPR, isEditingBudget]);

  React.useEffect(() => {
    const approved = prs.filter(p => {
      const s = (p.status || '').toLowerCase();
      return s === 'purchase initiated' || s === 'closed';
    });
    const calculated = approved.reduce((sum, p) => {
      const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
      return sum + CurrencyHelper.getINRAmount(amt, p.currency);
    }, 0);
    setActualSpend(calculated);
    setBalance(budget - calculated);

    if (prs.length > 0) {
      const spService = new SPService(context);
      spService.updateYearlyBudget(budget, calculated, budget - calculated)
        .catch(err => console.warn("Failed to auto-sync updated actual spend to SharePoint from dashboard:", err));
    }
  }, [prs, budget, context]);

  // Spend calculations
  const approvedPrs = prs.filter(p => {
    const s = (p.status || '').toLowerCase();
    return s === 'purchase initiated' || s === 'closed';
  });
  const pendingPrs = prs.filter(p => {
    const s = (p.status || '').toLowerCase();
    return s !== 'purchase initiated' && s !== 'closed' && s.indexOf('rejected') === -1;
  });
  const rejectedPrs = prs.filter(p => {
    const s = (p.status || '').toLowerCase();
    return s.indexOf('rejected') !== -1;
  });

  const totalSpend = approvedPrs.reduce((sum, p) => {
    const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
    return sum + CurrencyHelper.getINRAmount(amt, p.currency);
  }, 0);
  const pendingSpend = pendingPrs.reduce((sum, p) => {
    const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
    return sum + CurrencyHelper.getINRAmount(amt, p.currency);
  }, 0);

  const formatCurrency = (value: number): string => {
    if (value >= 10000000) { // 1 Crore
      return `₹${(value / 10000000).toFixed(1)} Cr`;
    }
    if (value >= 100000) { // 1 Lakh
      return `₹${(value / 100000).toFixed(1)} L`;
    }
    return `₹${value.toLocaleString('en-IN')}`;
  };

  // Group by business unit
  const buSpendMap: { [bu: string]: number } = {};
  prs.forEach(p => {
    const bu = p.businessUnit || 'Other';
    buSpendMap[bu] = (buSpendMap[bu] || 0) + CurrencyHelper.getINRAmount(Number(p.totalValue || 0), p.currency);
  });

  // Group by status for workflow distribution
  const statusCounts: { [status: string]: number } = {
    'Submitted': 0,
    'Reporting Manager Approved': 0,
    'Reporting Manager Rejected': 0,
    'Quote Generated': 0,
    'Completed': 0
  };
  prs.forEach(p => {
    const s = p.status || 'Submitted';
    const statusLower = s.toLowerCase();
    const targetStatus = statusLower === 'closed' ? 'completed' : statusLower;
    let matchedKey: string | undefined = undefined;
    const keys = Object.keys(statusCounts);
    for (let i = 0; i < keys.length; i++) {
      if (keys[i].toLowerCase() === targetStatus) {
        matchedKey = keys[i];
        break;
      }
    }
    if (matchedKey) {
      statusCounts[matchedKey]++;
    } else {
      const capitalized = s.charAt(0).toUpperCase() + s.slice(1);
      statusCounts[capitalized] = (statusCounts[capitalized] || 0) + 1;
    }
  });

  const displayedPrs = showAllPrs ? prs : prs.slice(0, 5);

  const handleOpenPRDetail = async (pr: IPurchaseRequest): Promise<void> => {
    setSelectedPR(pr);
    setIsLoadingTransactions(true);
    setIsLoadingAttachments(true);
    setIsLoadingConversations(true);
    setAttachments([]);
    setPrTransactions([]);
    setPrConversations([]);
    
    try {
      const [txs, files, convs] = await Promise.all([
        spService.getPurchaseTransactions(Number(pr.id), pr.prNumber || '', pr.materialType),
        spService.getPurchaseRequestAttachments(Number(pr.id)),
        spService.getPRConversations(Number(pr.id))
      ]);
      setPrTransactions(txs);
      setAttachments(files);
      setPrConversations(convs);
    } catch (e) {
      console.error("Failed to load PR details overlay:", e);
    } finally {
      setIsLoadingTransactions(false);
      setIsLoadingAttachments(false);
      setIsLoadingConversations(false);
    }
  };

  const handleAddComment = async (): Promise<void> => {
    if (!newComment.trim() || !selectedPR) return;
    setIsSubmittingComment(true);
    try {
      await spService.addPRConversationComment(Number(selectedPR.id), newComment.trim());
      await spService.logUserAction(`Added comment to PR ID: ${selectedPR.id}`);
      setNewComment('');
      
      // Refresh conversations
      const convs = await spService.getPRConversations(Number(selectedPR.id));
      setPrConversations(convs);
    } catch (err) {
      console.error("Error saving comment:", err);
      alert("Failed to save comment: " + (err as Error).message);
    } finally {
      setIsSubmittingComment(false);
    }
  };

  const getAbsoluteAttachmentUrl = (relativeUrl: string): string => {
    if (!relativeUrl) return '';
    const host = window.location.protocol + '//' + window.location.host;
    if (relativeUrl.indexOf('http') === 0) return relativeUrl;
    return `${host}${relativeUrl}`;
  };

  if (isLoading) {
    return (
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', minHeight: '300px' }}>
        <div style={{
          width: '40px',
          height: '40px',
          border: '3px solid #e2e8f0',
          borderTop: '3px solid #2563eb',
          borderRadius: '50%',
          animation: 'spin 1s linear infinite'
        }} />
        <p style={{ marginTop: '12px', color: '#64748b', fontSize: '14px', fontWeight: 500 }}>Loading procurement dashboard...</p>
        <style>{`
          @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
          }
        `}</style>
      </div>
    );
  }

  const getStatusBadgeClass = (status: string): string => {
    const s = (status || '').toLowerCase();
    if (s === 'completed' || s === 'closed') return `${styles.badge} ${styles.badgeOpen}`;
    if (s.indexOf('rejected') !== -1) return `${styles.badge} ${styles.badgeHigh}`;
    return `${styles.badge} ${styles.badgeInProgress}`;
  };

  return (
    <div>
      {/* Hero card */}
      <div className={styles.welcomeCard} style={{ background: 'linear-gradient(135deg, #0f172a 0%, #1e293b 100%)', color: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #334155' }}>
        <h1 style={{ fontSize: '26px', fontWeight: 700, margin: '0 0 8px 0', color: '#f8fafc' }}>Procurement & Purchase Control</h1>
        <p style={{ margin: 0, fontSize: '14px', color: '#94a3b8', lineHeight: '1.6' }}>
          Welcome back, {user.displayName}. Track procurement requests, manage quotes, analyze spend metrics, and streamline corporate asset provisioning.
        </p>
      </div>

      {/* Quick Actions */}
      {onNavigate && (
        <div style={{ marginTop: '24px', marginBottom: '8px' }}>
          <h3 style={{ fontSize: '15px', fontWeight: 600, color: '#334155', margin: '0 0 12px 0' }}>Quick Actions</h3>
          <div className={styles.grid}>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Tickets / IT Support')}>
              <div className={styles.cardIcon}>🖥️</div>
              <h3>IT Support</h3>
              <p>Submit or track support tickets</p>
            </div>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Travel Requests')}>
              <div className={styles.cardIcon}>✈️</div>
              <h3>Travel</h3>
              <p>Review travel requests, admin approvals, and download requisition forms</p>
            </div>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Purchase Requests')}>
              <div className={styles.cardIcon}>🛒</div>
              <h3>Purchase Request</h3>
              <p>Review procurement requests, approve quotes, and manage budgets</p>
            </div>
          </div>
        </div>
      )}

      {/* Yearly Budget Control */}
      <div className={styles.card} style={{ 
        marginTop: '24px', 
        padding: '24px', 
        borderLeft: '6px solid #4f46e5', 
        background: '#f8fafc',
        boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05), 0 2px 4px -1px rgba(0, 0, 0, 0.03)',
        display: 'block',
        textAlign: 'left'
      }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '16px', marginBottom: '16px' }}>
          <div>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 600, color: '#0f172a' }}>📅 Yearly Budget Control</h3>
            <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>Monitor overall corporate procurement spends against allocated yearly limits</p>
          </div>
          <button 
            className={styles.primaryButton}
            style={{ 
              backgroundColor: '#4f46e5', 
              borderColor: '#4338ca', 
              fontSize: '13px', 
              fontWeight: 600, 
              padding: '8px 16px',
              borderRadius: '6px',
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px'
            }}
            onClick={() => {
              setTempBudget(String(budget));
              setIsEditingBudget(true);
            }}
          >
            ✏️ Edit Yearly Budget
          </button>
        </div>

        <div style={{ display: 'flex', gap: '24px', flexWrap: 'wrap', margin: '20px 0' }}>
          <div style={{ flex: '1 1 150px' }}>
            <span style={{ fontSize: '12px', fontWeight: 500, color: '#64748b', textTransform: 'uppercase' }}>Yearly Allocation</span>
            <div style={{ fontSize: '24px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>{formatCurrency(budget)}</div>
          </div>
          <div style={{ flex: '1 1 150px' }}>
            <span style={{ fontSize: '12px', fontWeight: 500, color: '#64748b', textTransform: 'uppercase' }}>Total Spent & Committed</span>
            <div style={{ fontSize: '24px', fontWeight: 700, color: '#4f46e5', marginTop: '4px' }}>{formatCurrency(actualSpend)}</div>
          </div>
          <div style={{ flex: '1 1 150px' }}>
            <span style={{ fontSize: '12px', fontWeight: 500, color: '#64748b', textTransform: 'uppercase' }}>Remaining Balance</span>
            <div style={{ 
              fontSize: '24px', 
              fontWeight: 700, 
              color: balance >= 0 ? '#16a34a' : '#dc2626', 
              marginTop: '4px' 
            }}>
              {formatCurrency(balance)}
            </div>
          </div>
        </div>

        <div>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', fontWeight: 600, color: '#475569', marginBottom: '6px' }}>
            <span>Budget Utilization: {budget > 0 ? (actualSpend / budget * 100).toFixed(1) : '0.0'}%</span>
            <span>{formatCurrency(actualSpend)} / {formatCurrency(budget)}</span>
          </div>
          <div style={{ width: '100%', height: '12px', backgroundColor: '#e2e8f0', borderRadius: '6px', overflow: 'hidden' }}>
            <div style={{ 
              width: `${Math.min(100, budget > 0 ? (actualSpend / budget * 100) : 0)}%`, 
              height: '100%', 
              backgroundColor: (budget > 0 && (actualSpend / budget * 100) > 90) ? '#dc2626' : (budget > 0 && (actualSpend / budget * 100) > 75) ? '#ea580c' : '#4f46e5',
              borderRadius: '6px',
              transition: 'width 0.4s ease'
            }} />
          </div>
        </div>
      </div>

      <h3 className={styles.sectionTitle} style={{ marginTop: '30px' }}>
        Procurement Analytics <span className={styles.pillBadge} style={{ backgroundColor: '#2563eb', color: '#fff' }}>YTD Metrics</span>
      </h3>

      {/* Grid of Key Procurement Metrics */}
      <div className={styles.grid} style={{ marginBottom: '30px' }}>
        <div className={styles.card} style={{ borderLeft: '4px solid #22c55e' }}>
          <h3 style={{ fontSize: '13px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>total spend</h3>
          <div className={styles.value} style={{ fontSize: '28px', color: '#22c55e', margin: '8px 0' }}>{formatCurrency(actualSpend)}</div>
          <p style={{ margin: 0, color: '#64748b', fontSize: '12px' }}>Across {approvedPrs.length} completed requests</p>
        </div>

        <div className={styles.card} style={{ borderLeft: '4px solid #eab308' }}>
          <h3 style={{ fontSize: '13px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Pending approval</h3>
          <div className={styles.value} style={{ fontSize: '28px', color: '#eab308', margin: '8px 0' }}>{formatCurrency(pendingSpend)}</div>
          <p style={{ margin: 0, color: '#64748b', fontSize: '12px' }}>For {pendingPrs.length} active approvals</p>
        </div>

        <div 
          className={styles.card} 
          style={{ borderLeft: '4px solid #2563eb', transition: 'all 0.2s ease' }}
        >
          <h3 style={{ fontSize: '13px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Total Purchase Requests</h3>
          <div className={styles.value} style={{ fontSize: '28px', color: '#2563eb', margin: '8px 0' }}>{prs.length}</div>
          <p style={{ margin: 0, color: '#64748b', fontSize: '12px' }}>Total requests processed</p>
        </div>

        <div className={styles.card} style={{ borderLeft: '4px solid #ef4444' }}>
          <h3 style={{ fontSize: '13px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Rejected Requests</h3>
          <div className={styles.value} style={{ fontSize: '28px', color: '#ef4444', margin: '8px 0' }}>{rejectedPrs.length}</div>
          <p style={{ margin: 0, color: '#64748b', fontSize: '12px' }}>Requests declined during review</p>
        </div>
      </div>

      <div style={{ display: 'flex', gap: '24px', flexWrap: 'wrap', marginBottom: '30px' }}>
        {/* Left Column: Business Unit Spend */}
        <div className={styles.card} style={{ flex: '1 1 300px', padding: '24px', boxSizing: 'border-box', display: 'block', textAlign: 'left' }}>
          <h3 style={{ margin: '0 0 16px 0', fontSize: '16px', fontWeight: 600, color: '#0f172a' }}>Business Unit Spend Allocation</h3>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
            {Object.keys(buSpendMap).length === 0 ? (
              <p style={{ color: '#64748b', fontSize: '14px' }}>No spending data recorded.</p>
            ) : (
              Object.keys(buSpendMap).map(bu => {
                const amount = buSpendMap[bu];
                const denominator = actualSpend > 0 ? actualSpend : (totalSpend + pendingSpend || 1);
                const pct = (amount / denominator) * 100;
                return (
                  <div key={bu}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '13px', fontWeight: 500, color: '#334155', marginBottom: '4px' }}>
                      <span>{bu}</span>
                      <span>{formatCurrency(amount)}</span>
                    </div>
                    <div style={{ width: '100%', height: '8px', backgroundColor: '#f1f5f9', borderRadius: '4px', overflow: 'hidden' }}>
                      <div style={{ width: `${Math.min(100, pct)}%`, height: '100%', backgroundColor: '#2563eb', borderRadius: '4px' }} />
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* Right Column: Workflow Pipeline */}
        <div className={styles.card} style={{ flex: '1 1 300px', padding: '24px', boxSizing: 'border-box', display: 'block', textAlign: 'left' }}>
          <h3 style={{ margin: '0 0 16px 0', fontSize: '16px', fontWeight: 600, color: '#0f172a' }}>Purchase Request Status Breakdown</h3>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, 1fr)', gap: '12px' }}>
            {Object.keys(statusCounts).map(status => (
              <div key={status} style={{ display: 'flex', flexDirection: 'column', padding: '12px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                <span style={{ fontSize: '12px', fontWeight: 500, color: '#64748b' }}>{status}</span>
                <span style={{ fontSize: '20px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>{statusCounts[status]}</span>
              </div>
            ))}
          </div>
        </div>
      </div>

      {/* Recent/All Activity Table (Aligned to section layout and styling) */}
      <h3 className={styles.sectionTitle} style={{ marginTop: '30px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <span>
          {showAllPrs ? 'All' : 'Recent'} Procurement Pipeline <span className={styles.pillBadge} style={{ backgroundColor: '#475569', color: '#fff' }}>Activity Log</span>
        </span>
        <button 
          className={styles.primaryButton}
          style={{ fontSize: '12px', padding: '6px 12px', cursor: 'pointer', backgroundColor: '#475569', borderColor: '#475569' }}
          onClick={() => setShowAllPrs(prev => !prev)}
        >
          {showAllPrs ? 'Show Recent Only' : 'Show All'}
        </button>
      </h3>
      <div className={styles.tableContainer} style={{ padding: '24px', boxSizing: 'border-box', marginBottom: '30px', display: 'block', textAlign: 'left' }}>
        <div style={{ overflowX: 'auto' }}>
          <table className={styles.table} style={{ minWidth: '600px', width: '100%' }}>
            <thead>
              <tr>
                <th>PR ID</th>
                <th>Material Type</th>
                <th>Business Unit</th>
                <th>Total Value</th>
                <th>Status</th>
                <th>Created</th>
                <th style={{ textAlign: 'center' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {displayedPrs.length === 0 ? (
                <tr>
                  <td colSpan={7} style={{ textAlign: 'center', padding: '20px', color: '#64748b' }}>No Purchase Requests available.</td>
                </tr>
              ) : (
                displayedPrs.map(pr => (
                  <tr key={pr.id}>
                    <td style={{ fontWeight: 600 }}>{pr.prNumber || pr.id}</td>
                    <td>{pr.materialType}</td>
                    <td>{pr.businessUnit}</td>
                    <td style={{ fontWeight: 600 }}>{pr.currency} {Number(pr.totalValue || 0).toLocaleString()}</td>
                    <td>
                      <span className={getStatusBadgeClass(pr.status)}>{pr.status}</span>
                    </td>
                    <td style={{ color: '#64748b', fontSize: '13px' }}>{pr.created}</td>
                    <td style={{ textAlign: 'center' }}>
                      <button
                        className={styles.primaryButton}
                        style={{ padding: '6px 12px', fontSize: '12px', border: 'none', borderRadius: '4px', cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '4px' }}
                        onClick={() => handleOpenPRDetail(pr).catch(e => console.error(e))}
                      >
                        👁️ View Details
                      </button>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* High-Fidelity detailed information Modal Overlay */}
      {selectedPR && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          backgroundColor: 'rgba(15, 23, 42, 0.6)',
          backdropFilter: 'blur(8px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 9999,
          padding: '20px'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '100%',
            maxWidth: '750px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            overflow: 'hidden',
            display: 'flex',
            flexDirection: 'column',
            maxHeight: '90vh'
          }}>
            {/* Modal Header */}
            <div style={{
              padding: '20px 24px',
              borderBottom: '1px solid #e2e8f0',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              background: '#f8fafc'
            }}>
              <div>
                <span style={{ fontSize: '12px', fontWeight: 600, color: '#2563eb', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Purchase Request Details</span>
                <h2 style={{ margin: '4px 0 0 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
                  {selectedPR.prNumber || `PR-${selectedPR.id}`}
                </h2>
              </div>
              <button
                onClick={() => setSelectedPR(null)}
                style={{
                  border: 'none',
                  background: 'transparent',
                  fontSize: '20px',
                  fontWeight: 600,
                  color: '#64748b',
                  cursor: 'pointer',
                  padding: '4px 8px',
                  borderRadius: '4px',
                  transition: 'background-color 0.2s'
                }}
              >
                ✕
              </button>
            </div>

            {/* Modal Body */}
            <div style={{ padding: '24px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '24px' }}>
              
              {/* Properties Grid */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Material Type</span>
                  <span style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b', marginTop: '4px' }}>{selectedPR.materialType}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Total Value</span>
                  <span style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b', marginTop: '4px' }}>
                    {selectedPR.currency} {Number(selectedPR.totalValue || 0).toLocaleString()}
                  </span>
                </div>
                {selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null && (
                  <div style={{ display: 'flex', flexDirection: 'column' }}>
                    <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Quote Amount</span>
                    <span style={{ fontSize: '14px', fontWeight: 600, color: '#16a34a', marginTop: '4px' }}>
                      {selectedPR.currency} {Number(selectedPR.quoteAmount).toLocaleString()}
                    </span>
                  </div>
                )}
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Business Unit</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.businessUnit}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Department / Division</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.department} ({selectedPR.division})</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Required By</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.requiredBy || 'N/A'}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Status</span>
                  <span style={{ marginTop: '4px', display: 'inline-block' }}>
                    <span className={getStatusBadgeClass(selectedPR.status)}>{selectedPR.status}</span>
                  </span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Requester</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.authorEmail || 'N/A'}</span>
                </div>
              </div>



              {/* Purpose/Justification */}
              <div style={{ backgroundColor: '#f8fafc', padding: '16px', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                <h4 style={{ margin: '0 0 8px 0', fontSize: '13px', fontWeight: 600, color: '#475569' }}>Justification Purpose</h4>
                <p style={{ margin: 0, fontSize: '14px', color: '#334155', lineHeight: '1.5' }}>
                  {selectedPR.purpose || 'No description provided.'}
                </p>
              </div>

              {/* Attachments Section */}
              <div>
                <h4 style={{ margin: '0 0 10px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '6px' }}>
                  📎 Quotes & Documentation
                </h4>
                {isLoadingAttachments ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading attachments...</div>
                ) : attachments.length === 0 ? (
                  <div style={{ color: '#64748b', fontSize: '13px', fontStyle: 'italic', padding: '10px', backgroundColor: '#f8fafc', borderRadius: '6px' }}>No quotes uploaded for this PR.</div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                    {attachments.map(att => (
                      <div key={att.FileName} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '10px 14px', backgroundColor: '#f1f5f9', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                        <span style={{ fontSize: '13px', fontWeight: 500, color: '#334155' }}>{att.FileName}</span>
                        <button
                          className={styles.primaryButton}
                          style={{ padding: '4px 10px', fontSize: '11px', border: 'none', borderRadius: '4px', cursor: 'pointer' }}
                          onClick={() => window.open(getAbsoluteAttachmentUrl(att.ServerRelativeUrl), '_blank')}
                        >
                          View File ↗
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Dynamic Approval Timeline (Replicated from Admin view) */}
          <div>
                <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a' }}>Approval Timeline & Status Logs</h4>
                {isLoadingTransactions ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading status timeline...</div>
                ) : (
                  (() => {
                    const filteredTx = prTransactions.filter(function(tx) { return !!tx.Status; });
                    const txs: any[] = [...filteredTx];
                    const hasStatus = function(statusName: string): boolean {
                      const lowerName = statusName.toLowerCase();
                      for (let i = 0; i < txs.length; i++) {
                        const s = ((txs[i] as any).Status || '').toLowerCase();
                        if (s === lowerName || 
                           (lowerName === 'quote generated' && s === 'quote uploaded') ||
                           (lowerName === 'closed' && s === 'completed') ||
                           (lowerName === 'request submitted' && s === 'submitted')) {
                             return true;
                        }
                      }
                      return false;
                    };

                    const currentStatus = (selectedPR.status || (selectedPR as any).Status || '').toLowerCase();

                    if (txs.length === 0) {
                      txs.push({
                        Id: 'virtual-sub',
                        Status: 'Request submitted',
                        Created: selectedPR.created,
                        Author: { Title: selectedPR.authorEmail ? selectedPR.authorEmail.split('@')[0] : 'Requester' }
                      });
                    }

                    if (currentStatus === 'quote generated' || currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('quote generated')) {
                        let subTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('sub') !== -1) {
                            subTx = txs[i];
                            break;
                          }
                        }
                        const baseDate = subTx ? new Date((subTx as any).Created || (subTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const quoteDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-quote-gen',
                          Status: 'Quote Generated',
                          Created: quoteDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('purchase initiated')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('quote') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const initDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 10 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-purchase-init',
                          Status: 'Purchase initiated',
                          Created: initDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('closed')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('initiated') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const closeDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 15 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-closed',
                          Status: 'Closed',
                          Created: closeDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus.indexOf('rejected') !== -1) {
                      if (!hasStatus('rejected')) {
                        const baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const rejectDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-rejected',
                          Status: selectedPR.status || (selectedPR as any).Status || 'Rejected',
                          Created: rejectDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    txs.sort(function(a: any, b: any) { return new Date(a.Created || a.created).getTime() - new Date(b.Created || b.created).getTime(); });
                    const displayTxList = txs;

                    return (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0', width: '100%' }}>
                        {displayTxList.map((tx, idx, arr) => {
                          const isRejected = tx.Status && tx.Status.toLowerCase().indexOf('rejected') !== -1;
                          const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                          const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';

                          const dotColor = isRejected ? '#ef4444' : '#0078d4';
                          const glowColor = isRejected ? 'rgba(239,68,68,0.15)' : 'rgba(0,120,212,0.15)';
                          const nextIsRejected = arr[idx + 1]?.Status && arr[idx + 1].Status.toLowerCase().indexOf('rejected') !== -1;

                          return (
                            <div key={tx.Id || idx} style={{ display: 'flex', alignItems: 'flex-start', gap: '16px', position: 'relative', width: '100%' }}>
                              {idx < arr.length - 1 && (
                                <div style={{
                                  position: 'absolute',
                                  left: '9px',
                                  top: '22px',
                                  width: '2px',
                                  bottom: 0,
                                  backgroundColor: nextIsRejected ? '#ef4444' : '#0078d4'
                                }} />
                              )}
                              <div style={{
                                width: '20px',
                                height: '20px',
                                borderRadius: '50%',
                                backgroundColor: dotColor,
                                flexShrink: 0,
                                marginTop: '2px',
                                boxShadow: `0 0 0 3px ${glowColor}`
                              }} />
                              <div style={{ paddingBottom: '28px', textAlign: 'left' }}>
                                <div style={{ fontWeight: 600, color: isRejected ? '#ef4444' : '#1a1a1a', fontSize: '14px' }}>{tx.Status}</div>
                                <div style={{ fontSize: '12px', color: '#666', marginTop: '2px' }}>
                                  {dateStr}
                                </div>
                                {(user.role === UserRole.SuperAdmin || user.role === UserRole.PurchaseAdmin) && tx.ApproverComments && (
                                  <div style={{ fontSize: '12px', color: '#64748b', marginTop: '4px', fontStyle: 'italic' }}>
                                    {tx.ApproverComments}
                                  </div>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    );
                  })()
                )}
              </div>

              {/* Conversations comments section */}
              <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: '20px' }}>
                <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a' }}>Conversations</h4>
                {isLoadingConversations ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading conversations...</div>
                ) : prConversations.length === 0 ? (
                  <div style={{ color: '#64748b', fontSize: '13px', fontStyle: 'italic', padding: '10px', backgroundColor: '#f8fafc', borderRadius: '6px' }}>No comments recorded for this request.</div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '12px', width: '100%', boxSizing: 'border-box' }}>
                    {prConversations.map((tx, idx) => {
                      const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                      const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
                      const commenter = tx.Author?.Title || tx.Author || 'System';

                      return (
                        <div
                          key={tx.Id || idx}
                          style={{
                            backgroundColor: '#f8fafc',
                            border: '1px solid #e2e8f0',
                            borderRadius: '8px',
                            padding: '12px 16px',
                            display: 'flex',
                            flexDirection: 'column',
                            gap: '6px',
                            width: '100%',
                            boxSizing: 'border-box'
                          }}
                        >
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                            <span style={{ fontWeight: 600, fontSize: '13px', color: '#2563eb' }}>{commenter}</span>
                            <span style={{ fontSize: '11px', color: '#64748b' }}>{dateStr}</span>
                          </div>
                          <div style={{ fontSize: '13px', color: '#334155', lineHeight: '1.5', whiteSpace: 'pre-wrap' }}>
                            {tx.ApproverComments}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {/* Comment Input Tab/Box */}
                <div style={{ marginTop: '20px', paddingTop: '16px', borderTop: '1px solid #f1f5f9', width: '100%' }}>
                  <h5 style={{ margin: '0 0 10px 0', color: '#475569', fontSize: '13px', fontWeight: 600 }}>
                    Add a Message
                  </h5>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', width: '100%' }}>
                    <textarea
                      placeholder="Type your message here..."
                      rows={3}
                      style={{
                        width: '100%',
                        boxSizing: 'border-box',
                        borderRadius: '6px',
                        border: '1.5px solid #cbd5e1',
                        padding: '10px',
                        fontSize: '13px',
                        fontFamily: 'inherit',
                        resize: 'vertical',
                        outline: 'none',
                        transition: 'border-color 0.2s',
                        minHeight: '60px'
                      }}
                      value={newComment}
                      onChange={(e) => setNewComment(e.target.value)}
                    />
                    <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                      <button
                        className={styles.primaryButton}
                        onClick={handleAddComment}
                        disabled={isSubmittingComment || !newComment.trim()}
                        style={{
                          padding: '6px 16px',
                          fontSize: '13px',
                          fontWeight: 600,
                          backgroundColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                          borderColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                          color: '#fff',
                          cursor: newComment.trim() ? 'pointer' : 'not-allowed',
                          transition: 'all 0.2s'
                        }}
                      >
                        {isSubmittingComment ? 'Sending...' : 'Send Message 💬'}
                      </button>
                    </div>
                  </div>
                </div>
              </div>

            </div>

            {/* Modal Footer */}
            <div style={{
              padding: '16px 24px',
              borderTop: '1px solid #e2e8f0',
              display: 'flex',
              justifyContent: 'flex-end',
              background: '#f8fafc'
            }}>
              <button
                className={styles.primaryButton}
                onClick={() => setSelectedPR(null)}
                style={{ padding: '8px 18px', cursor: 'pointer' }}
              >
                Close View
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Edit Budget Modal */}
      {isEditingBudget && (
        <div style={{ 
          position: 'fixed', 
          top: 0, 
          left: 0, 
          right: 0, 
          bottom: 0, 
          backgroundColor: 'rgba(15, 23, 42, 0.5)', 
          backdropFilter: 'blur(4px)', 
          display: 'flex', 
          justifyContent: 'center', 
          alignItems: 'center', 
          zIndex: 10000 
        }}>
          <div className={styles.card} style={{ 
            backgroundColor: '#ffffff', 
            border: '2.5px solid #0f172a', 
            borderRadius: '12px', 
            boxShadow: '6px 6px 0px #0f172a', 
            padding: '24px', 
            width: '400px', 
            maxWidth: '95%',
            textAlign: 'left'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
              <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>✏️ Edit Yearly Budget</h3>
              <button 
                style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} 
                onClick={() => setIsEditingBudget(false)}
              >
                &times;
              </button>
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '20px' }}>
              <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Yearly Budget Limit (INR) *</label>
              <input 
                type="number" 
                className={styles.input} 
                value={tempBudget} 
                onChange={(e) => setTempBudget(e.target.value)} 
                placeholder="e.g. 5000000" 
                style={{ marginBottom: 0 }}
              />
              <span style={{ fontSize: '11px', color: '#64748b' }}>Enter budget amount in Rupees (INR). Current allocation: {formatCurrency(budget)}</span>
            </div>
            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
              <button 
                className={styles.button} 
                style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} 
                onClick={() => setIsEditingBudget(false)}
              >
                Cancel
              </button>
              <button 
                className={styles.button} 
                onClick={() => {
                  const val = Number(tempBudget);
                  if (isNaN(val) || val <= 0) {
                    alert('Please enter a valid positive number for the budget limit.');
                    return;
                  }
                  setIsLoading(true);
                  const newBalance = val - actualSpend;
                  spService.updateYearlyBudget(val, actualSpend, newBalance)
                    .then(() => {
                      setBudget(val);
                      setBalance(newBalance);
                      setIsEditingBudget(false);
                      setIsLoading(false);
                    })
                    .catch(err => {
                      console.error("Failed to update yearly budget:", err);
                      alert("Failed to save budget in list: " + err.message);
                      setBudget(val);
                      setBalance(newBalance);
                      setIsEditingBudget(false);
                      setIsLoading(false);
                    });
                }}
              >
                Save Budget
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
