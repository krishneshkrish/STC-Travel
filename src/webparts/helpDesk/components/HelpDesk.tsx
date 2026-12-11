import * as React from 'react';
import { IHelpDeskProps } from './IHelpDeskProps';
import { AuthService, IUserInfo } from '../services/AuthService';
import { LoadingScreen } from './LoadingScreen';
import { AppLayout } from './AppLayout';
import { UserRole } from '../services/RoleHelper';

import { EndUserDashboard } from './Dashboards/EndUserDashboard';
import { AgentDashboard } from './Dashboards/AgentDashboard';
import { AdminDashboard } from './Dashboards/AdminDashboard';
import { PurchaseManagerDashboard } from './Dashboards/PurchaseManagerDashboard';

import { TicketsModule } from './Modules/TicketsModule';
import { PurchaseRequestsModule } from './Modules/PurchaseRequestsModule';
import { ReportsModule } from './Modules/ReportsModule';
import { SettingsModule } from './Modules/SettingsModule';
import { FAQsModule } from './Modules/FAQsModule';
import { UploadQuoteModule } from './Modules/UploadQuoteModule';
import { ClosePurchaseModule } from './Modules/ClosePurchaseModule';
import { TravelModule } from './Modules/TravelModule';
import { ExpenseModule } from './Modules/ExpenseModule';
import { ExpenseService, IExpensePayload } from '../services/ExpenseService';
import { SPService } from '../services/SPService';
import { KekaService } from '../services/KekaService';

interface IExpenseClaimsHubProps {
  user: IUserInfo;
  context: any;
  onNavigate: (tab: string) => void;
  onSelectClaim: (claim: IExpensePayload) => void;
}

const ExpenseClaimsHub: React.FC<IExpenseClaimsHubProps> = ({ user, context, onNavigate, onSelectClaim }) => {
  const isElevatedExpenseViewer =
    user.role === UserRole.TravelPerson ||
    user.role === UserRole.FinanceTeam ||
    user.role === UserRole.SuperAdmin;
  const isManagerExpenseViewer =
    user.role === UserRole.ReportingManager ||
    user.role === UserRole.ProjectManager;

  const [subordinateEmails, setSubordinateEmails] = React.useState<string[]>([]);

  React.useEffect(() => {
    if (!isManagerExpenseViewer || !context) {
      setSubordinateEmails([]);
      return;
    }
    const kekaSvc = new KekaService(context);
    kekaSvc.getSubordinateEmails(user.email)
      .then(emails => setSubordinateEmails(emails))
      .catch(err => console.warn('[ExpenseClaimsHub] Could not load Keka subordinate emails:', err));
  }, [isManagerExpenseViewer, context, user.email]);

  const filterVisibleClaims = React.useCallback((allClaims: IExpensePayload[]): IExpensePayload[] => {
    if (isElevatedExpenseViewer) return allClaims;
    const currentUserEmail = (user.email || '').toLowerCase().trim();
    if (!currentUserEmail && subordinateEmails.length === 0) return [];
    return allClaims.filter(c => {
      const claimEmail = (c.requesterEmail || c.claimant?.email || '').toLowerCase().trim();
      if (!claimEmail) return false;
      if (currentUserEmail && claimEmail === currentUserEmail) return true;
      if (isManagerExpenseViewer && subordinateEmails.indexOf(claimEmail) !== -1) return true;
      return false;
    });
  }, [isElevatedExpenseViewer, isManagerExpenseViewer, subordinateEmails, user.email]);

  const [claims, setClaims] = React.useState<IExpensePayload[]>(() =>
    filterVisibleClaims(ExpenseService.getAllExpenseClaims())
  );
  const [filter, setFilter] = React.useState<'all' | 'pending_travel' | 'pending_finance' | 'approved'>('all');
  const [hubError, setHubError] = React.useState<string | null>(null);
  const [hubSuccess, setHubSuccess] = React.useState<string | null>(null);
  const [processingClaimRef, setProcessingClaimRef] = React.useState<string | null>(null);

  const refreshClaims = React.useCallback((): void => {
    setClaims(filterVisibleClaims(ExpenseService.getAllExpenseClaims()));
  }, [filterVisibleClaims]);

  React.useEffect(() => {
    if (context && context.spHttpClient) {
      const spSvc = new SPService(context);
      spSvc.getExpenseClaims()
        .then(spClaims => {
          if (Array.isArray(spClaims)) {
            const visibleSpClaims = filterVisibleClaims(spClaims);
            visibleSpClaims.forEach(c => ExpenseService.saveExpenseClaim(c));
            setClaims(visibleSpClaims);
          }
        })
        .catch(err => console.warn('[ExpenseClaimsHub] Could not sync Expense list from SharePoint:', err));
    }
  }, [context, filterVisibleClaims]);

  const handleApproveByTravel = async (c: IExpensePayload): Promise<void> => {
    setHubError(null);
    setHubSuccess(null);
    try {
      if (!context || !context.spHttpClient) {
        throw new Error('SharePoint context unavailable.');
      }
      const spSvc = new SPService(context);
      const spRes = await spSvc.updateExpenseClaimStatus(c.id, 'Travel Approved', c.claimReference);
      ExpenseService.approveByTravelDesk(
        c.linkedTravel.travelId,
        c.linkedTravel.travelReference,
        user.displayName || 'Travel Desk',
        user.email,
        undefined,
        c.claimReference
      );
      setHubSuccess(`Claim ${c.claimReference} updated in SharePoint (Item #${spRes.itemId}, ${spRes.updatedField}='${spRes.appliedStatus}').`);
      refreshClaims();
    } catch (err: any) {
      console.error('[ExpenseClaimsHub] Travel approval failed:', err);
      setHubError(err?.message || 'Failed to update SharePoint Expense item.');
    }
  };

  const handleRejectByTravel = async (c: IExpensePayload): Promise<void> => {
    const reason = window.prompt("Enter rejection reason for this expense claim:", "Documentation incomplete or policy limit exceeded");
    if (reason === null) return;
    setHubError(null);
    setHubSuccess(null);
    try {
      if (!context || !context.spHttpClient) {
        throw new Error('SharePoint context unavailable.');
      }
      const spSvc = new SPService(context);
      const spRes = await spSvc.updateExpenseClaimStatus(c.id, 'Rejected by Travel Desk', c.claimReference);
      ExpenseService.rejectClaim(
        c.linkedTravel.travelId,
        c.linkedTravel.travelReference,
        user.displayName || 'Travel Desk',
        'Travel',
        reason,
        c.claimReference
      );
      setHubSuccess(`Claim ${c.claimReference} rejected in SharePoint (Item #${spRes.itemId}).`);
      refreshClaims();
    } catch (err: any) {
      console.error('[ExpenseClaimsHub] Travel rejection failed:', err);
      setHubError(err?.message || 'Failed to update SharePoint Expense item.');
    }
  };

  const handleApproveByFinance = async (c: IExpensePayload): Promise<void> => {
    if (processingClaimRef) return;
    setHubError(null);
    setHubSuccess(null);
    setProcessingClaimRef(c.claimReference || String(c.id || ''));
    try {
      if (!context || !context.spHttpClient) {
        throw new Error('SharePoint context unavailable.');
      }
      const spSvc = new SPService(context);
      // 1. Save status "Finance Approved" in SharePoint first
      const spRes = await spSvc.updateExpenseClaimStatus(c.id, 'Finance Approved', c.claimReference);
      if (!spRes || !spRes.ok) {
        throw new Error('SharePoint status update failed.');
      }

      const approverName = user.displayName || 'Finance Team';
      const approverEmail = user.email || '';
      const remarks = 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.';

      // 2. Only after save succeeds, call triggerExpenseClaimFlow
      const flowRes = await spSvc.triggerExpenseClaimFlow({
        travelNumber: String(c.travelNumber || c.linkedTravel?.travelReference || ''),
        claimReference: String(c.claimReference || ''),
        requestedBy: String(c.requestedBy || c.claimant?.name || ''),
        requesterEmail: String(c.requesterEmail || c.claimant?.email || ''),
        totalAmount: Number(c.totalAmount || c.financials?.totalClaim || 0),
        expenses: c.expenses || []
      });

      ExpenseService.approveByFinance(
        c.linkedTravel?.travelId || String(spRes.itemId || ''),
        c.linkedTravel?.travelReference,
        approverName,
        approverEmail,
        remarks,
        c.claimReference
      );

      if (flowRes.success) {
        setHubSuccess(`Claim ${c.claimReference} approved & settled successfully!`);
      } else {
        setHubError(flowRes.message || 'Claim settled in SharePoint, but the flow did not start.');
      }
      refreshClaims();
    } catch (err: any) {
      console.error('[ExpenseClaimsHub] Finance approval failed:', err);
      setHubError(err?.message || 'Failed to update SharePoint Expense item.');
    } finally {
      setProcessingClaimRef(null);
    }
  };

  const handleRejectByFinance = async (c: IExpensePayload): Promise<void> => {
    const reason = window.prompt("Enter rejection reason for this expense claim:", "Documentation incomplete or policy limit exceeded");
    if (reason === null) return;
    setHubError(null);
    setHubSuccess(null);
    try {
      if (!context || !context.spHttpClient) {
        throw new Error('SharePoint context unavailable.');
      }
      const spSvc = new SPService(context);
      const spRes = await spSvc.updateExpenseClaimStatus(c.id, 'Rejected by Finance', c.claimReference);
      ExpenseService.rejectClaim(
        c.linkedTravel.travelId,
        c.linkedTravel.travelReference,
        user.displayName || 'Finance Team',
        'Finance',
        reason,
        c.claimReference
      );
      setHubSuccess(`Claim ${c.claimReference} rejected in SharePoint (Item #${spRes.itemId}).`);
      refreshClaims();
    } catch (err: any) {
      console.error('[ExpenseClaimsHub] Finance rejection failed:', err);
      setHubError(err?.message || 'Failed to update SharePoint Expense item.');
    }
  };

  React.useEffect(() => {
    const handleUpdate = (): void => {
      refreshClaims();
    };
    if (typeof window !== 'undefined') {
      window.addEventListener('nest_expense_claim_updated', handleUpdate);
    }
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('nest_expense_claim_updated', handleUpdate);
      }
    };
  }, []);

  const pendingTravelCount = claims.filter(c => ExpenseService.isPendingTravelApproval(c.status)).length;
  const pendingFinanceCount = claims.filter(c => ExpenseService.isPendingFinanceApproval(c.status)).length;
  const approvedCount = claims.filter(c => ExpenseService.isFinanceApproved(c.status)).length;

  const filteredClaims = claims.filter(c => {
    if (filter === 'pending_travel') return ExpenseService.isPendingTravelApproval(c.status);
    if (filter === 'pending_finance') return ExpenseService.isPendingFinanceApproval(c.status);
    if (filter === 'approved') return ExpenseService.isFinanceApproved(c.status);
    return true;
  });

  return (
    <div style={{ padding: '0 4px', maxWidth: '1440px', margin: '0 auto' }}>
      {/* Header */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '12px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
          <span style={{ fontSize: '28px' }}>💳</span>
          <div>
            <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 800, color: '#0f172a' }}>
              Expense Claims Management
            </h2>
            <div style={{ fontSize: '13px', color: '#64748b', marginTop: '2px' }}>
              Employee Reimbursement Claims, Travel Desk Review, and Finance Team Settlement
            </div>
          </div>
        </div>

        <button
          onClick={() => onNavigate('Travel Requests')}
          style={{
            backgroundColor: '#2563eb',
            color: '#ffffff',
            border: 'none',
            padding: '9px 16px',
            borderRadius: '6px',
            fontWeight: 600,
            fontSize: '13px',
            cursor: 'pointer',
            display: 'flex',
            alignItems: 'center',
            gap: '6px',
            boxShadow: '0 2px 4px rgba(37,99,235,0.2)'
          }}
        >
          <span>✈️</span>
          <span>Go to Travel Requests</span>
        </button>
      </div>

      {/* Metric Cards */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '14px', marginBottom: '20px' }}>
        <div
          onClick={() => setFilter('all')}
          style={{
            backgroundColor: '#ffffff',
            padding: '16px',
            borderRadius: '10px',
            border: `1.5px solid ${filter === 'all' ? '#2563eb' : '#e2e8f0'}`,
            boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
            cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>All Claims</div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a', marginTop: '4px' }}>{claims.length}</div>
        </div>

        <div
          onClick={() => setFilter('pending_travel')}
          style={{
            backgroundColor: '#fffbeb',
            padding: '16px',
            borderRadius: '10px',
            border: `1.5px solid ${filter === 'pending_travel' ? '#d97706' : '#fde68a'}`,
            boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
            cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#b45309', textTransform: 'uppercase' }}>Pending Travel Desk</div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#d97706', marginTop: '4px' }}>{pendingTravelCount}</div>
        </div>

        <div
          onClick={() => setFilter('pending_finance')}
          style={{
            backgroundColor: '#eff6ff',
            padding: '16px',
            borderRadius: '10px',
            border: `1.5px solid ${filter === 'pending_finance' ? '#2563eb' : '#bfdbfe'}`,
            boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
            cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#1e40af', textTransform: 'uppercase' }}>Pending Finance Team</div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#2563eb', marginTop: '4px' }}>{pendingFinanceCount}</div>
        </div>

        <div
          onClick={() => setFilter('approved')}
          style={{
            backgroundColor: '#f0fdf4',
            padding: '16px',
            borderRadius: '10px',
            border: `1.5px solid ${filter === 'approved' ? '#059669' : '#86efac'}`,
            boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
            cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#166534', textTransform: 'uppercase' }}>Settled & Approved</div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#15803d', marginTop: '4px' }}>{approvedCount}</div>
        </div>
      </div>

      {/* SharePoint Status Banners */}
      {hubError && (
        <div style={{ backgroundColor: '#fef2f2', border: '1px solid #f87171', color: '#991b1b', padding: '12px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600, marginBottom: '16px' }}>
          ⚠️ {hubError}
        </div>
      )}
      {hubSuccess && (
        <div style={{ backgroundColor: '#f0fdf4', border: '1px solid #86efac', color: '#166534', padding: '12px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600, marginBottom: '16px' }}>
          ✅ {hubSuccess}
        </div>
      )}

      {/* Claims List */}
      {claims.length === 0 ? (
        <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '40px 20px', textAlign: 'center' }}>
          <div style={{ fontSize: '36px', marginBottom: '12px' }}>💳</div>
          <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>No Expense Claims Submitted Yet</h3>
          <p style={{ margin: '0 auto 18px auto', fontSize: '13px', color: '#64748b', maxWidth: '500px', lineHeight: 1.5 }}>
            To raise an expense claim, select an <strong>MD approved</strong> travel request in the Travel Requests module and click <strong>Claim Expense</strong>.
          </p>
          <button
            onClick={() => onNavigate('Travel Requests')}
            style={{
              backgroundColor: '#2563eb',
              color: '#ffffff',
              border: 'none',
              padding: '9px 18px',
              borderRadius: '6px',
              fontWeight: 600,
              fontSize: '13px',
              cursor: 'pointer'
            }}
          >
            Go to Travel Requests
          </button>
        </div>
      ) : filteredClaims.length === 0 ? (
        <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '30px 20px', textAlign: 'center', color: '#64748b', fontSize: '13px' }}>
          No expense claims matching this filter.
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {filteredClaims.map((claim, idx) => {
            const isPendingTravel = ExpenseService.isPendingTravelApproval(claim.status);
            const isPendingFinance = ExpenseService.isPendingFinanceApproval(claim.status);
            const isApproved = ExpenseService.isFinanceApproved(claim.status);
            const isRej = ExpenseService.isRejected(claim.status);

            return (
              <div
                key={claim.claimReference || idx}
                style={{
                  backgroundColor: '#ffffff',
                  borderRadius: '10px',
                  border: '1px solid #e2e8f0',
                  padding: '18px 20px',
                  boxShadow: '0 1px 3px rgba(0,0,0,0.04)',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  flexWrap: 'wrap',
                  gap: '16px'
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px', flex: 1, minWidth: '280px' }}>
                  <div
                    style={{
                      width: '44px',
                      height: '44px',
                      borderRadius: '10px',
                      backgroundColor: isApproved ? '#dcfce7' : isPendingFinance ? '#dbeafe' : isRej ? '#fee2e2' : '#fef3c7',
                      color: isApproved ? '#166534' : isPendingFinance ? '#1e40af' : isRej ? '#991b1b' : '#92400e',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      fontSize: '20px',
                      fontWeight: 800
                    }}
                  >
                    {isApproved ? '✓' : isPendingFinance ? '💰' : isRej ? '✕' : '⏳'}
                  </div>

                  <div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                      <span style={{ fontSize: '15px', fontWeight: 800, color: '#0f172a' }}>
                        {claim.claimReference}
                      </span>
                      <span style={{ fontSize: '12px', color: '#64748b', fontWeight: 500 }}>
                        • Travel #{claim.linkedTravel.travelReference} ({claim.linkedTravel.destination})
                      </span>
                      <span
                        style={{
                          fontSize: '11px',
                          fontWeight: 700,
                          padding: '2px 8px',
                          borderRadius: '10px',
                          backgroundColor: isApproved ? '#dcfce7' : isPendingFinance ? '#dbeafe' : isRej ? '#fee2e2' : '#fef3c7',
                          color: isApproved ? '#166534' : isPendingFinance ? '#1e40af' : isRej ? '#991b1b' : '#92400e',
                          border: `1px solid ${isApproved ? '#86efac' : isPendingFinance ? '#bfdbfe' : isRej ? '#fecaca' : '#fde68a'}`
                        }}
                      >
                        {claim.status}
                      </span>
                    </div>

                    <div style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>
                      Claimant: <strong style={{ color: '#1e293b' }}>{claim.claimant.name}</strong> • Submitted: {new Date(claim.submissionDate).toLocaleDateString()} • Items: {claim.expenses.length} • Bills: {claim.attachments.length}
                    </div>
                  </div>
                </div>

                {/* Financials & Actions */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '20px', flexWrap: 'wrap' }}>
                  <div style={{ textAlign: 'right' }}>
                    <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600, textTransform: 'uppercase' }}>Net Payable</div>
                    <div style={{ fontSize: '17px', fontWeight: 800, color: '#059669' }}>
                      {claim.financials.currency} {claim.financials.netPayable.toFixed(2)}
                    </div>
                    <div style={{ fontSize: '11px', color: '#94a3b8' }}>
                      (Total: {claim.financials.currency} {claim.financials.totalClaim.toFixed(2)} | Adv: {claim.financials.advanceDeducted.toFixed(2)})
                    </div>
                  </div>

                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                    {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && isPendingTravel && (
                      <>
                        <button
                          onClick={() => handleApproveByTravel(claim)}
                          style={{
                            backgroundColor: '#0284c7',
                            color: '#ffffff',
                            border: 'none',
                            padding: '7px 14px',
                            borderRadius: '6px',
                            fontWeight: 700,
                            fontSize: '12px',
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            gap: '4px',
                            boxShadow: '0 1px 2px rgba(2,132,199,0.2)'
                          }}
                        >
                          ✓ Approve Expense
                        </button>
                        <button
                          onClick={() => handleRejectByTravel(claim)}
                          style={{
                            backgroundColor: '#fee2e2',
                            color: '#991b1b',
                            border: '1px solid #fecaca',
                            padding: '7px 12px',
                            borderRadius: '6px',
                            fontWeight: 600,
                            fontSize: '12px',
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            gap: '4px'
                          }}
                        >
                          ✕ Reject
                        </button>
                      </>
                    )}

                    {(user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && isPendingFinance && (
                      <>
                        <button
                          onClick={() => handleApproveByFinance(claim)}
                          disabled={processingClaimRef === (claim.claimReference || String(claim.id || ''))}
                          style={{
                            backgroundColor: '#059669',
                            color: '#ffffff',
                            border: 'none',
                            padding: '7px 14px',
                            borderRadius: '6px',
                            fontWeight: 700,
                            fontSize: '12px',
                            cursor: processingClaimRef === (claim.claimReference || String(claim.id || '')) ? 'not-allowed' : 'pointer',
                            opacity: processingClaimRef === (claim.claimReference || String(claim.id || '')) ? 0.7 : 1,
                            display: 'flex',
                            alignItems: 'center',
                            gap: '4px',
                            boxShadow: '0 1px 2px rgba(5,150,105,0.2)'
                          }}
                        >
                          {processingClaimRef === (claim.claimReference || String(claim.id || '')) ? 'Processing...' : '✓ Approve & Settle (Finance)'}
                        </button>
                        <button
                          onClick={() => handleRejectByFinance(claim)}
                          style={{
                            backgroundColor: '#fee2e2',
                            color: '#991b1b',
                            border: '1px solid #fecaca',
                            padding: '7px 12px',
                            borderRadius: '6px',
                            fontWeight: 600,
                            fontSize: '12px',
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            gap: '4px'
                          }}
                        >
                          ✕ Reject
                        </button>
                      </>
                    )}

                    <button
                      onClick={() => onSelectClaim(claim)}
                      style={{
                        backgroundColor: '#f1f5f9',
                        color: '#334155',
                        border: '1px solid #cbd5e1',
                        padding: '7px 12px',
                        borderRadius: '6px',
                        fontWeight: 600,
                        fontSize: '12px',
                        cursor: 'pointer'
                      }}
                    >
                      Review Claim
                    </button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

export default function HelpDesk(props: IHelpDeskProps): React.ReactElement {
  const [user, setUser] = React.useState<IUserInfo | null>(null);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [activeTab, setActiveTab] = React.useState<string>('Dashboard');

  React.useEffect(() => {
    const fetchUser = async (): Promise<void> => {
      try {
        const authService = new AuthService(props.context);
        const userInfo = await authService.getCurrentUserInfo();
        setUser(userInfo);
      } catch (error) {
        console.error("Failed to load user info", error);
      } finally {
        setLoading(false);
      }
    };
    fetchUser().catch(console.error);
  }, [props.context]);

  if (loading) {
    return <LoadingScreen />;
  }

  if (!user || user.role === UserRole.Unauthorized) {
    return (
      <div style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        height: '100vh',
        backgroundColor: '#f8fafc',
        fontFamily: 'Segoe UI, Tahoma, Geneva, Verdana, sans-serif',
        padding: '20px',
        textAlign: 'center'
      }}>
        <div style={{ fontSize: '64px', marginBottom: '20px' }}>🚫</div>
        <h1 style={{ color: '#0f172a', margin: '0 0 10px 0', fontSize: '28px', fontWeight: 700 }}>Access Denied</h1>
        <p style={{ color: '#475569', margin: '0 0 20px 0', fontSize: '16px', maxWidth: '480px', lineHeight: 1.6 }}>
          You do not have permission to access the IT Helpdesk application. Please contact your IT administrator to request group membership.
        </p>
      </div>
    );
  }

  const renderActiveTab = (): React.ReactElement => {
    switch (activeTab) {
      case 'Dashboard':
        if (user.role === UserRole.SuperAdmin) return <AdminDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        if (user.role === UserRole.ServiceDeskAgent) return <AgentDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        if (user.role === UserRole.PurchaseAdmin) return <PurchaseManagerDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        return <EndUserDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Tickets / IT Support':
        return <TicketsModule user={user} context={props.context} />;
      case 'Travel':
      case 'Travel Requests':
        return <TravelModule user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Expenses':
      case 'Expense Claims':
        if (sessionStorage.getItem('active_expense_travel_id')) {
          return <ExpenseModule user={user} context={props.context} onNavigate={setActiveTab} />;
        }
        return (
          <ExpenseClaimsHub
            user={user}
            context={props.context}
            onNavigate={setActiveTab}
            onSelectClaim={(claim) => {
              sessionStorage.setItem('active_expense_mode', 'review');
              sessionStorage.setItem('active_expense_claim_ref', claim.claimReference || '');
              sessionStorage.setItem('active_expense_travel_id', claim.linkedTravel.travelId);
              sessionStorage.setItem('active_expense_travel_ref', claim.linkedTravel.travelReference);
              sessionStorage.setItem('active_expense_travel_destination', claim.linkedTravel.destination);
              sessionStorage.setItem('active_expense_travel_purpose', claim.linkedTravel.purpose);
              sessionStorage.setItem('active_expense_travel_currency', claim.linkedTravel.currency);
              sessionStorage.setItem('active_expense_travel_advance', String(claim.financials?.advanceDeducted || 0));
              setActiveTab('Expense Claims');
            }}
          />
        );
      case 'Purchase Requests':
        if (
          user.role === UserRole.EndUser ||
          user.role === UserRole.FinanceTeam ||
          user.role === UserRole.TravelPerson ||
          user.role === UserRole.ReportingManager ||
          user.role === UserRole.ProjectManager ||
          user.role === UserRole.HR
        ) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: You do not have permissions to access Purchase Requests.</div>;
        }
        return <PurchaseRequestsModule user={user} context={props.context} />;
      case 'Upload Quote':
        if (user.role !== UserRole.PurchasePerson) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Purchase Persons can access this feature.</div>;
        }
        return <UploadQuoteModule user={user} context={props.context} />;
      case 'Close Purchase':
        if (user.role !== UserRole.PurchasePerson) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Purchase Persons can access this feature.</div>;
        }
        return <ClosePurchaseModule user={user} context={props.context} />;
      case 'Reports':
        if (user.role !== UserRole.SuperAdmin && user.role !== UserRole.PurchaseAdmin) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: You do not have permissions to access Reports.</div>;
        }
        return <ReportsModule context={props.context} user={user} />;
      case 'Settings':
        if (user.role !== UserRole.SuperAdmin) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Super Admins can access Settings.</div>;
        }
        return <SettingsModule context={props.context} />;
      case 'FAQs':
        return <FAQsModule context={props.context} user={user} />;
      default:
        return <div>Module not found.</div>;
    }
  };

  const handleSidebarTabChange = (tab: string): void => {
    if (tab === 'Expense Claims' || tab === 'Expenses') {
      sessionStorage.removeItem('active_expense_travel_id');
      sessionStorage.removeItem('active_expense_mode');
      sessionStorage.removeItem('active_expense_claim_ref');
    }
    setActiveTab(tab);
  };

  return (
    <AppLayout user={user} activeTab={activeTab} onTabChange={handleSidebarTabChange} context={props.context}>
      {renderActiveTab()}
    </AppLayout>
  );
}
