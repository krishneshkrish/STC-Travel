import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { ExpenseFinanceService } from '../services/ExpenseFinanceService';
import { FinanceExpenseListView } from './FinanceExpenseListView';
import { FinanceExpenseDetailView } from './FinanceExpenseDetailView';

export interface IFinanceExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

interface IToastItem {
  id: number;
  message: string;
  type: 'success' | 'error' | 'info';
}

export const FinanceExpenseModule: React.FC<IFinanceExpenseModuleProps> = ({ user, context }) => {
  const financeService = React.useMemo(() => new ExpenseFinanceService(context), [context]);

  const [viewState, setViewState] = React.useState<'list' | 'detail'>('list');
  const [claims, setClaims] = React.useState<IExpensePayload[]>([]);
  const [selectedClaim, setSelectedClaim] = React.useState<IExpensePayload | null>(null);
  const [linkedTravel, setLinkedTravel] = React.useState<ITravelRequest | null>(null);

  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [isRefreshing, setIsRefreshing] = React.useState<boolean>(false);
  const [isSubmittingAction, setIsSubmittingAction] = React.useState<boolean>(false);
  const [toasts, setToasts] = React.useState<IToastItem[]>([]);

  const selectedRef = React.useRef<IExpensePayload | null>(null);
  React.useEffect(() => {
    selectedRef.current = selectedClaim;
  }, [selectedClaim]);

  const addToast = React.useCallback((message: string, type: 'success' | 'error' | 'info' = 'success'): void => {
    const id = Date.now();
    setToasts(prev => [...prev, { id, message, type }]);
    window.setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4500);
  }, []);

  const loadList = React.useCallback(async (silent: boolean = false): Promise<void> => {
    if (!silent) setIsLoading(true);
    try {
      const list = await financeService.loadAllExpenseClaims();
      setClaims(list);

      if (selectedRef.current) {
        const curRef = selectedRef.current.claimReference;
        const match = list.find(c => c.claimReference === curRef);
        if (match && match.status !== selectedRef.current.status) {
          setSelectedClaim(match);
        }
      }
    } catch (err: any) {
      console.error('[FinanceExpenseModule] Failed to load claims:', err);
      if (!silent) {
        addToast(err?.message || 'Failed to load expense claims.', 'error');
      }
    } finally {
      if (!silent) setIsLoading(false);
    }
  }, [financeService, addToast]);

  const loadDetailContext = React.useCallback(async (claim: IExpensePayload): Promise<void> => {
    try {
      const bundle = await financeService.loadClaimDetailContext(claim);
      setSelectedClaim(bundle.claim);
      setLinkedTravel(bundle.linkedTravel);
    } catch (err) {
      console.warn('[FinanceExpenseModule] Could not load claim detail context:', err);
    }
  }, [financeService]);

  React.useEffect(() => {
    loadList(false).catch(console.error);
  }, [loadList]);

  React.useEffect(() => {
    if (isSubmittingAction) return;
    const timer = window.setInterval(() => {
      loadList(true).catch(console.warn);
    }, 10000);
    return () => {
      window.clearInterval(timer);
    };
  }, [loadList, isSubmittingAction]);

  const handleSelectClaim = (claim: IExpensePayload): void => {
    setSelectedClaim(claim);
    setLinkedTravel(null);
    setViewState('detail');
    loadDetailContext(claim).catch(console.error);
  };

  const handleRefresh = async (): Promise<void> => {
    setIsRefreshing(true);
    try {
      await loadList(true);
      if (viewState === 'detail' && selectedClaim) {
        await loadDetailContext(selectedClaim);
      }
      addToast('Expense claims refreshed.', 'info');
    } finally {
      setIsRefreshing(false);
    }
  };

  const handleApprove = async (remarks: string): Promise<void> => {
    if (!selectedClaim) return;
    setIsSubmittingAction(true);
    try {
      const updated = await financeService.approveToReportingManager({
        claim: selectedClaim,
        remarks,
        actorName: user.displayName || user.role,
        actorEmail: user.email || '',
        actorRole: user.role
      });
      setSelectedClaim(updated);
      setClaims(prev => prev.map(c => (c.claimReference === updated.claimReference ? updated : c)));
      addToast(`Approved ${updated.claimReference} → ${updated.status}.`, 'success');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleReject = async (reason: string): Promise<void> => {
    if (!selectedClaim) return;
    setIsSubmittingAction(true);
    try {
      const updated = await financeService.rejectClaim({
        claim: selectedClaim,
        reason,
        actorName: user.displayName || user.role,
        actorEmail: user.email || '',
        actorRole: user.role
      });
      setSelectedClaim(updated);
      setClaims(prev => prev.map(c => (c.claimReference === updated.claimReference ? updated : c)));
      addToast(`Rejected expense claim ${updated.claimReference}.`, 'info');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleSettle = async (settlementReference: string, remarks: string): Promise<void> => {
    if (!selectedClaim) return;
    setIsSubmittingAction(true);
    try {
      const updated = await financeService.recordSettlement({
        claim: selectedClaim,
        settlementReference,
        remarks,
        actorName: user.displayName || 'Finance Team',
        actorEmail: user.email || ''
      });
      setSelectedClaim(updated);
      setClaims(prev => prev.map(c => (c.claimReference === updated.claimReference ? updated : c)));
      addToast(`Recorded settlement for ${updated.claimReference} (Settled).`, 'success');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  return (
    <div>
      {toasts.length > 0 && (
        <div style={{ position: 'fixed', top: '24px', right: '24px', zIndex: 99999, display: 'flex', flexDirection: 'column', gap: '8px' }}>
          {toasts.map(t => (
            <div
              key={t.id}
              style={{
                padding: '12px 18px',
                borderRadius: '8px',
                backgroundColor: t.type === 'success' ? '#065f46' : t.type === 'error' ? '#991b1b' : '#1e3a8a',
                color: '#ffffff',
                fontSize: '13px',
                fontWeight: 600,
                boxShadow: '0 4px 12px rgba(0,0,0,0.15)',
                display: 'flex',
                alignItems: 'center',
                gap: '8px'
              }}
            >
              <span>{t.type === 'success' ? '✅' : t.type === 'error' ? '❌' : 'ℹ️'}</span>
              <span>{t.message}</span>
            </div>
          ))}
        </div>
      )}

      {viewState === 'detail' && selectedClaim ? (
        <FinanceExpenseDetailView
          user={user}
          claim={selectedClaim}
          linkedTravel={linkedTravel}
          financeService={financeService}
          isRefreshing={isRefreshing}
          isSubmittingAction={isSubmittingAction}
          onRefresh={() => { void handleRefresh(); }}
          onBack={() => {
            setViewState('list');
            loadList(true).catch(console.warn);
          }}
          onApprove={handleApprove}
          onReject={handleReject}
          onSettle={handleSettle}
        />
      ) : (
        <FinanceExpenseListView
          userRole={user.role}
          claims={claims}
          isLoading={isLoading}
          isRefreshing={isRefreshing}
          onRefresh={() => { void handleRefresh(); }}
          onSelectClaim={handleSelectClaim}
        />
      )}
    </div>
  );
};
