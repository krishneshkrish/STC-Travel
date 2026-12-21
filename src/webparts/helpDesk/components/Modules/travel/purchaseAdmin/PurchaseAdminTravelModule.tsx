import * as React from 'react';
import styles from '../../../wireframe.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  IStaleStatusError,
  TravelPurchaseAdminService
} from '../services/TravelPurchaseAdminService';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem
} from '../types/travelTypes';
import { PurchaseAdminTravelListView } from './PurchaseAdminTravelListView';
import { PurchaseAdminTravelDetailView } from './PurchaseAdminTravelDetailView';

export interface IPurchaseAdminTravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

interface IToastItem {
  id: number;
  message: string;
  type: 'success' | 'error' | 'info';
}

export const PurchaseAdminTravelModule: React.FC<IPurchaseAdminTravelModuleProps> = ({
  user,
  context
}) => {
  const paService = React.useMemo(
    () => new TravelPurchaseAdminService(context),
    [context]
  );

  const [viewState, setViewState] = React.useState<'list' | 'detail'>('list');
  const [requests, setRequests] = React.useState<ITravelRequest[]>([]);
  const [selectedTravel, setSelectedTravel] = React.useState<ITravelRequest | null>(null);
  const [attachments, setAttachments] = React.useState<ITravelAttachment[]>([]);
  const [transactions, setTransactions] = React.useState<ITravelTransactionItem[]>([]);
  const [conversations, setConversations] = React.useState<ITravelConversationItem[]>([]);

  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [isLoadingExtra, setIsLoadingExtra] = React.useState<boolean>(false);
  const [isRefreshing, setIsRefreshing] = React.useState<boolean>(false);
  const [isSubmittingAction, setIsSubmittingAction] = React.useState<boolean>(false);
  const [toasts, setToasts] = React.useState<IToastItem[]>([]);

  const selectedTravelRef = React.useRef<ITravelRequest | null>(null);

  React.useEffect(() => {
    selectedTravelRef.current = selectedTravel;
  }, [selectedTravel]);

  const addToast = React.useCallback(
    (message: string, type: 'success' | 'error' | 'info' = 'success'): void => {
      const id = Date.now() + Math.floor(Math.random() * 1000);
      setToasts(prev => [...prev, { id, message, type }]);
      window.setTimeout(() => {
        setToasts(prev => prev.filter(t => t.id !== id));
      }, 4500);
    },
    []
  );

  const loadList = React.useCallback(
    async (silent: boolean = false): Promise<void> => {
      if (!silent) setIsLoading(true);
      try {
        const list = await paService.loadAllTravelRequests(user.email);
        setRequests(list);

        if (selectedTravelRef.current) {
          const curId = String(selectedTravelRef.current.id);
          const match = list.find(r => String(r.id) === curId);
          if (match && match.status !== selectedTravelRef.current.status) {
            setSelectedTravel(match);
          }
        }
      } catch (err: any) {
        console.error('[PurchaseAdminTravelModule] Failed to load travel requests:', err);
        if (!silent) {
          addToast(
            err?.message || 'Failed to load travel requests from SharePoint.',
            'error'
          );
        }
      } finally {
        if (!silent) setIsLoading(false);
      }
    },
    [paService, user.email, addToast]
  );

  const loadDetailExtras = React.useCallback(
    async (travel: ITravelRequest): Promise<void> => {
      setIsLoadingExtra(true);
      try {
        const bundle = await paService.loadTravelDetail(
          travel.id,
          travel.travelNumber
        );

        if (bundle.travel) {
          setSelectedTravel(bundle.travel);
          setRequests(prev =>
            prev.map(r =>
              String(r.id) === String(bundle.travel!.id) ? bundle.travel! : r
            )
          );
        }

        setAttachments(bundle.attachments);
        setTransactions(bundle.transactions);
        setConversations(bundle.conversations);
      } catch (err) {
        console.error('[PurchaseAdminTravelModule] Failed to load detail extras:', err);
      } finally {
        setIsLoadingExtra(false);
      }
    },
    [paService]
  );

  React.useEffect(() => {
    loadList(false).catch(console.error);
  }, [loadList]);

  React.useEffect(() => {
    if (isSubmittingAction) return;
    const timer = window.setInterval(() => {
      loadList(true).catch(console.warn);
    }, 10000);
    return () => window.clearInterval(timer);
  }, [loadList, isSubmittingAction]);

  const handleSelectTravel = (travel: ITravelRequest): void => {
    setSelectedTravel(travel);
    setViewState('detail');
    loadDetailExtras(travel).catch(console.error);
  };

  const handleManualRefresh = async (): Promise<void> => {
    setIsRefreshing(true);
    try {
      await loadList(true);
      if (viewState === 'detail' && selectedTravel) {
        await loadDetailExtras(selectedTravel);
      }
      addToast('SharePoint data refreshed.', 'info');
    } finally {
      setIsRefreshing(false);
    }
  };

  const handleStaleOrError = async (err: any, fallbackMsg: string): Promise<void> => {
    if (err && (err as IStaleStatusError).isStaleStatus) {
      const latest = (err as IStaleStatusError).latestTravel;
      setSelectedTravel(latest);
      await loadList(true);
      await loadDetailExtras(latest);
      addToast(err.message, 'error');
      throw err;
    }

    const msg = err?.message || fallbackMsg;
    addToast(msg, 'error');
    throw err;
  };

  const handleApprove = async (remarks: string): Promise<void> => {
    if (!selectedTravel) return;
    setIsSubmittingAction(true);
    try {
      const updated = await paService.approveTravelRequest({
        travel: selectedTravel,
        remarks,
        actorName: user.displayName || 'Purchase Admin',
        actorEmail: user.email || '',
        actorRole: user.role
      });

      setSelectedTravel(updated);
      await Promise.all([loadList(true), loadDetailExtras(updated)]);

      addToast(
        `Approved ${updated.travelNumber}. Status set to "Admin Approved" (awaiting Travel Desk MD Approval).`,
        'success'
      );
    } catch (err: any) {
      await handleStaleOrError(err, 'Failed to approve travel request.');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleReject = async (reason: string): Promise<void> => {
    if (!selectedTravel) return;
    setIsSubmittingAction(true);
    try {
      const updated = await paService.rejectTravelRequest({
        travel: selectedTravel,
        reason,
        actorName: user.displayName || 'Purchase Admin',
        actorEmail: user.email || '',
        actorRole: user.role
      });

      setSelectedTravel(updated);
      await Promise.all([loadList(true), loadDetailExtras(updated)]);

      addToast(`Rejected ${updated.travelNumber}. Status set to "Rejected".`, 'success');
    } catch (err: any) {
      await handleStaleOrError(err, 'Failed to reject travel request.');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleAddComment = async (comment: string): Promise<void> => {
    if (!selectedTravel) return;
    try {
      const updated = await paService.addComment(selectedTravel.id, comment);
      setConversations(updated);
      addToast('Comment posted.', 'success');
    } catch (err: any) {
      addToast(err?.message || 'Failed to post comment.', 'error');
    }
  };

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto', width: '100%' }}>
      {/* Toast Notifications */}
      {toasts.length > 0 && (
        <div className={styles.toastContainer}>
          {toasts.map(toast => (
            <div
              key={toast.id}
              className={`${styles.toast} ${
                toast.type === 'success'
                  ? styles.toastSuccess
                  : toast.type === 'error'
                  ? styles.toastError
                  : ''
              }`}
            >
              <span>{toast.type === 'success' ? '✅' : toast.type === 'error' ? '❌' : 'ℹ️'}</span>
              <span>{toast.message}</span>
            </div>
          ))}
        </div>
      )}

      {viewState === 'detail' && selectedTravel ? (
        <PurchaseAdminTravelDetailView
          user={user}
          travel={selectedTravel}
          attachments={attachments}
          transactions={transactions}
          conversations={conversations}
          isLoadingExtra={isLoadingExtra}
          isRefreshing={isRefreshing}
          isSubmittingAction={isSubmittingAction}
          onRefresh={() => {
            void handleManualRefresh();
          }}
          onBack={() => {
            setViewState('list');
            loadList(true).catch(console.warn);
          }}
          onApprove={handleApprove}
          onReject={handleReject}
          onAddComment={handleAddComment}
        />
      ) : (
        <PurchaseAdminTravelListView
          requests={requests}
          isLoading={isLoading}
          isRefreshing={isRefreshing}
          onRefresh={() => {
            void handleManualRefresh();
          }}
          onSelectTravel={handleSelectTravel}
        />
      )}
    </div>
  );
};
