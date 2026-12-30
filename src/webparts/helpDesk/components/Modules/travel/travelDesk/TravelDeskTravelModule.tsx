import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { IProjectData, ITravelRequest } from '../../../../services/TravelSPService';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { TripType, TypeOfTravel } from '../../../../constants/travelStatuses';
import {
  ITravelSchemaCheckResult,
  TravelDeskService,
  doesExpenseClaimMatchTravel,
  isTravelApprovedForExpense
} from '../services/TravelDeskService';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem
} from '../types/travelTypes';
import { TravelDeskTravelListView } from './TravelDeskTravelListView';
import { TravelDeskTravelDetailView } from './TravelDeskTravelDetailView';
import styles from '../../../wireframe.module.scss';

export interface ITravelDeskTravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

interface IToastItem {
  id: number;
  message: string;
  type: 'success' | 'error' | 'info';
}

export const TravelDeskTravelModule: React.FC<ITravelDeskTravelModuleProps> = ({
  user,
  context,
  onNavigate
}) => {
  const deskService = React.useMemo(() => new TravelDeskService(context), [context]);

  const [viewState, setViewState] = React.useState<'list' | 'detail'>('list');
  const [requests, setRequests] = React.useState<ITravelRequest[]>([]);
  const [expenseClaims, setExpenseClaims] = React.useState<IExpensePayload[]>([]);
  const [projects, setProjects] = React.useState<IProjectData[]>([]);
  const [schemaStatus, setSchemaStatus] = React.useState<ITravelSchemaCheckResult | null>(null);
  const [expenseCheckError, setExpenseCheckError] = React.useState<string | null>(null);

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

  const addToast = React.useCallback((message: string, type: 'success' | 'error' | 'info' = 'success'): void => {
    const id = Date.now() + Math.floor(Math.random() * 1000);
    setToasts(prev => [...prev, { id, message, type }]);
    window.setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4500);
  }, []);

  const refreshClaims = React.useCallback(async (): Promise<void> => {
    try {
      const claims = await deskService.loadExpenseClaimsStrict();
      setExpenseClaims(claims);
      setExpenseCheckError(null);
    } catch (err: any) {
      setExpenseCheckError(
        err?.message ||
          'Unable to verify SharePoint expense claims. Cancellation is blocked until expense status can be verified.'
      );
    }
  }, [deskService]);

  const loadList = React.useCallback(
    async (silent: boolean = false): Promise<void> => {
      if (!silent) setIsLoading(true);
      try {
        const schema = await deskService.inspectTravelRequestSchema().catch((err: Error) => {
          console.error('[TravelDeskTravelModule] Schema inspection failed:', err);
          if (!silent) addToast(err.message || 'Failed to inspect SharePoint TravelRequest schema.', 'error');
          return null;
        });
        if (schema) {
          setSchemaStatus(schema);
        }

        const [list] = await Promise.all([
          deskService.loadTravelDeskRequests(user, schema || undefined),
          refreshClaims()
        ]);
        setRequests(list);

        if (selectedTravelRef.current) {
          const curId = String(selectedTravelRef.current.id);
          const match = list.find(r => String(r.id) === curId);
          if (match && match.status !== selectedTravelRef.current.status) {
            setSelectedTravel(match);
          }
        }
      } catch (err: any) {
        console.error('[TravelDeskTravelModule] Failed to load travel requests:', err);
        if (!silent) {
          addToast(err?.message || 'Failed to load travel requests from SharePoint.', 'error');
        }
      } finally {
        if (!silent) setIsLoading(false);
      }
    },
    [deskService, user, refreshClaims, addToast]
  );

  const loadDetailExtras = React.useCallback(
    async (travel: ITravelRequest): Promise<void> => {
      setIsLoadingExtra(true);
      try {
        const [bundle] = await Promise.all([
          deskService.loadTravelDetail(travel.id, travel.travelNumber, schemaStatus || undefined),
          refreshClaims()
        ]);
        if (bundle.travel) {
          setSelectedTravel(bundle.travel);
          setRequests(prev =>
            prev.map(r => (String(r.id) === String(bundle.travel!.id) ? bundle.travel! : r))
          );
        }
        setAttachments(bundle.attachments);
        setTransactions(bundle.transactions);
        setConversations(bundle.conversations);
      } catch (err) {
        console.error('[TravelDeskTravelModule] Failed to load detail extras:', err);
      } finally {
        setIsLoadingExtra(false);
      }
    },
    [deskService, schemaStatus, refreshClaims]
  );

  React.useEffect(() => {
    loadList(false).catch(console.error);
    deskService
      .getProjectDataList()
      .then(list => {
        if (Array.isArray(list)) setProjects(list);
      })
      .catch(() => {
        /* ignore */
      });

    const onClaimUpdate = (): void => {
      refreshClaims().catch(() => {
        /* ignore */
      });
    };
    window.addEventListener('nest_expense_claim_updated', onClaimUpdate);
    return () => {
      window.removeEventListener('nest_expense_claim_updated', onClaimUpdate);
    };
  }, [loadList, deskService, refreshClaims]);

  React.useEffect(() => {
    if (isSubmittingAction) return;
    const timer = window.setInterval(() => {
      loadList(true).catch(console.warn);
    }, 10000);
    return () => {
      window.clearInterval(timer);
    };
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

  const handleCreateRequest = async (params: {
    mode: 'Self' | 'OnBehalf';
    payload: {
      requestedBy: string;
      employeeName: string;
      employeeId: string;
      designation: string;
      department: string;
      du: string;
      businessUnit: string;
      reportingManager: string;
      reportingManagerEmail?: string;
      projectName: string;
      projectCode: string;
      subproject: string;
      travelType: TypeOfTravel;
      typeOfTravel: TypeOfTravel;
      tripType: TripType;
      modeOfTransport: string;
      travelClass: string;
      origin: string;
      destination: string;
      departureDate: string;
      returnDate: string;
      purpose: string;
      travelArrangedByCompany: boolean;
      accommodationArrangedByCompany: boolean;
      travelAdvanceRequired: boolean;
      advanceAmount: number;
      anticipatedCost: number;
      estimatedCost: number;
      totalCost?: number;
      forexExchange: string;
      currency: string;
      onBehalfEmployee?: string;
      onBehalfNote?: string;
    };
  }): Promise<void> => {
    setIsSubmittingAction(true);
    try {
      const created = await deskService.createTravelRequestAsTravelDesk({
        mode: params.mode,
        input: params.payload,
        actor: user
      });
      addToast(
        `${params.mode === 'OnBehalf' ? 'On-Behalf' : 'Travel'} request ${created.travelNumber} submitted (${created.status}).`,
        'success'
      );
      await loadList(true);
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleSetMdApproval = async (): Promise<void> => {
    if (!selectedTravel) return;
    setIsSubmittingAction(true);
    try {
      const updated = await deskService.setStatusToMdApproval({
        travel: selectedTravel,
        actor: user
      });
      setSelectedTravel(updated);
      setRequests(prev => prev.map(r => (String(r.id) === String(updated.id) ? updated : r)));
      await loadDetailExtras(updated);
      addToast(`${updated.travelNumber} marked Approved (MD Approval complete).`, 'success');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleCancelRequest = async (reason: string, isOwnEndUserCancel: boolean): Promise<void> => {
    if (!selectedTravel) return;
    setIsSubmittingAction(true);
    try {
      const updated = await deskService.cancelTravelRequest({
        travel: selectedTravel,
        reason,
        actor: user,
        isOwnEndUserCancel
      });
      setSelectedTravel(updated);
      setRequests(prev => prev.map(r => (String(r.id) === String(updated.id) ? updated : r)));
      await loadDetailExtras(updated);
      addToast(`Cancelled travel request ${updated.travelNumber}.`, 'info');
    } finally {
      setIsSubmittingAction(false);
    }
  };

  const handleAddExpense = (travel: ITravelRequest): void => {
    if (!isTravelApprovedForExpense(travel.status)) {
      addToast('Expense claims can only be added for Approved travel requests.', 'error');
      return;
    }

    try {
      sessionStorage.setItem('active_expense_travel_id', String(travel.id));
      sessionStorage.setItem('active_expense_travel_ref', travel.travelNumber || travel.title || '');
      sessionStorage.setItem('active_expense_travel_destination', travel.destination || '');
      sessionStorage.setItem('active_expense_travel_origin', travel.origin || '');
      sessionStorage.setItem('active_expense_travel_purpose', travel.purpose || '');
      sessionStorage.setItem('active_expense_travel_currency', travel.forexExchange || travel.currency || 'INR');
      sessionStorage.setItem('active_expense_travel_advance', String(travel.advanceAmount || 0));
      sessionStorage.setItem('active_expense_travel_status', travel.status || '');
      sessionStorage.setItem('active_expense_travel_type', travel.typeOfTravel || travel.travelType || '');
      sessionStorage.setItem('active_expense_trip_type', travel.tripType || '');
      sessionStorage.setItem('active_expense_employee_name', travel.requestedBy || travel.employeeName || user.displayName || '');
      sessionStorage.setItem('active_expense_employee_email', travel.authorEmail || user.email || '');
      sessionStorage.setItem('active_expense_employee_department', travel.department || user.department || '');
    } catch (err) {
      console.warn('[TravelDeskTravelModule] sessionStorage error while linking expense:', err);
    }

    if (onNavigate) {
      onNavigate('Expenses');
    } else {
      addToast(`Linked travel request ${travel.travelNumber}. Open Expense Claims tab to continue.`, 'info');
    }
  };

  const handleAddComment = async (comment: string): Promise<void> => {
    if (!selectedTravel) return;
    try {
      const updatedConvs = await deskService.addComment(
        selectedTravel.id,
        comment,
        user.displayName || 'Travel Desk'
      );
      setConversations(updatedConvs);
      addToast('Comment posted.', 'info');
    } catch (err: any) {
      addToast(err?.message || 'Failed to post comment.', 'error');
    }
  };

  const linkedExpenseForDetail = React.useMemo(() => {
    if (!selectedTravel) return null;
    return expenseClaims.find(c => doesExpenseClaimMatchTravel(c, selectedTravel)) || null;
  }, [selectedTravel, expenseClaims]);

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto', width: '100%' }}>
      {toasts.length > 0 && (
        <div className={styles.toastContainer}>
          {toasts.map(t => (
            <div
              key={t.id}
              className={`${styles.toast} ${
                t.type === 'success'
                  ? styles.toastSuccess
                  : t.type === 'error'
                  ? styles.toastError
                  : ''
              }`}
            >
              <span>{t.type === 'success' ? '\u2713' : t.type === 'error' ? '\u2715' : '\u2139'}</span>
              <span>{t.message}</span>
            </div>
          ))}
        </div>
      )}

      {viewState === 'detail' && selectedTravel ? (
        <TravelDeskTravelDetailView
          context={context}
          user={user}
          travel={selectedTravel}
          attachments={attachments}
          transactions={transactions}
          conversations={conversations}
          linkedExpense={linkedExpenseForDetail}
          expenseCheckError={expenseCheckError}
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
          onSetMdApproval={handleSetMdApproval}
          onCancelRequest={handleCancelRequest}
          onAddExpense={handleAddExpense}
          onAddComment={handleAddComment}
        />
      ) : (
        <TravelDeskTravelListView
          user={user}
          context={context}
          requests={requests}
          expenseClaims={expenseClaims}
          projects={projects}
          schemaStatus={schemaStatus}
          expenseCheckError={expenseCheckError}
          isLoading={isLoading}
          isRefreshing={isRefreshing}
          onRefresh={() => {
            void handleManualRefresh();
          }}
          onSelectTravel={handleSelectTravel}
          onAddExpense={handleAddExpense}
          onCreateRequest={handleCreateRequest}
        />
      )}
    </div>
  );
};
