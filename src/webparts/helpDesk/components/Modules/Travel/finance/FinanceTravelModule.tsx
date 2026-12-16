import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { ITravelRequest } from '../../../../services/TravelSPService';
import { TravelFinanceService } from '../services/TravelFinanceService';
import {
    ITravelAttachment,
    ITravelConversationItem,
    ITravelTransactionItem
} from '../types/travelTypes';
import { FinanceTravelListView } from './FinanceTravelListView';
import { FinanceTravelDetailView } from './FinanceTravelDetailView';

export interface IFinanceTravelModuleProps {
    user: IUserInfo;
    context: WebPartContext;
}

interface IToastItem {
    id: number;
    message: string;
    type: 'success' | 'error' | 'info';
}

export const FinanceTravelModule: React.FC<IFinanceTravelModuleProps> = ({
    user,
    context
}) => {
    const financeService = React.useMemo(
        () => new TravelFinanceService(context),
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
        (
            message: string,
            type: 'success' | 'error' | 'info' = 'success'
        ): void => {
            const id = Date.now();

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
                const list = await financeService.loadAllTravelRequests(user.email);
                setRequests(list);

                if (selectedTravelRef.current) {
                    const curId = String(selectedTravelRef.current.id);
                    const match = list.find(r => String(r.id) === curId);

                    if (match && match.status !== selectedTravelRef.current.status) {
                        setSelectedTravel(match);
                    }
                }
            } catch (err: any) {
                console.error('[FinanceTravelModule] Failed to load travel requests:', err);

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
        [financeService, user.email, addToast]
    );

    const loadDetailExtras = React.useCallback(
        async (travel: ITravelRequest): Promise<void> => {
            setIsLoadingExtra(true);

            try {
                const bundle = await financeService.loadTravelDetail(
                    travel.id,
                    travel.travelNumber
                );

                if (bundle.travel) {
                    setSelectedTravel(bundle.travel);

                    setRequests(prev =>
                        prev.map(r =>
                            String(r.id) === String(bundle.travel!.id)
                                ? bundle.travel!
                                : r
                        )
                    );
                }

                setAttachments(bundle.attachments);
                setTransactions(bundle.transactions);
                setConversations(bundle.conversations);
            } catch (err) {
                console.error('[FinanceTravelModule] Failed to load detail extras:', err);
            } finally {
                setIsLoadingExtra(false);
            }
        },
        [financeService]
    );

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

    const handleApprove = async (remarks: string): Promise<void> => {
        if (!selectedTravel) return;

        setIsSubmittingAction(true);

        try {
            const updated = await financeService.approveAndForwardToPurchaseAdmin({
                travel: selectedTravel,
                remarks,
                actorName: user.displayName || 'Finance'
            });

            setSelectedTravel(updated);

            setRequests(prev =>
                prev.map(r =>
                    String(r.id) === String(updated.id) ? updated : r
                )
            );

            await loadDetailExtras(updated);

            addToast(
                `Approved ${updated.travelNumber} and forwarded it to Purchase Admin.`,
                'success'
            );
        } catch (err: any) {
            addToast(
                err?.message || 'Failed to approve and forward travel request.',
                'error'
            );
            throw err;
        } finally {
            setIsSubmittingAction(false);
        }
    };

    const handleReject = async (reason: string): Promise<void> => {
        if (!selectedTravel) return;

        setIsSubmittingAction(true);

        try {
            const updated = await financeService.rejectTravelRequest({
                travel: selectedTravel,
                reason,
                actorName: user.displayName || 'Finance'
            });

            setSelectedTravel(updated);

            setRequests(prev =>
                prev.map(r =>
                    String(r.id) === String(updated.id) ? updated : r
                )
            );

            await loadDetailExtras(updated);

            addToast(
                `Rejected travel request ${updated.travelNumber}.`,
                'info'
            );
        } catch (err: any) {
            addToast(
                err?.message || 'Failed to reject travel request.',
                'error'
            );
            throw err;
        } finally {
            setIsSubmittingAction(false);
        }
    };

    const handleAddComment = async (comment: string): Promise<void> => {
        if (!selectedTravel) return;

        try {
            const updatedConversations = await financeService.addComment(
                selectedTravel.id,
                comment
            );

            setConversations(updatedConversations);
            addToast('Comment posted.', 'info');
        } catch (err: any) {
            addToast(err?.message || 'Failed to post comment.', 'error');
            throw err;
        }
    };

    return (
        <div>
            {toasts.length > 0 && (
                <div
                    style={{
                        position: 'fixed',
                        top: '24px',
                        right: '24px',
                        zIndex: 99999,
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '8px'
                    }}
                >
                    {toasts.map(t => (
                        <div
                            key={t.id}
                            style={{
                                padding: '12px 18px',
                                borderRadius: '8px',
                                backgroundColor:
                                    t.type === 'success'
                                        ? '#065f46'
                                        : t.type === 'error'
                                            ? '#991b1b'
                                            : '#1e3a8a',
                                color: '#ffffff',
                                fontSize: '13px',
                                fontWeight: 600,
                                boxShadow: '0 4px 12px rgba(0,0,0,0.15)',
                                display: 'flex',
                                alignItems: 'center',
                                gap: '8px'
                            }}
                        >
                            <span>
                                {t.type === 'success'
                                    ? '✓'
                                    : t.type === 'error'
                                        ? '✕'
                                        : 'ℹ'}
                            </span>
                            <span>{t.message}</span>
                        </div>
                    ))}
                </div>
            )}

            {viewState === 'detail' && selectedTravel ? (
                <FinanceTravelDetailView
                    user={user}
                    travel={selectedTravel}
                    attachments={attachments}
                    transactions={transactions}
                    conversations={conversations}
                    isLoadingExtra={isLoadingExtra}
                    isRefreshing={isRefreshing}
                    isSubmittingAction={isSubmittingAction}
                    onRefresh={() => { void handleManualRefresh(); }}
                    onBack={() => {
                        setViewState('list');
                        loadList(true).catch(console.warn);
                    }}
                    onApprove={handleApprove}
                    onReject={handleReject}
                    onAddComment={handleAddComment}
                />
            ) : (
                <FinanceTravelListView
                    requests={requests}
                    isLoading={isLoading}
                    isRefreshing={isRefreshing}
                    onRefresh={() => { void handleManualRefresh(); }}
                    onSelectTravel={handleSelectTravel}
                />
            )}
        </div>
    );
};
