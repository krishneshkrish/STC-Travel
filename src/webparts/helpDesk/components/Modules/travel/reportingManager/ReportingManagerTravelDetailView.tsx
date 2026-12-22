import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { TravelSPService } from '../../../../services/TravelSPService';
import { ITravelRequestExt } from '../../../../types/travel';
import { ITravelTransactionItem } from '../types/travelTypes';
import { TravelStatusTimeline } from '../components/TravelStatusTimeline';
import { TravelAuditTrail } from '../components/TravelAuditTrail';
import { TravelRequisitionDetailsCard } from '../components/TravelRequisitionDetailsCard';
import { ReportingManagerPanel } from '../ReportingManagerPanel';
import styles from '../travel.module.scss';

export interface IReportingManagerTravelDetailViewProps {
  request: ITravelRequestExt;
  currentUser: IUserInfo;
  context: WebPartContext;
  onBack: () => void;
  onChanged: () => void;
  onRefresh?: () => Promise<void>;
}

export const ReportingManagerTravelDetailView: React.FC<IReportingManagerTravelDetailViewProps> = ({
  request,
  currentUser,
  context,
  onBack,
  onChanged,
  onRefresh
}) => {
  const [transactions, setTransactions] = React.useState<ITravelTransactionItem[]>([]);
  const [isLoadingTx, setIsLoadingTx] = React.useState<boolean>(false);
  const [isRefreshing, setIsRefreshing] = React.useState<boolean>(false);

  const loadTransactions = React.useCallback(async (): Promise<void> => {
    const spService = new TravelSPService(context);
    setIsLoadingTx(true);
    try {
      const items = await spService.getTravelTransactions(request.id, request.travelNumber);
      if (Array.isArray(items)) {
        setTransactions(items as ITravelTransactionItem[]);
      }
    } catch {
      setTransactions([]);
    } finally {
      setIsLoadingTx(false);
    }
  }, [context, request.id, request.travelNumber]);

  React.useEffect(() => {
    void loadTransactions();
  }, [loadTransactions, request.status]);

  const handleRefresh = async (): Promise<void> => {
    setIsRefreshing(true);
    try {
      await Promise.all([
        loadTransactions(),
        onRefresh ? onRefresh() : Promise.resolve()
      ]);
    } finally {
      setIsRefreshing(false);
    }
  };

  const typeOfTravel = request.typeOfTravel || request.travelType || 'Business';
  const normalizedRequest = React.useMemo(
    () => ({
      ...request,
      hrDocuments: Array.isArray(request.hrDocuments)
        ? request.hrDocuments.join(',')
        : request.hrDocuments,
      groupEmployees:
        request.groupEmployees && request.groupEmployees.length > 0
          ? JSON.stringify(request.groupEmployees)
          : undefined
    }),
    [request]
  );

  return (
    <div>
      <div className={styles.pageHeader}>
        <div>
          <h2 className={styles.pageTitle}>
            Travel Request: {request.travelNumber || request.title}
          </h2>
          <p className={styles.pageSub}>
            Trip: {request.tripType} &bull; Type: {typeOfTravel} &bull; Mode:{' '}
            {request.raisedMode || 'Self'}
          </p>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <button
            type="button"
            className={styles.btnSecondary}
            disabled={isRefreshing || isLoadingTx}
            onClick={() => {
              void handleRefresh();
            }}
            style={{ cursor: isRefreshing || isLoadingTx ? 'wait' : 'pointer' }}
          >
            {isRefreshing || isLoadingTx ? 'Refreshing...' : '↻ Refresh'}
          </button>
          <button type="button" className={styles.btnSecondary} onClick={onBack}>
            &larr; Back to List
          </button>
        </div>
      </div>

      <div className={styles.detailGrid}>
        {/* Left Column: Requisition Details + Role Action + Audit Trail */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', minWidth: 0 }}>
          <TravelRequisitionDetailsCard travel={normalizedRequest} />

          <div className={styles.cardPad}>
            <strong style={{ fontSize: '14px', display: 'block', marginBottom: '10px' }}>
              Role Action ({currentUser.role})
            </strong>

            <ReportingManagerPanel
              request={request}
              currentUser={currentUser}
              context={context}
              onChanged={onChanged}
            />

            <strong style={{ fontSize: '12px', display: 'block', marginTop: '14px' }}>
              Audit Trail
            </strong>
            <TravelAuditTrail
              auditTrailRaw={request.auditTrail}
              transactions={transactions}
            />
          </div>
        </div>

        {/* Right Column: Standard Status Timeline */}
        <TravelStatusTimeline
          travel={normalizedRequest}
          transactions={transactions}
          isLoading={isLoadingTx}
        />
      </div>
    </div>
  );
};
