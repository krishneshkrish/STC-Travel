import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { TravelSPService } from '../../../services/TravelSPService';
import { UserRole } from '../../../services/RoleHelper';
import { ITravelRequestExt } from '../../../types/travel';
import { ITravelTransactionItem } from './types/travelTypes';
import { TravelStatusTimeline } from './components/TravelStatusTimeline';
import { TravelAuditTrail } from './components/TravelAuditTrail';
import { TravelRequisitionDetailsCard } from './components/TravelRequisitionDetailsCard';
import { TravelRoleActionRegistry } from './TravelRoleActionRegistry';
import styles from './travel.module.scss';

export interface ITravelDetailViewProps {
  request: ITravelRequestExt;
  currentUser: IUserInfo;
  context: WebPartContext;
  onBack: () => void;
  onChanged: () => void;
}

export const TravelDetailView: React.FC<ITravelDetailViewProps> = ({
  request,
  currentUser,
  context,
  onBack,
  onChanged
}) => {
  const [transactions, setTransactions] = React.useState<ITravelTransactionItem[]>([]);
  const [isLoadingTx, setIsLoadingTx] = React.useState<boolean>(false);

  React.useEffect(() => {
    let active = true;
    const spService = new TravelSPService(context);
    setIsLoadingTx(true);
    spService
      .getTravelTransactions(request.id, request.travelNumber)
      .then(items => {
        if (active && Array.isArray(items)) {
          setTransactions(items as ITravelTransactionItem[]);
        }
      })
      .catch(() => {
        if (active) setTransactions([]);
      })
      .finally(() => {
        if (active) setIsLoadingTx(false);
      });
    return () => {
      active = false;
    };
  }, [context, request.id, request.travelNumber, request.status]);

  const RoleActionPanel = TravelRoleActionRegistry.get(currentUser.role);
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
        <button type="button" className={styles.btnSecondary} onClick={onBack}>
          &larr; Back to List
        </button>
      </div>

      <div className={styles.detailGrid}>
        {/* Left Column: Requisition Details + Role Action + Audit Trail */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', minWidth: 0 }}>
          <TravelRequisitionDetailsCard travel={normalizedRequest} />

          <div className={styles.cardPad}>
            <strong style={{ fontSize: '14px', display: 'block', marginBottom: '10px' }}>
              Role Action ({currentUser.role})
            </strong>

            {RoleActionPanel ? (
              <RoleActionPanel
                request={request}
                currentUser={currentUser}
                onChanged={onChanged}
              />
            ) : currentUser.role === UserRole.ProjectManager ? (
              <div className={`${styles.alert} ${styles.alertInfo}`}>
                Project Manager view is read-only for existing requests.
              </div>
            ) : (
              <div className={`${styles.alert} ${styles.alertInfo}`}>
                No role action panel registered for <strong>{currentUser.role}</strong>.
              </div>
            )}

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
          travel={{
            ...request,
            hrDocuments: Array.isArray(request.hrDocuments)
              ? request.hrDocuments.join(',')
              : request.hrDocuments,
            groupEmployees: undefined
          }}
          transactions={transactions}
          isLoading={isLoadingTx}
        />
      </div>
    </div>
  );
};
