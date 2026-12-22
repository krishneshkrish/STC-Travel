import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { TravelSPService } from '../../../services/TravelSPService';
import { UserRole } from '../../../services/RoleHelper';
import { ITravelRequestExt } from '../../../types/travel';
import { ITravelTransactionItem } from './types/travelTypes';
import { TravelStatusTimeline } from './components/TravelStatusTimeline';
import { TravelAuditTrail } from './components/TravelAuditTrail';
import { GroupEmployeesDetail } from './components/GroupEmployeesDetail';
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
  const currency = request.currency || 'INR';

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
        <div>
          <div className={styles.cardPad}>
            <strong style={{ fontSize: '14px', display: 'block', marginBottom: '10px' }}>
              Travel Requisition Details
            </strong>
            <div className={styles.kekaBox} style={{ fontSize: '12.5px', marginBottom: 0 }}>
              <div className={styles.formGrid2} style={{ gap: '8px', marginBottom: 0 }}>
                <div>
                  <span style={{ color: '#64748b' }}>Requested By:</span>{' '}
                  <strong>{request.requestedBy}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Dept / DU / BU:</span>{' '}
                  <strong>
                    {request.department} / {request.du || '-'} / {request.businessUnit || '-'}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Trip Type:</span>{' '}
                  <strong>{request.tripType}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Type of Travel:</span>{' '}
                  <strong>{typeOfTravel}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Route:</span>{' '}
                  <strong>
                    {request.origin || '-'} &rarr; {request.destination}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Mode:</span>{' '}
                  <strong>{request.modeOfTransport}</strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Dates:</span>{' '}
                  <strong>
                    {request.departureDate} to {request.returnDate}
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Project:</span>{' '}
                  <strong>
                    {request.projectName || '-'} ({request.projectCode || '-'})
                  </strong>
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Anticipated Cost:</span>{' '}
                  <strong>
                    {currency} {Number(request.anticipatedCost || 0).toLocaleString('en-IN')}
                  </strong>
                  {request.originalAnticipatedCost !== undefined &&
                    request.originalAnticipatedCost !== request.anticipatedCost && (
                      <span
                        style={{
                          marginLeft: '6px',
                          fontSize: '11px',
                          color: '#64748b',
                          textDecoration: 'line-through'
                        }}
                      >
                        {currency} {Number(request.originalAnticipatedCost).toLocaleString('en-IN')}
                      </span>
                    )}
                </div>
                <div>
                  <span style={{ color: '#64748b' }}>Travel Advance Cost:</span>{' '}
                  <strong>
                    INR {Number(request.advanceAmount || 0).toLocaleString('en-IN')}
                  </strong>
                  {request.originalAdvanceAmount !== undefined &&
                    request.originalAdvanceAmount !== request.advanceAmount && (
                      <span
                        style={{
                          marginLeft: '6px',
                          fontSize: '11px',
                          color: '#64748b',
                          textDecoration: 'line-through'
                        }}
                      >
                        INR {Number(request.originalAdvanceAmount).toLocaleString('en-IN')}
                      </span>
                    )}
                </div>
                {request.tripType === 'International' && (
                  <div>
                    <span style={{ color: '#64748b' }}>Total Cost (Read-Only):</span>{' '}
                    <strong>
                      {currency}{' '}
                      {Number(request.totalCost || 0).toLocaleString('en-IN')}
                    </strong>
                  </div>
                )}
                <div>
                  <span style={{ color: '#64748b' }}>Reporting Manager:</span>{' '}
                  <strong>{request.reportingManager || '-'}</strong>
                </div>
              </div>

              <div style={{ marginTop: '8px' }}>
                <span style={{ color: '#64748b' }}>Purpose:</span> {request.purpose}
              </div>

              <GroupEmployeesDetail
                raisedMode={request.raisedMode}
                onBehalfEmployee={request.onBehalfEmployee}
                groupEmployees={
                  request.groupEmployees && request.groupEmployees.length > 0
                    ? JSON.stringify(request.groupEmployees)
                    : undefined
                }
                style={{ marginTop: '10px', paddingTop: '10px', borderTop: '1px solid #e2e8f0' }}
              />

              {request.hrDocuments && request.hrDocuments.length > 0 && (
                <div style={{ marginTop: '8px' }}>
                  <span style={{ color: '#64748b' }}>HR Supporting Docs:</span>{' '}
                  <strong>{request.hrDocuments.join(', ')}</strong>
                </div>
              )}
            </div>
          </div>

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
