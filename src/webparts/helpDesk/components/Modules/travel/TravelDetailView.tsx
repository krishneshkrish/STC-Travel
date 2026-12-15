import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { UserRole } from '../../../services/RoleHelper';
import { parseAuditTrail } from '../../../services/AuditTrailHelper';
import { ITravelRequestExt } from '../../../types/travel';
import { StatusTimeline } from './StatusTimeline';
import { AuditTrailView } from './AuditTrailView';
import { TravelRoleActionRegistry } from './TravelRoleActionRegistry';
import { getStatusPillClass } from './ReportingManagerQueue';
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
  onBack,
  onChanged
}) => {
  const auditEntries = React.useMemo(
    () => parseAuditTrail(request.auditTrail),
    [request.auditTrail]
  );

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

              {request.groupEmployees && request.groupEmployees.length > 0 && (
                <div style={{ marginTop: '8px' }}>
                  <span style={{ color: '#64748b' }}>Group Employees:</span>{' '}
                  <strong>
                    {request.groupEmployees.map((e) => `${e.name} (${e.email})`).join(', ')}
                  </strong>
                </div>
              )}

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
            <AuditTrailView audit={auditEntries} />
          </div>
        </div>

        {/* Right Column: Flipkart-style Status Timeline */}
        <div className={styles.cardPad}>
          <div
            style={{
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              marginBottom: '14px',
              paddingBottom: '10px',
              borderBottom: '1px solid #e2e8f0'
            }}
          >
            <strong style={{ fontSize: '14px', color: '#0f172a' }}>Status Timeline</strong>
            <span className={`${styles.statusPill} ${getStatusPillClass(request.status)}`}>
              {request.status}
            </span>
          </div>
          <StatusTimeline
            status={request.status}
            tripType={request.tripType}
            typeOfTravel={typeOfTravel}
            audit={auditEntries}
          />
        </div>
      </div>
    </div>
  );
};
