import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { ITravelRequestExt } from '../../../../types/travel';
import { ReportingManagerService } from '../../../../services/travel/ReportingManagerService';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { TravelRoleActionRegistry } from '../TravelRoleActionRegistry';
import { ReportingManagerPanel } from '../ReportingManagerPanel';
import { ReportingManagerQueue } from '../ReportingManagerQueue';
import { ReportingManagerTravelDetailView } from './ReportingManagerTravelDetailView';
import { EndUserTravelModule } from '../endUser/EndUserTravelModule';
import styles from '../travel.module.scss';

export interface IReportingManagerTravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

const isLocalDev =
  typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';

export const ReportingManagerTravelModule: React.FC<IReportingManagerTravelModuleProps> = ({
  user,
  context,
  onNavigate
}) => {
  const [activeUser, setActiveUser] = React.useState<IUserInfo>(user);
  const [activeTab, setActiveTab] = React.useState<'approvals' | 'myRequests'>('approvals');
  const [requests, setRequests] = React.useState<ITravelRequestExt[]>([]);
  const [selectedRequest, setSelectedRequest] = React.useState<ITravelRequestExt | null>(null);
  const [loading, setLoading] = React.useState<boolean>(false);

  const [managerQuery, setManagerQuery] = React.useState<string>('');
  const [lookupBusy, setLookupBusy] = React.useState<boolean>(false);
  const [lookupSource, setLookupSource] = React.useState<string | null>(null);
  const [lookupError, setLookupError] = React.useState<string | null>(null);

  React.useEffect(() => {
    setActiveUser(user);
    setLookupSource(null);
    setLookupError(null);
    setManagerQuery('');
  }, [user]);

  React.useEffect(() => {
    TravelRoleActionRegistry.register(UserRole.ReportingManager, (props) => (
      <ReportingManagerPanel {...props} context={context} />
    ));
  }, [context]);

  const loadRequests = React.useCallback(async () => {
    setLoading(true);
    try {
      const rmService = new ReportingManagerService(context);
      const list = await rmService.getReportingManagerQueue(activeUser);
      setRequests(list);
    } catch (err) {
      console.error('[ReportingManagerTravelModule] Failed to load queue:', err);
    } finally {
      setLoading(false);
    }
  }, [context, activeUser]);

  React.useEffect(() => {
    loadRequests().catch(console.error);
  }, [loadRequests]);

  const handleChanged = (): void => {
    setSelectedRequest(null);
    loadRequests().catch(console.error);
  };

  const handleSelectRequest = (req: ITravelRequestExt): void => {
    setSelectedRequest(req);
    const rmService = new ReportingManagerService(context);
    rmService
      .getTravelRequestById(req.id, req.travelNumber)
      .then((fresh) => {
        if (fresh) {
          setSelectedRequest(fresh);
        }
      })
      .catch(console.error);
  };

  const handleDevManagerLookup = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    const q = managerQuery.trim();
    if (!q || lookupBusy) return;
    setLookupBusy(true);
    setLookupError(null);
    try {
      const dir = EmployeeDirectoryService.fromContext(context);
      const matched =
        q.indexOf('@') !== -1
          ? await dir.getEmployeeProfile(q)
          : (await dir.searchEmployees(q))[0] || null;
      if (!matched) {
        setLookupError('No matching manager found in Keka or Microsoft Graph.');
      } else {
        setActiveUser({
          ...user,
          displayName: matched.displayName || matched.email,
          email: matched.email,
          department: matched.department || user.department
        });
        setLookupSource(matched.source);
        setSelectedRequest(null);
      }
    } catch (err) {
      setLookupError((err as Error).message || 'Failed to look up manager.');
    } finally {
      setLookupBusy(false);
    }
  };

  return (
    <div className={styles.travelContainer}>
      {isLocalDev && (
        <form
          onSubmit={handleDevManagerLookup}
          style={{
            backgroundColor: '#fefce8',
            border: '1px solid #fde047',
            borderRadius: '8px',
            padding: '10px 14px',
            marginBottom: '16px',
            display: 'flex',
            flexWrap: 'wrap',
            gap: '8px',
            alignItems: 'center'
          }}
        >
          <strong style={{ fontSize: '12px', color: '#854d0e' }}>
            DEV Manager Switch ({user.role}):
          </strong>
          <input
            type="text"
            className={styles.formControl}
            style={{ maxWidth: '280px', padding: '6px 10px' }}
            placeholder="Type manager name or email..."
            value={managerQuery}
            onChange={(e) => setManagerQuery(e.target.value)}
            disabled={lookupBusy}
          />
          <button type="submit" className={styles.btnPrimary} disabled={lookupBusy}>
            {lookupBusy ? 'Searching...' : 'Load Dashboard'}
          </button>
          {activeUser.email !== user.email && (
            <button
              type="button"
              className={styles.btnSecondary}
              onClick={() => {
                setActiveUser(user);
                setLookupSource(null);
                setLookupError(null);
                setManagerQuery('');
                setSelectedRequest(null);
              }}
            >
              Reset
            </button>
          )}
          <span style={{ fontSize: '12px', color: '#475569' }}>
            Viewing as: <strong>{activeUser.displayName}</strong>
            {lookupSource ? ` (${lookupSource})` : ''}
          </span>
          {lookupError && (
            <span style={{ fontSize: '12px', color: '#dc2626', width: '100%' }}>
              {lookupError}
            </span>
          )}
        </form>
      )}

      <div
        style={{
          display: 'flex',
          gap: '8px',
          marginBottom: '16px',
          borderBottom: '1px solid #e2e8f0',
          paddingBottom: '10px'
        }}
      >
        <button
          type="button"
          onClick={() => setActiveTab('approvals')}
          style={{
            padding: '8px 16px',
            borderRadius: '6px',
            border: activeTab === 'approvals' ? '1px solid #2563eb' : '1px solid #cbd5e1',
            backgroundColor: activeTab === 'approvals' ? '#2563eb' : '#ffffff',
            color: activeTab === 'approvals' ? '#ffffff' : '#334155',
            fontWeight: 600,
            fontSize: '13px',
            cursor: 'pointer'
          }}
        >
          Team Approvals
        </button>
        <button
          type="button"
          onClick={() => {
            setSelectedRequest(null);
            setActiveTab('myRequests');
          }}
          style={{
            padding: '8px 16px',
            borderRadius: '6px',
            border: activeTab === 'myRequests' ? '1px solid #2563eb' : '1px solid #cbd5e1',
            backgroundColor: activeTab === 'myRequests' ? '#2563eb' : '#ffffff',
            color: activeTab === 'myRequests' ? '#ffffff' : '#334155',
            fontWeight: 600,
            fontSize: '13px',
            cursor: 'pointer'
          }}
        >
          My Travel Requests
        </button>
      </div>

      {activeTab === 'myRequests' ? (
        <EndUserTravelModule user={activeUser} context={context} onNavigate={onNavigate} />
      ) : selectedRequest ? (
        <ReportingManagerTravelDetailView
          request={selectedRequest}
          currentUser={activeUser}
          context={context}
          onBack={() => setSelectedRequest(null)}
          onChanged={handleChanged}
          onRefresh={async () => {
            const rmService = new ReportingManagerService(context);
            const [fresh] = await Promise.all([
              rmService.getTravelRequestById(selectedRequest.id, selectedRequest.travelNumber),
              loadRequests()
            ]);
            if (fresh) {
              setSelectedRequest(fresh);
            }
          }}
        />
      ) : (
        <ReportingManagerQueue
          user={activeUser}
          context={context}
          requests={requests}
          loading={loading}
          onSelectRequest={handleSelectRequest}
          onRefresh={() => loadRequests().catch(console.error)}
        />
      )}
    </div>
  );
};
