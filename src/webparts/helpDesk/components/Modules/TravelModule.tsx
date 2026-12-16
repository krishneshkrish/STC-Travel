import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { ITravelRequestExt } from '../../types/travel';
import { ReportingManagerService } from '../../services/travel/ReportingManagerService';
import { GroupTravelService } from '../../services/travel/GroupTravelService';
import { EmployeeDirectoryService } from '../../services/directory/EmployeeDirectoryService';
import { TravelRoleActionRegistry } from './travel/TravelRoleActionRegistry';
import { ReportingManagerPanel } from './travel/ReportingManagerPanel';
import { ReportingManagerQueue } from './travel/ReportingManagerQueue';
import { ProjectManagerView } from './travel/ProjectManagerView';
import { TravelDetailView } from './travel/TravelDetailView';
import styles from './travel/travel.module.scss';

export interface ITravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

const isLocalDev =
  typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';

export const TravelModule: React.FC<ITravelModuleProps> = ({ user, context }) => {
  const [activeUser, setActiveUser] = React.useState<IUserInfo>(user);
  const [requests, setRequests] = React.useState<ITravelRequestExt[]>([]);
  const [selectedRequest, setSelectedRequest] = React.useState<ITravelRequestExt | null>(null);
  const [loading, setLoading] = React.useState<boolean>(false);

  // Dev-only manager lookup state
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

  // --- INTEGRATION POINT: Register ReportingManager role action panel ---
  React.useEffect(() => {
    TravelRoleActionRegistry.register(UserRole.ReportingManager, (props) => (
      <ReportingManagerPanel {...props} context={context} />
    ));
  }, [context]);

  const loadRequests = React.useCallback(async () => {
    setLoading(true);
    try {
      if (activeUser.role === UserRole.ReportingManager) {
        const rmService = new ReportingManagerService(context);
        const list = await rmService.getReportingManagerQueue(activeUser);
        setRequests(list);
      } else if (activeUser.role === UserRole.ProjectManager) {
        const pmService = new GroupTravelService(context);
        const list = await pmService.getProjectManagerVisibleRequests(activeUser);
        setRequests(list);
      } else {
        setRequests([]);
      }
    } catch (err) {
      console.error('[TravelModule] Failed to load Travel Requests:', err);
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

  const handleDevManagerLookup = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    const q = managerQuery.trim();
    if (!q || lookupBusy) return;
    setLookupBusy(true);
    setLookupError(null);
    try {
      const dir = EmployeeDirectoryService.fromContext(context);
      let matched = null;
      if (q.indexOf('@') !== -1) {
        matched = await dir.getEmployeeProfile(q);
      } else {
        const results = await dir.searchEmployees(q);
        matched = results.length > 0 ? results[0] : null;
      }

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

  const showDevManagerSwitcher =
    isLocalDev &&
    (user.role === UserRole.ReportingManager || user.role === UserRole.ProjectManager);

  return (
    <div className={styles.travelContainer}>
      {showDevManagerSwitcher && (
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

      {selectedRequest ? (
        <TravelDetailView
          request={selectedRequest}
          currentUser={activeUser}
          context={context}
          onBack={() => setSelectedRequest(null)}
          onChanged={handleChanged}
        />
      ) : activeUser.role === UserRole.ReportingManager ? (
        <ReportingManagerQueue
          user={activeUser}
          context={context}
          requests={requests}
          loading={loading}
          onSelectRequest={setSelectedRequest}
          onRefresh={() => loadRequests().catch(console.error)}
        />
      ) : activeUser.role === UserRole.ProjectManager ? (
        <ProjectManagerView
          user={activeUser}
          context={context}
          requests={requests}
          loading={loading}
          onSelectRequest={setSelectedRequest}
          onCreated={() => loadRequests().catch(console.error)}
        />
      ) : (
        <div className={styles.cardPad}>
          <h2 className={styles.pageTitle}>Travel Requests</h2>
          <p className={styles.pageSub}>
            Role view for <strong>{activeUser.role}</strong> is owned by the parallel Travel team.
            Switch to <strong>Reporting Manager</strong> or <strong>Project Manager</strong> to
            test those flows.
          </p>
        </div>
      )}
    </div>
  );
};
