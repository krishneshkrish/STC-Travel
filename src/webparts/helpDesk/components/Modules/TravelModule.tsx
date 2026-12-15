import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { ITravelRequestExt } from '../../types/travel';
import { ReportingManagerService } from '../../services/travel/ReportingManagerService';
import { GroupTravelService } from '../../services/travel/GroupTravelService';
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

export const TravelModule: React.FC<ITravelModuleProps> = ({ user, context }) => {
  const [requests, setRequests] = React.useState<ITravelRequestExt[]>([]);
  const [selectedRequest, setSelectedRequest] = React.useState<ITravelRequestExt | null>(null);
  const [loading, setLoading] = React.useState<boolean>(false);

  // --- INTEGRATION POINT: Register ReportingManager role action panel ---
  React.useEffect(() => {
    TravelRoleActionRegistry.register(UserRole.ReportingManager, (props) => (
      <ReportingManagerPanel {...props} context={context} />
    ));
  }, [context]);

  const loadRequests = React.useCallback(async () => {
    setLoading(true);
    try {
      if (user.role === UserRole.ReportingManager) {
        const rmService = new ReportingManagerService(context);
        const list = await rmService.getReportingManagerQueue(user);
        setRequests(list);
      } else if (user.role === UserRole.ProjectManager) {
        const pmService = new GroupTravelService(context);
        const list = await pmService.getProjectManagerVisibleRequests(user);
        setRequests(list);
      } else {
        setRequests([]);
      }
    } catch (err) {
      console.error('[TravelModule] Failed to load Travel Requests:', err);
    } finally {
      setLoading(false);
    }
  }, [context, user]);

  React.useEffect(() => {
    loadRequests().catch(console.error);
  }, [loadRequests]);

  const handleChanged = (): void => {
    setSelectedRequest(null);
    loadRequests().catch(console.error);
  };

  return (
    <div className={styles.travelContainer}>
      {selectedRequest ? (
        <TravelDetailView
          request={selectedRequest}
          currentUser={user}
          context={context}
          onBack={() => setSelectedRequest(null)}
          onChanged={handleChanged}
        />
      ) : user.role === UserRole.ReportingManager ? (
        <ReportingManagerQueue
          requests={requests}
          loading={loading}
          onSelectRequest={setSelectedRequest}
          onRefresh={() => loadRequests().catch(console.error)}
        />
      ) : user.role === UserRole.ProjectManager ? (
        <ProjectManagerView
          user={user}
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
            Role view for <strong>{user.role}</strong> is owned by the parallel Travel team.
            Switch to <strong>Reporting Manager</strong> or <strong>Project Manager</strong> to
            test those flows.
          </p>
        </div>
      )}
    </div>
  );
};
