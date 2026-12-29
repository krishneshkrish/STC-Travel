import * as React from 'react';
import { IHelpDeskProps } from './IHelpDeskProps';
import { AuthService, IUserInfo } from '../services/AuthService';
import { DummyAuthService } from '../services/dummyAuth';
import { LoadingScreen } from './LoadingScreen';
import { AppLayout } from './AppLayout';
import { UserRole } from '../services/RoleHelper';

import { EndUserDashboard } from './Dashboards/EndUserDashboard';
import { AgentDashboard } from './Dashboards/AgentDashboard';
import { AdminDashboard } from './Dashboards/AdminDashboard';
import { PurchaseManagerDashboard } from './Dashboards/PurchaseManagerDashboard';

import { TicketsModule } from './Modules/TicketsModule';
import { PurchaseRequestsModule } from './Modules/PurchaseRequestsModule';
import { ReportsModule } from './Modules/ReportsModule';
import { SettingsModule } from './Modules/SettingsModule';
import { FAQsModule } from './Modules/FAQsModule';
import { UploadQuoteModule } from './Modules/UploadQuoteModule';
import { ClosePurchaseModule } from './Modules/ClosePurchaseModule';
import { TravelModule, EndUserTravelModule } from './Modules/TravelModule';
import { ExpenseModule } from './Modules/ExpenseModule';
import { TravelDeskExpenseModule } from './Modules/expense/travelDesk/TravelDeskExpenseModule';
import { ReportingManagerExpenseModule } from './Modules/expense/reportingManager/ReportingManagerExpenseModule';

const resolveInitialTabFromUrl = (): string => {
  try {
    if (typeof window === 'undefined') return 'Dashboard';
    const params = new URLSearchParams(window.location.search || '');
    const viewParam = (params.get('view') || params.get('tab') || params.get('travelView') || '').toLowerCase().trim();
    const hash = (window.location.hash || '').toLowerCase().trim();
    if (
      viewParam === 'enduser-travel' ||
      viewParam === 'mytravelrequests' ||
      viewParam === 'my-travel-requests' ||
      viewParam === 'my-requests' ||
      hash === '#enduser-travel' ||
      hash === '#my-travel-requests'
    ) {
      return 'My Travel Requests';
    }
  } catch {
    // ignore URL parsing errors
  }
  return 'Dashboard';
};

interface IExpenseClaimsHubProps {
  user: IUserInfo;
  context: any;
  onNavigate: (tab: string) => void;
}

const ExpenseClaimsHub: React.FC<IExpenseClaimsHubProps> = ({ user, context, onNavigate }) => {
  if (user.role === UserRole.TravelPerson) {
    return <TravelDeskExpenseModule user={user} context={context} />;
  }
  if (user.role === UserRole.ReportingManager) {
    return <ReportingManagerExpenseModule user={user} context={context} />;
  }
  return <ExpenseModule user={user} context={context} onNavigate={onNavigate} />;
};
export default function HelpDesk(props: IHelpDeskProps): React.ReactElement {
  const [user, setUser] = React.useState<IUserInfo | null>(null);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [activeTab, setActiveTab] = React.useState<string>(() => resolveInitialTabFromUrl());

  React.useEffect(() => {
    const fetchUser = async (): Promise<void> => {
      try {
        const isLocalDev = typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
        const authService = isLocalDev ? new DummyAuthService(props.context) : new AuthService(props.context);
        const userInfo = await authService.getCurrentUserInfo();
        setUser(userInfo);
      } catch (error) {
        console.error("Failed to load user info", error);
      } finally {
        setLoading(false);
      }
    };
    fetchUser().catch(console.error);
  }, [props.context]);

  if (loading) {
    return <LoadingScreen />;
  }

  if (!user || user.role === UserRole.Unauthorized) {
    return (
      <div style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        height: '100vh',
        backgroundColor: '#f8fafc',
        fontFamily: 'Segoe UI, Tahoma, Geneva, Verdana, sans-serif',
        padding: '20px',
        textAlign: 'center'
      }}>
        <div style={{ fontSize: '64px', marginBottom: '20px' }}>ðŸš«</div>
        <h1 style={{ color: '#0f172a', margin: '0 0 10px 0', fontSize: '28px', fontWeight: 700 }}>Access Denied</h1>
        <p style={{ color: '#475569', margin: '0 0 20px 0', fontSize: '16px', maxWidth: '480px', lineHeight: 1.6 }}>
          You do not have permission to access the IT Helpdesk application. Please contact your IT administrator to request group membership.
        </p>
      </div>
    );
  }

  const renderActiveTab = (): React.ReactElement => {
    switch (activeTab) {
      case 'Dashboard':
        if (user.role === UserRole.SuperAdmin) return <AdminDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        if (user.role === UserRole.ServiceDeskAgent) return <AgentDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        if (user.role === UserRole.PurchaseAdmin) return <PurchaseManagerDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
        return <EndUserDashboard user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Tickets / IT Support':
        return <TicketsModule user={user} context={props.context} />;
      case 'My Travel Requests':
      case 'EndUserTravel':
      case 'enduser-travel':
        return <EndUserTravelModule user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Travel':
      case 'Travel Requests':
        return <TravelModule user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Expenses':
      case 'Expense Claims':
        return <ExpenseClaimsHub user={user} context={props.context} onNavigate={setActiveTab} />;
      case 'Purchase Requests':
        if (
          user.role === UserRole.EndUser ||
          user.role === UserRole.FinanceTeam ||
          user.role === UserRole.TravelPerson ||
          user.role === UserRole.ReportingManager ||
          user.role === UserRole.HR ||
          user.role === UserRole.ProjectManager
        ) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: You do not have permissions to access Purchase Requests.</div>;
        }
        return <PurchaseRequestsModule user={user} context={props.context} />;
      case 'Upload Quote':
        if (user.role !== UserRole.PurchasePerson) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Purchase Persons can access this feature.</div>;
        }
        return <UploadQuoteModule user={user} context={props.context} />;
      case 'Close Purchase':
        if (user.role !== UserRole.PurchasePerson) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Purchase Persons can access this feature.</div>;
        }
        return <ClosePurchaseModule user={user} context={props.context} />;
      case 'Reports':
        if (user.role !== UserRole.SuperAdmin && user.role !== UserRole.PurchaseAdmin) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: You do not have permissions to access Reports.</div>;
        }
        return <ReportsModule context={props.context} user={user} />;
      case 'Settings':
        if (user.role !== UserRole.SuperAdmin) {
          return <div style={{ padding: '20px', color: '#ef4444', fontWeight: 600 }}>Access Denied: Only Super Admins can access Settings.</div>;
        }
        return <SettingsModule context={props.context} />;
      case 'FAQs':
        return <FAQsModule context={props.context} user={user} />;
      default:
        return <div>Module not found.</div>;
    }
  };


  const handleSidebarTabChange = (tab: string): void => {
    setActiveTab(tab);
  };

  return (
    <AppLayout user={user} activeTab={activeTab} onTabChange={handleSidebarTabChange} context={props.context}>
      {renderActiveTab()}
    </AppLayout>
  );
}
