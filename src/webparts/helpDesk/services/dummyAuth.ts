import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { IUserInfo } from './AuthService';
import { RoleHelper, UserRole } from './RoleHelper';

export const DUMMY_ROLE_STORAGE_KEY = 'stc_dummy_role';

export type DummyRoleKey =
  | 'SuperAdmin'
  | 'PurchaseAdmin'
  | 'ServiceDeskAgent'
  | 'PurchasePerson'
  | 'PurchaseRequester'
  | 'TravelPerson'
  | 'FinanceTeam'
  | 'HR'
  | 'ProjectManager'
  | 'ReportingManager'
  | 'EndUser';

interface IDummyRoleConfig {
  groups: string[];
  displayName: string;
  email: string;
  department?: string;
}

const DUMMY_ROLE_CONFIG: Record<DummyRoleKey, IDummyRoleConfig> = {
  SuperAdmin: {
    groups: ['STC_HelpDesk_Admins'],
    displayName: 'Local Super Admin',
    email: 'admin.tester@nestgroup.net',
    department: 'Administration'
  },
  PurchaseAdmin: {
    groups: ['STC_HelpDesk_Admin_Head'],
    displayName: 'Local Admin Head',
    email: 'adminhead.tester@nestgroup.net',
    department: 'Administration'
  },
  ServiceDeskAgent: {
    groups: ['STC_HelpDesk_Agents'],
    displayName: 'Local Service Desk Agent',
    email: 'agent.tester@nestgroup.net',
    department: 'IT Support'
  },
  PurchasePerson: {
    groups: ['STC_HelpDesk_PurchasePersons'],
    displayName: 'Local Purchase Person',
    email: 'purchase.tester@nestgroup.net',
    department: 'Procurement'
  },
  PurchaseRequester: {
    groups: ['STC_HelpDesk_EndUsers_PurchaseRequester'],
    displayName: 'Local Purchase Requester',
    email: 'pr.requester@nestgroup.net',
    department: 'Engineering'
  },
  TravelPerson: {
    groups: ['STC_HelpDesk_TravelPersons'],
    displayName: 'Local Travel Desk',
    email: 'travel.tester@nestgroup.net',
    department: 'Travel Desk'
  },
  FinanceTeam: {
    groups: ['STC_HelpDesk_FinanceTeam'],
    displayName: 'Local Finance Team',
    email: 'finance.tester@nestgroup.net',
    department: 'Finance'
  },
  HR: {
    groups: ['STC_HelpDesk_HR', 'STC_HelpDesk_EndUsers'],
    displayName: 'Local HR Tester',
    email: 'hr.tester@nestgroup.net',
    department: 'HR'
  },
  ProjectManager: {
    groups: ['STC_HelpDesk_ProjectManagers', 'STC_HelpDesk_EndUsers'],
    displayName: 'Local Project Manager',
    email: 'pm.tester@nestgroup.net',
    department: 'Project Management'
  },
  ReportingManager: {
    groups: ['STC_HelpDesk_ReportingManagers', 'STC_HelpDesk_EndUsers'],
    displayName: 'Local Reporting Manager',
    email: 'rm.tester@nestgroup.net',
    department: 'Management'
  },
  EndUser: {
    groups: ['STC_HelpDesk_EndUsers'],
    displayName: 'Local End User',
    email: 'enduser.tester@nestgroup.net',
    department: 'General'
  }
};

// Default to Admin level (SuperAdmin) for local testing
let activeDummyRole: DummyRoleKey = 'SuperAdmin';

export const setDummyRole = (role: DummyRoleKey): void => {
  activeDummyRole = role;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(DUMMY_ROLE_STORAGE_KEY, role);
    }
  } catch {
    // ignore storage errors
  }
};

export const ALL_DUMMY_ROLES: DummyRoleKey[] = [
  'SuperAdmin',
  'PurchaseAdmin',
  'ServiceDeskAgent',
  'PurchasePerson',
  'PurchaseRequester',
  'TravelPerson',
  'FinanceTeam',
  'HR',
  'ProjectManager',
  'ReportingManager',
  'EndUser'
];

const DUMMY_ROLE_ALIASES: Record<string, DummyRoleKey> = {
  superadmin: 'SuperAdmin',
  admin: 'SuperAdmin',
  purchaseadmin: 'PurchaseAdmin',
  adminhead: 'PurchaseAdmin',
  servicedeskagent: 'ServiceDeskAgent',
  agent: 'ServiceDeskAgent',
  purchaseperson: 'PurchasePerson',
  purchaserequester: 'PurchaseRequester',
  travelperson: 'TravelPerson',
  traveldesk: 'TravelPerson',
  financeteam: 'FinanceTeam',
  finance: 'FinanceTeam',
  hr: 'HR',
  projectmanager: 'ProjectManager',
  pm: 'ProjectManager',
  reportingmanager: 'ReportingManager',
  rm: 'ReportingManager',
  enduser: 'EndUser',
  submitter: 'EndUser'
};

export const getDummyRole = (): DummyRoleKey => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(DUMMY_ROLE_STORAGE_KEY);
      if (raw) {
        const normalized = raw.trim().toLowerCase().replace(/[\s_-]+/g, '');
        const matched = DUMMY_ROLE_ALIASES[normalized];
        if (matched) {
          return matched;
        }
        console.warn(`[dummyAuth.ts] Unknown ${DUMMY_ROLE_STORAGE_KEY} value "${raw}". Falling back to ${activeDummyRole}.`);
      }
    }
  } catch {
    // ignore storage errors
  }
  return activeDummyRole;
};

export const getDummyUserInfo = (
  displayNameOverride?: string,
  emailOverride?: string
): IUserInfo => {
  const roleKey = getDummyRole();
  const config = DUMMY_ROLE_CONFIG[roleKey] || DUMMY_ROLE_CONFIG.SuperAdmin;
  const role: UserRole = RoleHelper.determineRole(config.groups);

  return {
    displayName: displayNameOverride || config.displayName,
    email: emailOverride || config.email,
    groups: config.groups,
    role,
    department: config.department
  };
};

/**
 * Drop-in local testing replacement for AuthService (does not modify AuthService.ts, auth.ts, or RoleHelper.ts).
 */
export class DummyAuthService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  public async getCurrentUserInfo(): Promise<IUserInfo> {
    const roleKey = getDummyRole();
    const config = DUMMY_ROLE_CONFIG[roleKey] || DUMMY_ROLE_CONFIG.SuperAdmin;
    let displayName = this.context?.pageContext?.user?.displayName || config.displayName;
    let email =
      this.context?.pageContext?.user?.email ||
      this.context?.pageContext?.user?.loginName ||
      config.email;

    // When testing as ReportingManager, impersonate the current user's actual Graph manager (/me/manager)
    if (roleKey === 'ReportingManager' && this.context && this.context.msGraphClientFactory) {
      try {
        const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
        const mgr = await client
          .api('/me/manager')
          .select('id,displayName,mail,userPrincipalName')
          .get();
        if (mgr && (mgr.displayName || mgr.mail || mgr.userPrincipalName)) {
          displayName = mgr.displayName || displayName;
          email = (mgr.mail || mgr.userPrincipalName || email).toLowerCase().trim();
        }
      } catch (err) {
        console.warn('[DummyAuthService] Graph /me/manager unavailable, using fallback identity:', err);
      }
    }

    const userInfo = getDummyUserInfo(displayName, email);
    console.warn(
      `[DummyAuthService] Active dummy role: ${roleKey} -> ${userInfo.role} (${userInfo.displayName} <${userInfo.email}>)`
    );
    return userInfo;
  }
}
