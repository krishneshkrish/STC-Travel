export enum UserRole {
  EndUser = 'End User',
  PurchaseRequester = 'Purchase Requester',
  ServiceDeskAgent = 'Service Desk Agent',
  SuperAdmin = 'Super Admin',
  PurchaseAdmin = 'Admin Head',
  PurchasePerson = 'Purchase Person',
  TravelPerson = 'Travel Person',
  FinanceTeam = 'Finance Team',
  ReportingManager = 'Reporting Manager',
  HR = 'HR',
  ProjectManager = 'Project Manager',
  Unauthorized = 'Unauthorized'
}

export class RoleHelper {
  // Legacy / Mock Group Names
  private static readonly ADMIN_GROUP_NAME = 'HelpDesk_Admins';
  private static readonly AGENT_GROUP_NAME = 'HelpDesk_Agents';
  private static readonly PURCHASE_ADMIN_GROUP_NAME = 'HelpDesk_Admin_Head';
  private static readonly PURCHASE_PERSON_GROUP_NAME = 'HelpDesk_PurchasePersons';
  private static readonly TRAVEL_PERSON_GROUP_NAME = 'HelpDesk_TravelPersons';
  private static readonly FINANCE_TEAM_GROUP_NAME = 'HelpDesk_FinanceTeam';
  private static readonly REPORTING_MANAGER_GROUP_NAME = 'HelpDesk_ReportingManagers';
  private static readonly HR_GROUP_NAME = 'HelpDesk_HR';
  private static readonly PROJECT_MANAGER_GROUP_NAME = 'HelpDesk_ProjectManagers';
  private static readonly END_USER_GROUP_NAME = 'HelpDesk_EndUsers';

  // Entra ID (Azure AD) Custom Group Names
  private static readonly CUSTOM_ADMIN_GROUP_NAME = 'STC_HelpDesk_Admins';
  private static readonly CUSTOM_AGENT_GROUP_NAME = 'STC_HelpDesk_Agents';
  private static readonly CUSTOM_PURCHASE_ADMIN_GROUP_NAME = 'STC_HelpDesk_Admin_Head';
  private static readonly CUSTOM_PURCHASE_PERSON_GROUP_NAME = 'STC_HelpDesk_PurchasePersons';
  private static readonly CUSTOM_TRAVEL_PERSON_GROUP_NAME = 'STC_HelpDesk_TravelPersons';
  private static readonly CUSTOM_FINANCE_TEAM_GROUP_NAME = 'STC_HelpDesk_FinanceTeam';
  private static readonly CUSTOM_REPORTING_MANAGER_GROUP_NAME = 'STC_HelpDesk_ReportingManagers';
  private static readonly CUSTOM_HR_GROUP_NAME = 'STC_HelpDesk_HR';
  private static readonly CUSTOM_PROJECT_MANAGER_GROUP_NAME = 'STC_HelpDesk_ProjectManagers';
  private static readonly CUSTOM_PURCHASE_REQUESTER_GROUP_NAME = 'STC_HelpDesk_EndUsers_PurchaseRequester';
  private static readonly CUSTOM_END_USER_GROUP_NAME = 'STC_HelpDesk_EndUsers';

  // Entra ID Group Object IDs
  private static readonly ADMIN_GROUP_ID = 'b9eb0013-0c41-47aa-93f4-59991ac0cc83';
  private static readonly AGENT_GROUP_ID = '3e36d396-e159-46ee-81c5-1f1489f8a533';
  private static readonly PURCHASE_ADMIN_GROUP_ID = '86fd77fd-bf9f-4c46-aa2b-c7d31fe43994';
  private static readonly PURCHASE_PERSON_GROUP_ID = '34e6a022-17f8-43f1-8436-8e80e520c4ea';
  private static readonly TRAVEL_PERSON_GROUP_ID = '03f34204-f275-44cc-9072-6266588587c3';
  private static readonly FINANCE_TEAM_GROUP_ID = '6b7d48ce-b82a-4928-b182-e94c8bbce86f';
  // TODO(Open Question): Replace placeholder Entra ID Object IDs with production group IDs
  private static readonly REPORTING_MANAGER_GROUP_ID = '00000000-0000-0000-0000-000000000001';
  private static readonly HR_GROUP_ID = '00000000-0000-0000-0000-000000000002';
  private static readonly PROJECT_MANAGER_GROUP_ID = '00000000-0000-0000-0000-000000000003';
  private static readonly PURCHASE_REQUESTER_GROUP_ID = '4fdc0cc0-9e15-4586-9da6-45682ee8019b';
  private static readonly END_USER_GROUP_ID = 'bc0ad99a-e905-4d37-8219-4eb77e4593bc';

  public static determineRole(groups: string[]): UserRole {
    if (!groups || groups.length === 0) {
      return UserRole.Unauthorized;
    }

    // Map Azure AD Security Groups to roles
    if (
      groups.indexOf(this.ADMIN_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_ADMIN_GROUP_NAME) !== -1 ||
      groups.indexOf(this.ADMIN_GROUP_NAME) !== -1
    ) {
      return UserRole.SuperAdmin;
    }

    if (
      groups.indexOf(this.AGENT_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_AGENT_GROUP_NAME) !== -1 ||
      groups.indexOf(this.AGENT_GROUP_NAME) !== -1
    ) {
      return UserRole.ServiceDeskAgent;
    }

    if (
      groups.indexOf(this.PURCHASE_ADMIN_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_PURCHASE_ADMIN_GROUP_NAME) !== -1 ||
      groups.indexOf(this.PURCHASE_ADMIN_GROUP_NAME) !== -1
    ) {
      return UserRole.PurchaseAdmin;
    }

    if (
      groups.indexOf(this.PURCHASE_PERSON_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_PURCHASE_PERSON_GROUP_NAME) !== -1 ||
      groups.indexOf(this.PURCHASE_PERSON_GROUP_NAME) !== -1
    ) {
      return UserRole.PurchasePerson;
    }

    if (
      groups.indexOf(this.TRAVEL_PERSON_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_TRAVEL_PERSON_GROUP_NAME) !== -1 ||
      groups.indexOf(this.TRAVEL_PERSON_GROUP_NAME) !== -1
    ) {
      return UserRole.TravelPerson;
    }

    if (
      groups.indexOf(this.FINANCE_TEAM_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_FINANCE_TEAM_GROUP_NAME) !== -1 ||
      groups.indexOf(this.FINANCE_TEAM_GROUP_NAME) !== -1
    ) {
      return UserRole.FinanceTeam;
    }

    if (
      groups.indexOf(this.HR_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_HR_GROUP_NAME) !== -1 ||
      groups.indexOf(this.HR_GROUP_NAME) !== -1
    ) {
      return UserRole.HR;
    }

    if (
      groups.indexOf(this.REPORTING_MANAGER_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_REPORTING_MANAGER_GROUP_NAME) !== -1 ||
      groups.indexOf(this.REPORTING_MANAGER_GROUP_NAME) !== -1
    ) {
      return UserRole.ReportingManager;
    }

    if (
      groups.indexOf(this.PROJECT_MANAGER_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_PROJECT_MANAGER_GROUP_NAME) !== -1 ||
      groups.indexOf(this.PROJECT_MANAGER_GROUP_NAME) !== -1
    ) {
      return UserRole.ProjectManager;
    }

    if (
      groups.indexOf(this.PURCHASE_REQUESTER_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_PURCHASE_REQUESTER_GROUP_NAME) !== -1
    ) {
      return UserRole.PurchaseRequester;
    }

    if (
      groups.indexOf(this.END_USER_GROUP_ID) !== -1 ||
      groups.indexOf(this.CUSTOM_END_USER_GROUP_NAME) !== -1 ||
      groups.indexOf(this.END_USER_GROUP_NAME) !== -1
    ) {
      return UserRole.EndUser;
    }

    return UserRole.Unauthorized;
  }
}
