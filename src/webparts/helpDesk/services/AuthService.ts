import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { RoleHelper, UserRole } from './RoleHelper';
import { getDevGroupsOverride } from './auth';

export interface IUserInfo {
  displayName: string;
  email: string;
  groups: string[];
  role: UserRole;
  department?: string;
}

/**
 * ORIGINAL MICROSOFT PRODUCTION AUTH SERVICE
 * Uses Microsoft Graph API to read Azure AD / Entra ID security groups
 * and determine the user's role.
 */
export class AuthService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  public async getCurrentUserInfo(): Promise<IUserInfo> {
    const displayName = this.context.pageContext.user.displayName || 'Test User';
    const email = this.context.pageContext.user.email || this.context.pageContext.user.loginName || 'test@example.com';

    // DEV-ONLY role override for local gulp serve testing; stripped out in --ship builds
    if (typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production') {
      const devOverride = getDevGroupsOverride();
      if (devOverride) {
        const groups = devOverride.groups;
        const role = RoleHelper.determineRole(groups);
        console.warn(`[DEV ROLE OVERRIDE] Active: "${devOverride.label}" -> ${role} (groups: ${groups.join(', ')})`);
        return {
          displayName,
          email,
          groups,
          role
        };
      }
    }

    let groups: string[] = [];

    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
      // Get memberOf groups from Microsoft Graph
      const response = await client.api('/me/memberOf').select('id,displayName').get();
      if (response && response.value) {
        const fetchedGroups: string[] = [];
        (response.value as { id: string; displayName: string }[]).forEach((group) => {
          if (group.id) fetchedGroups.push(group.id);
          if (group.displayName) fetchedGroups.push(group.displayName);
        });
        groups = fetchedGroups;
      }
    } catch (error) {
      console.error("Error fetching user groups from Microsoft Graph:", error);
      groups = [];
    }

    const role = RoleHelper.determineRole(groups);

    console.log("getCurrentUserInfo (Production Azure AD) - Fetched user role info:", {
      displayName,
      email,
      role,
      groups
    });

    return {
      displayName,
      email,
      groups,
      role
    };
  }
}
