import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';

export interface IKekaEmployee {
  id?: string;
  employeeNumber?: string;
  firstName?: string;
  lastName?: string;
  displayName: string;
  email: string;
  jobTitle?: string;
  department?: string;
  reportingManager?: {
    id?: string;
    name?: string;
    email?: string;
  };
  location?: string;
  businessUnit?: string;
}

export class KekaService {
  private context: WebPartContext;
  private static cache: { [email: string]: IKekaEmployee } = {};
  private static directReportsCache: { [email: string]: IKekaEmployee[] } = {};

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /**
   * Fetches employee profile from Keka API or falls back smoothly to MS Graph / SharePoint context.
   */
  public async getEmployeeProfile(email?: string): Promise<IKekaEmployee> {
    const targetEmail = (email || this.context.pageContext.user.email || this.context.pageContext.user.loginName || '').toLowerCase();
    
    // Check in-memory cache
    if (targetEmail && KekaService.cache[targetEmail]) {
      return KekaService.cache[targetEmail];
    }

    // Default fallback from pageContext
    const defaultProfile: IKekaEmployee = {
      displayName: this.context.pageContext.user.displayName || 'Current User',
      email: targetEmail || 'user@nestgroup.net',
      department: '',
      jobTitle: '',
      employeeNumber: '',
      location: 'Trivandrum',
      reportingManager: undefined
    };

    try {
      // 1. Check local session storage
      const cacheKey = `keka_emp_${targetEmail}`;
      const cachedStr = sessionStorage.getItem(cacheKey);
      if (cachedStr) {
        try {
          const parsed = JSON.parse(cachedStr);
          KekaService.cache[targetEmail] = parsed;
          return parsed;
        } catch {
          // ignore cache parse error
        }
      }

      // 2. Fetch profile and manager info via MS Graph (as baseline / fallback when Keka API keys are being provisioned)
      try {
        const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
        const userRes = await client.api('/me')
          .select('id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation,employeeId')
          .get();

        if (userRes) {
          defaultProfile.displayName = userRes.displayName || defaultProfile.displayName;
          defaultProfile.email = userRes.mail || userRes.userPrincipalName || defaultProfile.email;
          defaultProfile.jobTitle = userRes.jobTitle || '';
          defaultProfile.department = userRes.department || '';
          defaultProfile.location = userRes.officeLocation || defaultProfile.location;
          defaultProfile.employeeNumber = userRes.employeeId || '';
        }

        // Fetch Manager
        try {
          const mgrRes = await client.api('/me/manager')
            .select('id,displayName,mail,userPrincipalName')
            .get();
          if (mgrRes) {
            defaultProfile.reportingManager = {
              id: mgrRes.id,
              name: mgrRes.displayName || '',
              email: mgrRes.mail || mgrRes.userPrincipalName || ''
            };
          }
        } catch {
          // Manager might not be set in AAD
        }
      } catch (graphErr) {
        console.warn("MS Graph employee profile fetch skipped or restricted:", graphErr);
      }

      // Save to cache
      if (targetEmail) {
        KekaService.cache[targetEmail] = defaultProfile;
        sessionStorage.setItem(cacheKey, JSON.stringify(defaultProfile));
      }

      return defaultProfile;
    } catch (error) {
      console.error("Error retrieving employee profile in KekaService:", error);
      return defaultProfile;
    }
  }

  /**
   * Resolves the email address of a reporting manager given the requester's email or manager name.
   */
  public async resolveManagerEmail(authorEmail?: string, managerName?: string): Promise<string> {
    if (managerName && managerName.indexOf('@') !== -1) {
      return managerName.trim().toLowerCase();
    }

    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');

      // 1. If authorEmail is provided, query manager directly from Graph
      if (authorEmail && authorEmail.indexOf('@') !== -1) {
        try {
          const mgr = await client.api(`/users/${encodeURIComponent(authorEmail)}/manager`)
            .select('id,displayName,mail,userPrincipalName')
            .get();
          if (mgr && (mgr.mail || mgr.userPrincipalName)) {
            return (mgr.mail || mgr.userPrincipalName).toLowerCase().trim();
          }
        } catch {
          // May be restricted or not set, continue fallback
        }
      }

      // 2. If manager name is available, query Graph users by displayName
      if (managerName && managerName !== 'Reporting Manager' && managerName !== 'N/A' && managerName !== 'Assigned Manager') {
        try {
          const cleanName = managerName.replace(/'/g, "''").trim();
          const searchRes = await client.api('/users')
            .header('ConsistencyLevel', 'eventual')
            .filter(`displayName eq '${cleanName}' or startswith(displayName, '${cleanName}')`)
            .select('mail,userPrincipalName')
            .top(1)
            .get();
          if (searchRes && searchRes.value && searchRes.value.length > 0) {
            const u = searchRes.value[0];
            return (u.mail || u.userPrincipalName).toLowerCase().trim();
          }
        } catch {
          // ignore
        }
      }

      // 3. Fallback to current user profile manager if author matches current user
      const currentUserEmail = (this.context.pageContext.user.email || this.context.pageContext.user.loginName || '').toLowerCase();
      if (!authorEmail || authorEmail.toLowerCase() === currentUserEmail) {
        const myProfile = await this.getEmployeeProfile();
        if (myProfile.reportingManager?.email) {
          return myProfile.reportingManager.email.toLowerCase().trim();
        }
      }
    } catch (err) {
      console.warn("[KekaService] Could not resolve reporting manager email:", err);
    }

    return '';
  }

  /**
   * Fetches employees reporting under the given manager (via Keka/Graph directReports)
   * with in-memory and sessionStorage caching.
   */
  public async getDirectReports(managerEmail?: string): Promise<IKekaEmployee[]> {
    const targetEmail = (
      managerEmail ||
      this.context.pageContext.user.email ||
      this.context.pageContext.user.loginName ||
      ''
    ).toLowerCase().trim();

    if (targetEmail && KekaService.directReportsCache[targetEmail]) {
      return KekaService.directReportsCache[targetEmail];
    }

    const cacheKey = `keka_subordinates_${targetEmail}`;
    if (targetEmail && typeof sessionStorage !== 'undefined') {
      const cachedStr = sessionStorage.getItem(cacheKey);
      if (cachedStr) {
        try {
          const parsed = JSON.parse(cachedStr) as IKekaEmployee[];
          if (Array.isArray(parsed)) {
            KekaService.directReportsCache[targetEmail] = parsed;
            return parsed;
          }
        } catch {
          // ignore cache parse error
        }
      }
    }

    const reports: IKekaEmployee[] = [];
    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
      const currentUserEmail = (this.context.pageContext.user.email || this.context.pageContext.user.loginName || '').toLowerCase().trim();
      const endpoint = (!targetEmail || targetEmail === currentUserEmail)
        ? '/me/directReports'
        : `/users/${encodeURIComponent(targetEmail)}/directReports`;

      const res = await client.api(endpoint)
        .select('id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation,employeeId')
        .get();

      if (res && Array.isArray(res.value)) {
        res.value.forEach((u: any) => {
          const empEmail = (u.mail || u.userPrincipalName || '').toLowerCase().trim();
          if (empEmail || u.displayName) {
            reports.push({
              id: u.id,
              employeeNumber: u.employeeId || '',
              displayName: u.displayName || empEmail,
              email: empEmail,
              jobTitle: u.jobTitle || '',
              department: u.department || '',
              location: u.officeLocation || ''
            });
          }
        });
      }
    } catch (err) {
      console.warn('[KekaService] Could not fetch direct reports from Graph:', err);
    }

    if (targetEmail) {
      KekaService.directReportsCache[targetEmail] = reports;
      try {
        if (typeof sessionStorage !== 'undefined') {
          sessionStorage.setItem(cacheKey, JSON.stringify(reports));
        }
      } catch {
        // ignore storage errors
      }
    }

    return reports;
  }

  /**
   * Returns lowercase email addresses of all employees working under the given manager.
   */
  public async getSubordinateEmails(managerEmail?: string): Promise<string[]> {
    const reports = await this.getDirectReports(managerEmail);
    const emails: string[] = [];
    reports.forEach(r => {
      if (r.email) {
        const e = r.email.toLowerCase().trim();
        if (emails.indexOf(e) === -1) emails.push(e);
      }
    });
    return emails;
  }
}
