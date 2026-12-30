/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import {
  DirectoryProviderError,
  IDirectoryProvider,
  IEmployeeProfile,
  IReportingManagerRef
} from '../../types/directory';
import { computeMissingProfileFields } from './EmployeeDirectoryMapper';

export class GraphDirectoryProvider implements IDirectoryProvider {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  private async getClient(): Promise<MSGraphClientV3> {
    if (!this.context || !this.context.msGraphClientFactory) {
      throw new DirectoryProviderError('Microsoft Graph client unavailable', {
        errorType: 'graph_unavailable'
      });
    }
    return this.context.msGraphClientFactory.getClient('3');
  }

  private mapGraphUser(
    u: any,
    reportingManager?: IReportingManagerRef
  ): IEmployeeProfile {
    const base = {
      employeeId: u.employeeId || undefined,
      displayName: u.displayName || '',
      email: (u.mail || u.userPrincipalName || '').toLowerCase(),
      department: u.department || undefined,
      // DU and Business Unit are not standard Graph fields; never invent values
      du: undefined,
      businessUnit: u.companyName || undefined,
      location: u.officeLocation || undefined,
      designation: u.jobTitle || undefined,
      reportingManager
    };

    return {
      ...base,
      source: 'graph',
      missingFields: computeMissingProfileFields(base)
    };
  }

  public async getEmployeeProfile(email: string): Promise<IEmployeeProfile | null> {
    const targetEmail = (email || '').trim().toLowerCase();
    const currentEmail = (
      this.context?.pageContext?.user?.email ||
      this.context?.pageContext?.user?.loginName ||
      ''
    )
      .trim()
      .toLowerCase();

    const isSelf = !targetEmail || targetEmail === currentEmail;

    try {
      const client = await this.getClient();
      const userEndpoint = isSelf
        ? '/me'
        : `/users/${encodeURIComponent(targetEmail)}`;
      const userRes = await client
        .api(userEndpoint)
        .select('id,displayName,mail,userPrincipalName,jobTitle,department,employeeId,companyName,officeLocation')
        .get();

      if (!userRes) return null;

      let managerRef: IReportingManagerRef | undefined;
      try {
        const mgrEndpoint = isSelf
          ? '/me/manager'
          : `/users/${encodeURIComponent(targetEmail)}/manager`;
        const mgrRes = await client
          .api(mgrEndpoint)
          .select('id,displayName,mail,userPrincipalName')
          .get();
        if (mgrRes && (mgrRes.displayName || mgrRes.mail || mgrRes.userPrincipalName)) {
          managerRef = {
            name: mgrRes.displayName || mgrRes.mail || mgrRes.userPrincipalName,
            email: (mgrRes.mail || mgrRes.userPrincipalName || '').toLowerCase() || undefined
          };
        }
      } catch {
        // Manager may not be set or User.Read.All may not be granted
      }

      return this.mapGraphUser(userRes, managerRef);
    } catch {
      if (isSelf && this.context?.pageContext?.user) {
        const fallbackBase = {
          displayName: this.context.pageContext.user.displayName || '',
          email: currentEmail,
          department: undefined,
          du: undefined,
          businessUnit: undefined,
          designation: undefined,
          reportingManager: undefined
        };
        if (fallbackBase.displayName || fallbackBase.email) {
          return {
            ...fallbackBase,
            source: 'graph',
            missingFields: computeMissingProfileFields(fallbackBase)
          };
        }
      }
      throw new DirectoryProviderError('Failed to fetch profile from Microsoft Graph', {
        errorType: 'graph_error'
      });
    }
  }

  public async searchEmployees(query: string): Promise<IEmployeeProfile[]> {
    const q = (query || '').trim().replace(/'/g, "''");
    if (!q) return [];

    try {
      const client = await this.getClient();
      const res = await client
        .api('/users')
        .header('ConsistencyLevel', 'eventual')
        .filter(`startswith(displayName,'${q}') or startswith(mail,'${q}')`)
        .select('id,displayName,mail,userPrincipalName,jobTitle,department,employeeId,companyName,officeLocation')
        .top(15)
        .get();

      const items = (res && res.value) || [];
      return items.map((u: any) => this.mapGraphUser(u));
    } catch {
      throw new DirectoryProviderError('Failed to search employees in Microsoft Graph', {
        errorType: 'graph_search_error'
      });
    }
  }

  public async getTeamMembers(_managerEmail: string): Promise<IEmployeeProfile[]> {
    try {
      const client = await this.getClient();
      const res = await client
        .api('/me/directReports')
        .select('id,displayName,mail,userPrincipalName,jobTitle,department,employeeId,companyName,officeLocation')
        .get();

      const items = (res && res.value) || [];
      return items.map((u: any) => this.mapGraphUser(u));
    } catch {
      throw new DirectoryProviderError('Failed to fetch direct reports from Microsoft Graph', {
        errorType: 'graph_team_error'
      });
    }
  }
}
