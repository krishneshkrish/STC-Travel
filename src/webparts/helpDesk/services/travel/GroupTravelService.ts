/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import { ITravelRequestInput, TravelSPService, IProjectData } from '../TravelSPService';
import { IUserInfo } from '../AuthService';
import { UserRole } from '../RoleHelper';
import { appendAuditEntry } from '../AuditTrailHelper';
import {
  GROUP_APPROVER_STRATEGY,
  TRAVEL_STATUS,
  TypeOfTravel
} from '../../constants/travelStatuses';
import {
  IGroupEmployee,
  ITeamMember,
  ITeamMemberProvider,
  ITravelRequestExt
} from '../../types/travel';
import { toTravelRequestExt, writeLocalExtMeta } from './ReportingManagerService';

/**
 * Mock implementation of ITeamMemberProvider for local dev/testing.
 */
export class MockTeamMemberProvider implements ITeamMemberProvider {
  public async getTeamMembers(_pmEmail: string): Promise<ITeamMember[]> {
    return [
      {
        name: 'Ananya Nair',
        email: 'ananya.nair@helpdesk.local',
        department: 'IT',
        reportingManager: 'Local Reporting Manager',
        reportingManagerEmail: 'rm.tester@nestgroup.net'
      },
      {
        name: 'Rahul Menon',
        email: 'rahul.menon@helpdesk.local',
        department: 'Engineering',
        reportingManager: 'Local Reporting Manager',
        reportingManagerEmail: 'rm.tester@nestgroup.net'
      },
      {
        name: 'Meera Krishnan',
        email: 'meera.krishnan@helpdesk.local',
        department: 'QA',
        reportingManager: 'Suresh Menon',
        reportingManagerEmail: 'suresh.menon@helpdesk.local'
      },
      {
        name: 'Vikram Das',
        email: 'vikram.das@helpdesk.local',
        department: 'IT',
        reportingManager: 'Local Reporting Manager',
        reportingManagerEmail: 'rm.tester@nestgroup.net'
      }
    ];
  }
}

/**
 * Assumption (Open Question #4): Fetches team members from MS Graph `/me/directReports`,
 * falling back to MockTeamMemberProvider if Graph is unavailable in local workbench.
 */
export class GraphTeamMemberProvider implements ITeamMemberProvider {
  private context: WebPartContext;
  private fallback: MockTeamMemberProvider;

  constructor(context: WebPartContext) {
    this.context = context;
    this.fallback = new MockTeamMemberProvider();
  }

  public async getTeamMembers(pmEmail: string): Promise<ITeamMember[]> {
    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
      const res = await client
        .api('/me/directReports')
        .select('id,displayName,mail,userPrincipalName,department')
        .get();

      const items = (res && res.value) || [];
      if (items.length > 0) {
        return items.map((u: any) => ({
          name: u.displayName || u.userPrincipalName || 'Unknown',
          email: (u.mail || u.userPrincipalName || '').toLowerCase(),
          department: u.department || ''
        }));
      }
    } catch (err) {
      console.warn('[GraphTeamMemberProvider] Graph /me/directReports unavailable, using mock:', err);
    }

    return this.fallback.getTeamMembers(pmEmail);
  }
}

export interface IGroupTravelCreateInput extends ITravelRequestInput {
  typeOfTravel: TypeOfTravel;
  totalCost?: number;
  groupEmployees: IGroupEmployee[];
}

/**
 * Resolves the Reporting Manager for a Group request per GROUP_APPROVER_STRATEGY.
 */
export function resolveGroupReportingManager(employees: IGroupEmployee[]): {
  name: string;
  email: string;
} {
  if (!employees || employees.length === 0) {
    return { name: '', email: '' };
  }

  if (GROUP_APPROVER_STRATEGY === 'first_employee') {
    const first = employees[0];
    return {
      name: first.reportingManager || '',
      email: first.reportingManagerEmail || ''
    };
  }

  return { name: '', email: '' };
}

export class GroupTravelService {
  private context: WebPartContext;
  private spService: TravelSPService;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
  }

  public async getProjects(): Promise<IProjectData[]> {
    try {
      return await this.spService.getProjectDataList();
    } catch {
      return [];
    }
  }

  /**
   * Read-only project-level visibility for Project Manager:
   * returns requests raised by the PM or tagged to projects matching the PM's project codes.
   */
  public async getProjectManagerVisibleRequests(
    user: IUserInfo,
    pmProjectCodes: string[] = []
  ): Promise<ITravelRequestExt[]> {
    const all = await this.spService.getTravelRequests(user.email, true);
    const lowerEmail = (user.email || '').trim().toLowerCase();
    const lowerName = (user.displayName || '').trim().toLowerCase();
    const codeSet = new Set(pmProjectCodes.map((c) => c.trim().toLowerCase()).filter(Boolean));

    return all
      .map((item) => toTravelRequestExt(item as any))
      .filter((req) => {
        const author = (req.authorEmail || '').trim().toLowerCase();
        const reqBy = (req.requestedBy || '').trim().toLowerCase();
        const raisedByPm =
          (lowerEmail && (author === lowerEmail || reqBy.indexOf(lowerEmail) !== -1)) ||
          (lowerName && reqBy.indexOf(lowerName) !== -1);

        const matchesProject =
          req.projectCode ? codeSet.has(req.projectCode.trim().toLowerCase()) : false;

        return raisedByPm || matchesProject;
      });
  }

  /**
   * Creates a Group Travel Request with RaisedMode = 'Group',
   * GroupEmployees JSON, VisibleInTravelDesk = false, and initial status Pending Reporting Manager.
   */
  public async createGroupTravelRequest(
    input: IGroupTravelCreateInput,
    actor: IUserInfo
  ): Promise<ITravelRequestExt> {
    if (actor.role !== UserRole.ProjectManager) {
      throw new Error('Only Project Managers can raise Group Travel Requests.');
    }

    if (!input.groupEmployees || input.groupEmployees.length === 0) {
      throw new Error('Please select at least one team employee for the Group Travel Request.');
    }

    if (
      input.tripType === 'International' &&
      (input.totalCost === undefined || isNaN(Number(input.totalCost)) || Number(input.totalCost) <= 0)
    ) {
      throw new Error('Total Cost is required for International Travel Requests.');
    }

    const resolvedRm = resolveGroupReportingManager(input.groupEmployees);
    const reportingManagerValue =
      resolvedRm.email || resolvedRm.name || input.reportingManager || '';

    const employeeNames = input.groupEmployees.map((e) => e.name).join(', ');
    const managerDetails = input.groupEmployees
      .map((e) => `${e.name} (RM: ${e.reportingManager || e.reportingManagerEmail || 'Unassigned'})`)
      .join('; ');

    const auditTrailJson = appendAuditEntry(null, {
      actorName: actor.displayName || actor.email,
      actorEmail: actor.email,
      actorRole: actor.role,
      action: `Group Travel Request raised by ${actor.displayName || actor.email} for ${employeeNames} [${managerDetails}]`,
      toStatus: TRAVEL_STATUS.PendingReportingManager
    });

    const createdItem = await this.spService.createTravelRequest({
      ...input,
      requestedBy: `${actor.displayName || actor.email} (Group: ${input.groupEmployees.length})`,
      reportingManager: reportingManagerValue,
      status: TRAVEL_STATUS.PendingReportingManager
    });

    const newId = String(
      (createdItem && (createdItem.Id || createdItem.id)) || `local-${Date.now()}`
    );

    const extPatch: Partial<ITravelRequestExt> = {
      typeOfTravel: input.typeOfTravel,
      totalCost: input.tripType === 'International' ? Number(input.totalCost || 0) : undefined,
      visibleInTravelDesk: false,
      raisedMode: 'Group',
      groupEmployees: input.groupEmployees,
      auditTrail: auditTrailJson,
      reportingManagerEmail: resolvedRm.email || undefined
    };

    writeLocalExtMeta(newId, extPatch);

    // Best-effort patch for new SharePoint columns (graceful fallback if not provisioned)
    const numericId = Number(newId);
    if (!isNaN(numericId)) {
      await this.patchExtendedGroupColumns(numericId, input, auditTrailJson);
    }

    return toTravelRequestExt({
      ...(createdItem || {}),
      id: newId,
      travelNumber:
        (createdItem && (createdItem.Title || createdItem.travelNumber)) ||
        input.travelRequestNo ||
        `TR-${newId}`,
      title: input.title || `Group Travel - ${input.destination}`,
      requestedBy: `${actor.displayName || actor.email} (Group: ${input.groupEmployees.length})`,
      tripType: input.tripType,
      modeOfTransport: input.modeOfTransport,
      destination: input.destination,
      departureDate: input.departureDate,
      returnDate: input.returnDate,
      purpose: input.purpose,
      projectCode: input.projectCode,
      projectName: input.projectName,
      subproject: input.subproject,
      department: input.department,
      du: input.du,
      businessUnit: input.businessUnit,
      reportingManager: reportingManagerValue,
      travelAdvanceRequired: Boolean(input.travelAdvanceRequired),
      travelArrangedByCompany: Boolean(input.travelArrangedByCompany),
      accommodationArrangedByCompany: Boolean(input.accommodationArrangedByCompany),
      anticipatedCost: Number(input.anticipatedCost || 0),
      advanceAmount: Number(input.advanceAmount || 0),
      forexExchange: input.forexExchange || 'INR',
      currency: input.tripType === 'International' ? input.forexExchange || 'USD' : 'INR',
      estimatedCost: Number(input.anticipatedCost || 0),
      status: TRAVEL_STATUS.PendingReportingManager,
      created: new Date().toISOString(),
      updated: new Date().toISOString(),
      authorEmail: actor.email,
      ...extPatch
    } as any);
  }

  private async patchExtendedGroupColumns(
    id: number,
    input: IGroupTravelCreateInput,
    auditTrailJson: string
  ): Promise<void> {
    try {
      const siteUrl = await this.spService.getTravelRequestSiteUrl();
      const listTitle = await this.spService.getTravelRequestListTitle();
      const digest = await this.spService.getRequestDigest(siteUrl);

      const body: Record<string, any> = {
        TypeOfTravel: input.typeOfTravel,
        VisibleInTravelDesk: false,
        RaisedMode: 'Group',
        GroupEmployees: JSON.stringify(input.groupEmployees),
        AuditTrail: auditTrailJson
      };
      if (input.tripType === 'International' && input.totalCost !== undefined) {
        body.TotalCost = Number(input.totalCost);
      }

      const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
      await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE',
          ...(digest ? { 'X-RequestDigest': digest } : {})
        },
        body: JSON.stringify(body)
      });
    } catch (err) {
      console.warn('[GroupTravelService] Extended columns patch skipped (using local cache):', err);
    }
  }
}
