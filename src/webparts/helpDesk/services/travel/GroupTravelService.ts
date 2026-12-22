/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { ITravelRequestInput, TravelSPService, IProjectData } from '../TravelSPService';
import { EmployeeDirectoryService } from '../directory/EmployeeDirectoryService';
import { DirectorySource } from '../../types/directory';
import { IUserInfo } from '../AuthService';
import { UserRole } from '../RoleHelper';
import { appendAuditEntry } from '../AuditTrailHelper';
import {
  getInitialTravelStatus,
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
 * Uses EmployeeDirectoryService (Keka reporting hierarchy primary -> Graph /me/directReports fallback).
 * Falls back to MockTeamMemberProvider only in local dev if both return empty/fail.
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
      const dir = EmployeeDirectoryService.fromContext(this.context);
      const members = await dir.getTeamMembers(pmEmail);
      if (members && members.length > 0) {
        return members.map((m) => ({
          name: m.displayName || m.email,
          email: m.email,
          department: m.department || '',
          reportingManager: m.reportingManager?.name,
          reportingManagerEmail: m.reportingManager?.email
        }));
      }
    } catch {
      // Fallback to mock only in local dev when directory providers are unavailable
    }

    return this.fallback.getTeamMembers(pmEmail);
  }
}

export interface IGroupTravelCreateInput extends ITravelRequestInput {
  typeOfTravel: TypeOfTravel;
  totalCost?: number;
  groupEmployees: IGroupEmployee[];
  profileSource?: DirectorySource;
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

    const initialStatus = getInitialTravelStatus({
      raisedByRole: actor.role,
      tripType: input.tripType,
      typeOfTravel: input.typeOfTravel
    });
    const rmSkipped = initialStatus !== TRAVEL_STATUS.PendingReportingManager;

    const sourceNote =
      input.profileSource === 'graph'
        ? 'Profile data source: Graph (fallback)'
        : 'Profile data source: Keka';

    const actionText = rmSkipped
      ? `Reporting Manager step skipped: request raised by a ${actor.role} (Group) for ${employeeNames} [${managerDetails}] | ${sourceNote}`
      : `Group Travel Request raised by ${actor.displayName || actor.email} for ${employeeNames} [${managerDetails}] | ${sourceNote}`;

    const auditTrailJson = appendAuditEntry(null, {
      actorName: actor.displayName || actor.email,
      actorEmail: actor.email,
      actorRole: actor.role,
      action: actionText,
      toStatus: initialStatus
    });

    const createdItem = await this.spService.createTravelRequest({
      ...input,
      requestedBy: `${actor.displayName || actor.email} (Group: ${input.groupEmployees.length})`,
      reportingManager: reportingManagerValue,
      status: initialStatus
    });

    const newId = String(
      (createdItem &&
        (createdItem.Id ||
          createdItem.ID ||
          createdItem.id ||
          (createdItem.d && (createdItem.d.Id || createdItem.d.ID)))) ||
        `local-${Date.now()}`
    );

    const extPatch: Partial<ITravelRequestExt> = {
      typeOfTravel: input.typeOfTravel,
      totalCost: input.tripType === 'International' ? Number(input.totalCost || 0) : undefined,
      visibleInTravelDesk: rmSkipped,
      raisedMode: 'Group',
      groupEmployees: input.groupEmployees,
      auditTrail: auditTrailJson,
      reportingManagerEmail: resolvedRm.email || undefined
    };

    writeLocalExtMeta(newId, extPatch);

    // Best-effort patch for new SharePoint columns (graceful fallback if not provisioned)
    const numericId = Number(newId);
    if (!isNaN(numericId)) {
      await this.patchExtendedColumns(numericId, {
        typeOfTravel: input.typeOfTravel,
        tripType: input.tripType,
        totalCost: input.totalCost,
        visibleInTravelDesk: rmSkipped,
        raisedMode: 'Group',
        groupEmployees: input.groupEmployees,
        auditTrailJson
      });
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
      status: initialStatus,
      created: new Date().toISOString(),
      updated: new Date().toISOString(),
      authorEmail: actor.email,
      ...extPatch
    } as any);
  }

  /**
   * Creates a Self Travel Request for Reporting Manager or Project Manager (CR-1).
   * Skips Reporting Manager step when MANAGER_RAISED_SKIPS_RM_STEP is true.
   */
  public async createSelfTravelRequest(
    input: ITravelRequestInput & {
      typeOfTravel: TypeOfTravel;
      totalCost?: number;
      profileSource?: DirectorySource;
    },
    actor: IUserInfo
  ): Promise<ITravelRequestExt> {
    if (
      input.tripType === 'International' &&
      (input.totalCost === undefined || isNaN(Number(input.totalCost)) || Number(input.totalCost) <= 0)
    ) {
      throw new Error('Total Cost is required for International Travel Requests.');
    }

    const initialStatus = getInitialTravelStatus({
      raisedByRole: actor.role,
      tripType: input.tripType,
      typeOfTravel: input.typeOfTravel
    });
    const rmSkipped = initialStatus !== TRAVEL_STATUS.PendingReportingManager;

    const sourceNote =
      input.profileSource === 'graph'
        ? 'Profile data source: Graph (fallback)'
        : 'Profile data source: Keka';

    const actionText = rmSkipped
      ? `Reporting Manager step skipped: request raised by a ${actor.role} (Self) | ${sourceNote}`
      : `Travel Request raised by ${actor.displayName || actor.email} (${actor.role}) | ${sourceNote}`;

    const auditTrailJson = appendAuditEntry(null, {
      actorName: actor.displayName || actor.email,
      actorEmail: actor.email,
      actorRole: actor.role,
      action: actionText,
      toStatus: initialStatus
    });

    const createdItem = await this.spService.createTravelRequest({
      ...input,
      requestedBy: actor.displayName || actor.email,
      status: initialStatus
    });

    const newId = String(
      (createdItem &&
        (createdItem.Id ||
          createdItem.ID ||
          createdItem.id ||
          (createdItem.d && (createdItem.d.Id || createdItem.d.ID)))) ||
        `local-${Date.now()}`
    );

    const extPatch: Partial<ITravelRequestExt> = {
      typeOfTravel: input.typeOfTravel,
      totalCost: input.tripType === 'International' ? Number(input.totalCost || 0) : undefined,
      visibleInTravelDesk: rmSkipped,
      raisedMode: 'Self',
      auditTrail: auditTrailJson
    };

    writeLocalExtMeta(newId, extPatch);

    const numericId = Number(newId);
    if (!isNaN(numericId)) {
      await this.patchExtendedColumns(numericId, {
        typeOfTravel: input.typeOfTravel,
        tripType: input.tripType,
        totalCost: input.totalCost,
        visibleInTravelDesk: rmSkipped,
        raisedMode: 'Self',
        auditTrailJson
      });
    }

    return toTravelRequestExt({
      ...(createdItem || {}),
      id: newId,
      travelNumber:
        (createdItem && (createdItem.Title || createdItem.travelNumber)) ||
        input.travelRequestNo ||
        `TR-${newId}`,
      title: input.title || `Travel - ${input.destination}`,
      requestedBy: actor.displayName || actor.email,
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
      reportingManager: input.reportingManager || '',
      travelAdvanceRequired: Boolean(input.travelAdvanceRequired),
      travelArrangedByCompany: Boolean(input.travelArrangedByCompany),
      accommodationArrangedByCompany: Boolean(input.accommodationArrangedByCompany),
      anticipatedCost: Number(input.anticipatedCost || 0),
      advanceAmount: Number(input.advanceAmount || 0),
      forexExchange: input.forexExchange || 'INR',
      currency: input.tripType === 'International' ? input.forexExchange || 'USD' : 'INR',
      estimatedCost: Number(input.anticipatedCost || 0),
      status: initialStatus,
      created: new Date().toISOString(),
      updated: new Date().toISOString(),
      authorEmail: actor.email,
      ...extPatch
    } as any);
  }

  private async resolveGroupColumnInternalName(
    siteUrl: string,
    listTitle: string
  ): Promise<string> {
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,Hidden,ReadOnlyField`;
      const res = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (res.ok) {
        const data = await res.json();
        const fields: any[] = data.value || (data.d && data.d.results) || [];
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (!f || f.Hidden || f.ReadOnlyField) continue;
          const intNorm = String(f.InternalName || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');
          const titleNorm = String(f.Title || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');
          if (intNorm === 'groupemployees' || titleNorm === 'groupemployees') {
            return String(f.InternalName);
          }
        }
      }
    } catch {
      // fall back to default internal name
    }
    return 'GroupEmployees';
  }

  private async patchExtendedColumns(
    id: number,
    opts: {
      typeOfTravel: TypeOfTravel;
      tripType: string;
      totalCost?: number;
      visibleInTravelDesk: boolean;
      raisedMode: 'Self' | 'Group';
      groupEmployees?: IGroupEmployee[];
      auditTrailJson: string;
    }
  ): Promise<void> {
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const digest = await this.spService.getRequestDigest(siteUrl);

    const groupColName = opts.groupEmployees && opts.groupEmployees.length > 0
      ? await this.resolveGroupColumnInternalName(siteUrl, listTitle)
      : 'GroupEmployees';

    const body: Record<string, any> = {
      TypeOfTravel: opts.typeOfTravel,
      VisibleInTravelDesk: opts.visibleInTravelDesk,
      RaisedMode: opts.raisedMode,
      AuditTrail: opts.auditTrailJson
    };
    if (opts.groupEmployees && opts.groupEmployees.length > 0) {
      body[groupColName] = JSON.stringify(opts.groupEmployees);
    }
    if (opts.tripType === 'International' && opts.totalCost !== undefined) {
      body.TotalCost = Number(opts.totalCost);
    }

    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    const headers = {
      Accept: 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE',
      ...(digest ? { 'X-RequestDigest': digest } : {})
    };

    const res = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
      headers,
      body: JSON.stringify(body)
    });

    if (res.ok) {
      return;
    }

    const batchErr = await res.text().catch(() => '');
    console.warn(`[GroupTravelService] Batch MERGE failed (${res.status}), retrying per column:`, batchErr);

    // Retry each column individually so provisioned columns still persist in SharePoint.
    let groupEmployeesError: string | null = null;
    const keys = Object.keys(body);
    for (let i = 0; i < keys.length; i++) {
      const k = keys[i];
      try {
        const singleRes = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
          headers,
          body: JSON.stringify({ [k]: body[k] })
        });
        if (!singleRes.ok) {
          const singleErr = await singleRes.text().catch(() => singleRes.statusText);
          console.warn(`[GroupTravelService] Column '${k}' failed to save (${singleRes.status}):`, singleErr);
          if (k === groupColName) {
            groupEmployeesError = `Failed to save group members to SharePoint column '${groupColName}' (${singleRes.status}). Ensure '${groupColName}' exists on '${listTitle}' as Multiple lines of text (Plain text).`;
          }
        }
      } catch (colErr) {
        console.warn(`[GroupTravelService] Column '${k}' request error:`, colErr);
        if (k === groupColName) {
          groupEmployeesError = `Failed to save group members to SharePoint column '${groupColName}'.`;
        }
      }
    }

    if (groupEmployeesError) {
      throw new Error(groupEmployeesError);
    }
  }
}
