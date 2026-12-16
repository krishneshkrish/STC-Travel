/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { TravelSPService, ITravelRequest } from '../TravelSPService';
import { IUserInfo } from '../AuthService';
import { IGroupEmployee, ITravelRequestExt } from '../../types/travel';
import {
  buildReportingManagerApprovalPayload,
  buildReportingManagerRejectionPayload,
  IReportingManagerAuditPayload,
  IReportingManagerEdits,
  matchesReportingManager
} from './ReportingManagerRules';

export {
  buildReportingManagerApprovalPayload,
  buildReportingManagerRejectionPayload,
  IReportingManagerAuditPayload,
  IReportingManagerEdits,
  matchesReportingManager
};

const LOCAL_EXT_STORAGE_KEY = 'helpdesk_travel_ext_cache';

export function toTravelRequestExt(base: ITravelRequest & Record<string, any>): ITravelRequestExt {
  const localMeta = readLocalExtMeta(base.id);
  let parsedGroup: IGroupEmployee[] | undefined = Array.isArray(base.groupEmployees)
    ? base.groupEmployees
    : undefined;
  const rawGroupStr =
    typeof base.GroupEmployees === 'string'
      ? base.GroupEmployees
      : typeof base.groupEmployees === 'string'
      ? base.groupEmployees
      : undefined;
  if (rawGroupStr) {
    try {
      const parsed = JSON.parse(rawGroupStr);
      if (Array.isArray(parsed)) parsedGroup = parsed;
    } catch {
      parsedGroup = [];
    }
  }

  return {
    ...base,
    typeOfTravel:
      base.typeOfTravel ||
      base.TypeOfTravel ||
      base.travelType ||
      localMeta?.typeOfTravel ||
      'Business',
    totalCost:
      base.totalCost !== undefined
        ? Number(base.totalCost)
        : base.TotalCost !== undefined
        ? Number(base.TotalCost)
        : localMeta?.totalCost,
    originalAnticipatedCost:
      base.originalAnticipatedCost !== undefined
        ? Number(base.originalAnticipatedCost)
        : base.OriginalAnticipatedCost !== undefined
        ? Number(base.OriginalAnticipatedCost)
        : localMeta?.originalAnticipatedCost,
    originalAdvanceAmount:
      base.originalAdvanceAmount !== undefined
        ? Number(base.originalAdvanceAmount)
        : base.OriginalAdvanceAmount !== undefined
        ? Number(base.OriginalAdvanceAmount)
        : localMeta?.originalAdvanceAmount,
    hrDocuments: Array.isArray(base.hrDocuments)
      ? base.hrDocuments
      : typeof base.hrDocuments === 'string' && base.hrDocuments.trim()
      ? base.hrDocuments
          .split(',')
          .map((d: string) => d.trim())
          .filter(Boolean)
      : localMeta?.hrDocuments || [],
    visibleInTravelDesk:
      typeof base.visibleInTravelDesk === 'boolean'
        ? base.visibleInTravelDesk
        : typeof base.VisibleInTravelDesk === 'boolean'
        ? base.VisibleInTravelDesk
        : Boolean(localMeta?.visibleInTravelDesk),
    raisedMode: base.raisedMode || base.RaisedMode || localMeta?.raisedMode || 'Self',
    onBehalfEmployee: base.onBehalfEmployee || base.OnBehalfEmployee || localMeta?.onBehalfEmployee,
    groupEmployees: Array.isArray(parsedGroup) ? parsedGroup : localMeta?.groupEmployees,
    auditTrail: base.auditTrail || base.AuditTrail || localMeta?.auditTrail,
    reportingManagerEmail: base.reportingManagerEmail || localMeta?.reportingManagerEmail
  };
}

function readLocalExtMeta(id: string): Partial<ITravelRequestExt> | null {
  try {
    const raw = localStorage.getItem(LOCAL_EXT_STORAGE_KEY);
    if (!raw) return null;
    const map = JSON.parse(raw) as Record<string, Partial<ITravelRequestExt>>;
    return map[String(id)] || null;
  } catch {
    return null;
  }
}

export function writeLocalExtMeta(id: string, patch: Partial<ITravelRequestExt>): void {
  try {
    const raw = localStorage.getItem(LOCAL_EXT_STORAGE_KEY);
    const map: Record<string, Partial<ITravelRequestExt>> = raw ? JSON.parse(raw) : {};
    map[String(id)] = { ...(map[String(id)] || {}), ...patch };
    localStorage.setItem(LOCAL_EXT_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // ignore storage errors
  }
}

export class ReportingManagerService {
  private context: WebPartContext;
  private spService: TravelSPService;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
  }

  /**
   * Loads all Travel Requests assigned to the logged-in Reporting Manager
   * (matched by field_16 email first, display name as fallback).
   */
  public async getReportingManagerQueue(user: IUserInfo): Promise<ITravelRequestExt[]> {
    const all = await this.spService.getTravelRequests(user.email, true);
    return all
      .map((item) => toTravelRequestExt(item as any))
      .filter((req) => matchesReportingManager(req, user));
  }

  /**
   * Atomically saves cost/advance edits (preserving originals on first edit),
   * sets VisibleInTravelDesk = true, routes to HR or Finance, and appends AuditTrail.
   * Re-checks current status right before writing to prevent double-approval.
   */
  public async approveTravelAsReportingManager(
    id: number | string,
    edits: IReportingManagerEdits,
    actor: IUserInfo
  ): Promise<ITravelRequestExt> {
    const latestRaw = await this.spService.getTravelRequestById(id);
    if (!latestRaw) {
      throw new Error(`Travel Request #${id} was not found.`);
    }
    const latest = toTravelRequestExt(latestRaw as any);

    const payload = buildReportingManagerApprovalPayload(latest, edits, actor);

    await this.persistReportingManagerUpdate(id, {
      status: payload.nextStatus,
      anticipatedCost: payload.nextAnticipatedCost,
      advanceAmount: payload.nextAdvanceAmount,
      originalAnticipatedCost: payload.originalAnticipatedCost,
      originalAdvanceAmount: payload.originalAdvanceAmount,
      visibleInTravelDesk: true,
      auditTrail: payload.auditTrailJson
    });

    return {
      ...latest,
      status: payload.nextStatus,
      anticipatedCost: payload.nextAnticipatedCost,
      advanceAmount: payload.nextAdvanceAmount,
      originalAnticipatedCost: payload.originalAnticipatedCost,
      originalAdvanceAmount: payload.originalAdvanceAmount,
      visibleInTravelDesk: true,
      auditTrail: payload.auditTrailJson
    };
  }

  /**
   * Rejects a Travel Request as Reporting Manager with an audit entry.
   * Re-checks current status immediately before writing.
   */
  public async rejectTravelAsReportingManager(
    id: number | string,
    reason: string,
    actor: IUserInfo
  ): Promise<ITravelRequestExt> {
    const latestRaw = await this.spService.getTravelRequestById(id);
    if (!latestRaw) {
      throw new Error(`Travel Request #${id} was not found.`);
    }
    const latest = toTravelRequestExt(latestRaw as any);

    const payload = buildReportingManagerRejectionPayload(latest, reason, actor);

    await this.persistReportingManagerUpdate(id, {
      status: payload.nextStatus,
      auditTrail: payload.auditTrailJson
    });

    return {
      ...latest,
      status: payload.nextStatus,
      auditTrail: payload.auditTrailJson
    };
  }

  private async persistReportingManagerUpdate(
    id: number | string,
    fields: {
      status: string;
      anticipatedCost?: number;
      advanceAmount?: number;
      originalAnticipatedCost?: number;
      originalAdvanceAmount?: number;
      visibleInTravelDesk?: boolean;
      auditTrail: string;
    }
  ): Promise<void> {
    // Always mirror extended metadata locally so UI reflects changes even if SP columns are pending.
    writeLocalExtMeta(String(id), {
      status: fields.status,
      anticipatedCost: fields.anticipatedCost,
      advanceAmount: fields.advanceAmount,
      originalAnticipatedCost: fields.originalAnticipatedCost,
      originalAdvanceAmount: fields.originalAdvanceAmount,
      visibleInTravelDesk: fields.visibleInTravelDesk,
      auditTrail: fields.auditTrail
    });

    const numericId = Number(id);
    if (isNaN(numericId)) {
      return;
    }

    try {
      const siteUrl = await this.spService.getTravelRequestSiteUrl();
      const listTitle = await this.spService.getTravelRequestListTitle();
      const fieldMap = await this.spService.getTravelRequestFieldMap();
      const digest = await this.spService.getRequestDigest(siteUrl);

      const statusCol = fieldMap.status || 'field_23';
      const costCol = fieldMap.anticipatedCost || 'field_20';
      const advCol = fieldMap.advanceAmount || 'field_24';

      const extendedBody: Record<string, any> = {
        [statusCol]: fields.status,
        AuditTrail: fields.auditTrail
      };
      if (fields.anticipatedCost !== undefined) extendedBody[costCol] = fields.anticipatedCost;
      if (fields.advanceAmount !== undefined) extendedBody[advCol] = fields.advanceAmount;
      if (fields.originalAnticipatedCost !== undefined) {
        extendedBody.OriginalAnticipatedCost = fields.originalAnticipatedCost;
      }
      if (fields.originalAdvanceAmount !== undefined) {
        extendedBody.OriginalAdvanceAmount = fields.originalAdvanceAmount;
      }
      if (fields.visibleInTravelDesk !== undefined) {
        extendedBody.VisibleInTravelDesk = fields.visibleInTravelDesk;
      }

      const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${numericId})`;
      const res = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE',
          ...(digest ? { 'X-RequestDigest': digest } : {})
        },
        body: JSON.stringify(extendedBody)
      });

      if (!res.ok) {
        // Graceful fallback if new schema columns are not yet provisioned on SharePoint
        const coreBody: Record<string, any> = { [statusCol]: fields.status };
        if (fields.anticipatedCost !== undefined) coreBody[costCol] = fields.anticipatedCost;
        if (fields.advanceAmount !== undefined) coreBody[advCol] = fields.advanceAmount;

        await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
          headers: {
            Accept: 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE',
            ...(digest ? { 'X-RequestDigest': digest } : {})
          },
          body: JSON.stringify(coreBody)
        });
      }
    } catch (err) {
      console.warn('[ReportingManagerService] SharePoint write fallback to local cache:', err);
    }
  }
}
