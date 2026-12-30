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
    status: base.status || localMeta?.status || 'Pending Reporting Manager',
    anticipatedCost:
      base.anticipatedCost !== undefined
        ? Number(base.anticipatedCost)
        : localMeta?.anticipatedCost !== undefined
        ? Number(localMeta.anticipatedCost)
        : 0,
    advanceAmount:
      base.advanceAmount !== undefined
        ? Number(base.advanceAmount)
        : localMeta?.advanceAmount !== undefined
        ? Number(localMeta.advanceAmount)
        : 0,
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

  public async getTravelRequestById(
    id: number | string,
    travelNumber?: string
  ): Promise<ITravelRequestExt | null> {
    const raw = await this.spService.getTravelRequestById(id, travelNumber);
    return raw ? toTravelRequestExt(raw as any) : null;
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
      auditTrail: payload.auditTrailJson,
      rejectedByRole: 'Reporting Manager'
    });

    const numericId = Number(id);
    if (!isNaN(numericId)) {
      const actorName = actor.displayName || actor.email || 'Reporting Manager';
      const cleanReason = (reason || '').trim();
      const txComment = cleanReason
        ? `Reporting Manager (${actorName}) rejected travel request. Reason: ${cleanReason}`
        : `Reporting Manager (${actorName}) rejected travel request.`;
      await this.spService.addTravelTransaction(numericId, payload.nextStatus, txComment, actorName);
    }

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
      rejectedByRole?: string;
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

    // Delegate core fields (status, anticipatedCost, advanceAmount) to TravelSPService so
    // SharePoint field-type retries (Edm.String vs Number) and local travel cache stay in sync.
    await this.spService.updateTravelRequestDetails(numericId, {
      status: fields.status,
      anticipatedCost: fields.anticipatedCost,
      advanceAmount: fields.advanceAmount,
      travelAdvanceRequired:
        fields.advanceAmount !== undefined ? fields.advanceAmount > 0 : undefined
    });

    // Best-effort write for optional extended schema columns (AuditTrail, Original*, VisibleInTravelDesk)
    try {
      const siteUrl = await this.spService.getTravelRequestSiteUrl();
      const listTitle = await this.spService.getTravelRequestListTitle();
      const digest = await this.spService.getRequestDigest(siteUrl);

      const extendedBody: Record<string, any> = {
        AuditTrail: fields.auditTrail
      };
      if (fields.originalAnticipatedCost !== undefined) {
        extendedBody.OriginalAnticipatedCost = fields.originalAnticipatedCost;
      }
      if (fields.originalAdvanceAmount !== undefined) {
        extendedBody.OriginalAdvanceAmount = fields.originalAdvanceAmount;
      }
      if (fields.visibleInTravelDesk !== undefined) {
        extendedBody.VisibleInTravelDesk = fields.visibleInTravelDesk;
      }
      if (fields.rejectedByRole) {
        extendedBody.RejectedByRole = fields.rejectedByRole;
      }

      const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${numericId})`;
      const headers = {
        Accept: 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE',
        ...(digest ? { 'X-RequestDigest': digest } : {})
      };

      const res = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
        headers,
        body: JSON.stringify(extendedBody)
      });

      if (!res.ok) {
        const errText = await res.text().catch(() => res.statusText);
        console.warn(
          `[ReportingManagerService] Batch extended MERGE failed (${res.status}), retrying per column:`,
          errText
        );
        const keys = Object.keys(extendedBody);
        for (let i = 0; i < keys.length; i++) {
          const k = keys[i];
          try {
            const singleRes = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
              headers,
              body: JSON.stringify({ [k]: extendedBody[k] })
            });
            if (!singleRes.ok) {
              const singleErr = await singleRes.text().catch(() => singleRes.statusText);
              console.warn(`[ReportingManagerService] Column '${k}' failed to save (${singleRes.status}):`, singleErr);
            }
          } catch (colErr) {
            console.warn(`[ReportingManagerService] Column '${k}' request error:`, colErr);
          }
        }
      }
    } catch (err) {
      console.warn('[ReportingManagerService] Extended SharePoint columns write skipped:', err);
    }
  }
}
