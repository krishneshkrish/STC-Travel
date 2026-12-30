import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem,
  TravelWorkflowStatus,
  parseAuditTrail
} from '../types/travelTypes';

export interface IPurchaseAdminTravelDetailBundle {
  travel: ITravelRequest | null;
  attachments: ITravelAttachment[];
  transactions: ITravelTransactionItem[];
  conversations: ITravelConversationItem[];
}

export interface IPurchaseAdminApproveParams {
  travel: ITravelRequest;
  remarks?: string;
  actorName: string;
  actorEmail: string;
  actorRole: string;
}

export interface IPurchaseAdminRejectParams {
  travel: ITravelRequest;
  reason: string;
  actorName: string;
  actorEmail: string;
  actorRole: string;
}

export interface IStaleStatusError extends Error {
  isStaleStatus: true;
  latestTravel: ITravelRequest;
}

interface IOptionalColumnInfo {
  auditTrailCol?: string;
  rejectedByRoleCol?: string;
}

interface IFullAuditEntry {
  // AuditTrailHelper.ts schema
  timestamp: string;
  actorName: string;
  actorEmail: string;
  actorRole: string;
  action: string;
  fromStatus: string;
  toStatus: string;
  comment?: string;
  // travelTypes.ts / TravelAuditTrail.tsx display fields
  time: string;
  actor: string;
  role: string;
  text: string;
}

const isPendingPurchaseAdminStatus = (status?: string): boolean =>
  (status || '').trim() === TravelWorkflowStatus.PendingPurchaseAdmin;

export class TravelPurchaseAdminService {
  private context: WebPartContext;
  private spService: TravelSPService;
  private cachedOptionalCols: IOptionalColumnInfo | null = null;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
  }

  public async loadAllTravelRequests(userEmail?: string): Promise<ITravelRequest[]> {
    return this.spService.getTravelRequests(userEmail, true);
  }

  public async loadTravelDetail(
    travelId: string,
    travelNumber?: string
  ): Promise<IPurchaseAdminTravelDetailBundle> {
    const numId = Number(travelId) || 0;

    const [travel, attachments, transactions, conversations] = await Promise.all([
      this.spService.getTravelRequestById(travelId, travelNumber),
      numId > 0 ? this.spService.getTravelRequestAttachments(numId) : Promise.resolve([]),
      this.spService.getTravelTransactions(travelId),
      numId > 0 ? this.spService.getTravelConversations(numId) : Promise.resolve([])
    ]);

    return {
      travel,
      attachments: attachments || [],
      transactions: (transactions || []) as ITravelTransactionItem[],
      conversations: (conversations || []) as ITravelConversationItem[]
    };
  }

  public async addComment(
    travelId: string,
    comment: string
  ): Promise<ITravelConversationItem[]> {
    const numId = Number(travelId) || 0;
    await this.spService.addTravelConversationComment(numId, comment);
    const updated = await this.spService.getTravelConversations(numId);
    return (updated || []) as ITravelConversationItem[];
  }

  private async detectOptionalColumns(): Promise<IOptionalColumnInfo> {
    if (this.cachedOptionalCols) {
      return this.cachedOptionalCols;
    }

    const info: IOptionalColumnInfo = {};

    try {
      const siteUrl = await this.spService.getTravelRequestSiteUrl();
      const listTitle = await this.spService.getTravelRequestListTitle();
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden`;

      const res = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1
      );

      if (res.ok) {
        const data = await res.json();
        const fields: any[] = data.value || (data.d && data.d.results) || [];

        for (let i = 0; i < fields.length; i++) {
          const field = fields[i];
          if (!field || field.ReadOnlyField || field.Hidden) continue;

          const internalName = String(field.InternalName || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');
          const title = String(field.Title || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');

          if (internalName === 'audittrail' || title === 'audittrail') {
            info.auditTrailCol = field.InternalName;
          }
          if (internalName === 'rejectedbyrole' || title === 'rejectedbyrole') {
            info.rejectedByRoleCol = field.InternalName;
          }
        }
      }
    } catch (err) {
      console.warn('[TravelPurchaseAdminService] Could not inspect optional columns:', err);
    }

    this.cachedOptionalCols = info;
    return info;
  }

  private async resolveStatusColumnName(): Promise<string> {
    const fieldMap = await this.spService.getTravelRequestFieldMap();
    return fieldMap.status || 'field_23';
  }

  private async mergeTravelRequestItem(
    itemId: number,
    payload: { [key: string]: any }
  ): Promise<void> {
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const digest = await this.spService.getRequestDigest(siteUrl);

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;

    const headers: { [key: string]: string } = {
      Accept: 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };

    if (digest) {
      headers['X-RequestDigest'] = digest;
    }

    const opts: ISPHttpClientOptions = {
      headers,
      body: JSON.stringify(payload)
    };

    const res = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      opts
    );

    if (!res.ok) {
      const errText = await res.text();
      throw new Error(`SharePoint update failed (${res.status}): ${errText || res.statusText}`);
    }
  }

  private buildFullAuditEntry(params: {
    actorName: string;
    actorEmail: string;
    actorRole: string;
    action: string;
    fromStatus: string;
    toStatus: string;
    comment?: string;
    text: string;
  }): IFullAuditEntry {
    const now = new Date();
    const displayTime = now.toLocaleString('en-GB', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    });

    return {
      timestamp: now.toISOString(),
      actorName: params.actorName,
      actorEmail: params.actorEmail,
      actorRole: params.actorRole,
      action: params.action,
      fromStatus: params.fromStatus,
      toStatus: params.toStatus,
      comment: params.comment,
      time: displayTime,
      actor: params.actorName,
      role: params.actorRole,
      text: params.text
    };
  }

  private async verifyLiveStatusOrThrow(
    travel: ITravelRequest,
    actionVerb: 'approve' | 'reject'
  ): Promise<ITravelRequest> {
    const latest = await this.spService.getTravelRequestById(
      travel.id,
      travel.travelNumber
    );

    if (!latest) {
      throw new Error(
        `Could not reload ${travel.travelNumber || travel.id} from SharePoint. No update was made.`
      );
    }

    if (!isPendingPurchaseAdminStatus(latest.status)) {
      const err = new Error(
        `Cannot ${actionVerb} this request because its current SharePoint status is "${latest.status}" (expected "${TravelWorkflowStatus.PendingPurchaseAdmin}"). The view has been refreshed.`
      ) as IStaleStatusError;
      err.isStaleStatus = true;
      err.latestTravel = latest;
      throw err;
    }

    return latest;
  }

  public async approveTravelRequest(
    params: IPurchaseAdminApproveParams
  ): Promise<ITravelRequest> {
    const { travel, remarks, actorName, actorEmail, actorRole } = params;
    const itemId = Number(travel.id);

    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID.');
    }

    // Re-read live SharePoint status before saving (no stale overwrites)
    const latest = await this.verifyLiveStatusOrThrow(travel, 'approve');
    const oldStatus = latest.status;
    const newStatus = TravelWorkflowStatus.AdminApproved;

    const statusCol = await this.resolveStatusColumnName();
    const optCols = await this.detectOptionalColumns();

    const cleanRemarks = (remarks || '').trim();
    const remarksSuffix = cleanRemarks ? ` | Remarks: ${cleanRemarks}` : '';
    const auditText =
      `Purchase Admin (${actorName}) approved the request. ` +
      `Status changed from "${oldStatus}" to "${newStatus}"` +
      ` (awaiting Travel Desk MD Approval)${remarksSuffix}`;

    const existingAudit = parseAuditTrail(latest.auditTrail);
    const updatedAudit = [
      ...existingAudit,
      this.buildFullAuditEntry({
        actorName,
        actorEmail,
        actorRole,
        action: 'Approve',
        fromStatus: oldStatus,
        toStatus: newStatus,
        comment: cleanRemarks || undefined,
        text: auditText
      })
    ];

    const payload: { [key: string]: any } = {
      [statusCol]: newStatus
    };

    if (optCols.auditTrailCol) {
      payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
    }

    await this.mergeTravelRequestItem(itemId, payload);

    await this.spService.addTravelTransaction(itemId, newStatus, auditText);

    // Re-read directly from SharePoint so UI reflects authoritative server state
    const refreshed = await this.spService.getTravelRequestById(
      travel.id,
      travel.travelNumber
    );

    if (refreshed) {
      return refreshed;
    }

    return {
      ...latest,
      status: newStatus,
      auditTrail: JSON.stringify(updatedAudit)
    };
  }

  public async rejectTravelRequest(
    params: IPurchaseAdminRejectParams
  ): Promise<ITravelRequest> {
    const { travel, reason, actorName, actorEmail, actorRole } = params;
    const itemId = Number(travel.id);

    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID.');
    }

    const cleanReason = (reason || '').trim();
    if (!cleanReason) {
      throw new Error('Please enter a rejection reason before rejecting this travel request.');
    }

    // Re-read live SharePoint status before saving (no stale overwrites)
    const latest = await this.verifyLiveStatusOrThrow(travel, 'reject');
    const oldStatus = latest.status;
    const newStatus = TravelWorkflowStatus.Rejected;

    const statusCol = await this.resolveStatusColumnName();
    const optCols = await this.detectOptionalColumns();

    const auditText =
      `Purchase Admin (${actorName}) rejected the request. ` +
      `Status changed from "${oldStatus}" to "${newStatus}". Reason: ${cleanReason}`;

    const existingAudit = parseAuditTrail(latest.auditTrail);
    const updatedAudit = [
      ...existingAudit,
      this.buildFullAuditEntry({
        actorName,
        actorEmail,
        actorRole,
        action: 'Reject',
        fromStatus: oldStatus,
        toStatus: newStatus,
        comment: cleanReason,
        text: auditText
      })
    ];

    const payload: { [key: string]: any } = {
      [statusCol]: newStatus
    };

    if (optCols.auditTrailCol) {
      payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
    }
    if (optCols.rejectedByRoleCol) {
      payload[optCols.rejectedByRoleCol] = 'Admin Head';
    }

    await this.mergeTravelRequestItem(itemId, payload);

    await this.spService.addTravelTransaction(itemId, newStatus, auditText);

    // Re-read directly from SharePoint so UI reflects authoritative server state
    const refreshed = await this.spService.getTravelRequestById(
      travel.id,
      travel.travelNumber
    );

    if (refreshed) {
      return refreshed;
    }

    return {
      ...latest,
      status: newStatus,
      auditTrail: JSON.stringify(updatedAudit)
    };
  }
}
