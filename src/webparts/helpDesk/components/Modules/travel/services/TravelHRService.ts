import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import {
  ITravelAttachment,
  ITravelAuditEntry,
  ITravelConversationItem,
  ITravelTransactionItem,
  TravelWorkflowStatus,
  isPendingHrReviewStatus,
  parseAuditTrail,
  parseHrDocuments
} from '../types/travelTypes';

export interface ITravelDetailBundle {
  travel: ITravelRequest | null;
  attachments: ITravelAttachment[];
  transactions: ITravelTransactionItem[];
  conversations: ITravelConversationItem[];
  statusChoices: string[];
}

export interface IHRApproveParams {
  travel: ITravelRequest;
  files: File[];
  remarks?: string;
  actorName: string;
  actorEmail?: string;
}

export interface IHRRejectParams {
  travel: ITravelRequest;
  reason: string;
  actorName: string;
  actorEmail?: string;
}

export interface IHRUploadDocsParams {
  travel: ITravelRequest;
  files: File[];
  actorName: string;
}

interface IOptionalColumnInfo {
  hrDocumentsCol?: string;
  hrDocumentsType?: string;
  auditTrailCol?: string;
  auditTrailType?: string;
  rejectedByRoleCol?: string;
}

/**
 * Dedicated SharePoint service for the Travel Request HR workflow.
 * Wraps existing SPService connections without altering unrelated modules.
 */
export class TravelHRService {
  private context: WebPartContext;
  private spService: TravelSPService;
  private cachedOptionalCols: IOptionalColumnInfo | null = null;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
  }

  public async loadAllTravelRequests(userEmail?: string): Promise<ITravelRequest[]> {
    // HR has full read/audit visibility across Travel Requests per BRD Section 3
    return this.spService.getTravelRequests(userEmail, true);
  }

  public async loadTravelDetail(travelId: string, travelNumber?: string): Promise<ITravelDetailBundle> {
    const numId = Number(travelId) || 0;
    const [travel, attachments, transactions, conversations, statusChoices] = await Promise.all([
      this.spService.getTravelRequestById(travelId, travelNumber),
      numId > 0 ? this.spService.getTravelRequestAttachments(numId) : Promise.resolve([]),
      this.spService.getTravelTransactions(travelId),
      numId > 0 ? this.spService.getTravelConversations(numId) : Promise.resolve([]),
      this.spService.getTravelStatusChoices()
    ]);

    return {
      travel,
      attachments: attachments || [],
      transactions: (transactions || []) as ITravelTransactionItem[],
      conversations: (conversations || []) as ITravelConversationItem[],
      statusChoices: statusChoices || []
    };
  }

  public async addComment(travelId: string, comment: string): Promise<ITravelConversationItem[]> {
    const numId = Number(travelId) || 0;
    await this.spService.addTravelConversationComment(numId, comment);
    const updated = await this.spService.getTravelConversations(numId);
    return (updated || []) as ITravelConversationItem[];
  }

  /**
   * Inspects the TravelRequest SharePoint list metadata once to discover whether
   * optional BRD v1.1 columns (HRDocuments, AuditTrail) are provisioned yet.
   * Never invents or writes unprovisioned columns.
   */
  private async detectOptionalColumns(): Promise<IOptionalColumnInfo> {
    if (this.cachedOptionalCols) {
      return this.cachedOptionalCols;
    }

    const info: IOptionalColumnInfo = {};
    try {
      const siteUrl = await this.spService.getTravelRequestSiteUrl();
      const listTitle = await this.spService.getTravelRequestListTitle();
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden`;
      const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (res.ok) {
        const data = await res.json();
        const fields: any[] = data.value || (data.d && data.d.results) || [];
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (!f || f.ReadOnlyField || f.Hidden) continue;
          const intNorm = String(f.InternalName || '').toLowerCase().replace(/[\s_x0020]/g, '');
          const titleNorm = String(f.Title || '').toLowerCase().replace(/[\s_x0020]/g, '');
          if (intNorm === 'hrdocuments' || titleNorm === 'hrdocuments') {
            info.hrDocumentsCol = f.InternalName;
            info.hrDocumentsType = f.TypeAsString;
          }
          if (intNorm === 'audittrail' || titleNorm === 'audittrail') {
            info.auditTrailCol = f.InternalName;
            info.auditTrailType = f.TypeAsString;
          }
          if (intNorm === 'rejectedbyrole' || titleNorm === 'rejectedbyrole') {
            info.rejectedByRoleCol = f.InternalName;
          }
        }
      }
    } catch (err) {
      console.warn('[TravelHRService] Could not inspect optional SharePoint columns:', err);
    }

    this.cachedOptionalCols = info;
    return info;
  }

  private async mergeTravelRequestItem(itemId: number, payload: { [key: string]: any }): Promise<void> {
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const digest = await this.spService.getRequestDigest(siteUrl);

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) {
      headers['X-RequestDigest'] = digest;
    }

    let currentPayload: { [key: string]: any } = { ...payload };
    let attempts = 0;
    const maxAttempts = 4;

    while (attempts < maxAttempts && Object.keys(currentPayload).length > 0) {
      attempts++;
      const opts: ISPHttpClientOptions = {
        headers,
        body: JSON.stringify(currentPayload)
      };
      const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, opts);
      if (res.ok) {
        return;
      }

      const errText = await res.text();
      // If a secondary/optional column is missing, strip only that column and retry
      const missingMatch = errText.match(/The property '([^']+)' does not exist/i);
      if (missingMatch && missingMatch[1] && Object.prototype.hasOwnProperty.call(currentPayload, missingMatch[1])) {
        const badCol = missingMatch[1];
        delete currentPayload[badCol];
        if (Object.keys(currentPayload).length === 0) {
          throw new Error(`SharePoint rejected update because column '${badCol}' does not exist on list '${listTitle}'.`);
        }
        continue;
      }

      if (res.status === 400 && (errText.toLowerCase().indexOf('choice') !== -1 || errText.toLowerCase().indexOf('invalid') !== -1)) {
        throw new Error(
          `SharePoint rejected the status update on '${listTitle}' (${errText}). Verify the SharePoint Status choice column includes the BRD v1.1 statuses ('Pending HR Review', 'Pending Finance Review', 'Rejected').`
        );
      }

      throw new Error(`SharePoint update failed (${res.status}): ${errText || res.statusText}`);
    }
  }

  private buildAuditEntry(actorName: string, text: string): ITravelAuditEntry {
    return {
      time: new Date().toLocaleString('en-GB', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit'
      }),
      actor: actorName,
      role: 'HR',
      text
    };
  }

  private syncLocalTravelCache(
    travelId: string,
    updates: Partial<ITravelRequest>
  ): void {
    try {
      const raw = localStorage.getItem('nest_local_travel_requests');
      if (!raw) return;
      const list: ITravelRequest[] = JSON.parse(raw);
      let changed = false;
      for (let i = 0; i < list.length; i++) {
        if (String(list[i].id) === String(travelId)) {
          list[i] = { ...list[i], ...updates };
          changed = true;
          break;
        }
      }
      if (changed) {
        localStorage.setItem('nest_local_travel_requests', JSON.stringify(list));
      }
    } catch {
      // ignore cache sync error
    }
  }

  private async resolveStatusColumnName(): Promise<string> {
    const fieldMap = await this.spService.getTravelRequestFieldMap();
    return fieldMap.status || 'field_23';
  }

  public async uploadSupportingDocumentsOnly(params: IHRUploadDocsParams): Promise<{
    uploadedNames: string[];
    allHrDocs: string[];
    attachments: ITravelAttachment[];
  }> {
    const { travel, files, actorName } = params;
    const itemId = Number(travel.id);
    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID for SharePoint attachment upload.');
    }
    if (!files || files.length === 0) {
      throw new Error('Please select at least one supporting document to upload.');
    }

    const uploadedNames: string[] = [];
    for (let i = 0; i < files.length; i++) {
      await this.spService.uploadTravelRequestAttachment(itemId, files[i]);
      uploadedNames.push(files[i].name);
    }

    const existingDocs = parseHrDocuments(travel.hrDocuments);
    const mergedDocs: string[] = [...existingDocs];
    for (let i = 0; i < uploadedNames.length; i++) {
      if (mergedDocs.indexOf(uploadedNames[i]) === -1) {
        mergedDocs.push(uploadedNames[i]);
      }
    }

    const optCols = await this.detectOptionalColumns();
    const existingAudit = parseAuditTrail(travel.auditTrail);
    const newAuditEntry = this.buildAuditEntry(
      actorName,
      `HR uploaded supporting document(s): ${uploadedNames.join(', ')}`
    );
    const updatedAudit = [...existingAudit, newAuditEntry];

    const optionalUpdate: { [key: string]: any } = {};
    if (optCols.hrDocumentsCol) {
      optionalUpdate[optCols.hrDocumentsCol] =
        optCols.hrDocumentsType === 'Note' ? JSON.stringify(mergedDocs) : mergedDocs.join(', ');
    }
    if (optCols.auditTrailCol) {
      optionalUpdate[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
    }

    if (Object.keys(optionalUpdate).length > 0) {
      await this.mergeTravelRequestItem(itemId, optionalUpdate);
    }

    await this.spService.addTravelTransaction(
      itemId,
      travel.status || TravelWorkflowStatus.PendingHRReview,
      `HR (${actorName}) uploaded supporting document(s): ${uploadedNames.join(', ')}`
    );

    const freshAttachments = await this.spService.getTravelRequestAttachments(itemId);
    this.syncLocalTravelCache(travel.id, {
      hrDocuments: JSON.stringify(mergedDocs),
      auditTrail: JSON.stringify(updatedAudit)
    });

    return {
      uploadedNames,
      allHrDocs: mergedDocs,
      attachments: freshAttachments
    };
  }

  public async approveAndForwardToFinance(params: IHRApproveParams): Promise<ITravelRequest> {
    const { travel, files, remarks, actorName } = params;
    const itemId = Number(travel.id);
    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID.');
    }
    if (!isPendingHrReviewStatus(travel.status)) {
      throw new Error(`Cannot perform HR approval when status is '${travel.status}'. Expected '${TravelWorkflowStatus.PendingHRReview}'.`);
    }

    // Check existing attachments + queued files
    const existingAttachments = await this.spService.getTravelRequestAttachments(itemId);
    const existingHrDocs = parseHrDocuments(travel.hrDocuments);
    if (files.length === 0 && existingHrDocs.length === 0 && existingAttachments.length === 0) {
      throw new Error('Please upload at least one HR supporting document before forwarding to Finance Manager.');
    }

    const uploadedNames: string[] = [];
    for (let i = 0; i < files.length; i++) {
      await this.spService.uploadTravelRequestAttachment(itemId, files[i]);
      uploadedNames.push(files[i].name);
    }

    const mergedDocs: string[] = [...existingHrDocs];
    for (let i = 0; i < uploadedNames.length; i++) {
      if (mergedDocs.indexOf(uploadedNames[i]) === -1) {
        mergedDocs.push(uploadedNames[i]);
      }
    }
    if (mergedDocs.length === 0 && existingAttachments.length > 0) {
      for (let i = 0; i < existingAttachments.length; i++) {
        if (mergedDocs.indexOf(existingAttachments[i].FileName) === -1) {
          mergedDocs.push(existingAttachments[i].FileName);
        }
      }
    }

    const statusCol = await this.resolveStatusColumnName();
    const optCols = await this.detectOptionalColumns();

    const docSummary = uploadedNames.length > 0
      ? `uploaded ${uploadedNames.join(', ')}`
      : `verified supporting document(s) (${mergedDocs.join(', ')})`;
    const remarksSuffix = remarks && remarks.trim() ? ` | Remarks: ${remarks.trim()}` : '';
    const auditText = `HR (${actorName}) ${docSummary} & forwarded to Finance Manager (${TravelWorkflowStatus.PendingFinanceReview})${remarksSuffix}`;

    const existingAudit = parseAuditTrail(travel.auditTrail);
    const updatedAudit = [...existingAudit, this.buildAuditEntry(actorName, auditText)];

    const payload: { [key: string]: any } = {
      [statusCol]: TravelWorkflowStatus.PendingFinanceReview
    };
    if (optCols.hrDocumentsCol) {
      payload[optCols.hrDocumentsCol] =
        optCols.hrDocumentsType === 'Note' ? JSON.stringify(mergedDocs) : mergedDocs.join(', ');
    }
    if (optCols.auditTrailCol) {
      payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
    }

    await this.mergeTravelRequestItem(itemId, payload);
    await this.spService.addTravelTransaction(
      itemId,
      TravelWorkflowStatus.PendingFinanceReview,
      auditText
    );

    const updatedTravel: ITravelRequest = {
      ...travel,
      status: TravelWorkflowStatus.PendingFinanceReview,
      hrDocuments: JSON.stringify(mergedDocs),
      auditTrail: JSON.stringify(updatedAudit),
      updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
    };
    this.syncLocalTravelCache(travel.id, updatedTravel);

    return updatedTravel;
  }

  public async rejectTravelRequest(params: IHRRejectParams): Promise<ITravelRequest> {
    const { travel, reason, actorName } = params;
    const itemId = Number(travel.id);
    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID.');
    }
    if (!isPendingHrReviewStatus(travel.status)) {
      throw new Error(`Cannot perform HR rejection when status is '${travel.status}'. Expected '${TravelWorkflowStatus.PendingHRReview}'.`);
    }
    const cleanReason = (reason || '').trim();
    if (!cleanReason) {
      throw new Error('Please enter a rejection reason before rejecting this travel request.');
    }

    const statusCol = await this.resolveStatusColumnName();
    const optCols = await this.detectOptionalColumns();

    const auditText = `HR (${actorName}) rejected travel request. Reason: ${cleanReason}`;
    const existingAudit = parseAuditTrail(travel.auditTrail);
    const updatedAudit = [...existingAudit, this.buildAuditEntry(actorName, auditText)];

    const payload: { [key: string]: any } = {
      [statusCol]: TravelWorkflowStatus.Rejected
    };
    if (optCols.auditTrailCol) {
      payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
    }
    if (optCols.rejectedByRoleCol) {
      payload[optCols.rejectedByRoleCol] = 'HR';
    }

    await this.mergeTravelRequestItem(itemId, payload);
    await this.spService.addTravelTransaction(itemId, TravelWorkflowStatus.Rejected, auditText);

    const updatedTravel: ITravelRequest = {
      ...travel,
      status: TravelWorkflowStatus.Rejected,
      auditTrail: JSON.stringify(updatedAudit),
      updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
    };
    this.syncLocalTravelCache(travel.id, updatedTravel);

    return updatedTravel;
  }
}
