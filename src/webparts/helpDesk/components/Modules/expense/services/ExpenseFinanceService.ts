import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { Endpoints } from '../../../../constants/endpoints';
import { ExpenseService, IExpensePayload } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import { appendAuditEntry } from '../../../../services/AuditTrailHelper';
import {
  ExpenseWorkflowStatus,
  isFinalApprovedExpenseStatus,
  isPendingFinanceExpenseStatus
} from '../types/expenseTypes';

export interface IFinanceExpenseDetailBundle {
  claim: IExpensePayload;
  linkedTravel: ITravelRequest | null;
}

export interface IFinanceExpenseApproveParams {
  claim: IExpensePayload;
  remarks?: string;
  actorName: string;
  actorEmail: string;
  actorRole?: string;
}

export interface IFinanceExpenseRejectParams {
  claim: IExpensePayload;
  reason: string;
  actorName: string;
  actorEmail: string;
  actorRole?: string;
}

export interface IFinanceSettlementParams {
  claim: IExpensePayload;
  settlementReference: string;
  remarks?: string;
  actorName: string;
  actorEmail: string;
}

interface IOptionalExpenseColumns {
  auditTrailCol?: string;
  settlementStatusCol?: string;
  settlementDetailsCol?: string;
}

/**
 * Dedicated SharePoint service for the Finance Team stage of Expense Claims.
 * Wraps ExpenseSPService and TravelSPService without modifying existing services.
 */
export class ExpenseFinanceService {
  private context: WebPartContext;
  private expenseSP: ExpenseSPService;
  private travelSP: TravelSPService;
  private cachedOptionalCols: IOptionalExpenseColumns | null = null;

  constructor(context: WebPartContext) {
    this.context = context;
    this.expenseSP = new ExpenseSPService(context);
    this.travelSP = new TravelSPService(context);
  }

  public async loadAllExpenseClaims(): Promise<IExpensePayload[]> {
    const localClaims = ExpenseService.getAllExpenseClaims();
    let spClaims: IExpensePayload[] = [];

    try {
      spClaims = await this.expenseSP.getExpenseClaims();
    } catch (err) {
      console.warn('[ExpenseFinanceService] Could not fetch Expense list from SharePoint:', err);
    }

    const mergedMap: { [key: string]: IExpensePayload } = {};
    const orderedKeys: string[] = [];

    const addOrMerge = (c: IExpensePayload): void => {
      const key = c.claimReference || (c.id !== undefined ? String(c.id) : '');
      if (!key) return;
      if (!mergedMap[key]) {
        mergedMap[key] = c;
        orderedKeys.push(key);
      } else {
        const existing = mergedMap[key];
        mergedMap[key] = {
          ...existing,
          ...c,
          attachments: ExpenseService.mergeAttachments(c.attachments, existing.attachments),
          expenses: (c.expenses && c.expenses.length > 1) ? c.expenses : (existing.expenses || c.expenses)
        };
      }
    };

    // Seed with localStorage first, then let live SharePoint data ALWAYS override status/audit/fields
    localClaims.forEach(addOrMerge);
    spClaims.forEach(addOrMerge);

    return orderedKeys.map(k => mergedMap[k]);
  }

  public async loadClaimDetailContext(claim: IExpensePayload): Promise<IFinanceExpenseDetailBundle> {
    let linkedTravel: ITravelRequest | null = null;
    let refreshedAttachments = claim.attachments || [];

    const travelId = claim.linkedTravel?.travelId || '';
    const travelRef = claim.linkedTravel?.travelReference || claim.travelNumber || '';

    const [travelResult, attResult] = await Promise.all([
      (travelId || travelRef)
        ? this.travelSP.getTravelRequestById(travelId || travelRef, travelRef).catch(() => null)
        : Promise.resolve(null),
      this.expenseSP.loadClaimAttachments(
        claim.claimReference,
        claim.id,
        travelRef || travelId
      ).catch(() => ({ attachments: [], status: 500, error: 'Failed to load attachments' }))
    ]);

    linkedTravel = travelResult;
    if (attResult.attachments && attResult.attachments.length > 0) {
      refreshedAttachments = ExpenseService.mergeAttachments(attResult.attachments, claim.attachments);
    }

    return {
      claim: {
        ...claim,
        attachments: refreshedAttachments
      },
      linkedTravel
    };
  }

  private inferPreviewMimeType(fileName?: string, rawMime?: string): string {
    const cleanRaw = String(rawMime || '').trim().toLowerCase();
    if (cleanRaw && cleanRaw !== 'application/octet-stream') {
      return cleanRaw;
    }
    const lower = String(fileName || '').trim().toLowerCase();
    if (lower.endsWith('.pdf')) return 'application/pdf';
    if (lower.endsWith('.png')) return 'image/png';
    if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
    if (lower.endsWith('.gif')) return 'image/gif';
    if (lower.endsWith('.webp')) return 'image/webp';
    return cleanRaw || 'application/pdf';
  }

  private createTypedBlobUrl(blob: Blob, att: IExpensePayload['attachments'][0]): { url: string; mimeType: string } {
    const mimeType = this.inferPreviewMimeType(att.name || att.serverRelativeUrl, blob.type || att.type);
    const typedBlob = blob.type === mimeType ? blob : new Blob([blob], { type: mimeType });
    return {
      url: URL.createObjectURL(typedBlob),
      mimeType
    };
  }

  public async fetchAttachmentBlobUrl(
    att: IExpensePayload['attachments'][0]
  ): Promise<{ url: string; mimeType: string }> {
    const inline = att.dataUrl || att.base64;
    if (inline) {
      return { url: inline, mimeType: this.inferPreviewMimeType(att.name, att.type) };
    }

    const targetUrl = att.url || (att.serverRelativeUrl ? `${Endpoints.SiteUrl.replace(/\/sites\/.*$/i, '')}${att.serverRelativeUrl}` : '');
    if (!targetUrl && !att.serverRelativeUrl) {
      throw new Error('No SharePoint URL available for this bill.');
    }

    // 1. Prefer SharePoint REST GetFileByServerRelativeUrl/$value when ServerRelativeUrl is known
    if (att.serverRelativeUrl) {
      try {
        const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
        const encodedPath = att.serverRelativeUrl.replace(/'/g, "''");
        const restFileUrl = `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${encodedPath}')/$value`;
        const restResp = await this.context.spHttpClient.get(restFileUrl, SPHttpClient.configurations.v1);
        if (restResp.ok) {
          const blob = await restResp.blob();
          return this.createTypedBlobUrl(blob, att);
        }
      } catch {
        // fall through to direct fetch
      }
    }

    // 2. Fallback: direct spHttpClient GET or authenticated browser fetch
    try {
      const resp = await this.context.spHttpClient.get(targetUrl, SPHttpClient.configurations.v1);
      if (resp.ok) {
        const blob = await resp.blob();
        return this.createTypedBlobUrl(blob, att);
      }
    } catch {
      // fall through to credentials fetch
    }

    const credResp = await fetch(targetUrl, { credentials: 'include' });
    if (!credResp.ok) {
      throw new Error(`Unable to fetch bill from SharePoint (HTTP ${credResp.status}).`);
    }

    const blob = await credResp.blob();
    return this.createTypedBlobUrl(blob, att);
  }

  private async detectOptionalColumns(): Promise<IOptionalExpenseColumns> {
    if (this.cachedOptionalCols) {
      return this.cachedOptionalCols;
    }

    const info: IOptionalExpenseColumns = {};
    try {
      const schema = await this.expenseSP.getExpenseListSchema();
      const fields = schema.fields || [];
      for (let i = 0; i < fields.length; i++) {
        const f = fields[i];
        const normInt = String(f.InternalName || '').toLowerCase().replace(/[\s_]/g, '');
        const normTitle = String(f.Title || '').toLowerCase().replace(/[\s_]/g, '');
        if (normInt === 'audittrail' || normTitle === 'audittrail') {
          info.auditTrailCol = f.InternalName;
        } else if (normInt === 'settlementstatus' || normTitle === 'settlementstatus') {
          info.settlementStatusCol = f.InternalName;
        } else if (normInt === 'settlementdetails' || normTitle === 'settlementdetails') {
          info.settlementDetailsCol = f.InternalName;
        }
      }
    } catch {
      // Optional column detection is non-fatal
    }

    this.cachedOptionalCols = info;
    return info;
  }

  private async tryWriteAuditTrail(
    itemId: number,
    listTitle: string,
    auditTrailJson: string
  ): Promise<void> {
    const opt = await this.detectOptionalColumns();
    if (!opt.auditTrailCol || !itemId) return;

    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const escTitle = listTitle.replace(/'/g, "''");
    const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${itemId})`;
    const digest = await this.expenseSP.getRequestDigest(siteUrl);

    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const body: { [key: string]: string } = {};
    body[opt.auditTrailCol] = auditTrailJson;

    const spOpts: ISPHttpClientOptions = {
      headers,
      body: JSON.stringify(body)
    };

    try {
      await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    } catch (err) {
      console.warn('[ExpenseFinanceService] Optional AuditTrail column update skipped:', err);
    }
  }

  /**
   * BRD v1.1 Finance Team Action:
   * Verifies bills & net payable, then approves to 'Pending Reporting Manager'.
   */
  public async approveToReportingManager(params: IFinanceExpenseApproveParams): Promise<IExpensePayload> {
    const { claim, remarks, actorName, actorEmail, actorRole } = params;

    const isOnBehalf =
      (claim as any).raisedMode === 'OnBehalf' ||
      Boolean((claim as any).raisedOnBehalfOf);

    let nextStatus: string;
    let actionLabel: string;

    if (isPendingFinanceExpenseStatus(claim.status)) {
      nextStatus = isOnBehalf
        ? ExpenseWorkflowStatus.PendingPurchaseAdmin
        : ExpenseWorkflowStatus.PendingReportingManager;
      actionLabel = isOnBehalf
        ? 'Finance Manager (PurchasePerson) verified on-behalf claim, forwarded to Purchase Admin'
        : 'Finance Manager (PurchasePerson) verified bills & net payable, forwarded to Reporting Manager';
    } else if (claim.status === ExpenseWorkflowStatus.PendingReportingManager) {
      nextStatus = ExpenseWorkflowStatus.PendingPurchaseAdmin;
      actionLabel = 'Reporting Manager approved claim, forwarded to Purchase Admin';
    } else if (claim.status === ExpenseWorkflowStatus.PendingPurchaseAdmin) {
      nextStatus = ExpenseWorkflowStatus.Approved;
      actionLabel = 'Purchase Admin gave final approval';
    } else {
      throw new Error(
        `Claim '${claim.claimReference}' is in status '${claim.status}' and cannot be approved at this stage.`
      );
    }

    const spRes = await this.expenseSP.updateExpenseClaimStatus(
      claim.id,
      nextStatus,
      claim.claimReference
    );

    const existingAudit = (claim as any).auditTrail as string | undefined;
    const nextAudit = appendAuditEntry(existingAudit, {
      actorName,
      actorEmail,
      actorRole: actorRole || 'PurchasePerson',
      action: actionLabel,
      fromStatus: claim.status,
      toStatus: spRes.appliedStatus,
      comment: remarks && remarks.trim() ? remarks.trim() : undefined
    });

    await this.tryWriteAuditTrail(spRes.itemId, spRes.listTitle, nextAudit);

    const updatedClaim: IExpensePayload & { auditTrail?: string } = {
      ...claim,
      id: spRes.itemId,
      status: spRes.appliedStatus,
      financeApproval: {
        approvedBy: actorName,
        approvedAt: new Date().toISOString(),
        remarks: remarks && remarks.trim()
          ? remarks.trim()
          : nextStatus === ExpenseWorkflowStatus.Approved
          ? 'Final approval by Purchase Admin.'
          : 'Verified bills & net payable; forwarded to Reporting Manager.'
      },
      auditTrail: nextAudit
    };

    ExpenseService.saveExpenseClaim(updatedClaim);
    return updatedClaim;
  }

  /**
   * BRD v1.1 Finance Team Action:
   * Rejects the expense claim with a mandatory reason -> Status: 'Rejected'.
   */
  public async rejectClaim(params: IFinanceExpenseRejectParams): Promise<IExpensePayload> {
    const { claim, reason, actorName, actorEmail, actorRole } = params;
    const cleanReason = (reason || '').trim();

    if (!cleanReason) {
      throw new Error('Please provide a rejection reason before rejecting this expense claim.');
    }

    const canRejectStage =
      isPendingFinanceExpenseStatus(claim.status) ||
      claim.status === ExpenseWorkflowStatus.PendingReportingManager ||
      claim.status === ExpenseWorkflowStatus.PendingPurchaseAdmin;

    if (!canRejectStage) {
      throw new Error(
        `Claim '${claim.claimReference}' is in status '${claim.status}' and cannot be rejected at this stage.`
      );
    }

    const spRes = await this.expenseSP.updateExpenseClaimStatus(
      claim.id,
      ExpenseWorkflowStatus.Rejected,
      claim.claimReference
    );

    const existingAudit = (claim as any).auditTrail as string | undefined;
    const nextAudit = appendAuditEntry(existingAudit, {
      actorName,
      actorEmail,
      actorRole: actorRole || 'PurchasePerson',
      action: `${actorRole || 'Finance Manager (PurchasePerson)'} rejected expense claim`,
      fromStatus: claim.status,
      toStatus: spRes.appliedStatus,
      comment: cleanReason
    });

    await this.tryWriteAuditTrail(spRes.itemId, spRes.listTitle, nextAudit);

    const updatedClaim: IExpensePayload & { auditTrail?: string } = {
      ...claim,
      id: spRes.itemId,
      status: spRes.appliedStatus,
      rejection: {
        rejectedBy: actorName,
        rejectedAt: new Date().toISOString(),
        reason: cleanReason,
        stage: 'Finance'
      },
      auditTrail: nextAudit
    };

    ExpenseService.saveExpenseClaim(updatedClaim);
    return updatedClaim;
  }

  /**
   * BRD Finance Team Settlement Action (post-approval only):
   * Keeps approval status as 'Approved' and records separate settlement status 'Settled'.
   */
  public async recordSettlement(params: IFinanceSettlementParams): Promise<IExpensePayload> {
    const { claim, settlementReference, remarks, actorName, actorEmail } = params;
    const cleanRef = (settlementReference || '').trim();

    if (!isFinalApprovedExpenseStatus(claim.status)) {
      throw new Error(
        `Claim '${claim.claimReference}' must be Approved before Finance Team can record settlement (current status: '${claim.status}').`
      );
    }

    if (!cleanRef) {
      throw new Error('Please enter a Settlement Reference / Transaction ID.');
    }

    const settledAt = new Date().toISOString();
    const settlementDetailsObj = {
      settledBy: actorName,
      settledAt,
      reference: cleanRef,
      remarks: remarks && remarks.trim() ? remarks.trim() : undefined
    };

    const existingAudit = (claim as any).auditTrail as string | undefined;
    const nextAudit = appendAuditEntry(existingAudit, {
      actorName,
      actorEmail,
      actorRole: 'Finance Team',
      action: `Finance Team recorded settlement (Ref: ${cleanRef})`,
      fromStatus: claim.status,
      toStatus: claim.status,
      comment: remarks && remarks.trim() ? remarks.trim() : undefined
    });

    const numericId = claim.id !== undefined && !isNaN(Number(claim.id)) ? Number(claim.id) : 0;
    if (numericId > 0) {
      try {
        const schema = await this.expenseSP.getExpenseListSchema();
        const opt = await this.detectOptionalColumns();
        const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
        const escTitle = schema.listTitle.replace(/'/g, "''");
        const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${numericId})`;
        const digest = await this.expenseSP.getRequestDigest(siteUrl);

        const body: { [key: string]: string } = {};
        if (opt.settlementStatusCol) body[opt.settlementStatusCol] = 'Settled';
        if (opt.settlementDetailsCol) body[opt.settlementDetailsCol] = JSON.stringify(settlementDetailsObj);
        if (opt.auditTrailCol) body[opt.auditTrailCol] = nextAudit;

        if (Object.keys(body).length > 0) {
          const headers: { [key: string]: string } = {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': '',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          };
          if (digest) headers['X-RequestDigest'] = digest;

          await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
            headers,
            body: JSON.stringify(body)
          });
        }
      } catch (err) {
        console.warn('[ExpenseFinanceService] SharePoint settlement metadata update skipped:', err);
      }
    }

    const updatedClaim: IExpensePayload = {
      ...claim,
      settlementStatus: 'Settled',
      settlementDetails: settlementDetailsObj,
      auditTrail: nextAudit
    };

    ExpenseService.saveExpenseClaim(updatedClaim);
    return updatedClaim;
  }
}
