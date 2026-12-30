import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { Endpoints } from '../../../../constants/endpoints';
import { ExpenseService, IExpensePayload } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import { appendAuditEntry, parseAuditTrail } from '../../../../services/AuditTrailHelper';
import {
  ExpenseWorkflowStatus,
  isFinalApprovedExpenseStatus,
  isPendingFinanceExpenseStatus,
  isSettledExpenseStatus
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
  rejectedByRoleCol?: string;
  settlementStatusCol?: string;
  settlementDetailsCol?: string;
  settlementReferenceCol?: string;
  settlementRemarksCol?: string;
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

  public getContext(): WebPartContext {
    return this.context;
  }

  /**
   * Groups SharePoint expense rows sharing the same Claim Reference (Title) into a single
   * IExpensePayload with all line items combined, totals summed, and attachments merged.
   */
  private groupSharePointRowsByClaim(spRows: IExpensePayload[]): IExpensePayload[] {
    const groupsMap: { [key: string]: IExpensePayload[] } = {};
    const orderedKeys: string[] = [];

    for (let i = 0; i < spRows.length; i++) {
      const row = spRows[i];
      const key = String(row.claimReference || (row.id !== undefined ? row.id : '')).trim();
      if (!key) continue;
      if (!groupsMap[key]) {
        groupsMap[key] = [];
        orderedKeys.push(key);
      }
      groupsMap[key].push(row);
    }

    return orderedKeys.map(claimRef => {
      const rows = groupsMap[claimRef].slice().sort((a, b) => {
        const aId = Number(a.id || 0);
        const bId = Number(b.id || 0);
        return aId - bId;
      });

      if (rows.length === 1) {
        const single = rows[0];
        const singleId = single.id !== undefined && !isNaN(Number(single.id)) ? Number(single.id) : 0;
        return {
          ...single,
          itemIds: singleId > 0 ? [singleId] : undefined
        };
      }

      const first = rows[0];
      const itemIds: number[] = [];
      const combinedExpenses: IExpensePayload['expenses'] = [];
      const seenExpenseIds: { [id: string]: boolean } = {};
      const combinedAttachments: IExpensePayload['attachments'] = [];
      const expenseTypes: string[] = [];

      let totalClaim = 0;
      let maxAdvanceDeducted = 0;
      let bestAuditTrail: string | undefined;
      let bestStatus = first.status;
      let bestRaisedMode = first.raisedMode;
      let bestOnBehalf = first.onBehalfEmployee;
      let bestGroupEmployees = first.groupEmployees;
      let bestSettlementStatus = first.settlementStatus;
      let bestSettlementDetails = first.settlementDetails;

      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const numId = r.id !== undefined && !isNaN(Number(r.id)) ? Number(r.id) : 0;
        if (numId > 0 && itemIds.indexOf(numId) === -1) {
          itemIds.push(numId);
        }

        const rowExpenses = Array.isArray(r.expenses) ? r.expenses : [];
        for (let e = 0; e < rowExpenses.length; e++) {
          const item = rowExpenses[e];
          const expKey = item.id || `${numId}-${e}`;
          if (!seenExpenseIds[expKey]) {
            seenExpenseIds[expKey] = true;
            combinedExpenses.push(item);
            totalClaim += Number(item.amount || 0);
          }
        }
        if (rowExpenses.length === 0) {
          totalClaim += Number(r.financials?.totalClaim || r.totalAmount || 0);
        }

        const rowAdv = Number(r.financials?.advanceDeducted || 0);
        if (rowAdv > maxAdvanceDeducted) maxAdvanceDeducted = rowAdv;

        const rowType = String(r.expenseType || '').trim();
        if (rowType && expenseTypes.indexOf(rowType) === -1) {
          expenseTypes.push(rowType);
        }

        const rowAtts = Array.isArray(r.attachments) ? r.attachments : [];
        for (let a = 0; a < rowAtts.length; a++) {
          const att = rowAtts[a];
          const exists = combinedAttachments.some(
            x => x.name === att.name && (x.serverRelativeUrl || '') === (att.serverRelativeUrl || '')
          );
          if (!exists) combinedAttachments.push(att);
        }

        const rowAudit = (r as any).auditTrail as string | undefined;
        if (rowAudit && (!bestAuditTrail || rowAudit.length > bestAuditTrail.length)) {
          bestAuditTrail = rowAudit;
        }

        if (!bestRaisedMode && r.raisedMode) bestRaisedMode = r.raisedMode;
        if (!bestOnBehalf && r.onBehalfEmployee) bestOnBehalf = r.onBehalfEmployee;
        if (!bestGroupEmployees && r.groupEmployees) bestGroupEmployees = r.groupEmployees;
        if (!bestSettlementStatus && r.settlementStatus) bestSettlementStatus = r.settlementStatus;
        if (!bestSettlementDetails && r.settlementDetails) bestSettlementDetails = r.settlementDetails;
        if ((!bestStatus || bestStatus === 'Pending Travel Desk') && r.status && r.status !== 'Pending Travel Desk') {
          bestStatus = r.status;
        }
      }

      const roundedTotal = parseFloat(totalClaim.toFixed(2));
      const roundedAdvance = parseFloat(maxAdvanceDeducted.toFixed(2));
      const netPayable = parseFloat(Math.max(0, roundedTotal - roundedAdvance).toFixed(2));
      const currency = first.financials?.currency || first.linkedTravel?.currency || 'INR';

      return {
        ...first,
        id: itemIds.length > 0 ? itemIds[0] : first.id,
        itemIds: itemIds.length > 0 ? itemIds : undefined,
        status: bestStatus,
        expenseType: expenseTypes.length > 0 ? expenseTypes.join(', ') : first.expenseType,
        totalAmount: roundedTotal,
        raisedMode: bestRaisedMode,
        onBehalfEmployee: bestOnBehalf,
        groupEmployees: bestGroupEmployees,
        auditTrail: bestAuditTrail,
        settlementStatus: bestSettlementStatus,
        settlementDetails: bestSettlementDetails,
        expenses: combinedExpenses,
        financials: {
          totalClaim: roundedTotal,
          advanceDeducted: roundedAdvance,
          netPayable,
          currency
        },
        attachments: combinedAttachments
      };
    });
  }

  public async loadAllExpenseClaims(): Promise<IExpensePayload[]> {
    const localClaims = ExpenseService.getAllExpenseClaims();
    let spRows: IExpensePayload[] = [];

    try {
      spRows = await this.expenseSP.getExpenseClaims();
    } catch (err) {
      console.warn('[ExpenseFinanceService] Could not fetch Expense list from SharePoint:', err);
    }

    const groupedSpClaims = this.groupSharePointRowsByClaim(spRows);

    const mergedMap: { [key: string]: IExpensePayload } = {};
    const orderedKeys: string[] = [];

    const addOrMerge = (c: IExpensePayload, isLiveSP: boolean): void => {
      const key = String(c.claimReference || (c.id !== undefined ? c.id : '')).trim();
      if (!key) return;
      if (!mergedMap[key]) {
        mergedMap[key] = c;
        orderedKeys.push(key);
      } else {
        const existing = mergedMap[key];
        const useIncomingExpenses =
          isLiveSP
            ? (c.expenses && c.expenses.length > 0)
            : (c.expenses && c.expenses.length > 1);
        mergedMap[key] = {
          ...existing,
          ...c,
          attachments: ExpenseService.mergeAttachments(c.attachments, existing.attachments),
          expenses: useIncomingExpenses ? c.expenses : (existing.expenses || c.expenses),
          itemIds: (c.itemIds && c.itemIds.length > 0) ? c.itemIds : existing.itemIds
        };
      }
    };

    // Seed with localStorage first, then let live SharePoint grouped claims ALWAYS override status/audit/totals/entries
    localClaims.forEach(c => addOrMerge(c, false));
    groupedSpClaims.forEach(c => addOrMerge(c, true));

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
        } else if (normInt === 'rejectedbyrole' || normTitle === 'rejectedbyrole') {
          info.rejectedByRoleCol = f.InternalName;
        } else if (normInt === 'settlementstatus' || normTitle === 'settlementstatus') {
          info.settlementStatusCol = f.InternalName;
        } else if (normInt === 'settlementdetails' || normTitle === 'settlementdetails') {
          info.settlementDetailsCol = f.InternalName;
        } else if (
          normInt === 'settlementreference' ||
          normTitle === 'settlementreference' ||
          normInt === 'utr' ||
          normTitle === 'utr' ||
          normInt === 'utrnumber' ||
          normTitle === 'utrnumber' ||
          normInt === 'transactionid' ||
          normTitle === 'transactionid'
        ) {
          info.settlementReferenceCol = f.InternalName;
        } else if (normInt === 'settlementremarks' || normTitle === 'settlementremarks') {
          info.settlementRemarksCol = f.InternalName;
        }
      }
    } catch {
      // Optional column detection is non-fatal
    }

    this.cachedOptionalCols = info;
    return info;
  }

  private async tryWriteAuditTrail(
    itemIds: number | number[],
    listTitle: string,
    auditTrailJson: string,
    rejectedByRole?: string
  ): Promise<void> {
    const opt = await this.detectOptionalColumns();
    const targets = (Array.isArray(itemIds) ? itemIds : [itemIds]).filter(id => id > 0);
    if ((!opt.auditTrailCol && !(opt.rejectedByRoleCol && rejectedByRole)) || targets.length === 0) return;

    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const escTitle = listTitle.replace(/'/g, "''");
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
    if (opt.auditTrailCol) {
      body[opt.auditTrailCol] = auditTrailJson;
    }
    if (opt.rejectedByRoleCol && rejectedByRole) {
      body[opt.rejectedByRoleCol] = rejectedByRole;
    }

    const spOpts: ISPHttpClientOptions = {
      headers,
      body: JSON.stringify(body)
    };

    for (let i = 0; i < targets.length; i++) {
      const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${targets[i]})`;
      try {
        await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
      } catch (err) {
        console.warn(`[ExpenseFinanceService] Optional AuditTrail/RejectedByRole column update skipped for item #${targets[i]}:`, err);
      }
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

    const isManagerRoleName = (roleVal?: string): boolean => {
      const r = String(roleVal || '').toLowerCase().trim();
      return (
        r === 'reporting manager' ||
        r === 'reportingmanager' ||
        r === 'project manager' ||
        r === 'projectmanager'
      );
    };

    const auditEntries = parseAuditTrail((claim as any).auditTrail as string | undefined);
    const submitAuditEntry = auditEntries.find(entry => {
      const action = String((entry as any)?.action || '').toLowerCase();
      return action.indexOf('submit') !== -1;
    }) || auditEntries[0];

    const submitterRoleFromClaim =
      (claim as any).submitterRole ||
      (claim.claimant as any)?.role ||
      (submitAuditEntry as any)?.actorRole ||
      '';

    const skipReportingManager =
      isOnBehalf ||
      (claim as any).skipReportingManagerApproval === true ||
      isManagerRoleName(submitterRoleFromClaim);

    let nextStatus: string;
    let actionLabel: string;

    if (isPendingFinanceExpenseStatus(claim.status)) {
      nextStatus = skipReportingManager
        ? ExpenseWorkflowStatus.PendingPurchaseAdmin
        : ExpenseWorkflowStatus.PendingReportingManager;
      actionLabel = isOnBehalf
        ? 'Finance Manager (PurchasePerson) verified on-behalf claim, forwarded to Purchase Admin'
        : skipReportingManager
        ? `Finance Manager (PurchasePerson) verified ${submitterRoleFromClaim || 'Manager'} claim, forwarded directly to Purchase Admin (Reporting Manager approval skipped)`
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

    await this.tryWriteAuditTrail(spRes.itemIds || [spRes.itemId], spRes.listTitle, nextAudit);

    const updatedClaim: IExpensePayload & { auditTrail?: string } = {
      ...claim,
      id: spRes.itemId,
      itemIds: spRes.itemIds || claim.itemIds,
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

    const rejectedByRole =
      actorRole ||
      (claim.status === ExpenseWorkflowStatus.PendingPurchaseAdmin
        ? 'Admin Head'
        : 'Finance Manager');

    await this.tryWriteAuditTrail(
      spRes.itemIds || [spRes.itemId],
      spRes.listTitle,
      nextAudit,
      rejectedByRole
    );

    const updatedClaim: IExpensePayload & { auditTrail?: string } = {
      ...claim,
      id: spRes.itemId,
      itemIds: spRes.itemIds || claim.itemIds,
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
   * Transitions status from 'Approved' -> 'Settled' and records settlement details.
   */
  public async recordSettlement(params: IFinanceSettlementParams): Promise<IExpensePayload> {
    const { claim, settlementReference, remarks, actorName, actorEmail } = params;
    const cleanRef = (settlementReference || '').trim();

    if (isSettledExpenseStatus(claim.status) || claim.settlementStatus === 'Settled') {
      throw new Error(`Claim '${claim.claimReference}' is already settled.`);
    }

    if (!isFinalApprovedExpenseStatus(claim.status)) {
      throw new Error(
        `Claim '${claim.claimReference}' must be Approved before Finance Team can record settlement (current status: '${claim.status}').`
      );
    }

    if (!cleanRef) {
      throw new Error('Please enter a Settlement Reference / Transaction ID.');
    }

    const spRes = await this.expenseSP.updateExpenseClaimStatus(
      claim.id,
      ExpenseWorkflowStatus.Settled,
      claim.claimReference
    );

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
      toStatus: spRes.appliedStatus,
      comment: remarks && remarks.trim() ? remarks.trim() : undefined
    });

    const targetIds: number[] = [];
    if (Array.isArray(spRes.itemIds)) {
      spRes.itemIds.forEach(id => {
        if (id > 0 && targetIds.indexOf(id) === -1) targetIds.push(id);
      });
    }
    if (Array.isArray(claim.itemIds)) {
      claim.itemIds.forEach(id => {
        if (id > 0 && targetIds.indexOf(id) === -1) targetIds.push(id);
      });
    }
    const fallbackNumericId = claim.id !== undefined && !isNaN(Number(claim.id)) ? Number(claim.id) : 0;
    if (claim.claimReference) {
      const spIds = await this.expenseSP.getItemIdsByClaimReference(claim.claimReference);
      spIds.forEach(id => {
        if (id > 0 && targetIds.indexOf(id) === -1) targetIds.push(id);
      });
    }
    if (spRes.itemId > 0 && targetIds.indexOf(spRes.itemId) === -1) {
      targetIds.push(spRes.itemId);
    }
    if (fallbackNumericId > 0 && targetIds.indexOf(fallbackNumericId) === -1) {
      targetIds.push(fallbackNumericId);
    }

    if (targetIds.length > 0) {
      try {
        const schema = await this.expenseSP.getExpenseListSchema();
        const opt = await this.detectOptionalColumns();
        const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
        const escTitle = schema.listTitle.replace(/'/g, "''");
        const digest = await this.expenseSP.getRequestDigest(siteUrl);

        const body: { [key: string]: string } = {};
        if (opt.settlementStatusCol) body[opt.settlementStatusCol] = 'Settled';
        if (opt.settlementDetailsCol) body[opt.settlementDetailsCol] = JSON.stringify(settlementDetailsObj);
        if (opt.settlementReferenceCol) body[opt.settlementReferenceCol] = cleanRef;
        if (opt.settlementRemarksCol) body[opt.settlementRemarksCol] = remarks && remarks.trim() ? remarks.trim() : '';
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

          for (let i = 0; i < targetIds.length; i++) {
            const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${targetIds[i]})`;
            await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
              headers,
              body: JSON.stringify(body)
            });
          }
        }
      } catch (err) {
        console.warn('[ExpenseFinanceService] SharePoint settlement metadata update skipped:', err);
      }
    }

    const updatedClaim: IExpensePayload = {
      ...claim,
      id: spRes.itemId,
      itemIds: spRes.itemIds || claim.itemIds,
      status: spRes.appliedStatus,
      settlementStatus: 'Settled',
      settlementDetails: settlementDetailsObj,
      auditTrail: nextAudit
    };

    ExpenseService.saveExpenseClaim(updatedClaim);
    return updatedClaim;
  }
}
