/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Endpoints } from '../../../../constants/endpoints';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import { appendAuditEntry, parseAuditTrail, IAuditEntry } from '../../../../services/AuditTrailHelper';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { ClaimFormGenerator } from '../../../../services/ClaimFormGenerator';
import { IExpenseItem, IExpensePayload } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import {
  EXPENSE_STATUS,
  IExpenseClaimGroup,
  IExpenseDocRef,
  IExpenseEntryRow,
  RaisedMode,
  isCanonicalExpenseStatus,
  isPendingReportingManager,
  parseMappedBillFileNames
} from '../types/expenseTypes';
import { IDocumentBlobFetcher } from '../components/InAppDocumentViewerModal';

interface ISPFieldInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  Choices?: string[];
  FillInChoice?: boolean;
}

interface IExpenseSchemaCache {
  listTitle: string;
  fields: ISPFieldInfo[];
}

export interface IUnresolvedManagerWarning {
  claimNumber: string;
  travelNumber: string;
  employeeEmail: string;
  reason: string;
}

export interface IReportingManagerClaimsResult {
  claims: IExpenseClaimGroup[];
  unresolvedWarnings: IUnresolvedManagerWarning[];
  managerEmailsByClaim: Record<string, string>;
}

interface ITravelMeta {
  advance: number;
  currency: string;
  raisedMode?: RaisedMode;
  onBehalfEmployee?: string;
  groupEmployees?: string;
  reportingManagerEmail?: string;
  reportingManagerRaw?: string;
  travelRequest?: ITravelRequest;
}

const DEFAULT_MAX_PAGES = 20;

function extractEmailAddress(raw?: string | null): string {
  if (!raw || typeof raw !== 'string') return '';
  const trimmed = raw.trim().toLowerCase();
  const angleMatch = trimmed.match(/<([^>\s]+@[^>\s]+)>/);
  if (angleMatch && angleMatch[1]) return angleMatch[1].trim();
  const emailMatch = trimmed.match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i);
  return emailMatch ? emailMatch[0].toLowerCase() : '';
}

function toRaisedMode(raw?: string | null): RaisedMode | undefined {
  const v = String(raw || '').trim().toLowerCase();
  if (v === 'onbehalf' || v === 'on behalf' || v === 'on-behalf') return 'OnBehalf';
  if (v === 'group') return 'Group';
  if (v === 'self') return 'Self';
  return undefined;
}

/**
 * SharePoint-backed service for the Reporting Manager role in the Expense module.
 * - Never persists statuses or audit entries in localStorage.
 * - Never exposes On-Behalf claims to the Reporting Manager.
 * - Matches reporting manager strictly by email (never display name).
 * - Resolves manager via TravelRequest (TravelNumber) first, then Keka -> Graph fallback.
 */
export class ReportingManagerExpenseService implements IDocumentBlobFetcher {
  private context: WebPartContext;
  private siteUrl: string;
  private expenseSchemaCache: IExpenseSchemaCache | null = null;
  private directoryService: EmployeeDirectoryService;

  constructor(context: WebPartContext) {
    this.context = context;
    this.siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    this.directoryService = EmployeeDirectoryService.fromContext(context);
  }

  private assertReportingManagerRole(user: IUserInfo, actionLabel: string): void {
    if (!user || user.role !== UserRole.ReportingManager) {
      throw new Error(
        `Access denied: Only Reporting Manager users can ${actionLabel}. Current role: ${user?.role || 'Unknown'}.`
      );
    }
    if (!user.email || !user.email.trim()) {
      throw new Error('Access denied: Signed-in user email could not be determined.');
    }
  }

  private extractSPError(rawText: string): string {
    if (!rawText) return 'Unknown SharePoint error';
    try {
      const parsed = JSON.parse(rawText);
      const msg =
        parsed?.['odata.error']?.message?.value ||
        parsed?.error?.message?.value ||
        parsed?.error?.message ||
        parsed?.Message;
      if (msg) return String(msg);
    } catch {
      // ignore non-JSON
    }
    return rawText;
  }

  private normalizeName(s: string): string {
    return (s || '').toLowerCase().replace(/_x0020_|_x002f_|[\s_/-]/g, '');
  }

  private findField(fields: ISPFieldInfo[], candidates: string[]): ISPFieldInfo | undefined {
    for (let i = 0; i < candidates.length; i++) {
      const target = this.normalizeName(candidates[i]);
      const exact = fields.find(
        f => this.normalizeName(f.InternalName) === target || this.normalizeName(f.Title) === target
      );
      if (exact) return exact;
    }
    return undefined;
  }

  private async getRequestDigest(): Promise<string> {
    const res = await this.context.spHttpClient.post(
      `${this.siteUrl}/_api/contextinfo`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        }
      }
    );
    if (!res.ok) return '';
    const data = await res.json();
    return data.FormDigestValue || data.d?.GetContextWebInformation?.FormDigestValue || '';
  }

  private async fetchAllPaged(initialUrl: string, maxPages: number = DEFAULT_MAX_PAGES): Promise<any[]> {
    const results: any[] = [];
    let nextUrl: string | undefined = initialUrl;
    let pages = 0;

    while (nextUrl && pages < maxPages) {
      const resp: SPHttpClientResponse = await this.context.spHttpClient.get(
        nextUrl,
        SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' } }
      );
      if (!resp.ok) {
        const text = await resp.text().catch(() => '');
        throw new Error(`SharePoint GET failed (HTTP ${resp.status}): ${this.extractSPError(text)}`);
      }
      const json: any = await resp.json();
      const pageItems: any[] = json.value || json.d?.results || [];
      for (let i = 0; i < pageItems.length; i++) {
        results.push(pageItems[i]);
      }
      nextUrl = json['odata.nextLink'] || json['@odata.nextLink'] || json.d?.__next;
      pages++;
    }

    return results;
  }

  private async getExpenseSchema(forceRefresh: boolean = false): Promise<IExpenseSchemaCache> {
    if (this.expenseSchemaCache && !forceRefresh) return this.expenseSchemaCache;

    const listTitle = Endpoints.Lists.ExpenseClaims || 'Expense';
    const esc = listTitle.replace(/'/g, "''");
    const fieldsUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${esc}')/fields?$filter=Hidden eq false`;
    const resp = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });
    if (!resp.ok) {
      const errText = await resp.text().catch(() => '');
      throw new Error(`Unable to read '${listTitle}' schema (HTTP ${resp.status}): ${this.extractSPError(errText)}`);
    }
    const json = await resp.json();
    const fields: ISPFieldInfo[] = json.value || json.d?.results || [];
    this.expenseSchemaCache = { listTitle, fields };
    return this.expenseSchemaCache;
  }

  private getOrigin(): string {
    if (typeof window !== 'undefined' && window.location?.origin) {
      return window.location.origin.replace(/\/$/, '');
    }
    const m = this.siteUrl.match(/^https?:\/\/[^/]+/i);
    return m ? m[0] : '';
  }

  private buildFileFullUrl(serverRelUrl: string): string {
    if (!serverRelUrl) return '';
    if (/^https?:\/\//i.test(serverRelUrl)) return serverRelUrl;
    const origin = this.getOrigin();
    return `${origin}${serverRelUrl.charAt(0) === '/' ? '' : '/'}${serverRelUrl}`;
  }

  private inferMimeType(fileName: string): string {
    const l = (fileName || '').toLowerCase();
    if (l.endsWith('.pdf')) return 'application/pdf';
    if (l.endsWith('.png')) return 'image/png';
    if (l.endsWith('.jpg') || l.endsWith('.jpeg')) return 'image/jpeg';
    if (l.endsWith('.gif')) return 'image/gif';
    if (l.endsWith('.webp')) return 'image/webp';
    return 'application/octet-stream';
  }

  private async fetchAllExpenseDocs(): Promise<IExpenseDocRef[]> {
    const libName = (Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs';
    const escTitle = libName.replace(/'/g, "''");
    const url = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,File/Name,File/ServerRelativeUrl,File/Length&$expand=File&$orderby=Created desc&$top=500`;
    let rows: any[] = [];
    try {
      rows = await this.fetchAllPaged(url);
    } catch {
      const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,FileRef,FileLeafRef&$orderby=Created desc&$top=500`;
      rows = await this.fetchAllPaged(fallbackUrl);
    }

    const docs: IExpenseDocRef[] = [];
    rows.forEach(row => {
      if (row.FSObjType === 1) return;
      const name = String(row.File?.Name || row.FileLeafRef || row.LinkFilename || '').trim();
      const serverRelativeUrl = String(row.File?.ServerRelativeUrl || row.FileRef || '').trim();
      if (!name || !serverRelativeUrl) return;

      const travelRaw =
        row.TravelId ||
        row.TravelNumber ||
        row.Travel_x0020_Number ||
        row.TravelIDId ||
        row.TravelIdId ||
        '';
      const claimRaw = row.ClaimReference || row.Claim_x0020_Reference || row.ClaimRef || row.Title || '';
      const expenseIdRaw =
        row.ExpenseIDId ??
        row.ExpenseIdId ??
        row.Expense_x0020_IDId ??
        row.Expense_x0020_IdId ??
        row.ExpenseID ??
        row.ExpenseId ??
        row.Expense_x0020_ID ??
        '';
      const expenseIdStr =
        typeof expenseIdRaw === 'object'
          ? String(expenseIdRaw?.Id ?? expenseIdRaw?.Title ?? '').trim()
          : String(expenseIdRaw ?? '').trim();

      docs.push({
        name,
        serverRelativeUrl,
        url: this.buildFileFullUrl(serverRelativeUrl),
        size: Number(row.File?.Length || 0),
        type: this.inferMimeType(name),
        travelNumber: travelRaw && typeof travelRaw !== 'object' ? String(travelRaw).trim() : undefined,
        claimReference: claimRaw && typeof claimRaw !== 'object' ? String(claimRaw).trim() : undefined,
        expenseId: expenseIdStr || undefined
      });
    });

    return docs;
  }

  private async fetchTravelMetaMap(): Promise<Record<string, ITravelMeta>> {
    const map: Record<string, ITravelMeta> = {};
    try {
      const travelService = new TravelSPService(this.context);
      const allTrips = await travelService.getTravelRequests(undefined, true);
      allTrips.forEach(t => {
        const key = String(t.travelNumber || '').trim().toLowerCase();
        if (!key) return;
        const adv = Number(t.advanceAmount || 0);
        const rawRmEmail = String((t as any).reportingManagerEmail || '').trim();
        const rawRmField = String(t.reportingManager || '').trim();
        map[key] = {
          advance: isNaN(adv) || adv < 0 ? 0 : adv,
          currency: t.forexExchange || t.currency || 'INR',
          raisedMode: toRaisedMode(t.raisedMode),
          onBehalfEmployee: t.onBehalfEmployee ? String(t.onBehalfEmployee).trim() : undefined,
          groupEmployees: t.groupEmployees ? String(t.groupEmployees).trim() : undefined,
          reportingManagerEmail: extractEmailAddress(rawRmEmail) || extractEmailAddress(rawRmField) || undefined,
          reportingManagerRaw: rawRmField || undefined,
          travelRequest: t
        };
      });

      // Pull raw optional columns from TravelRequest in case TravelSPService omitted any
      try {
        const trSite = (await travelService.getTravelRequestSiteUrl()).replace(/\/$/, '');
        const trList = await travelService.getTravelRequestListTitle();
        const escTrList = trList.replace(/'/g, "''");
        const rawRows = await this.fetchAllPaged(
          `${trSite}/_api/web/lists/getByTitle('${escTrList}')/items?$select=Title,field_1,field_16,RaisedMode,OnBehalfEmployee,GroupEmployees&$top=500`
        );
        rawRows.forEach(r => {
          const trNo = String(r.field_1 || r.Title || '').trim().toLowerCase();
          if (!trNo) return;
          if (!map[trNo]) {
            map[trNo] = { advance: 0, currency: 'INR' };
          }
          const rmMode = toRaisedMode(r.RaisedMode);
          if (rmMode && !map[trNo].raisedMode) map[trNo].raisedMode = rmMode;
          if (r.OnBehalfEmployee && !map[trNo].onBehalfEmployee) {
            map[trNo].onBehalfEmployee = String(r.OnBehalfEmployee).trim();
          }
          if (r.GroupEmployees && !map[trNo].groupEmployees) {
            map[trNo].groupEmployees = String(r.GroupEmployees).trim();
          }
          const rmEmail = extractEmailAddress(String(r.field_16 || ''));
          if (rmEmail && !map[trNo].reportingManagerEmail) {
            map[trNo].reportingManagerEmail = rmEmail;
          }
        });
      } catch {
        // Optional columns may not exist on TravelRequest
      }
    } catch (err) {
      console.warn('[ReportingManagerExpenseService] Failed to fetch TravelRequest metadata:', err);
    }
    return map;
  }

  private mapRawRow(item: any, schema: IExpenseSchemaCache): IExpenseEntryRow {
    const pick = (names: string[]): any => {
      const f = this.findField(schema.fields, names);
      if (f && item[f.InternalName] !== undefined && item[f.InternalName] !== null) {
        return item[f.InternalName];
      }
      for (let i = 0; i < names.length; i++) {
        if (item[names[i]] !== undefined && item[names[i]] !== null) {
          return item[names[i]];
        }
      }
      return undefined;
    };

    const rawEmp = item.Employee;
    const empName =
      (rawEmp && typeof rawEmp === 'object' ? String(rawEmp.Title || '').trim() : '') ||
      String(pick(['EmployeeName', 'RequestedBy']) || '').trim() ||
      (item.Author && typeof item.Author === 'object' ? String(item.Author.Title || '').trim() : '');

    const empEmail =
      (rawEmp && typeof rawEmp === 'object' ? String(rawEmp.EMail || '').trim() : '') ||
      String(pick(['RequesterEmail', 'EmployeeEmail']) || '').trim() ||
      (item.Author && typeof item.Author === 'object' ? String(item.Author.EMail || '').trim() : '');

    const mappedRaw = pick(['MappedBillFileName']);
    const mappedNames = parseMappedBillFileNames(mappedRaw ? String(mappedRaw) : '');
    const raisedModeRaw = pick(['RaisedMode']);
    const onBehalfRaw = pick(['OnBehalfEmployee']);
    const groupRaw = pick(['GroupEmployees']);

    const amountRaw = pick(['Amount', 'TotalAmount', 'TotalClaimAmount', 'Cost']);
    const amount = Number(amountRaw || 0);

    return {
      itemId: Number(item.Id || item.ID || 0),
      title: String(item.Title || pick(['ClaimReference']) || '').trim(),
      expenseType: String(pick(['ExpenseType', 'Category']) || '').trim(),
      merchant: String(pick(['Merchant', 'HotelName']) || '').trim(),
      invoiceNumber: String(pick(['InvoiceNumber', 'Invoice']) || '').trim(),
      hotelName: String(pick(['HotelName', 'Hotel']) || '').trim(),
      fromLocation: String(pick(['FromLocation', 'From']) || '').trim(),
      toLocation: String(pick(['ToLocation', 'To']) || '').trim(),
      modeOfTransport: String(pick(['ModeOfTransport', 'Mode']) || '').trim(),
      foodType: String(pick(['FoodType', 'PerDiemType']) || '').trim(),
      otherExpenseType: String(pick(['OtherExpenseType', 'OtherType']) || '').trim(),
      expenseDate: String(pick(['ExpenseDate']) || '').trim(),
      checkInDate: String(pick(['CheckInDate']) || '').trim(),
      checkOutDate: String(pick(['CheckOutDate']) || '').trim(),
      startDate: String(pick(['StartDate']) || '').trim(),
      endDate: String(pick(['EndDate']) || '').trim(),
      amount: isNaN(amount) ? 0 : amount,
      expenseNotes: String(pick(['ExpenseNotes', 'Details', 'Description', 'Remarks']) || '').trim(),
      mappedBillFileNames: mappedNames,
      claimStatus: String(pick(['ClaimStatus', 'Status']) || '').trim(),
      travelNumber: String(pick(['TravelNumber', 'TravelID']) || '').trim(),
      requesterEmail: String(pick(['RequesterEmail']) || empEmail || '').trim(),
      employeeName: empName,
      employeeEmail: empEmail,
      raisedMode: toRaisedMode(raisedModeRaw ? String(raisedModeRaw) : undefined) || 'Self',
      onBehalfEmployee: onBehalfRaw ? String(onBehalfRaw).trim() : '',
      groupEmployeesRaw: groupRaw ? String(groupRaw).trim() : '',
      auditTrailJson: String(pick(['AuditTrail']) || '').trim(),
      created: String(item.Created || '').trim(),
      createdByName: item.Author && typeof item.Author === 'object' ? String(item.Author.Title || '').trim() : '',
      createdByEmail: item.Author && typeof item.Author === 'object' ? String(item.Author.EMail || '').trim() : '',
      modified: String(item.Modified || '').trim(),
      modifiedByName: item.Editor && typeof item.Editor === 'object' ? String(item.Editor.Title || '').trim() : '',
      bills: [],
      hasMissingBill: false,
      missingBillNames: [],
      isLegacySummaryRow: !String(pick(['ExpenseType', 'Category']) || '').trim()
    };
  }

  private linkBillsToRows(rows: IExpenseEntryRow[], allDocs: IExpenseDocRef[]): void {
    const docByNameLower: Record<string, IExpenseDocRef> = {};
    allDocs.forEach(doc => {
      const k = doc.name.toLowerCase();
      if (!docByNameLower[k]) docByNameLower[k] = doc;
    });

    rows.forEach(row => {
      const matched: IExpenseDocRef[] = [];
      const missing: string[] = [];

      if (row.mappedBillFileNames.length > 0) {
        row.mappedBillFileNames.forEach(name => {
          const hit = docByNameLower[name.toLowerCase()];
          if (hit) {
            if (!matched.some(m => m.serverRelativeUrl === hit.serverRelativeUrl)) {
              matched.push(hit);
            }
          } else {
            missing.push(name);
          }
        });
      } else {
        const claimLower = (row.title || '').toLowerCase();
        const travelLower = (row.travelNumber || '').toLowerCase();
        const idStr = String(row.itemId || '');

        allDocs.forEach(doc => {
          const refMatch = Boolean(claimLower && doc.claimReference && doc.claimReference.toLowerCase() === claimLower);
          const expIdMatch = Boolean(
            doc.expenseId &&
              (doc.expenseId.toLowerCase() === claimLower ||
                doc.expenseId === idStr ||
                (travelLower && doc.expenseId.toLowerCase() === travelLower))
          );
          const travelMatch = Boolean(travelLower && doc.travelNumber && doc.travelNumber.toLowerCase() === travelLower);

          if ((refMatch || expIdMatch || travelMatch) && !matched.some(m => m.serverRelativeUrl === doc.serverRelativeUrl)) {
            matched.push(doc);
          }
        });
      }

      row.bills = matched;
      row.missingBillNames = missing;
      row.hasMissingBill = missing.length > 0;
    });
  }

  private groupRowsIntoClaims(
    rows: IExpenseEntryRow[],
    travelMetaMap: Record<string, ITravelMeta>
  ): IExpenseClaimGroup[] {
    const groupsMap: Record<string, IExpenseEntryRow[]> = {};
    const order: string[] = [];

    rows.forEach(r => {
      const key = r.title || `CLM-${r.itemId}`;
      if (!groupsMap[key]) {
        groupsMap[key] = [];
        order.push(key);
      }
      groupsMap[key].push(r);
    });

    const claims: IExpenseClaimGroup[] = order.map(claimNumber => {
      const entries = groupsMap[claimNumber].sort((a, b) => a.itemId - b.itemId);
      const first = entries[0];

      const distinctStatuses: string[] = [];
      entries.forEach(e => {
        const s = e.claimStatus || 'Unknown';
        if (distinctStatuses.indexOf(s) === -1) distinctStatuses.push(s);
      });

      const expenseTypes: string[] = [];
      entries.forEach(e => {
        if (e.expenseType && expenseTypes.indexOf(e.expenseType) === -1) {
          expenseTypes.push(e.expenseType);
        }
      });

      const auditSeen: Record<string, boolean> = {};
      const auditEntries: IAuditEntry[] = [];
      entries.forEach(e => {
        parseAuditTrail(e.auditTrailJson).forEach(a => {
          const sig = `${a.timestamp}|${a.actorEmail}|${a.action}|${a.fromStatus || ''}|${a.toStatus || ''}|${a.comment || ''}`;
          if (!auditSeen[sig]) {
            auditSeen[sig] = true;
            auditEntries.push(a);
          }
        });
      });
      auditEntries.sort((a, b) => a.timestamp.localeCompare(b.timestamp));

      const totalAmount = entries.reduce((sum, e) => sum + (e.amount || 0), 0);
      const travelKey = (first.travelNumber || '').trim().toLowerCase();
      const travelMeta = travelKey && travelMetaMap[travelKey] ? travelMetaMap[travelKey] : undefined;
      const advanceAmount = travelMeta ? travelMeta.advance : 0;
      const netPayable = Math.max(0, totalAmount - advanceAmount);

      // Prefer explicit OnBehalf from either Expense row or linked TravelRequest
      const rowHasOnBehalf = entries.some(e => e.raisedMode === 'OnBehalf' || Boolean(e.onBehalfEmployee));
      const travelHasOnBehalf = Boolean(
        travelMeta && (travelMeta.raisedMode === 'OnBehalf' || travelMeta.onBehalfEmployee)
      );
      const rowHasGroup = entries.some(e => e.raisedMode === 'Group');

      let resolvedRaisedMode: RaisedMode = 'Self';
      if (rowHasOnBehalf || travelHasOnBehalf) {
        resolvedRaisedMode = 'OnBehalf';
      } else if (rowHasGroup || travelMeta?.raisedMode === 'Group') {
        resolvedRaisedMode = 'Group';
      }

      const resolvedOnBehalf =
        entries.find(e => Boolean(e.onBehalfEmployee))?.onBehalfEmployee || travelMeta?.onBehalfEmployee || '';
      const resolvedGroup =
        entries.find(e => Boolean(e.groupEmployeesRaw))?.groupEmployeesRaw || travelMeta?.groupEmployees || '';

      const allBills: IExpenseDocRef[] = [];
      entries.forEach(e => {
        e.bills.forEach(b => {
          if (!allBills.some(x => x.serverRelativeUrl === b.serverRelativeUrl)) {
            allBills.push(b);
          }
        });
      });

      const latestModified = entries.reduce((max, e) => (e.modified > max ? e.modified : max), first.modified);
      const primaryStatus = distinctStatuses[0] || 'Unknown';

      return {
        claimNumber,
        travelNumber: first.travelNumber,
        employeeName: first.employeeName,
        employeeEmail: first.employeeEmail,
        requesterEmail: first.requesterEmail,
        raisedMode: resolvedRaisedMode,
        onBehalfEmployee: resolvedOnBehalf,
        groupEmployeesRaw: resolvedGroup,
        claimStatus: primaryStatus,
        isLegacyStatus: !isCanonicalExpenseStatus(primaryStatus),
        hasMixedStatuses: distinctStatuses.length > 1,
        totalAmount: parseFloat(totalAmount.toFixed(2)),
        advanceAmount: parseFloat(advanceAmount.toFixed(2)),
        netPayable: parseFloat(netPayable.toFixed(2)),
        currency: travelMeta?.currency || 'INR',
        entries,
        entryCount: entries.length,
        expenseTypes,
        auditEntries,
        created: first.created,
        createdByName: first.createdByName,
        modified: latestModified,
        modifiedByName: first.modifiedByName,
        allBills
      };
    });

    claims.sort((a, b) => (b.created || '').localeCompare(a.created || ''));
    return claims;
  }

  /**
   * Resolves a claimant's Reporting Manager EMAIL ONLY (never display name).
   * Order:
   * 1) TravelRequest via TravelNumber
   * 2) EmployeeDirectoryService (Keka primary -> Microsoft Graph fallback)
   */
  private async resolveReportingManagerEmail(
    claim: IExpenseClaimGroup,
    travelMetaMap: Record<string, ITravelMeta>,
    directoryCache: Record<string, string | null>
  ): Promise<{ email: string | null; error?: string }> {
    const travelKey = (claim.travelNumber || '').trim().toLowerCase();
    const travelMeta = travelKey ? travelMetaMap[travelKey] : undefined;

    if (travelMeta?.reportingManagerEmail) {
      return { email: travelMeta.reportingManagerEmail.toLowerCase() };
    }

    const claimantEmail = extractEmailAddress(claim.employeeEmail) || extractEmailAddress(claim.requesterEmail);
    if (!claimantEmail) {
      return {
        email: null,
        error: `Claim ${claim.claimNumber} has no reporting manager email on TravelRequest and no valid claimant email for Keka/Graph lookup.`
      };
    }

    if (directoryCache[claimantEmail] !== undefined) {
      return directoryCache[claimantEmail]
        ? { email: directoryCache[claimantEmail] }
        : {
            email: null,
            error: `Could not resolve reporting manager email for ${claimantEmail} from TravelRequest, Keka, or Microsoft Graph.`
          };
    }

    try {
      const profile = await this.directoryService.getEmployeeProfile(claimantEmail);
      const dirEmail = extractEmailAddress(profile?.reportingManager?.email);

      if (dirEmail) {
        directoryCache[claimantEmail] = dirEmail;
        return { email: dirEmail };
      }

      directoryCache[claimantEmail] = null;
      return {
        email: null,
        error: `No reporting manager email found for ${claimantEmail} in TravelRequest, Keka, or Microsoft Graph.`
      };
    } catch (err: any) {
      directoryCache[claimantEmail] = null;
      return {
        email: null,
        error: `Manager lookup failed for ${claimantEmail}: ${err?.message || err}`
      };
    }
  }

  /**
   * Loads claims visible to the signed-in Reporting Manager.
   * - Excludes ALL On-Behalf claims.
   * - Matches strictly by reporting manager email.
   * - Hides any claim whose manager cannot be resolved and returns a clear warning.
   */
  public async getClaimsForManager(user: IUserInfo): Promise<IReportingManagerClaimsResult> {
    this.assertReportingManagerRole(user, 'view team expense claims');
    const signedInEmail = user.email.trim().toLowerCase();

    const schema = await this.getExpenseSchema();
    const escTitle = schema.listTitle.replace(/'/g, "''");
    const itemsUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,Employee/Title,Employee/EMail,Author/Title,Author/EMail,Editor/Title&$expand=Employee,Author,Editor&$orderby=Created desc&$top=500`;

    let rawItems: any[];
    try {
      rawItems = await this.fetchAllPaged(itemsUrl);
    } catch {
      const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*&$orderby=Created desc&$top=500`;
      rawItems = await this.fetchAllPaged(fallbackUrl);
    }

    const rows = rawItems.map(item => this.mapRawRow(item, schema));
    const [allDocs, travelMetaMap] = await Promise.all([
      this.fetchAllExpenseDocs().catch(() => [] as IExpenseDocRef[]),
      this.fetchTravelMetaMap()
    ]);

    this.linkBillsToRows(rows, allDocs);
    const allClaims = this.groupRowsIntoClaims(rows, travelMetaMap);

    const visibleClaims: IExpenseClaimGroup[] = [];
    const unresolvedWarnings: IUnresolvedManagerWarning[] = [];
    const managerEmailsByClaim: Record<string, string> = {};
    const directoryCache: Record<string, string | null> = {};

    for (let i = 0; i < allClaims.length; i++) {
      const claim = allClaims[i];

      // Hard rule: NEVER show On-Behalf claims to the Reporting Manager
      if (claim.raisedMode === 'OnBehalf') {
        continue;
      }

      const resolved = await this.resolveReportingManagerEmail(claim, travelMetaMap, directoryCache);
      if (!resolved.email) {
        const msg = resolved.error || `Reporting manager could not be resolved for ${claim.claimNumber}.`;
        console.warn(`[ReportingManagerExpenseService] ${msg}`);
        unresolvedWarnings.push({
          claimNumber: claim.claimNumber,
          travelNumber: claim.travelNumber,
          employeeEmail: claim.employeeEmail || claim.requesterEmail || '',
          reason: msg
        });
        continue;
      }

      if (resolved.email === signedInEmail) {
        visibleClaims.push(claim);
        managerEmailsByClaim[claim.claimNumber] = resolved.email;
      }
    }

    return {
      claims: visibleClaims,
      unresolvedWarnings,
      managerEmailsByClaim
    };
  }

  /**
   * Lazy fallback bill loader for a single claim opened in Detail View:
   * checks Expense list item AttachmentFiles + typed ExpenseDocs lookups via ExpenseSPService.
   */
  public async ensureClaimBillsLoaded(claim: IExpenseClaimGroup): Promise<IExpenseClaimGroup> {
    if (!claim.entries.some(e => e.bills.length === 0)) {
      return claim;
    }
    const copy: IExpenseClaimGroup = {
      ...claim,
      entries: claim.entries.map(e => ({ ...e }))
    };
    const expenseSP = new ExpenseSPService(this.context);
    const rowsMissingBills = copy.entries.filter(e => e.bills.length === 0);

    try {
      const firstEntry = copy.entries[0];
      const fallbackRes = await expenseSP.loadClaimAttachments(
        copy.claimNumber,
        firstEntry?.itemId,
        copy.travelNumber
      );
      const fallbackDocs: IExpenseDocRef[] = (fallbackRes.attachments || [])
        .filter(att => Boolean(att.serverRelativeUrl || att.url))
        .map(att => ({
          name: att.name,
          serverRelativeUrl: att.serverRelativeUrl || att.url,
          url: att.url || this.buildFileFullUrl(att.serverRelativeUrl),
          size: Number(att.size || 0),
          type: att.type || this.inferMimeType(att.name),
          travelNumber: copy.travelNumber,
          claimReference: copy.claimNumber
        }));

      if (fallbackDocs.length > 0) {
        rowsMissingBills.forEach((row, idx) => {
          if (row.mappedBillFileNames.length > 0) {
            const matchedMapped = fallbackDocs.filter(d =>
              row.mappedBillFileNames.some(m => m.toLowerCase() === d.name.toLowerCase())
            );
            if (matchedMapped.length > 0) {
              row.bills = matchedMapped;
              row.missingBillNames = [];
              row.hasMissingBill = false;
              return;
            }
          }
          if (fallbackDocs.length === 1 || copy.entries.length === 1) {
            row.bills = fallbackDocs;
            row.missingBillNames = [];
            row.hasMissingBill = false;
          } else if (fallbackDocs[idx]) {
            row.bills = [fallbackDocs[idx]];
            row.missingBillNames = [];
            row.hasMissingBill = false;
          }
        });

        const mergedAll: IExpenseDocRef[] = [];
        copy.entries.forEach(e => {
          e.bills.forEach(b => {
            if (!mergedAll.some(x => x.serverRelativeUrl === b.serverRelativeUrl)) {
              mergedAll.push(b);
            }
          });
        });
        copy.allBills = mergedAll;
      }
    } catch (err) {
      console.warn(`[ReportingManagerExpenseService] Attachment fallback failed for ${copy.claimNumber}:`, err);
    }

    return copy;
  }

  /**
   * Loads a single claim by number with full RM authorization enforcement.
   * Returns null if the claim does not exist, is On-Behalf, or does not belong to this RM.
   */
  public async getClaimByNumber(
    user: IUserInfo,
    claimNumber: string
  ): Promise<IExpenseClaimGroup | null> {
    this.assertReportingManagerRole(user, 'view expense claim details');
    const cleanNumber = (claimNumber || '').trim();
    if (!cleanNumber) return null;

    const result = await this.getClaimsForManager(user);
    return result.claims.find(c => c.claimNumber.toLowerCase() === cleanNumber.toLowerCase()) || null;
  }

  private async fetchRawRowsForClaim(claimNumber: string, schema: IExpenseSchemaCache): Promise<any[]> {
    const escTitle = schema.listTitle.replace(/'/g, "''");
    const escClaim = claimNumber.replace(/'/g, "''");
    const url = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,Employee/Title,Employee/EMail,Author/Title,Author/EMail,Editor/Title&$expand=Employee,Author,Editor&$filter=Title eq '${escClaim}'&$top=500`;
    try {
      return await this.fetchAllPaged(url);
    } catch {
      const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*&$filter=Title eq '${escClaim}'&$top=500`;
      return await this.fetchAllPaged(fallbackUrl);
    }
  }

  private async mergeListItem(
    listTitle: string,
    itemId: number,
    body: Record<string, any>,
    digest: string
  ): Promise<void> {
    const escTitle = listTitle.replace(/'/g, "''");
    const itemUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${itemId})`;
    const headers: Record<string, string> = {
      Accept: 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const resp = await this.context.spHttpClient.post(itemUrl, SPHttpClient.configurations.v1, {
      headers,
      body: JSON.stringify(body)
    });
    if (!resp.ok) {
      const errText = await resp.text().catch(() => '');
      throw new Error(`HTTP ${resp.status} updating item #${itemId}: ${this.extractSPError(errText)}`);
    }
  }

  private async validateTargetChoice(
    statusField: ISPFieldInfo,
    targetStatus: string
  ): Promise<void> {
    if (
      statusField.TypeAsString === 'Choice' &&
      Array.isArray(statusField.Choices) &&
      statusField.Choices.length > 0 &&
      !statusField.FillInChoice &&
      statusField.Choices.indexOf(targetStatus) === -1
    ) {
      throw new Error(
        `Choice value '${targetStatus}' is missing from SharePoint column '${statusField.InternalName}'. Available choices: [${statusField.Choices.join(', ')}].`
      );
    }
  }

  private async verifyOwnershipAndGetRows(
    user: IUserInfo,
    claimNumber: string,
    schema: IExpenseSchemaCache
  ): Promise<IExpenseEntryRow[]> {
    const freshRows = await this.fetchRawRowsForClaim(claimNumber, schema);
    if (freshRows.length === 0) {
      throw new Error(`Claim '${claimNumber}' was not found in SharePoint.`);
    }

    const mappedFresh = freshRows.map(r => this.mapRawRow(r, schema));
    const travelMetaMap = await this.fetchTravelMetaMap();
    const claimGroup = this.groupRowsIntoClaims(mappedFresh, travelMetaMap)[0];

    if (!claimGroup || claimGroup.raisedMode === 'OnBehalf') {
      throw new Error('Access denied: On-Behalf claims are not visible or actionable by Reporting Managers.');
    }

    const resolved = await this.resolveReportingManagerEmail(claimGroup, travelMetaMap, {});
    if (!resolved.email) {
      throw new Error(resolved.error || `Cannot act on '${claimNumber}': reporting manager could not be resolved.`);
    }

    if (resolved.email !== user.email.trim().toLowerCase()) {
      throw new Error('Access denied: You are not the reporting manager for this claimant.');
    }

    const nonPending = mappedFresh.filter(r => !isPendingReportingManager(r.claimStatus));
    if (nonPending.length > 0) {
      const currentStates = mappedFresh
        .map(r => r.claimStatus || 'Unknown')
        .filter((v, i, arr) => arr.indexOf(v) === i)
        .join(', ');
      throw new Error(
        `This claim was already updated elsewhere. Expected status '${EXPENSE_STATUS.PENDING_REPORTING_MANAGER}', but current status is '${currentStates}'. Refreshing from SharePoint.`
      );
    }

    return mappedFresh;
  }

  private async applyStatusTransition(
    user: IUserInfo,
    claimNumber: string,
    targetStatus: string,
    actionLabel: string,
    comment?: string,
    rejectedByRole?: string
  ): Promise<IExpenseClaimGroup> {
    const schema = await this.getExpenseSchema();
    const statusField = this.findField(schema.fields, ['ClaimStatus', 'Status']);
    if (!statusField) {
      throw new Error("The SharePoint 'Expense' list is missing the 'ClaimStatus' column.");
    }
    const auditField = this.findField(schema.fields, ['AuditTrail']);
    const rejectedByRoleField = rejectedByRole
      ? this.findField(schema.fields, ['RejectedByRole'])
      : undefined;
    await this.validateTargetChoice(statusField, targetStatus);

    const notifyField = this.findField(schema.fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
    if (!notifyField) {
      throw new Error(
        `The SharePoint '${schema.listTitle}' list is missing the required 'IsNotifyRow' (Yes/No) column. Cannot update claim status safely without it.`
      );
    }
    const notifyCol = notifyField.InternalName;
    const isNotifyBool = String(notifyField.TypeAsString || '').toLowerCase() === 'boolean';
    const formatNotify = (flag: boolean): boolean | string => (isNotifyBool ? flag : flag ? 'Yes' : 'No');
    const isTruthyNotify = (val: any): boolean => {
      if (val === true) return true;
      const l = String(val || '').trim().toLowerCase();
      return l === 'true' || l === 'yes' || l === '1';
    };

    // Re-read all rows and verify role, ownership, OnBehalf exclusion, and live status before writing
    const mappedFresh = await this.verifyOwnershipAndGetRows(user, claimNumber, schema);
    const rawNotifyRows = await this.fetchRawRowsForClaim(claimNumber, schema);
    const rawNotifyById: Record<number, boolean> = {};
    rawNotifyRows.forEach((fr: any) => {
      const fid = Number(fr.Id || fr.ID || 0);
      if (fid > 0) {
        rawNotifyById[fid] = isTruthyNotify(fr[notifyCol]);
      }
    });
    const sortedRows = mappedFresh.slice().sort((a, b) => a.itemId - b.itemId);
    const existingNotifyRows = sortedRows.filter(r => rawNotifyById[r.itemId]);
    const notifyRowId =
      existingNotifyRows.length > 0
        ? existingNotifyRows[existingNotifyRows.length - 1].itemId
        : sortedRows[sortedRows.length - 1].itemId;
    const orderedRows = [
      ...sortedRows.filter(r => r.itemId !== notifyRowId),
      ...sortedRows.filter(r => r.itemId === notifyRowId)
    ];

    const digest = await this.getRequestDigest();
    const timestamp = new Date().toISOString();
    const updatedBackups: Array<{ itemId: number; prevStatus: string; prevAudit: string; prevNotify: boolean }> = [];
    const failedItems: string[] = [];

    try {
      for (let i = 0; i < orderedRows.length; i++) {
        const row = orderedRows[i];
        const body: Record<string, any> = {
          [statusField.InternalName]: targetStatus,
          [notifyCol]: formatNotify(row.itemId === notifyRowId)
        };
        if (rejectedByRoleField && rejectedByRole) {
          body[rejectedByRoleField.InternalName] = rejectedByRole;
        }
        if (auditField) {
          body[auditField.InternalName] = appendAuditEntry(row.auditTrailJson, {
            timestamp,
            actorName: user.displayName || user.email,
            actorEmail: user.email,
            actorRole: user.role,
            action: actionLabel,
            fromStatus: EXPENSE_STATUS.PENDING_REPORTING_MANAGER,
            toStatus: targetStatus,
            comment: comment && comment.trim() ? comment.trim() : undefined
          });
        }

        try {
          await this.mergeListItem(schema.listTitle, row.itemId, body, digest);
          updatedBackups.push({
            itemId: row.itemId,
            prevStatus: row.claimStatus,
            prevAudit: row.auditTrailJson,
            prevNotify: Boolean(rawNotifyById[row.itemId])
          });
        } catch (itemErr: any) {
          failedItems.push(`item #${row.itemId}: ${itemErr?.message || itemErr}`);
          throw itemErr;
        }
      }
    } catch (err: any) {
      const rollbackErrors: string[] = [];
      for (let r = updatedBackups.length - 1; r >= 0; r--) {
        const b = updatedBackups[r];
        try {
          const revertBody: Record<string, any> = {
            [statusField.InternalName]: b.prevStatus,
            [notifyCol]: formatNotify(b.prevNotify)
          };
          if (auditField) revertBody[auditField.InternalName] = b.prevAudit;
          await this.mergeListItem(schema.listTitle, b.itemId, revertBody, digest);
        } catch (rbErr: any) {
          rollbackErrors.push(`item #${b.itemId}: ${rbErr?.message || rbErr}`);
        }
      }

      const partialSummary =
        updatedBackups.length > 0
          ? ` Partial failure after updating ${updatedBackups.length} of ${mappedFresh.length} item(s).`
          : '';
      const rbNote =
        rollbackErrors.length > 0
          ? ` Rollback errors: ${rollbackErrors.join('; ')}.`
          : updatedBackups.length > 0
          ? ' Previously updated items were rolled back.'
          : '';
      const failNote = failedItems.length > 0 ? ` Failed: ${failedItems.join('; ')}.` : '';

      throw new Error(
        `Failed to update claim '${claimNumber}': ${err?.message || err}.${partialSummary}${failNote}${rbNote}`
      );
    }

    const refreshed = await this.getClaimByNumber(user, claimNumber);
    if (!refreshed) {
      throw new Error(`Claim '${claimNumber}' was updated in SharePoint, but could not be reloaded.`);
    }
    return refreshed;
  }

  /**
   * Approves a claim from 'Pending Reporting Manager' -> 'Pending Purchase Admin' (one stage only).
   */
  public async approveClaim(
    user: IUserInfo,
    claimNumber: string,
    comment?: string
  ): Promise<IExpenseClaimGroup> {
    this.assertReportingManagerRole(user, 'approve expense claims');
    return this.applyStatusTransition(
      user,
      claimNumber,
      EXPENSE_STATUS.PENDING_PURCHASE_ADMIN,
      'Approve -> Purchase Admin',
      comment?.trim() || 'Reporting Manager approved claim and forwarded to Purchase Admin.'
    );
  }

  /**
   * Rejects a claim from 'Pending Reporting Manager' -> 'Rejected'.
   * Requires a rejection comment, which is stored in the AuditTrail JSON column.
   */
  public async rejectClaim(
    user: IUserInfo,
    claimNumber: string,
    comment: string
  ): Promise<IExpenseClaimGroup> {
    this.assertReportingManagerRole(user, 'reject expense claims');
    const trimmed = (comment || '').trim();
    if (!trimmed) {
      throw new Error('A rejection comment is required before rejecting a claim.');
    }
    return this.applyStatusTransition(
      user,
      claimNumber,
      EXPENSE_STATUS.REJECTED,
      'Reject',
      trimmed,
      user.role || 'Reporting Manager'
    );
  }

  /**
   * Streams a bill file from SharePoint using the signed-in user's authenticated context.
   */
  public async fetchDocumentBlob(
    serverRelativeUrl: string
  ): Promise<{ blob: Blob; contentType: string }> {
    if (!serverRelativeUrl) {
      throw new Error('MISSING_FILE: File path is missing.');
    }

    const relPath = /^https?:\/\//i.test(serverRelativeUrl)
      ? serverRelativeUrl.replace(/^https?:\/\/[^/]+/i, '')
      : serverRelativeUrl;

    const encodedRel = relPath.replace(/'/g, "''");
    const apiUrl = `${this.siteUrl}/_api/web/GetFileByServerRelativeUrl('${encodedRel}')/$value`;

    const resp = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
    if (resp.status === 404) {
      throw new Error('MISSING_FILE: The requested file could not be found in SharePoint.');
    }
    if (resp.status === 403 || resp.status === 401) {
      throw new Error('ACCESS_DENIED: You do not have permission to view this document.');
    }
    if (!resp.ok) {
      const errText = await resp.text().catch(() => '');
      throw new Error(`LOAD_FAILED: Unable to load document (HTTP ${resp.status}): ${this.extractSPError(errText)}`);
    }

    const rawBlob = await resp.blob();
    const headerType = String(resp.headers?.get('content-type') || rawBlob.type || '').trim().toLowerCase();
    const contentType =
      headerType && headerType !== 'application/octet-stream'
        ? headerType
        : this.inferMimeType(relPath);
    const blob = rawBlob.type === contentType ? rawBlob : new Blob([rawBlob], { type: contentType });
    return { blob, contentType };
  }

  /**
   * Generates Claim Form HTML (one line per entry) reusing the existing ClaimFormGenerator.
   */
  public generateClaimFormHtml(claim: IExpenseClaimGroup): string {
    const items: IExpenseItem[] = claim.entries.map(entry => {
      const dateStr =
        entry.checkInDate || entry.startDate || entry.expenseDate || '';
      const billNames =
        entry.bills.length > 0
          ? entry.bills.map(b => b.name).join(', ')
          : entry.mappedBillFileNames.join(', ');

      return {
        id: String(entry.itemId),
        category: entry.expenseType || 'Expense',
        categoryKey: 'other',
        details: entry.expenseNotes || entry.merchant || entry.expenseType || '',
        amount: Number(entry.amount || 0),
        date: dateStr,
        meta: {
          merchant: entry.merchant || entry.hotelName || '-',
          hotel: entry.hotelName || '',
          invoice: entry.invoiceNumber || '-',
          checkIn: entry.checkInDate || '',
          startDate: entry.startDate || '',
          travelDate: entry.expenseDate || '',
          billFileName: billNames || '-'
        }
      };
    });

    const payload: IExpensePayload = {
      claimReference: claim.claimNumber,
      travelNumber: claim.travelNumber,
      requesterEmail: claim.requesterEmail || claim.employeeEmail,
      requestedBy: claim.employeeName,
      totalAmount: claim.totalAmount,
      submissionDate: claim.created,
      status: claim.claimStatus,
      claimant: {
        name: claim.employeeName,
        email: claim.employeeEmail || claim.requesterEmail
      },
      linkedTravel: {
        travelId: claim.travelNumber,
        travelReference: claim.travelNumber,
        destination: '',
        purpose: '',
        currency: claim.currency || 'INR'
      },
      expenses: items,
      financials: {
        totalClaim: claim.totalAmount,
        advanceDeducted: claim.advanceAmount,
        netPayable: claim.netPayable,
        currency: claim.currency || 'INR'
      },
      attachments: claim.allBills.map(b => ({
        name: b.name,
        size: b.size,
        type: b.type,
        serverRelativeUrl: b.serverRelativeUrl,
        url: b.url
      }))
    };

    return ClaimFormGenerator.generateClaimFormHtml(payload);
  }
}
