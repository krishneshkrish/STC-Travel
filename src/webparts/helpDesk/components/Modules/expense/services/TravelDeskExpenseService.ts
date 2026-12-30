/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Endpoints } from '../../../../constants/endpoints';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { TravelSPService } from '../../../../services/TravelSPService';
import { appendAuditEntry, parseAuditTrail, IAuditEntry } from '../../../../services/AuditTrailHelper';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import {
  EXPENSE_STATUS,
  IApprovedTravelOption,
  IExpenseClaimGroup,
  IExpenseDocRef,
  IExpenseEntryRow,
  IOnBehalfDraftEntry,
  IOnBehalfEmployeeOption,
  RaisedMode,
  buildUniqueBillFileName,
  isCanonicalExpenseStatus,
  isPendingTravelDesk,
  parseMappedBillFileNames,
  serializeMappedBillFileNames,
  validateBillFile
} from '../types/expenseTypes';

interface ISPFieldInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  Required?: boolean;
  ReadOnlyField?: boolean;
  AllowMultipleValues?: boolean;
  Choices?: string[];
  FillInChoice?: boolean;
  Indexed?: boolean;
}

interface IExpenseSchemaCache {
  listTitle: string;
  fields: ISPFieldInfo[];
  fieldMap: Record<string, ISPFieldInfo>;
}

interface IDocsSchemaCache {
  listTitle: string;
  folderRelUrl: string;
  fields: ISPFieldInfo[];
  fieldMap: Record<string, ISPFieldInfo>;
}

const DEFAULT_MAX_PAGES = 20; // Safety guard against infinite loops (20 * 500 = 10,000 rows)

export class TravelDeskExpenseService {
  private context: WebPartContext;
  private siteUrl: string;
  private expenseSchemaCache: IExpenseSchemaCache | null = null;
  private docsSchemaCache: IDocsSchemaCache | null = null;

  constructor(context: WebPartContext) {
    this.context = context;
    this.siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
  }

  public getContext(): WebPartContext {
    return this.context;
  }

  private assertTravelDeskRole(user: IUserInfo, actionLabel: string): void {
    if (!user || user.role !== UserRole.TravelPerson) {
      throw new Error(
        `Access denied: Only Travel Desk (TravelPerson) users can ${actionLabel}. Current role: ${user?.role || 'Unknown'}.`
      );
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

  private toIsoDate(val?: string): string | undefined {
    if (!val) return undefined;
    const raw = String(val).trim();
    if (!raw) return undefined;
    const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) return `${m[1]}-${m[2]}-${m[3]}T00:00:00Z`;
    const d = new Date(raw);
    return isNaN(d.getTime()) ? undefined : d.toISOString();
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
      const resp: SPHttpClientResponse = await this.context.spHttpClient.get(nextUrl, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata' }
      });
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
    const fieldMap: Record<string, ISPFieldInfo> = {};
    fields.forEach(f => {
      fieldMap[f.InternalName] = f;
    });

    this.expenseSchemaCache = { listTitle, fields, fieldMap };
    return this.expenseSchemaCache;
  }

  private getDocsFolderRelUrl(): string {
    const libName = (Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs';
    const sitePath = this.siteUrl.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
    return `${sitePath}/${libName}`;
  }

  private async getDocsSchema(forceRefresh: boolean = false): Promise<IDocsSchemaCache> {
    if (this.docsSchemaCache && !forceRefresh) return this.docsSchemaCache;

    const libName = (Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs';
    const folderRelUrl = this.getDocsFolderRelUrl();
    const fieldsUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${libName.replace(/'/g, "''")}')/fields?$filter=Hidden eq false`;
    let fields: ISPFieldInfo[] = [];

    try {
      const resp = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata' }
      });
      if (resp.ok) {
        const json = await resp.json();
        fields = json.value || json.d?.results || [];
      }
    } catch {
      // ignore if fields endpoint is restricted; we still match by FileRef/Folder
    }

    const fieldMap: Record<string, ISPFieldInfo> = {};
    fields.forEach(f => {
      fieldMap[f.InternalName] = f;
    });

    this.docsSchemaCache = { listTitle: libName, folderRelUrl, fields, fieldMap };
    return this.docsSchemaCache;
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
    const docsSchema = await this.getDocsSchema();
    const escTitle = docsSchema.listTitle.replace(/'/g, "''");
    const url = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,File/Name,File/ServerRelativeUrl,File/Length&$expand=File&$orderby=Created desc&$top=500`;
    let rows: any[] = [];
    try {
      rows = await this.fetchAllPaged(url);
    } catch (err) {
      // Fallback without $expand=File
      const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*,FileRef,FileLeafRef&$orderby=Created desc&$top=500`;
      rows = await this.fetchAllPaged(fallbackUrl);
    }

    const docs: IExpenseDocRef[] = [];
    rows.forEach(row => {
      if (row.FSObjType === 1) return; // skip folders
      const fileName = row.File?.Name || row.FileLeafRef || row.LinkFilename || '';
      const serverRel = row.File?.ServerRelativeUrl || row.FileRef || '';
      if (!fileName || !serverRel) return;

      const travelNum = row.TravelNumber || row.Travel_x0020_Number || row.TravelId || row.TravelIDId || row.TravelIdId || '';
      const claimRef = row.ClaimReference || row.Claim_x0020_Reference || row.ClaimRef || '';
      const rawExpId =
        row.ExpenseIDId ??
        row.ExpenseIdId ??
        row.Expense_x0020_IDId ??
        row.Expense_x0020_IdId ??
        row.ExpenseID ??
        row.Expense_x0020_ID ??
        row.ExpenseId ??
        '';
      const expIdStr = typeof rawExpId === 'object' ? String(rawExpId?.Title || rawExpId?.Id || '') : String(rawExpId || '');

      docs.push({
        name: String(fileName),
        serverRelativeUrl: String(serverRel),
        url: this.buildFileFullUrl(String(serverRel)),
        size: Number(row.File?.Length || row.File_x0020_Size || 0),
        type: this.inferMimeType(String(fileName)),
        travelNumber: travelNum ? String(travelNum).trim() : undefined,
        claimReference: claimRef ? String(claimRef).trim() : undefined,
        expenseId: expIdStr ? expIdStr.trim() : undefined
      });
    });

    return docs;
  }

  private async fetchTravelInfoMap(
    travelNumbers: string[]
  ): Promise<
    Record<
      string,
      {
        advance: number;
        currency: string;
        raisedMode?: RaisedMode;
        onBehalfEmployee?: string;
        groupEmployees?: string;
      }
    >
  > {
    const map: Record<
      string,
      {
        advance: number;
        currency: string;
        raisedMode?: RaisedMode;
        onBehalfEmployee?: string;
        groupEmployees?: string;
      }
    > = {};
    const unique = travelNumbers
      .map(t => String(t || '').trim())
      .filter((v, i, arr) => Boolean(v) && arr.indexOf(v) === i);
    if (unique.length === 0) return map;

    const toRaisedMode = (raw?: string): RaisedMode | undefined => {
      const v = String(raw || '').trim().toLowerCase();
      if (v === 'onbehalf' || v === 'on behalf' || v === 'on-behalf') return 'OnBehalf';
      if (v === 'group') return 'Group';
      if (v === 'self') return 'Self';
      return undefined;
    };

    try {
      const travelService = new TravelSPService(this.context);
      const allTrips = await travelService.getTravelRequests(undefined, true);
      allTrips.forEach(t => {
        const key = String(t.travelNumber || '').trim().toLowerCase();
        if (!key) return;
        const adv = Number(t.advanceAmount || 0);
        map[key] = {
          advance: isNaN(adv) || adv < 0 ? 0 : adv,
          currency: t.forexExchange || t.currency || 'INR',
          raisedMode: toRaisedMode(t.raisedMode),
          onBehalfEmployee: t.onBehalfEmployee ? String(t.onBehalfEmployee).trim() : undefined,
          groupEmployees: t.groupEmployees ? String(t.groupEmployees).trim() : undefined
        };
      });

      // Read raw OnBehalfEmployee / RaisedMode / GroupEmployees directly from TravelRequest
      // so we get them even if TravelSPService does not map OnBehalfEmployee
      try {
        const trSite = (await travelService.getTravelRequestSiteUrl()).replace(/\/$/, '');
        const trList = await travelService.getTravelRequestListTitle();
        const escTrList = trList.replace(/'/g, "''");
        const rawRows = await this.fetchAllPaged(
          `${trSite}/_api/web/lists/getByTitle('${escTrList}')/items?$select=Title,field_1,RaisedMode,OnBehalfEmployee,GroupEmployees&$top=500`
        );
        rawRows.forEach(r => {
          const trNo = String(r.field_1 || r.Title || '').trim().toLowerCase();
          if (!trNo || !map[trNo]) return;
          const rm = toRaisedMode(r.RaisedMode);
          if (rm && !map[trNo].raisedMode) map[trNo].raisedMode = rm;
          if (r.OnBehalfEmployee && !map[trNo].onBehalfEmployee) {
            map[trNo].onBehalfEmployee = String(r.OnBehalfEmployee).trim();
          }
          if (r.GroupEmployees && !map[trNo].groupEmployees) {
            map[trNo].groupEmployees = String(r.GroupEmployees).trim();
          }
        });
      } catch {
        // Ignore if optional columns are missing or restricted on TravelRequest
      }
    } catch (err) {
      console.warn('[TravelDeskExpenseService] Failed to fetch TravelRequest info:', err);
    }

    return map;
  }

  private mapRawRow(item: any, schema: IExpenseSchemaCache): IExpenseEntryRow {
    const f = schema.fields;
    const pick = (names: string[]): any => {
      const def = this.findField(f, names);
      if (def && item[def.InternalName] !== undefined) return item[def.InternalName];
      for (let i = 0; i < names.length; i++) {
        if (item[names[i]] !== undefined) return item[names[i]];
      }
      return undefined;
    };

    const empObj = item.Employee;
    const authorObj = item.Author;
    const editorObj = item.Editor;

    const mappedRaw = pick(['MappedBillFileName']);
    const mappedNames = parseMappedBillFileNames(mappedRaw ? String(mappedRaw) : '');

    const title = String(item.Title || `CLM-${item.Id}`).trim();
    const notes = String(pick(['ExpenseNotes']) || '').trim();
    const expenseType = String(pick(['ExpenseType']) || 'Other Expenses').trim();
    const rawAmount = Number(pick(['Amount']) ?? 0);
    const amount = isNaN(rawAmount) ? 0 : rawAmount;
    const claimStatus = String(pick(['ClaimStatus']) || '').trim();
    const travelNumber = String(pick(['TravelNumber']) || '').trim();
    const requesterEmail = String(pick(['RequesterEmail']) || '').trim();

    const employeeName =
      empObj && typeof empObj === 'object'
        ? String(empObj.Title || empObj.EMail || '')
        : String(authorObj?.Title || 'Employee');
    const employeeEmail =
      (empObj && typeof empObj === 'object' ? String(empObj.EMail || '') : '') ||
      requesterEmail ||
      String(authorObj?.EMail || '');

    return {
      itemId: Number(item.Id),
      title,
      expenseType,
      merchant: String(pick(['Merchant', 'Vendor', 'VendorName', 'Restaurant']) || pick(['HotelName']) || '').trim(),
      invoiceNumber: String(pick(['InvoiceNumber', 'Invoice']) || '').trim(),
      hotelName: String(pick(['HotelName']) || '').trim(),
      fromLocation: String(pick(['FromLocation']) || '').trim(),
      toLocation: String(pick(['ToLocation']) || '').trim(),
      modeOfTransport: String(pick(['ModeOfTransport']) || '').trim(),
      foodType: String(pick(['FoodType']) || '').trim(),
      otherExpenseType: String(pick(['OtherExpenseType']) || '').trim(),
      expenseDate: String(pick(['ExpenseDate']) || '').trim(),
      checkInDate: String(pick(['CheckInDate']) || '').trim(),
      checkOutDate: String(pick(['CheckOutDate']) || '').trim(),
      startDate: String(pick(['StartDate']) || '').trim(),
      endDate: String(pick(['EndDate']) || '').trim(),
      amount,
      expenseNotes: notes,
      mappedBillFileNames: mappedNames,
      claimStatus,
      travelNumber,
      requesterEmail,
      employeeName,
      employeeEmail,
      // Populated directly from TravelRequest (via TravelNumber) in groupRowsIntoClaims
      raisedMode: 'Self',
      onBehalfEmployee: '',
      groupEmployeesRaw: '',
      auditTrailJson: String(pick(['AuditTrail']) || '').trim(),
      created: String(item.Created || ''),
      createdByName: String(authorObj?.Title || ''),
      createdByEmail: String(authorObj?.EMail || ''),
      modified: String(item.Modified || ''),
      modifiedByName: String(editorObj?.Title || ''),
      bills: [],
      hasMissingBill: false,
      missingBillNames: [],
      isLegacySummaryRow: notes.indexOf(' | ') !== -1 && mappedNames.length === 0
    };
  }

  private linkDocsToEntries(rows: IExpenseEntryRow[], allDocs: IExpenseDocRef[]): void {
    // Build fast filename index
    const byLowerName: Record<string, IExpenseDocRef> = {};
    allDocs.forEach(doc => {
      byLowerName[doc.name.toLowerCase()] = doc;
    });

    rows.forEach(row => {
      const matched: IExpenseDocRef[] = [];
      const missing: string[] = [];

      if (row.mappedBillFileNames.length > 0) {
        // Explicit per-entry bill mapping (new model)
        row.mappedBillFileNames.forEach(name => {
          const hit = byLowerName[name.toLowerCase()];
          if (hit) {
            matched.push(hit);
          } else {
            missing.push(name);
          }
        });
      } else {
        // Legacy fallback: match by ClaimReference, ExpenseID == claim title, item ID, or TravelNumber
        const claimLower = row.title.toLowerCase();
        const travelLower = row.travelNumber.toLowerCase();
        const idStr = String(row.itemId);

        allDocs.forEach(doc => {
          const refMatch = Boolean(doc.claimReference && doc.claimReference.toLowerCase() === claimLower);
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
    travelInfoMap: Record<
      string,
      {
        advance: number;
        currency: string;
        raisedMode?: RaisedMode;
        onBehalfEmployee?: string;
        groupEmployees?: string;
      }
    >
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

      // Merge audit entries across rows, deduplicating by timestamp+actor+action+from+to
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
      const travelInfo = travelKey && travelInfoMap[travelKey] ? travelInfoMap[travelKey] : { advance: 0, currency: 'INR' };
      const advanceAmount = travelInfo.advance;
      const netPayable = Math.max(0, totalAmount - advanceAmount);

      const resolvedRaisedMode: RaisedMode = travelInfo.raisedMode || 'Self';
      const resolvedOnBehalf = travelInfo.onBehalfEmployee || '';
      const resolvedGroup = travelInfo.groupEmployees || '';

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
        currency: travelInfo.currency || 'INR',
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

    // Sort newest first
    claims.sort((a, b) => (b.created || '').localeCompare(a.created || ''));
    return claims;
  }

  /**
   * Loads all expense claims grouped by Title (claim number), linked with ExpenseDocs bills
   * and TravelRequest advance amounts (deducted once per claim).
   */
  public async getClaims(user: IUserInfo): Promise<IExpenseClaimGroup[]> {
    this.assertTravelDeskRole(user, 'view the Travel Desk Expense Claims queue');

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

    const [docs, travelInfoMap] = await Promise.all([
      this.fetchAllExpenseDocs().catch(err => {
        console.warn('[TravelDeskExpenseService] Failed loading ExpenseDocs:', err);
        return [] as IExpenseDocRef[];
      }),
      this.fetchTravelInfoMap(rows.map(r => r.travelNumber))
    ]);

    this.linkDocsToEntries(rows, docs);
    return this.groupRowsIntoClaims(rows, travelInfoMap);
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
    await this.attachFallbackBills([copy]);
    return copy;
  }
  private async attachFallbackBills(claims: IExpenseClaimGroup[]): Promise<void> {
    const expenseSP = new ExpenseSPService(this.context);
    for (let c = 0; c < claims.length; c++) {
      const claim = claims[c];
      const rowsMissingBills = claim.entries.filter(e => e.bills.length === 0);
      if (rowsMissingBills.length === 0) continue;

      try {
        const firstEntry = claim.entries[0];
        const fallbackRes = await expenseSP.loadClaimAttachments(
          claim.claimNumber,
          firstEntry?.itemId,
          claim.travelNumber
        );
        const fallbackDocs: IExpenseDocRef[] = (fallbackRes.attachments || [])
          .filter(att => Boolean(att.serverRelativeUrl || att.url))
          .map(att => ({
            name: att.name,
            serverRelativeUrl: att.serverRelativeUrl || att.url,
            url: att.url || this.buildFileFullUrl(att.serverRelativeUrl),
            size: Number(att.size || 0),
            type: att.type || this.inferMimeType(att.name),
            travelNumber: claim.travelNumber,
            claimReference: claim.claimNumber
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
            if (fallbackDocs.length === 1 || claim.entries.length === 1) {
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
          claim.entries.forEach(e => {
            e.bills.forEach(b => {
              if (!mergedAll.some(x => x.serverRelativeUrl === b.serverRelativeUrl)) {
                mergedAll.push(b);
              }
            });
          });
          claim.allBills = mergedAll;
        }
      } catch (err) {
        console.warn(`[TravelDeskExpenseService] Attachment fallback failed for ${claim.claimNumber}:`, err);
      }
    }
  }

  /**
   * Fetches fresh rows for a single claim by Title directly from SharePoint.
   */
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

  /**
   * Fetches a single fresh claim group (with linked bills & advance).
   */
  public async getClaimByNumber(user: IUserInfo, claimNumber: string): Promise<IExpenseClaimGroup | null> {
    this.assertTravelDeskRole(user, 'view expense claim details');
    const schema = await this.getExpenseSchema();
    const rawItems = await this.fetchRawRowsForClaim(claimNumber, schema);
    if (rawItems.length === 0) return null;

    const rows = rawItems.map(item => this.mapRawRow(item, schema));
    const [docs, travelInfoMap] = await Promise.all([
      this.fetchAllExpenseDocs().catch(() => [] as IExpenseDocRef[]),
      this.fetchTravelInfoMap(rows.map(r => r.travelNumber))
    ]);
    this.linkDocsToEntries(rows, docs);
    const single = this.groupRowsIntoClaims(rows, travelInfoMap)[0] || null;
    if (single) {
      await this.attachFallbackBills([single]);
    }
    return single;
  }

  private async mergeListItem(listTitle: string, itemId: number, body: Record<string, any>, digest: string): Promise<void> {
    const escTitle = listTitle.replace(/'/g, "''");
    const url = `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${itemId})`;
    const headers: Record<string, string> = {
      Accept: 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const resp = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers,
      body: JSON.stringify(body)
    });
    if (!resp.ok) {
      const errText = await resp.text().catch(() => '');
      throw new Error(`Failed updating item #${itemId} (HTTP ${resp.status}): ${this.extractSPError(errText)}`);
    }
  }

  /**
   * Approves all rows of a claim from "Pending Travel Desk" -> "Pending Finance Manager".
   * Strictly checks role, re-fetches live status before saving, blocks non-Pending-Travel-Desk states,
   * appends AuditTrail, and rolls back updated rows on partial failure so claims are never half-updated.
   */
  public async approveBills(
    user: IUserInfo,
    claimNumber: string,
    remarks?: string
  ): Promise<IExpenseClaimGroup> {
    this.assertTravelDeskRole(user, 'approve bills');

    const schema = await this.getExpenseSchema();
    const statusField = this.findField(schema.fields, ['ClaimStatus']);
    if (!statusField) {
      throw new Error("The SharePoint 'Expense' list is missing the 'ClaimStatus' column.");
    }
    const auditField = this.findField(schema.fields, ['AuditTrail']);

    // Validate target choice exists in SharePoint
    const targetStatus = EXPENSE_STATUS.PENDING_FINANCE;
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

    // Re-check live status from SharePoint before saving
    const freshRows = await this.fetchRawRowsForClaim(claimNumber, schema);
    if (freshRows.length === 0) {
      throw new Error(`Claim '${claimNumber}' was not found in SharePoint.`);
    }

    const mappedFresh = freshRows.map(r => this.mapRawRow(r, schema));
    const nonPending = mappedFresh.filter(r => !isPendingTravelDesk(r.claimStatus));
    if (nonPending.length > 0) {
      const currentStates = mappedFresh
        .map(r => r.claimStatus || 'Unknown')
        .filter((v, i, arr) => arr.indexOf(v) === i)
        .join(', ');
      throw new Error(
        `Cannot approve claim '${claimNumber}'. Expected all entries to be '${EXPENSE_STATUS.PENDING_TRAVEL_DESK}', but current status is: ${currentStates}. Another user may have already updated it.`
      );
    }

    const notifyField = this.findField(schema.fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
    if (!notifyField) {
      throw new Error(
        `The SharePoint '${schema.listTitle}' list is missing the required 'IsNotifyRow' (Yes/No) column. Cannot approve claim safely without it.`
      );
    }

    const digest = await this.getRequestDigest();
    const timestamp = new Date().toISOString();
    const notifyCol = notifyField.InternalName;
    const isNotifyBool = String(notifyField.TypeAsString || '').toLowerCase() === 'boolean';
    const formatNotify = (flag: boolean): boolean | string => (isNotifyBool ? flag : flag ? 'Yes' : 'No');
    const isTruthyNotify = (val: any): boolean => {
      if (val === true) return true;
      const l = String(val || '').trim().toLowerCase();
      return l === 'true' || l === 'yes' || l === '1';
    };
    const rawNotifyById: Record<number, boolean> = {};
    freshRows.forEach((fr: any) => {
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

    const updatedBackups: Array<{ itemId: number; prevStatus: string; prevAudit: string; prevNotify: boolean }> = [];

    try {
      for (let i = 0; i < orderedRows.length; i++) {
        const row = orderedRows[i];
        const body: Record<string, any> = {
          [statusField.InternalName]: targetStatus,
          [notifyCol]: formatNotify(row.itemId === notifyRowId)
        };

        if (auditField) {
          body[auditField.InternalName] = appendAuditEntry(row.auditTrailJson, {
            timestamp,
            actorName: user.displayName || 'Travel Desk',
            actorEmail: user.email || '',
            actorRole: user.role,
            action: 'Approve Bills',
            fromStatus: EXPENSE_STATUS.PENDING_TRAVEL_DESK,
            toStatus: targetStatus,
            comment: remarks?.trim() || 'Travel Desk verified bills and approved claim to Finance.'
          });
        }

        await this.mergeListItem(schema.listTitle, row.itemId, body, digest);
        updatedBackups.push({
          itemId: row.itemId,
          prevStatus: row.claimStatus,
          prevAudit: row.auditTrailJson,
          prevNotify: Boolean(rawNotifyById[row.itemId])
        });
      }
    } catch (err: any) {
      // Rollback any rows that were already updated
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
      const rbNote =
        rollbackErrors.length > 0
          ? ` Rollback warning: ${rollbackErrors.join('; ')}`
          : ' All partial updates were rolled back.';
      throw new Error(`Approval failed for '${claimNumber}': ${err?.message || err}.${rbNote}`);
    }

    const updatedClaim = await this.getClaimByNumber(user, claimNumber);
    if (!updatedClaim) {
      throw new Error(`Claim '${claimNumber}' was updated but could not be reloaded.`);
    }
    return updatedClaim;
  }

  /**
   * Rejects all rows of a claim from "Pending Travel Desk" -> "Rejected".
   * Strictly checks role, requires a reason, re-fetches live status before saving,
   * appends AuditTrail, and rolls back updated rows on partial failure.
   */
  public async rejectClaim(
    user: IUserInfo,
    claimNumber: string,
    reason: string
  ): Promise<IExpenseClaimGroup> {
    this.assertTravelDeskRole(user, 'reject expense claims');

    const cleanReason = String(reason || '').trim();
    if (!cleanReason) {
      throw new Error('Please enter a reason before rejecting this expense claim.');
    }

    const schema = await this.getExpenseSchema();
    const statusField = this.findField(schema.fields, ['ClaimStatus']);
    if (!statusField) {
      throw new Error("The SharePoint 'Expense' list is missing the 'ClaimStatus' column.");
    }
    const auditField = this.findField(schema.fields, ['AuditTrail']);
    const rejectedByRoleField = this.findField(schema.fields, ['RejectedByRole']);

    const targetStatus = EXPENSE_STATUS.REJECTED;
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

    const freshRows = await this.fetchRawRowsForClaim(claimNumber, schema);
    if (freshRows.length === 0) {
      throw new Error(`Claim '${claimNumber}' was not found in SharePoint.`);
    }

    const mappedFresh = freshRows.map(r => this.mapRawRow(r, schema));
    const nonPending = mappedFresh.filter(r => !isPendingTravelDesk(r.claimStatus));
    if (nonPending.length > 0) {
      const currentStates = mappedFresh
        .map(r => r.claimStatus || 'Unknown')
        .filter((v, i, arr) => arr.indexOf(v) === i)
        .join(', ');
      throw new Error(
        `Cannot reject claim '${claimNumber}'. Expected all entries to be '${EXPENSE_STATUS.PENDING_TRAVEL_DESK}', but current status is: ${currentStates}.`
      );
    }

    const notifyField = this.findField(schema.fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
    if (!notifyField) {
      throw new Error(
        `The SharePoint '${schema.listTitle}' list is missing the required 'IsNotifyRow' (Yes/No) column. Cannot reject claim safely without it.`
      );
    }

    const digest = await this.getRequestDigest();
    const timestamp = new Date().toISOString();
    const notifyCol = notifyField.InternalName;
    const isNotifyBool = String(notifyField.TypeAsString || '').toLowerCase() === 'boolean';
    const formatNotify = (flag: boolean): boolean | string => (isNotifyBool ? flag : flag ? 'Yes' : 'No');
    const isTruthyNotify = (val: any): boolean => {
      if (val === true) return true;
      const l = String(val || '').trim().toLowerCase();
      return l === 'true' || l === 'yes' || l === '1';
    };
    const rawNotifyById: Record<number, boolean> = {};
    freshRows.forEach((fr: any) => {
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

    const updatedBackups: Array<{ itemId: number; prevStatus: string; prevAudit: string; prevNotify: boolean }> = [];

    try {
      for (let i = 0; i < orderedRows.length; i++) {
        const row = orderedRows[i];
        const body: Record<string, any> = {
          [statusField.InternalName]: targetStatus,
          [notifyCol]: formatNotify(row.itemId === notifyRowId)
        };

        if (rejectedByRoleField) {
          body[rejectedByRoleField.InternalName] = user.role || 'Travel Person';
        }

        if (auditField) {
          body[auditField.InternalName] = appendAuditEntry(row.auditTrailJson, {
            timestamp,
            actorName: user.displayName || 'Travel Desk',
            actorEmail: user.email || '',
            actorRole: user.role,
            action: 'Reject Claim',
            fromStatus: EXPENSE_STATUS.PENDING_TRAVEL_DESK,
            toStatus: targetStatus,
            comment: cleanReason
          });
        }

        await this.mergeListItem(schema.listTitle, row.itemId, body, digest);
        updatedBackups.push({
          itemId: row.itemId,
          prevStatus: row.claimStatus,
          prevAudit: row.auditTrailJson,
          prevNotify: Boolean(rawNotifyById[row.itemId])
        });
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
      const rbNote =
        rollbackErrors.length > 0
          ? ` Rollback warning: ${rollbackErrors.join('; ')}`
          : ' All partial updates were rolled back.';
      throw new Error(`Rejection failed for '${claimNumber}': ${err?.message || err}.${rbNote}`);
    }

    const updatedClaim = await this.getClaimByNumber(user, claimNumber);
    if (!updatedClaim) {
      throw new Error(`Claim '${claimNumber}' was rejected but could not be reloaded.`);
    }
    return updatedClaim;
  }

  /**
   * Saves a Travel Desk amount correction directly to SharePoint, recalculates totals,
   * and logs old & new values in AuditTrail. Only allowed while ClaimStatus is "Pending Travel Desk".
   */
  public async updateEntryAmount(
    user: IUserInfo,
    claimNumber: string,
    itemId: number,
    newAmount: number,
    reason?: string
  ): Promise<IExpenseClaimGroup> {
    this.assertTravelDeskRole(user, 'correct expense amounts');

    if (typeof newAmount !== 'number' || isNaN(newAmount) || newAmount <= 0) {
      throw new Error('Corrected amount must be a valid number greater than 0.');
    }
    const roundedNew = parseFloat(newAmount.toFixed(2));

    const schema = await this.getExpenseSchema();
    const amountField = this.findField(schema.fields, ['Amount']);
    if (!amountField) {
      throw new Error("The SharePoint 'Expense' list is missing the 'Amount' column.");
    }
    const auditField = this.findField(schema.fields, ['AuditTrail']);

    // Re-check live claim status from SharePoint
    const freshRows = await this.fetchRawRowsForClaim(claimNumber, schema);
    const mappedFresh = freshRows.map(r => this.mapRawRow(r, schema));
    const targetRow = mappedFresh.find(r => r.itemId === itemId);
    if (!targetRow) {
      throw new Error(`Expense entry #${itemId} was not found in claim '${claimNumber}'.`);
    }
    if (!isPendingTravelDesk(targetRow.claimStatus)) {
      throw new Error(
        `Amount corrections are only allowed when claim status is '${EXPENSE_STATUS.PENDING_TRAVEL_DESK}'. Current status: '${targetRow.claimStatus}'.`
      );
    }

    const oldAmount = parseFloat((targetRow.amount || 0).toFixed(2));
    if (oldAmount === roundedNew) {
      const unchanged = await this.getClaimByNumber(user, claimNumber);
      if (unchanged) return unchanged;
    }

    const body: Record<string, any> = {
      [amountField.InternalName]: roundedNew
    };
    if (auditField) {
      const note = reason?.trim() ? ` | Reason: ${reason.trim()}` : '';
      body[auditField.InternalName] = appendAuditEntry(targetRow.auditTrailJson, {
        actorName: user.displayName || 'Travel Desk',
        actorEmail: user.email || '',
        actorRole: user.role,
        action: 'Amount Correction',
        fromStatus: targetRow.claimStatus,
        toStatus: targetRow.claimStatus,
        comment: `Entry #${itemId} (${targetRow.expenseType}) amount updated from ${oldAmount.toFixed(2)} to ${roundedNew.toFixed(2)}${note}`
      });
    }

    const digest = await this.getRequestDigest();
    await this.mergeListItem(schema.listTitle, itemId, body, digest);

    const updated = await this.getClaimByNumber(user, claimNumber);
    if (!updated) throw new Error('Amount was saved, but claim could not be reloaded.');
    return updated;
  }

  /**
   * Downloads a file from SharePoint using the signed-in user's authenticated context.
   * Returns a Blob (and HTTP status errors mapped clearly for missing/denied files).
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
   * Searches employees using Keka primary / Microsoft Graph fallback via EmployeeDirectoryService.
   */
  public async searchEmployees(query: string): Promise<IOnBehalfEmployeeOption[]> {
    const dir = EmployeeDirectoryService.fromContext(this.context);
    const trimmed = (query || '').trim();
    const results: IOnBehalfEmployeeOption[] = [];

    try {
      if (trimmed.indexOf('@') !== -1) {
        const prof = await dir.getEmployeeProfile(trimmed);
        if (prof && prof.email) {
          results.push({
            displayName: prof.displayName || prof.email,
            email: prof.email,
            department: prof.department,
            businessUnit: prof.businessUnit,
            employeeId: prof.employeeId
          });
        }
      } else if (trimmed.length >= 2) {
        const matches = await dir.searchEmployees(trimmed);
        (matches || []).forEach((p: any) => {
          if (p?.email) {
            results.push({
              displayName: p.displayName || p.email,
              email: p.email,
              department: p.department,
              businessUnit: p.businessUnit,
              employeeId: p.employeeId
            });
          }
        });
      }
    } catch (err) {
      console.warn('[TravelDeskExpenseService] Employee lookup warning:', err);
    }

    return results;
  }

  /**
   * Loads Approved TravelRequest options for On-Behalf expense linking.
   */
  public async getApprovedTravelRequestsForEmployee(
    employeeEmail?: string
  ): Promise<IApprovedTravelOption[]> {
    const travelService = new TravelSPService(this.context);
    const allTrips = await travelService.getTravelRequests(undefined, true);
    const lowerEmail = (employeeEmail || '').trim().toLowerCase();

    return allTrips
      .filter(t => {
        const isApproved = String(t.status || '').trim().toLowerCase() === 'approved';
        if (!isApproved) return false;
        if (!lowerEmail) return true;
        const tripEmail = String(t.authorEmail || '').trim().toLowerCase();
        return tripEmail === lowerEmail;
      })
      .map(t => ({
        id: t.id,
        travelNumber: t.travelNumber,
        destination: t.destination,
        origin: t.origin,
        departureDate: t.departureDate,
        returnDate: t.returnDate,
        purpose: t.purpose,
        advanceAmount: Number(t.advanceAmount || 0),
        currency: t.forexExchange || t.currency || 'INR',
        employeeName: t.requestedBy || t.employeeName || '',
        employeeEmail: t.authorEmail || '',
        department: t.department
      }));
  }

  private async ensureUserId(email: string): Promise<number> {
    const resp = await this.context.spHttpClient.post(
      `${this.siteUrl}/_api/web/ensureUser`,
      SPHttpClient.configurations.v1,
      {
        body: JSON.stringify({ logonName: email }),
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        }
      }
    );
    if (!resp.ok) {
      const txt = await resp.text().catch(() => '');
      throw new Error(`Could not resolve SharePoint user for '${email}' (HTTP ${resp.status}): ${this.extractSPError(txt)}`);
    }
    const json = await resp.json();
    const id = json.Id || json.d?.Id;
    if (!id) throw new Error(`SharePoint ensureUser returned no Id for '${email}'.`);
    return Number(id);
  }

  private async generateNextClaimNumber(schema: IExpenseSchemaCache): Promise<string> {
    const escTitle = schema.listTitle.replace(/'/g, "''");
    const year = new Date().getFullYear();
    const items = await this.fetchAllPaged(
      `${this.siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=Id,Title&$orderby=Id desc&$top=500`
    );

    let maxSeq = 0;
    const regex = /^CLM-(\d{4})-(\d+)$/i;
    items.forEach(row => {
      const m = String(row.Title || '').trim().match(regex);
      if (m && parseInt(m[1], 10) === year) {
        const seq = parseInt(m[2], 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    });

    const next = maxSeq + 1;
    const padded = next < 10000 ? ('0000' + next).slice(-4) : String(next);
    return `CLM-${year}-${padded}`;
  }

  private async uploadSingleBill(
    docsSchema: IDocsSchemaCache,
    file: File,
    uniqueName: string,
    metadata: { travelNumber: string; claimNumber: string; requesterEmail: string; invoiceNumber?: string },
    digest: string
  ): Promise<string> {
    const buffer = await file.arrayBuffer();
    const folderRel = docsSchema.folderRelUrl.replace(/'/g, "''");
    const safeName = uniqueName.replace(/'/g, "''");

    const uploadUrl = `${this.siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folderRel}')/Files/add(url='${safeName}',overwrite=false)?$expand=ListItemAllFields`;
    const headers: Record<string, string> = {
      Accept: 'application/json;odata=nometadata',
      'Content-type': 'application/octet-stream'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const uploadResp = await this.context.spHttpClient.post(uploadUrl, SPHttpClient.configurations.v1, {
      body: buffer,
      headers
    });
    if (!uploadResp.ok) {
      const errText = await uploadResp.text().catch(() => '');
      throw new Error(`Upload failed for '${file.name}' (HTTP ${uploadResp.status}): ${this.extractSPError(errText)}`);
    }

    const uploadData = await uploadResp.json();
    const serverRelUrl = uploadData.ServerRelativeUrl || `${docsSchema.folderRelUrl}/${uniqueName}`;
    const docItemId = uploadData.ListItemAllFields?.Id || uploadData.ListItemAllFields?.ID;

    // Populate metadata tags on ExpenseDocs item
    const formValues: Array<{ FieldName: string; FieldValue: string }> = [];
    const travelField = this.findField(docsSchema.fields, ['TravelNumber', 'Travel_x0020_Number']);
    const claimField = this.findField(docsSchema.fields, ['ClaimReference', 'Claim_x0020_Reference']);
    const expIdField = this.findField(docsSchema.fields, ['ExpenseID', 'Expense_x0020_ID', 'ExpenseId']);
    const emailField = this.findField(docsSchema.fields, ['RequesterEmail', 'Requester_x0020_Email']);
    const invField = this.findField(docsSchema.fields, ['InvoiceNumber', 'Invoice_x0020_Number']);

    if (travelField && metadata.travelNumber) {
      formValues.push({ FieldName: travelField.InternalName, FieldValue: metadata.travelNumber });
    }
    if (claimField && metadata.claimNumber) {
      formValues.push({ FieldName: claimField.InternalName, FieldValue: metadata.claimNumber });
    }
    if (expIdField && metadata.claimNumber && expIdField.TypeAsString !== 'Lookup' && expIdField.TypeAsString !== 'Number') {
      formValues.push({ FieldName: expIdField.InternalName, FieldValue: metadata.claimNumber });
    }
    if (emailField && metadata.requesterEmail) {
      formValues.push({ FieldName: emailField.InternalName, FieldValue: metadata.requesterEmail });
    }
    if (invField && metadata.invoiceNumber) {
      formValues.push({ FieldName: invField.InternalName, FieldValue: metadata.invoiceNumber });
    }

    if (formValues.length > 0 && docItemId) {
      const valUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${docsSchema.listTitle.replace(/'/g, "''")}')/items(${docItemId})/validateUpdateListItem`;
      const valResp = await this.context.spHttpClient.post(valUrl, SPHttpClient.configurations.v1, {
        body: JSON.stringify({ formValues, bNewDocumentUpdate: true }),
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          ...(digest ? { 'X-RequestDigest': digest } : {})
        }
      });
      if (!valResp.ok) {
        console.warn(`[TravelDeskExpenseService] Metadata update warning for '${uniqueName}'`);
      }
    }

    return serverRelUrl;
  }

  private async deleteFileBestEffort(serverRelUrl: string, digest: string): Promise<void> {
    try {
      const headers: Record<string, string> = {
        Accept: 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      };
      if (digest) headers['X-RequestDigest'] = digest;
      await this.context.spHttpClient.post(
        `${this.siteUrl}/_api/web/GetFileByServerRelativeUrl('${serverRelUrl.replace(/'/g, "''")}')`,
        SPHttpClient.configurations.v1,
        { headers }
      );
    } catch {
      // ignore rollback cleanup failure
    }
  }

  private async deleteListItemBestEffort(listTitle: string, itemId: number, digest: string): Promise<void> {
    try {
      const headers: Record<string, string> = {
        Accept: 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      };
      if (digest) headers['X-RequestDigest'] = digest;
      await this.context.spHttpClient.post(
        `${this.siteUrl}/_api/web/lists/getByTitle('${listTitle.replace(/'/g, "''")}')/items(${itemId})`,
        SPHttpClient.configurations.v1,
        { headers }
      );
    } catch {
      // ignore rollback cleanup failure
    }
  }

  /**
   * Validates and creates an On-Behalf expense claim with one SharePoint row per entry,
   * unique bill filenames uploaded to ExpenseDocs, and full rollback on any failure.
   */
  public async createOnBehalfClaim(
    user: IUserInfo,
    params: {
      employee: IOnBehalfEmployeeOption;
      travelNumber: string;
      note: string;
      entries: IOnBehalfDraftEntry[];
    }
  ): Promise<IExpenseClaimGroup> {
    this.assertTravelDeskRole(user, 'raise On-Behalf expense claims');

    // Validate header inputs
    if (!params.employee || !params.employee.email) {
      throw new Error('Please select a valid employee for the On-Behalf claim.');
    }
    const cleanTravelNo = String(params.travelNumber || '').trim();
    if (!cleanTravelNo) {
      throw new Error('Please select an Approved Travel Request.');
    }
    if (!params.entries || params.entries.length === 0) {
      throw new Error('Please add at least one expense entry.');
    }

    // Re-verify the linked TravelRequest is Approved in SharePoint
    const approvedTrips = await this.getApprovedTravelRequestsForEmployee();
    const linkedTrip = approvedTrips.find(t => t.travelNumber === cleanTravelNo);
    if (!linkedTrip) {
      throw new Error(`Travel Request '${cleanTravelNo}' is not Approved or could not be found.`);
    }

    // Validate every draft entry before uploading or saving anything
    for (let i = 0; i < params.entries.length; i++) {
      const e = params.entries[i];
      const idxLabel = `Entry #${i + 1} (${e.expenseType})`;
      const amt = Number(e.amount);
      if (!e.amount || isNaN(amt) || amt <= 0) {
        throw new Error(`${idxLabel}: Amount must be greater than 0.`);
      }
      if (!e.merchant.trim()) {
        throw new Error(`${idxLabel}: Merchant / Vendor is required.`);
      }
      if (!e.files || e.files.length === 0) {
        throw new Error(`${idxLabel}: At least one bill file is required.`);
      }
      for (let f = 0; f < e.files.length; f++) {
        const fileErr = validateBillFile(e.files[f]);
        if (fileErr) throw new Error(`${idxLabel}: ${fileErr}`);
      }

      if (e.expenseType === 'Travelling Expenses' || e.expenseType === 'Local Conveyance') {
        if (!e.expenseDate) throw new Error(`${idxLabel}: Date is required.`);
        if (!e.fromLocation.trim() || !e.toLocation.trim()) {
          throw new Error(`${idxLabel}: From and To locations are required.`);
        }
        if (!e.modeOfTransport.trim()) throw new Error(`${idxLabel}: Mode of transport is required.`);
      } else if (e.expenseType === 'Accommodation') {
        if (!e.checkInDate || !e.checkOutDate) {
          throw new Error(`${idxLabel}: Check-in and Check-out dates are required.`);
        }
        if (e.checkOutDate < e.checkInDate) {
          throw new Error(`${idxLabel}: Check-out date cannot be before Check-in date.`);
        }
        if (!e.hotelName.trim()) throw new Error(`${idxLabel}: Hotel name is required.`);
      } else if (e.expenseType === 'Food / Per Diem') {
        if (!e.startDate || !e.endDate) {
          throw new Error(`${idxLabel}: Start date and End date are required.`);
        }
        if (e.endDate < e.startDate) {
          throw new Error(`${idxLabel}: End date cannot be before Start date.`);
        }
        if (!e.foodType.trim()) throw new Error(`${idxLabel}: Food / Per Diem type is required.`);
      } else {
        if (!e.expenseDate) throw new Error(`${idxLabel}: Date is required.`);
        if (!e.otherExpenseType.trim()) throw new Error(`${idxLabel}: Other expense type is required.`);
      }
    }

    const schema = await this.getExpenseSchema();
    const docsSchema = await this.getDocsSchema();
    const employeeUserId = await this.ensureUserId(params.employee.email);
    const claimNumber = await this.generateNextClaimNumber(schema);
    const digest = await this.getRequestDigest();

    const uploadedUrls: string[] = [];
    const createdItemIds: number[] = [];

    try {
      // 1. Upload all bills with unique filenames (overwrite=false)
      const entryUploadedNames: string[][] = [];
      for (let i = 0; i < params.entries.length; i++) {
        const entry = params.entries[i];
        const namesForEntry: string[] = [];
        for (let f = 0; f < entry.files.length; f++) {
          const uniqueName = buildUniqueBillFileName(entry.files[f].name, claimNumber, i, f);
          const serverRelUrl = await this.uploadSingleBill(
            docsSchema,
            entry.files[f],
            uniqueName,
            {
              travelNumber: cleanTravelNo,
              claimNumber,
              requesterEmail: params.employee.email,
              invoiceNumber: entry.invoiceNumber.trim()
            },
            digest
          );
          uploadedUrls.push(serverRelUrl);
          namesForEntry.push(uniqueName);
        }
        entryUploadedNames.push(namesForEntry);
      }

      // 2. Create one SharePoint item per expense entry
      const escList = schema.listTitle.replace(/'/g, "''");
      const postUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${escList}')/items`;
      const initialAudit = appendAuditEntry('', {
        actorName: user.displayName || 'Travel Desk',
        actorEmail: user.email || '',
        actorRole: user.role,
        action: 'On-Behalf Claim Submitted',
        toStatus: EXPENSE_STATUS.PENDING_TRAVEL_DESK,
        comment: `Raised on behalf of ${params.employee.displayName} (${params.employee.email})${params.note.trim() ? ` — ${params.note.trim()}` : ''}`
      });

      const assignIfExists = (body: Record<string, any>, names: string[], val: any): void => {
        if (val === undefined || val === null || val === '') return;
        const field = this.findField(schema.fields, names);
        if (!field) return;
        if (field.TypeAsString === 'DateTime') {
          const iso = this.toIsoDate(String(val));
          if (iso) body[field.InternalName] = iso;
        } else if (field.TypeAsString === 'Number' || field.TypeAsString === 'Currency') {
          body[field.InternalName] = Number(val);
        } else {
          body[field.InternalName] = String(val);
        }
      };

      const notifyField = this.findField(schema.fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
      if (!notifyField) {
        throw new Error(
          `The SharePoint '${schema.listTitle}' list is missing the required 'IsNotifyRow' (Yes/No) column. Cannot create claim safely without it.`
        );
      }

      const notifyCol = notifyField.InternalName;
      const notifyType = String(notifyField.TypeAsString || '').toLowerCase();
      const formatNotify = (flag: boolean): boolean | string => {
        if (notifyType === 'boolean') return flag;
        return flag ? 'Yes' : 'No';
      };

      for (let i = 0; i < params.entries.length; i++) {
        const entry = params.entries[i];
        const body: Record<string, any> = {
          Title: claimNumber,
          [notifyCol]: formatNotify(i === params.entries.length - 1)
        };

        assignIfExists(body, ['ExpenseType'], entry.expenseType);
        assignIfExists(body, ['Amount'], parseFloat(Number(entry.amount).toFixed(2)));
        assignIfExists(body, ['TravelNumber'], cleanTravelNo);
        assignIfExists(body, ['RequesterEmail'], params.employee.email);
        assignIfExists(body, ['ClaimStatus'], EXPENSE_STATUS.PENDING_TRAVEL_DESK);
        assignIfExists(body, ['Merchant'], entry.merchant.trim());
        assignIfExists(body, ['InvoiceNumber'], entry.invoiceNumber.trim());
        assignIfExists(body, ['ExpenseNotes'], entry.expenseNotes.trim());
        assignIfExists(body, ['MappedBillFileName'], serializeMappedBillFileNames(entryUploadedNames[i]));
        assignIfExists(body, ['AuditTrail'], initialAudit);

        const empField = this.findField(schema.fields, ['Employee']);
        if (empField && (empField.TypeAsString === 'User' || empField.TypeAsString === 'UserMulti')) {
          body[`${empField.InternalName}Id`] = empField.AllowMultipleValues
            ? { results: [employeeUserId] }
            : employeeUserId;
        }

        // Fill only matching category-specific columns
        if (entry.expenseType === 'Travelling Expenses' || entry.expenseType === 'Local Conveyance') {
          assignIfExists(body, ['ExpenseDate'], entry.expenseDate);
          assignIfExists(body, ['FromLocation'], entry.fromLocation.trim());
          assignIfExists(body, ['ToLocation'], entry.toLocation.trim());
          assignIfExists(body, ['ModeOfTransport'], entry.modeOfTransport);
        } else if (entry.expenseType === 'Accommodation') {
          assignIfExists(body, ['CheckInDate'], entry.checkInDate);
          assignIfExists(body, ['CheckOutDate'], entry.checkOutDate);
          assignIfExists(body, ['HotelName'], entry.hotelName.trim());
          assignIfExists(body, ['ExpenseDate'], entry.checkInDate);
        } else if (entry.expenseType === 'Food / Per Diem') {
          assignIfExists(body, ['StartDate'], entry.startDate);
          assignIfExists(body, ['EndDate'], entry.endDate);
          assignIfExists(body, ['FoodType'], entry.foodType);
          assignIfExists(body, ['ExpenseDate'], entry.startDate);
        } else {
          assignIfExists(body, ['ExpenseDate'], entry.expenseDate);
          assignIfExists(body, ['OtherExpenseType'], entry.otherExpenseType);
        }

        const headers: Record<string, string> = {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        };
        if (digest) headers['X-RequestDigest'] = digest;

        const resp = await this.context.spHttpClient.post(postUrl, SPHttpClient.configurations.v1, {
          headers,
          body: JSON.stringify(body)
        });
        if (!resp.ok) {
          const errText = await resp.text().catch(() => '');
          throw new Error(`Failed saving Entry #${i + 1} (HTTP ${resp.status}): ${this.extractSPError(errText)}`);
        }
        const created = await resp.json();
        const createdId = created.Id || created.ID;
        if (createdId) createdItemIds.push(Number(createdId));
      }
    } catch (err: any) {
      // Full rollback: delete created list items and uploaded files so no partial claim remains
      for (let i = createdItemIds.length - 1; i >= 0; i--) {
        await this.deleteListItemBestEffort(schema.listTitle, createdItemIds[i], digest);
      }
      for (let i = uploadedUrls.length - 1; i >= 0; i--) {
        await this.deleteFileBestEffort(uploadedUrls[i], digest);
      }
      throw new Error(`On-Behalf claim creation failed and was rolled back: ${err?.message || err}`);
    }

    const createdClaim = await this.getClaimByNumber(user, claimNumber);
    if (!createdClaim) {
      throw new Error(`Claim '${claimNumber}' was created but could not be reloaded.`);
    }
    return createdClaim;
  }
}
