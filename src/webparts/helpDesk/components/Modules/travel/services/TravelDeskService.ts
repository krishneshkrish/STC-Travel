/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import {
  TravelSPService,
  ITravelRequest,
  ITravelRequestInput,
  IProjectData
} from '../../../../services/TravelSPService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { ExpenseService, IExpensePayload } from '../../../../services/ExpenseService';
import { IUserInfo } from '../../../../services/AuthService';
import { appendAuditEntry } from '../../../../services/AuditTrailHelper';
import {
  TRAVEL_STATUS,
  getNextStatusAfterReportingManager
} from '../../../../constants/travelStatuses';
import {
  ITravelAttachment,
  ITravelConversationItem,
  ITravelTransactionItem,
  isRejectedOrCancelledStatus
} from '../types/travelTypes';

export interface IMissingSharePointColumn {
  name: string;
  type: string;
  details: string;
}

export interface ITravelSchemaCheckResult {
  isReady: boolean;
  missingColumns: IMissingSharePointColumn[];
  missingStatusChoices: string[];
  colMap: {
    typeOfTravelCol?: string;
    totalCostCol?: string;
    visibleInTravelDeskCol?: string;
    raisedModeCol?: string;
    onBehalfEmployeeCol?: string;
    auditTrailCol?: string;
    hrDocumentsCol?: string;
    originCol?: string;
    statusCol: string;
  };
  errorMessage: string | null;
}

export interface ITravelDeskDetailBundle {
  travel: ITravelRequest | null;
  attachments: ITravelAttachment[];
  transactions: ITravelTransactionItem[];
  conversations: ITravelConversationItem[];
}

export interface ITravelDeskCreateParams {
  mode: 'Self' | 'OnBehalf';
  input: ITravelRequestInput & {
    totalCost?: number;
    onBehalfEmployee?: string;
    onBehalfNote?: string;
  };
  actor: IUserInfo;
  files?: File[];
}

export interface IMDApprovalParams {
  travel: ITravelRequest;
  actor: IUserInfo;
}

export interface ICancelTravelDeskParams {
  travel: ITravelRequest;
  reason: string;
  actor: IUserInfo;
  isOwnEndUserCancel: boolean;
}

const REQUIRED_BRD_COLUMNS: Array<{
  key: 'typeOfTravelCol' | 'totalCostCol' | 'visibleInTravelDeskCol' | 'raisedModeCol' | 'onBehalfEmployeeCol' | 'auditTrailCol';
  name: string;
  type: string;
  details: string;
  aliases: string[];
}> = [
  {
    key: 'typeOfTravelCol',
    name: 'TypeOfTravel',
    type: 'Choice',
    details: 'Choices: Business, Deputation',
    aliases: ['typeoftravel', 'type_x0020_of_x0020_travel']
  },
  {
    key: 'totalCostCol',
    name: 'TotalCost',
    type: 'Number',
    details: 'Number (International trips)',
    aliases: ['totalcost', 'total_x0020_cost']
  },
  {
    key: 'visibleInTravelDeskCol',
    name: 'VisibleInTravelDesk',
    type: 'Yes/No (Boolean)',
    details: 'Default: No',
    aliases: ['visibleintraveldesk']
  },
  {
    key: 'raisedModeCol',
    name: 'RaisedMode',
    type: 'Choice',
    details: 'Choices: Self, OnBehalf, Group (Default: Self)',
    aliases: ['raisedmode']
  },
  {
    key: 'onBehalfEmployeeCol',
    name: 'OnBehalfEmployee',
    type: 'Single line of text',
    details: 'Employee name/email for On-Behalf requests',
    aliases: ['onbehalfemployee']
  },
  {
    key: 'auditTrailCol',
    name: 'AuditTrail',
    type: 'Multiple lines of text',
    details: 'Plain text JSON array',
    aliases: ['audittrail']
  }
];

const REQUIRED_STATUS_CHOICES: string[] = [
  TRAVEL_STATUS.PendingReportingManager,
  TRAVEL_STATUS.PendingHRReview,
  TRAVEL_STATUS.PendingFinanceReview,
  TRAVEL_STATUS.PendingPurchaseAdmin,
  TRAVEL_STATUS.AdminApproved,
  TRAVEL_STATUS.PendingMDApproval,
  TRAVEL_STATUS.Approved,
  TRAVEL_STATUS.Rejected,
  TRAVEL_STATUS.Cancelled
];

export const isOwnTravelRequest = (req: ITravelRequest, user: IUserInfo): boolean => {
  if (!req || !user) return false;
  // On-Behalf requests created by Travel Desk for someone else are tracked under On-Behalf, not Self
  if ((req.raisedMode || '').trim().toLowerCase() === 'onbehalf') {
    const onBehalf = (req.onBehalfEmployee || '').toLowerCase();
    const userEmail = (user.email || '').toLowerCase().trim();
    if (!userEmail || onBehalf.indexOf(userEmail) === -1) {
      return false;
    }
  }
  const userEmail = (user.email || '').toLowerCase().trim();
  const userName = (user.displayName || '').toLowerCase().trim();
  if (!userEmail && !userName) return false;

  const authorEmail = (req.authorEmail || '').toLowerCase().trim();
  const reqBy = (req.requestedBy || req.employeeName || '').toLowerCase().trim();
  const prefix = userEmail ? userEmail.split('@')[0].replace(/[._-]/g, ' ') : '';

  if (userEmail && authorEmail && (authorEmail === userEmail || authorEmail.indexOf(userEmail) !== -1)) {
    return true;
  }
  if (userEmail && reqBy && (reqBy === userEmail || reqBy.indexOf(userEmail) !== -1)) {
    return true;
  }
  if (prefix && reqBy && reqBy.indexOf(prefix) !== -1) {
    return true;
  }
  if (userName && reqBy && reqBy === userName) {
    return true;
  }
  return false;
};

export const isTravelApprovedForExpense = (status?: string): boolean => {
  const s = (status || '').toLowerCase().trim();
  return (
    s === 'approved' ||
    s === 'md approved' ||
    s === 'md_approved' ||
    s === 'booked' ||
    s === 'tickets booked' ||
    s === 'completed' ||
    s === 'travel completed'
  );
};

export const isPastReportingManagerStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  if (!s || s === 'request submitted' || s === 'pending reporting manager') {
    return false;
  }
  return true;
};

export const doesExpenseClaimMatchTravel = (claim: IExpensePayload, travel: ITravelRequest): boolean => {
  if (!claim || !travel) return false;
  const tId = String(travel.id || '').trim().toLowerCase();
  const tNum = String(travel.travelNumber || '').trim().toLowerCase();

  const cTravelId = String(claim.linkedTravel?.travelId || '').trim().toLowerCase();
  const cTravelRef = String(claim.linkedTravel?.travelReference || '').trim().toLowerCase();
  const cTravelNum = String(claim.travelNumber || '').trim().toLowerCase();

  if (tId && cTravelId && cTravelId === tId) return true;
  if (tNum && cTravelRef && cTravelRef !== 'tr-linked' && cTravelRef !== 'n/a' && cTravelRef === tNum) return true;
  if (tNum && cTravelNum && cTravelNum === tNum) return true;
  return false;
};

export class TravelDeskService {
  private context: WebPartContext;
  private spService: TravelSPService;
  private expenseSPService: ExpenseSPService;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
    this.expenseSPService = new ExpenseSPService(context);
  }

  public async getProjectDataList(): Promise<IProjectData[]> {
    return this.spService.getProjectDataList();
  }

  /**
   * Checks the live TravelRequest SharePoint list schema for all required BRD columns and Status choices.
   * Never silently falls back to localStorage when columns or choices are missing.
   */
  public async inspectTravelRequestSchema(): Promise<ITravelSchemaCheckResult> {
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const fieldMap = await this.spService.getTravelRequestFieldMap();
    const statusCol = fieldMap.status || 'field_23';

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden,Choices`;
    const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) {
      const errText = await res.text();
      throw new Error(`Unable to inspect SharePoint '${listTitle}' schema (${res.status}): ${errText || res.statusText}`);
    }

    const data = await res.json();
    const fields: any[] = data.value || (data.d && data.d.results) || [];

    const colMap: ITravelSchemaCheckResult['colMap'] = { statusCol };
    let spStatusChoices: string[] = [];

    for (let i = 0; i < fields.length; i++) {
      const f = fields[i];
      if (!f || f.Hidden) continue;
      const intName = String(f.InternalName || '');
      const title = String(f.Title || '');
      const intNorm = intName.toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');
      const titleNorm = title.toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');

      if (
        intName === statusCol ||
        intNorm === statusCol.toLowerCase() ||
        intNorm === 'status' ||
        titleNorm === 'status'
      ) {
        const rawChoices = f.Choices?.results || f.Choices || [];
        if (Array.isArray(rawChoices) && rawChoices.length > 0) {
          spStatusChoices = rawChoices.map((c: any) => String(c || '').trim()).filter(Boolean);
        }
      }

      if (f.ReadOnlyField) continue;

      if (intNorm === 'hrdocuments' || titleNorm === 'hrdocuments') {
        colMap.hrDocumentsCol = intName;
      }
      if (intNorm === 'origin' || titleNorm === 'origin') {
        colMap.originCol = intName;
      }

      for (let r = 0; r < REQUIRED_BRD_COLUMNS.length; r++) {
        const reqCol = REQUIRED_BRD_COLUMNS[r];
        if (reqCol.aliases.indexOf(intNorm) !== -1 || reqCol.aliases.indexOf(titleNorm) !== -1) {
          colMap[reqCol.key] = intName;
        }
      }
    }

    const missingColumns: IMissingSharePointColumn[] = [];
    for (let r = 0; r < REQUIRED_BRD_COLUMNS.length; r++) {
      const reqCol = REQUIRED_BRD_COLUMNS[r];
      if (!colMap[reqCol.key]) {
        missingColumns.push({
          name: reqCol.name,
          type: reqCol.type,
          details: reqCol.details
        });
      }
    }

    const missingStatusChoices: string[] = [];
    if (spStatusChoices.length > 0) {
      const lowerChoices = spStatusChoices.map(c => c.toLowerCase());
      for (let c = 0; c < REQUIRED_STATUS_CHOICES.length; c++) {
        if (lowerChoices.indexOf(REQUIRED_STATUS_CHOICES[c].toLowerCase()) === -1) {
          missingStatusChoices.push(REQUIRED_STATUS_CHOICES[c]);
        }
      }
    }

    const parts: string[] = [];
    if (missingColumns.length > 0) {
      parts.push(
        `Missing SharePoint columns on '${listTitle}': ${missingColumns
          .map(m => `${m.name} (${m.type})`)
          .join(', ')}.`
      );
    }
    if (missingStatusChoices.length > 0) {
      parts.push(
        `Missing Status Choice values on '${listTitle}': ${missingStatusChoices.join(', ')}.`
      );
    }

    return {
      isReady: missingColumns.length === 0 && missingStatusChoices.length === 0,
      missingColumns,
      missingStatusChoices,
      colMap,
      errorMessage: parts.length > 0 ? parts.join(' ') : null
    };
  }

  private mergeExtendedRawFields(base: ITravelRequest, raw: any, colMap?: ITravelSchemaCheckResult['colMap']): ITravelRequest {
    if (!raw) return base;

    const extractText = (v: any): string => {
      if (v === undefined || v === null) return '';
      if (typeof v === 'object') return String(v.Value || v.Title || v.ValueText || '').trim();
      return String(v).trim();
    };

    const visRaw =
      (colMap?.visibleInTravelDeskCol ? raw[colMap.visibleInTravelDeskCol] : undefined) !== undefined
        ? raw[colMap!.visibleInTravelDeskCol!]
        : raw.VisibleInTravelDesk;

    let visibleInTravelDesk: boolean | undefined = base.visibleInTravelDesk;
    if (typeof visRaw === 'boolean') {
      visibleInTravelDesk = visRaw;
    } else if (typeof visRaw === 'string') {
      const lv = visRaw.trim().toLowerCase();
      if (lv === 'yes' || lv === 'true' || lv === '1') visibleInTravelDesk = true;
      if (lv === 'no' || lv === 'false' || lv === '0') visibleInTravelDesk = false;
    } else if (visRaw === null || visRaw === undefined) {
      visibleInTravelDesk = undefined;
    }

    const raisedModeRaw = extractText(
      (colMap?.raisedModeCol && raw[colMap.raisedModeCol]) || raw.RaisedMode || base.raisedMode
    );
    const onBehalfRaw = extractText(
      (colMap?.onBehalfEmployeeCol && raw[colMap.onBehalfEmployeeCol]) || raw.OnBehalfEmployee || base.onBehalfEmployee
    );
    const groupEmployeesRaw = extractText(
      raw.GroupEmployees || raw.Group_x0020_Employees || raw.groupEmployees || base.groupEmployees
    );
    const auditTrailRaw = extractText(
      (colMap?.auditTrailCol && raw[colMap.auditTrailCol]) || raw.AuditTrail || base.auditTrail
    );
    const hrDocsRaw = extractText(
      (colMap?.hrDocumentsCol && raw[colMap.hrDocumentsCol]) || raw.HRDocuments || base.hrDocuments
    );
    const typeOfTravelRaw = extractText(
      (colMap?.typeOfTravelCol && raw[colMap.typeOfTravelCol]) ||
        raw.TypeOfTravel ||
        base.typeOfTravel ||
        base.travelType
    );
    const totalCostRaw =
      (colMap?.totalCostCol ? raw[colMap.totalCostCol] : undefined) ?? raw.TotalCost ?? base.totalCost;
    const totalCost =
      totalCostRaw !== undefined && totalCostRaw !== null && totalCostRaw !== '' && !isNaN(Number(totalCostRaw))
        ? Number(totalCostRaw)
        : undefined;

    return {
      ...base,
      visibleInTravelDesk,
      raisedMode: raisedModeRaw || undefined,
      onBehalfEmployee: onBehalfRaw || undefined,
      groupEmployees: groupEmployeesRaw || undefined,
      auditTrail: auditTrailRaw || undefined,
      hrDocuments: hrDocsRaw || undefined,
      typeOfTravel: typeOfTravelRaw || base.typeOfTravel,
      travelType: typeOfTravelRaw || base.travelType,
      totalCost,
      authorEmail: base.authorEmail || (raw.Author && raw.Author.EMail) || ''
    };
  }

  private async fetchRawItemsById(siteUrl: string, listTitle: string): Promise<Record<string, any>> {
    const byId: Record<string, any> = {};
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$top=500&$expand=Author&$select=*,Author/Title,Author/EMail&$orderby=Created desc`;
    const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (res.ok) {
      const data = await res.json();
      const rows: any[] = data.value || (data.d && data.d.results) || [];
      for (let i = 0; i < rows.length; i++) {
        if (rows[i] && rows[i].Id !== undefined) {
          byId[String(rows[i].Id)] = rows[i];
        }
      }
    }
    return byId;
  }

  public isVisibleToTravelDesk(req: ITravelRequest, user: IUserInfo): boolean {
    if (!req) return false;

    // 1. Travel Desk user's own requests: always visible at any status
    if (isOwnTravelRequest(req, user)) {
      return true;
    }

    // 2. Exception: On-Behalf requests raised by Travel Desk are visible at any status
    if ((req.raisedMode || '').trim().toLowerCase() === 'onbehalf') {
      return true;
    }

    // 3. Explicit VisibleInTravelDesk flag OR already past Reporting Manager approval
    if (req.visibleInTravelDesk === true || isPastReportingManagerStatus(req.status)) {
      return true;
    }

    return false;
  }

  public async loadTravelDeskRequests(
    user: IUserInfo,
    schema?: ITravelSchemaCheckResult
  ): Promise<ITravelRequest[]> {
    const all = await this.spService.getTravelRequests(user.email, true);
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const rawById = await this.fetchRawItemsById(siteUrl, listTitle).catch(() => ({} as Record<string, any>));

    const enriched = all.map(item => this.mergeExtendedRawFields(item, rawById[String(item.id)], schema?.colMap));
    return enriched.filter(r => this.isVisibleToTravelDesk(r, user));
  }

  public async loadTravelDetail(
    travelId: string,
    travelNumber?: string,
    schema?: ITravelSchemaCheckResult
  ): Promise<ITravelDeskDetailBundle> {
    const numId = Number(travelId) || 0;
    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();

    const [travel, attachments, transactions, conversations, rawRes] = await Promise.all([
      this.spService.getTravelRequestById(travelId, travelNumber),
      numId > 0 ? this.spService.getTravelRequestAttachments(numId) : Promise.resolve([]),
      this.spService.getTravelTransactions(travelId, travelNumber),
      numId > 0 ? this.spService.getTravelConversations(numId) : Promise.resolve([]),
      numId > 0
        ? this.context.spHttpClient
            .get(
              `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${numId})?$expand=Author&$select=*,Author/Title,Author/EMail`,
              SPHttpClient.configurations.v1
            )
            .then(r => (r.ok ? r.json() : null))
            .catch(() => null)
        : Promise.resolve(null)
    ]);

    return {
      travel: travel ? this.mergeExtendedRawFields(travel, rawRes, schema?.colMap) : null,
      attachments: attachments || [],
      transactions: (transactions || []) as ITravelTransactionItem[],
      conversations: (conversations || []) as ITravelConversationItem[]
    };
  }

  public async loadExpenseClaimsStrict(): Promise<IExpensePayload[]> {
    const localClaims = ExpenseService.getAllExpenseClaims();
    const [spClaims] = await Promise.all([
      this.expenseSPService.getExpenseClaims(),
      this.spService.verifySharePointExpenseList()
    ]);

    const merged = [...localClaims];
    spClaims.forEach((sc: IExpensePayload) => {
      const exists = merged.some(
        lc =>
          (sc.claimReference && lc.claimReference === sc.claimReference) ||
          (sc.id && lc.id && String(lc.id) === String(sc.id))
      );
      if (!exists) merged.push(sc);
    });
    return merged;
  }

  private async mergeSharePointItemStrict(itemId: number, payload: { [key: string]: any }): Promise<void> {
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
    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, opts);
    if (!res.ok) {
      const errText = await res.text();
      throw new Error(
        `SharePoint update failed on '${listTitle}' (${res.status}): ${errText || res.statusText}`
      );
    }
  }

  private assertSchemaForWrite(
    schema: ITravelSchemaCheckResult,
    requiredKeys: Array<'typeOfTravelCol' | 'totalCostCol' | 'visibleInTravelDeskCol' | 'raisedModeCol' | 'onBehalfEmployeeCol' | 'auditTrailCol'>,
    requiredStatuses: string[]
  ): void {
    const missingCols = schema.missingColumns.filter(c =>
      requiredKeys.some(k => {
        const meta = REQUIRED_BRD_COLUMNS.find(r => r.key === k);
        return meta && meta.name === c.name;
      })
    );
    const missingChoices = schema.missingStatusChoices.filter(
      ch => requiredStatuses.indexOf(ch) !== -1
    );

    const msgs: string[] = [];
    if (missingCols.length > 0) {
      msgs.push(
        `Missing required SharePoint column(s): ${missingCols
          .map(c => `${c.name} [${c.type}: ${c.details}]`)
          .join('; ')}.`
      );
    }
    if (missingChoices.length > 0) {
      msgs.push(`Missing Status Choice value(s): ${missingChoices.join(', ')}.`);
    }
    if (msgs.length > 0) {
      throw new Error(msgs.join(' '));
    }
  }

  /**
   * Creates a Self or On-Behalf Travel Request starting at Pending Reporting Manager.
   * Does not call any Power Automate flow.
   */
  public async createTravelRequestAsTravelDesk(params: ITravelDeskCreateParams): Promise<ITravelRequest> {
    const { mode, input, actor, files } = params;
    const isInternational = (input.tripType || '').trim().toLowerCase() === 'international';
    const schema = await this.inspectTravelRequestSchema();

    const requiredKeys: Array<
      'typeOfTravelCol' | 'totalCostCol' | 'visibleInTravelDeskCol' | 'raisedModeCol' | 'onBehalfEmployeeCol' | 'auditTrailCol'
    > = ['typeOfTravelCol', 'visibleInTravelDeskCol', 'raisedModeCol', 'auditTrailCol'];
    if (mode === 'OnBehalf') {
      requiredKeys.push('onBehalfEmployeeCol');
    }
    if (isInternational) {
      requiredKeys.push('totalCostCol');
    }

    const effectiveTypeOfTravel = input.typeOfTravel || input.travelType || 'Business';
    const initialStatus =
      mode === 'OnBehalf'
        ? getNextStatusAfterReportingManager(input.tripType, effectiveTypeOfTravel)
        : TRAVEL_STATUS.PendingReportingManager;
    const isVisibleImmediately = mode === 'OnBehalf';

    this.assertSchemaForWrite(schema, requiredKeys, [initialStatus]);

    const actorName = actor.displayName || actor.email || 'Travel Desk';
    const targetEmployee = (input.onBehalfEmployee || input.requestedBy || '').trim();
    const noteText = (input.onBehalfNote || '').trim();

    const actionText =
      mode === 'OnBehalf'
        ? `Reporting Manager step skipped: Travel Desk (${actorName}) raised On-Behalf Travel Request for ${targetEmployee}${
            noteText ? ` | Note: ${noteText}` : ''
          }`
        : `Travel Desk (${actorName}) created Self Travel Request (${input.tripType || 'Domestic'} | ${effectiveTypeOfTravel})`;

    const auditTrailJson = appendAuditEntry(null, {
      actorName,
      actorEmail: actor.email || '',
      actorRole: actor.role || 'Travel Person',
      action: actionText,
      toStatus: initialStatus,
      comment: noteText || undefined
    });

    const createdRaw = await this.spService.createTravelRequest(
      {
        ...input,
        status: initialStatus,
        authorEmail: actor.email,
        authorName: actorName
      },
      files
    );

    const newId = Number(createdRaw && (createdRaw.Id || createdRaw.ID));
    if (!newId || isNaN(newId)) {
      throw new Error('SharePoint created the Travel Request item but did not return a valid ID.');
    }

    const extendedBody: { [key: string]: any } = {
      [schema.colMap.visibleInTravelDeskCol!]: isVisibleImmediately,
      [schema.colMap.raisedModeCol!]: mode,
      [schema.colMap.auditTrailCol!]: auditTrailJson,
      [schema.colMap.typeOfTravelCol!]: effectiveTypeOfTravel
    };

    if (mode === 'OnBehalf' && schema.colMap.onBehalfEmployeeCol) {
      extendedBody[schema.colMap.onBehalfEmployeeCol] = targetEmployee;
    }
    if (isInternational && schema.colMap.totalCostCol && input.totalCost !== undefined) {
      extendedBody[schema.colMap.totalCostCol] = Number(input.totalCost);
    }

    await this.mergeSharePointItemStrict(newId, extendedBody);
    await this.spService.addTravelTransaction(
      newId,
      initialStatus,
      actionText,
      actorName
    );

    const fetched = await this.spService.getTravelRequestById(newId, createdRaw.Title);
    return {
      ...(fetched || {
        id: String(newId),
        travelNumber: createdRaw.Title || `TR-${newId}`,
        title: createdRaw.Title || `TR-${newId}`,
        requestedBy: input.requestedBy,
        tripType: input.tripType,
        modeOfTransport: input.modeOfTransport,
        destination: input.destination,
        departureDate: input.departureDate,
        returnDate: input.returnDate,
        purpose: input.purpose,
        department: input.department,
        travelAdvanceRequired: Boolean(input.travelAdvanceRequired),
        travelArrangedByCompany: Boolean(input.travelArrangedByCompany),
        accommodationArrangedByCompany: Boolean(input.accommodationArrangedByCompany),
        anticipatedCost: input.anticipatedCost,
        estimatedCost: input.anticipatedCost,
        forexExchange: input.forexExchange,
        currency: input.forexExchange,
        status: initialStatus,
        created: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
      }),
      typeOfTravel: input.typeOfTravel || input.travelType,
      totalCost: isInternational ? input.totalCost : undefined,
      visibleInTravelDesk: isVisibleImmediately,
      raisedMode: mode,
      onBehalfEmployee: mode === 'OnBehalf' ? targetEmployee : undefined,
      auditTrail: auditTrailJson
    };
  }

  /**
   * "Set status to MD Approval": permitted only when status is 'Pending MD Approval'.
   * Sets SharePoint Status to 'Approved' and writes AuditTrail + transaction.
   * Does not call any Power Automate flow.
   */
  public async setStatusToMdApproval(params: IMDApprovalParams): Promise<ITravelRequest> {
    const { travel, actor } = params;
    const itemId = Number(travel.id);
    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID for MD Approval.');
    }

    if ((travel.status || '').trim().toLowerCase() !== TRAVEL_STATUS.PendingMDApproval.toLowerCase()) {
      throw new Error(
        `Cannot set MD Approval when status is '${travel.status}'. Status must be '${TRAVEL_STATUS.PendingMDApproval}'.`
      );
    }

    const schema = await this.inspectTravelRequestSchema();
    this.assertSchemaForWrite(schema, ['auditTrailCol'], [TRAVEL_STATUS.Approved]);

    const actorName = actor.displayName || actor.email || 'Travel Desk';
    const actionText = `Travel Desk (${actorName}) set status to MD Approval (Final Status: ${TRAVEL_STATUS.Approved})`;
    const updatedAuditJson = appendAuditEntry(travel.auditTrail, {
      actorName,
      actorEmail: actor.email || '',
      actorRole: actor.role || 'Travel Person',
      action: actionText,
      fromStatus: travel.status,
      toStatus: TRAVEL_STATUS.Approved
    });

    await this.mergeSharePointItemStrict(itemId, {
      [schema.colMap.statusCol]: TRAVEL_STATUS.Approved,
      [schema.colMap.auditTrailCol!]: updatedAuditJson
    });

    await this.spService.addTravelTransaction(
      itemId,
      TRAVEL_STATUS.Approved,
      actionText,
      actorName
    );

    return {
      ...travel,
      status: TRAVEL_STATUS.Approved,
      auditTrail: updatedAuditJson,
      updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
    };
  }

  /**
   * Cancels a travel request as Travel Desk (when Approved) or as End User (own request).
   * Always verifies against SharePoint Expense list before cancelling. Does not call any flow.
   */
  public async cancelTravelRequest(params: ICancelTravelDeskParams): Promise<ITravelRequest> {
    const { travel, reason, actor, isOwnEndUserCancel } = params;
    const itemId = Number(travel.id);
    if (!itemId || isNaN(itemId)) {
      throw new Error('Invalid Travel Request ID for cancellation.');
    }

    if (isRejectedOrCancelledStatus(travel.status)) {
      throw new Error(`Travel request ${travel.travelNumber} is already '${travel.status}'.`);
    }

    if (!isOwnEndUserCancel && !isTravelApprovedForExpense(travel.status)) {
      throw new Error(
        `Travel Desk can cancel only after MD Approval ('${TRAVEL_STATUS.Approved}'). Current status is '${travel.status}'.`
      );
    }

    const cleanReason = (reason || '').trim();
    if (!cleanReason) {
      throw new Error('Please enter a cancellation reason.');
    }

    // Strict read-only check against SharePoint Expense list
    const claims = await this.loadExpenseClaimsStrict();
    const linked = claims.find(c => doesExpenseClaimMatchTravel(c, travel));
    if (linked) {
      throw new Error(
        `Cannot cancel ${travel.travelNumber}: Expense claim ${linked.claimReference || ''} already exists.`
      );
    }

    const schema = await this.inspectTravelRequestSchema();
    this.assertSchemaForWrite(schema, ['auditTrailCol'], [TRAVEL_STATUS.Cancelled]);

    const actorName = actor.displayName || actor.email || 'Travel Desk';
    const roleLabel = isOwnEndUserCancel ? 'End User' : 'Travel Desk';
    const actionText = `${roleLabel} (${actorName}) cancelled travel request. Reason: ${cleanReason}`;

    const updatedAuditJson = appendAuditEntry(travel.auditTrail, {
      actorName,
      actorEmail: actor.email || '',
      actorRole: isOwnEndUserCancel ? 'End User' : actor.role || 'Travel Person',
      action: actionText,
      fromStatus: travel.status,
      toStatus: TRAVEL_STATUS.Cancelled,
      comment: cleanReason
    });

    await this.mergeSharePointItemStrict(itemId, {
      [schema.colMap.statusCol]: TRAVEL_STATUS.Cancelled,
      [schema.colMap.auditTrailCol!]: updatedAuditJson
    });

    await this.spService.addTravelTransaction(
      itemId,
      TRAVEL_STATUS.Cancelled,
      actionText,
      actorName
    );

    return {
      ...travel,
      status: TRAVEL_STATUS.Cancelled,
      auditTrail: updatedAuditJson,
      updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
    };
  }

  public async addComment(
    travelId: string,
    comment: string,
    authorName: string
  ): Promise<ITravelConversationItem[]> {
    const numId = Number(travelId) || 0;
    await this.spService.addTravelConversationComment(numId, comment, authorName);
    const updated = await this.spService.getTravelConversations(numId);
    return (updated || []) as ITravelConversationItem[];
  }
}
