/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable require-atomic-updates */
/* eslint-disable max-lines */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { Endpoints } from '../constants/endpoints';
import { TravelSPService } from './TravelSPService';

export class ExpenseSPService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  public async getRequestDigest(siteUrl: string): Promise<string> {
    try {
      const digestUrl = `${siteUrl}/_api/contextinfo`;
      const res = await this.context.spHttpClient.post(digestUrl, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        }
      });
      if (res.ok) {
        const data = await res.json();
        return data.FormDigestValue || (data.d && data.d.GetContextWebInformation && data.d.GetContextWebInformation.FormDigestValue) || '';
      }
    } catch (e) {
      console.warn(`[SPService] Failed to get request digest for ${siteUrl}:`, e);
    }
    return '';
  }

  private async mergeItem(url: string, body: any, customHeaders?: { [key: string]: string }): Promise<void> {
    const cleanBody: any = { ...body };
    if (cleanBody.__metadata) {
      delete cleanBody.__metadata;
    }
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE',
      ...(customHeaders || {})
    };
    if (!headers['X-RequestDigest']) {
      const apiIdx = url.indexOf('/_api/');
      if (apiIdx !== -1) {
        const targetSite = url.substring(0, apiIdx);
        const digest = await this.getRequestDigest(targetSite);
        if (digest) {
          headers['X-RequestDigest'] = digest;
        }
      }
    }
    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(cleanBody),
      headers: headers
    };
    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!res.ok) {
      const err = await res.text();
      console.error(`Error in mergeItem to ${url}:`, err);
      throw new Error(`SharePoint Error (${res.status}): ${err}`);
    }
  }

  public async ensureUser(email: string): Promise<number> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/ensureUser`;
    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify({ logonName: email }),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      }
    };
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) {
      throw new Error(`Failed to ensure user for ${email}: ${response.statusText}`);
    }
    const data = await response.json();
    return data.Id;
  }

  /**
   * Retrieves expense line items from the SharePoint 'Expense' list by claimReference.
   */
  public async getExpenseItemsByClaimReference(claimReference: string): Promise<any[]> {
    if (!claimReference) return [];
    try {
      const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
      const schema = await this.getExpenseListSchema();
      const listTitle = schema.listTitle;
      const escTitle = listTitle.replace(/'/g, "''");
      const cleanRef = claimReference.trim();
      const escRef = cleanRef.replace(/'/g, "''");

      const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$filter=Title eq '${escRef}' or ClaimReference eq '${escRef}'&$top=100`;
      const resp = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!resp.ok) return [];
      const data = await resp.json();
      const items = data.value || (data.d && data.d.results) || [];
      return items.map((item: any) => ({
        category: item.ExpenseType || item.Expense_x0020_Type || item.Category || '',
        date: item.ExpenseDate || item.Expense_x0020_Date || (item.Created ? new Date(item.Created).toISOString().split('T')[0] : ''),
        amount: Number(item.Amount !== undefined ? item.Amount : (item.Cost || item.TotalAmount || item.TotalClaimAmount || 0)),
        from: item.FromLocation || item.From || '',
        to: item.ToLocation || item.To || '',
        mode: item.ModeOfTransport || item.ModeOfTransp || '',
        hotel: item.Hotel || item.Property || '',
        invoice: item.Invoice || item.InvoiceNumber || '',
        checkIn: item.StartDate || item.CheckInDate || item.CheckIn || '',
        checkOut: item.EndDate || item.CheckOutDate || item.CheckOut || '',
        startDate: item.StartDate || item.CheckInDate || '',
        endDate: item.EndDate || item.CheckOutDate || '',
        foodType: item.FoodType || item.PerDiemType || '',
        otherType: item.OtherExpenseType || item.OtherType || '',
        notes: item.ExpenseNotes || item.Details || item.Description || item.Remarks || ''
      }));
    } catch {
      return [];
    }
  }

  /**
   * Triggers the Power Automate ExpenseClaim Flow via HTTP POST.
   * Required payload shape: { travelNumber, claimReference, requestedBy, requesterEmail, totalAmount, expenses }
   */
  public async triggerExpenseClaimFlow(payload: {
    travelNumber: string;
    claimReference: string;
    requestedBy: string;
    requesterEmail: string;
    totalAmount: number;
    expenses?: any[];
  }): Promise<{ success: boolean; message?: string }> {
    const flowUrl = (Endpoints as any).Flows?.ExpenseClaim;
    if (!flowUrl || typeof flowUrl !== 'string' || !flowUrl.trim()) {
      return {
        success: false,
        message: 'Power Automate ExpenseClaim flow URL is not configured in Endpoints.'
      };
    }

    let rawExpenses = Array.isArray(payload.expenses) && payload.expenses.length > 0 ? payload.expenses : [];
    if (rawExpenses.length === 0 && payload.claimReference) {
      rawExpenses = await this.getExpenseItemsByClaimReference(payload.claimReference);
    }

    const sanitizedExpenses = rawExpenses.map((item: any) => {
      const meta = item?.meta || {};
      return {
        category: String(item?.category || meta.category || ''),
        date: String(item?.date || meta.travelDate || meta.localDate || meta.date || meta.checkIn || meta.startDate || ''),
        amount: typeof item?.amount === 'number' ? item.amount : (Number(item?.amount !== undefined ? item.amount : meta.amount) || 0),
        from: String(item?.from || meta.origin || meta.from || ''),
        to: String(item?.to || meta.destination || meta.to || ''),
        mode: String(item?.mode || meta.mode || ''),
        hotel: String(item?.hotel || meta.hotel || ''),
        invoice: String(item?.invoice || meta.invoice || ''),
        checkIn: String(item?.checkIn || meta.checkIn || ''),
        checkOut: String(item?.checkOut || meta.checkOut || ''),
        startDate: String(item?.startDate || meta.startDate || ''),
        endDate: String(item?.endDate || meta.endDate || ''),
        foodType: String(item?.foodType || (item?.categoryKey === 'perdiem' ? (meta.type || 'Food') : '') || ''),
        otherType: String(item?.otherType || (item?.categoryKey === 'other' ? (meta.type || '') : '') || ''),
        notes: String(item?.notes || item?.details || meta.description || '')
      };
    });

    const body = {
      travelNumber: String(payload.travelNumber || ''),
      claimReference: String(payload.claimReference || ''),
      requestedBy: String(payload.requestedBy || ''),
      requesterEmail: String(payload.requesterEmail || ''),
      totalAmount: typeof payload.totalAmount === 'number' ? payload.totalAmount : (Number(payload.totalAmount) || 0),
      expenses: sanitizedExpenses
    };

    try {
      const response = await fetch(flowUrl.trim(), {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(body)
      });

      if (response.status === 200 || response.status === 202) {
        return {
          success: true,
          message: 'ExpenseClaim workflow triggered successfully.'
        };
      }

      return {
        success: false,
        message: 'Claim settled in SharePoint, but the flow did not start.'
      };
    } catch {
      return {
        success: false,
        message: 'Claim settled in SharePoint, but the flow did not start.'
      };
    }
  }

  /**
   * Triggers the Power Automate Finance Approval Flow for Expense Claims via HTTP POST.
   */
  public async triggerFinanceExpenseApprovalFlow(payload: {
    id: number;
    claimReference: string;
    travelNumber: string;
    requestedBy: string;
    requesterEmail: string;
    totalAmount: number;
    approvedBy: string;
    approvedAt: string;
  }): Promise<{ success: boolean; message?: string }> {
    const flowUrl = (Endpoints as any).Flows?.FinanceExpenseApproval;

    if (!flowUrl || typeof flowUrl !== 'string' || !flowUrl.trim()) {
      return {
        success: false,
        message: 'Power Automate Finance flow URL is not configured in Endpoints.'
      };
    }

    const body = {
      id: typeof payload.id === 'number' ? payload.id : (Number(payload.id) || 0),
      claimReference: String(payload.claimReference || ''),
      travelNumber: String(payload.travelNumber || ''),
      requestedBy: String(payload.requestedBy || ''),
      requesterEmail: String(payload.requesterEmail || ''),
      totalAmount: typeof payload.totalAmount === 'number' ? payload.totalAmount : (Number(payload.totalAmount) || 0),
      approvedBy: String(payload.approvedBy || ''),
      approvedAt: String(payload.approvedAt || '')
    };

    try {
      const response = await fetch(flowUrl.trim(), {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(body)
      });

      if (response.status === 200 || response.status === 202) {
        return {
          success: true,
          message: 'Finance Expense Approval workflow triggered successfully.'
        };
      }

      return {
        success: false,
        message: 'Claim settled in SharePoint, but the approval flow did not start.'
      };
    } catch {
      return {
        success: false,
        message: 'Claim settled in SharePoint, but the approval flow did not start.'
      };
    }
  }

  /**
   * Retrieves Expense Claims from the SharePoint 'Expense' list (with fallback to 'Expense Claims')
   */
  /**
   * Resolves the server-relative URL for the ExpenseDocs document library
   */
  private getExpenseDocsFolderRelUrl(siteUrl: string): string {
    const cleanSite = (siteUrl || Endpoints.SiteUrl || '').replace(/\/$/, '');
    const libSegment = (Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs';
    try {
      const pathName = cleanSite.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
      return `${pathName}/${libSegment}`;
    } catch {
      return `/sites/ithelpdeskstc/${libSegment}`;
    }
  }

  /**
   * Converts a dataUrl or File/Blob to an ArrayBuffer cleanly
   */
  private async fileOrDataUrlToArrayBuffer(f: { file?: File | Blob; dataUrl?: string }): Promise<ArrayBuffer | null> {
    if (f.file) {
      if ((f.file as any).arrayBuffer) {
        return await (f.file as any).arrayBuffer();
      }
      return await new Promise<ArrayBuffer>((resolve, reject) => {
        const reader = new FileReader();
        reader.onerror = () => reject(reader.error);
        reader.onload = () => resolve(reader.result as ArrayBuffer);
        reader.readAsArrayBuffer(f.file as Blob);
      });
    }
    if (f.dataUrl && f.dataUrl.indexOf('data:') === 0) {
      const resp = await fetch(f.dataUrl);
      return await resp.arrayBuffer();
    }
    return null;
  }

  /**
   * Fetches non-hidden writable field metadata + up to 5 sample rows for a SharePoint list or document library
   */
  private async getListSchemaAndSamples(
    siteUrl: string,
    titleOrRelUrl: string,
    isServerRelativePath: boolean
  ): Promise<{ listId?: string; listTitle?: string; fields: any[]; sampleItems: any[] }> {
    const cleanSite = siteUrl.replace(/\/$/, '');
    const esc = titleOrRelUrl.replace(/'/g, "''");
    const baseListUrl = isServerRelativePath
      ? `${cleanSite}/_api/web/GetList('${esc}')`
      : `${cleanSite}/_api/web/lists/getByTitle('${esc}')`;

    let listId: string | undefined;
    let listTitle: string | undefined = isServerRelativePath ? undefined : titleOrRelUrl;
    let fields: any[] = [];
    let sampleItems: any[] = [];

    try {
      const metaResp = await this.context.spHttpClient.get(
        `${baseListUrl}?$select=Id,Title`,
        SPHttpClient.configurations.v1
      );
      if (metaResp.ok) {
        const metaJson = await metaResp.json();
        listId = metaJson.Id || (metaJson.d && metaJson.d.Id);
        listTitle = metaJson.Title || (metaJson.d && metaJson.d.Title) || listTitle;
      }
    } catch {
      // ignore
    }

    try {
      const fieldsResp = await this.context.spHttpClient.get(
        `${baseListUrl}/fields?$filter=Hidden eq false and ReadOnlyField eq false&$select=Title,InternalName,TypeAsString,AllowMultipleValues,Choices,Required,LookupList`,
        SPHttpClient.configurations.v1
      );
      if (fieldsResp.ok) {
        const fieldsJson = await fieldsResp.json();
        fields = fieldsJson.value || (fieldsJson.d && fieldsJson.d.results) || [];
      }
    } catch {
      // ignore
    }

    try {
      const sampleResp = await this.context.spHttpClient.get(
        `${baseListUrl}/items?$top=5&$orderby=Created desc&$select=*`,
        SPHttpClient.configurations.v1
      );
      if (sampleResp.ok) {
        const sampleJson = await sampleResp.json();
        sampleItems = sampleJson.value || (sampleJson.d && sampleJson.d.results) || [];
      }
    } catch {
      // ignore
    }

    return { listId, listTitle, fields, sampleItems };
  }

  /**
   * Finds the best matching field object by normalized InternalName or Title
   */
  private findMatchingField(fields: any[], exactNormNames: string[], partialKeywords?: string[]): any | undefined {
    const normalize = (s: string): string =>
      (s || '').toLowerCase().replace(/_x0020_|_x002f_|[\s_/-]/g, '');

    for (let p = 0; p < exactNormNames.length; p++) {
      const target = normalize(exactNormNames[p]);
      for (let i = 0; i < fields.length; i++) {
        const f = fields[i];
        if (normalize(f.InternalName) === target || normalize(f.Title) === target) {
          return f;
        }
      }
    }

    if (partialKeywords && partialKeywords.length > 0) {
      for (let i = 0; i < fields.length; i++) {
        const f = fields[i];
        const intN = normalize(f.InternalName);
        const titN = normalize(f.Title);
        const matchesAll = partialKeywords.every(kw => intN.indexOf(kw) !== -1 || titN.indexOf(kw) !== -1);
        if (matchesAll) return f;
      }
    }

    return undefined;
  }

  /**
   * Resolves the consistent Travel ID value for both ExpenseDocs (TravelId) and Expense (TravelNumber)
   * matching SharePoint column types and existing sample conventions.
   */
  private async resolveConsistentTravelIdValue(
    rawTravelId: string | undefined,
    rawTravelRef: string | undefined,
    docsSchema?: { fields: any[]; sampleItems: any[] },
    expenseSchema?: { fields: any[]; sampleItems: any[] }
  ): Promise<{ value: string; numericId: number | null; textRef: string }> {
    let cleanId = String(rawTravelId || '').trim();
    let cleanRef = String(rawTravelRef && rawTravelRef !== 'N/A' ? rawTravelRef : '').trim();

    // If cleanRef is not in TR- format, or if cleanRef is numeric/missing, resolve the real Request # from TravelRequest list
    if (!cleanRef || /^\d+$/.test(cleanRef) || cleanRef === 'TRV-001') {
      const candidateNumeric = (cleanId && !isNaN(Number(cleanId))) ? cleanId : (/^\d+$/.test(cleanRef) ? cleanRef : '');
      if (candidateNumeric) {
        try {
          const trSite = await new TravelSPService(this.context).getTravelRequestSiteUrl();
          const trList = await new TravelSPService(this.context).getTravelRequestListTitle();
          const trResp = await this.context.spHttpClient.get(
            `${trSite}/_api/web/lists/getByTitle('${trList}')/items?$select=Id,Title,field_1&$filter=Id eq ${Number(candidateNumeric)}&$top=1`,
            SPHttpClient.configurations.v1
          );
          if (trResp.ok) {
            const trJson = await trResp.json();
            const trRows = trJson.value || (trJson.d && trJson.d.results) || [];
            if (trRows.length > 0) {
              const matchedNo = trRows[0].field_1 || trRows[0].Title;
              if (matchedNo && String(matchedNo).trim() !== '') {
                cleanRef = String(matchedNo).trim();
              }
            }
          }
        } catch {
          // ignore lookup fallback failure
        }
      }
    }

    // If cleanId is numeric, retain it as numericId for doc libraries that require a numeric lookup
    const numericId = cleanId && !isNaN(Number(cleanId)) ? Number(cleanId) : null;

    // The primary TravelNumber must always be the Request # (TR-26-27/xxxx), never item ID or TRV-001
    const finalRequestNo = cleanRef || (cleanId && !/^\d+$/.test(cleanId) && cleanId !== 'TRV-001' ? cleanId : '');

    return { value: finalRequestNo, numericId, textRef: finalRequestNo };
  }

  /**
   * Lists uploaded files and their Travel ID metadata from the ExpenseDocs document library
   */
  public async getExpenseDocsFiles(): Promise<Array<{
    name: string;
    size: number;
    type: string;
    serverRelativeUrl: string;
    url: string;
    travelIdKeys: string[];
    claimReference?: string;
    expenseItemId?: string | number;
  }> & { httpStatus?: number; errorMessage?: string }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const folderRelUrl = this.getExpenseDocsFolderRelUrl(siteUrl);
    const origin = (typeof window !== 'undefined' && window.location.origin)
      ? window.location.origin.replace(/\/$/, '')
      : (siteUrl.match(/https?:\/\/[^/]+/)?.[0] || 'https://nestgroup.sharepoint.com');

    const candidateListUrls = [
      `${siteUrl}/_api/web/GetList('${folderRelUrl.replace(/'/g, "''")}')`,
      `${siteUrl}/_api/web/lists/getByTitle('${(Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs'}')`,
      `${siteUrl}/_api/web/lists/getByTitle('Expense Docs')`
    ];

    let lastErrorStatus: number | undefined = undefined;
    let lastErrorText: string | undefined = undefined;
    const recordHttpError = (url: string, status: number, responseText: string): void => {
      console.error('[SPService] getExpenseDocsFiles non-OK response:', {
        url,
        status,
        responseText
      });
      if (lastErrorStatus === undefined || status === 403) {
        lastErrorStatus = status;
        lastErrorText = responseText || `HTTP ${status}`;
      }
    };

    const extractDocMeta = (rowOrFields: any): { claimReference?: string; expenseItemId?: string | number } => {
      const lookupId =
        rowOrFields.ExpenseIDId !== undefined && rowOrFields.ExpenseIDId !== null ? rowOrFields.ExpenseIDId :
          rowOrFields.ExpenseIdId !== undefined && rowOrFields.ExpenseIdId !== null ? rowOrFields.ExpenseIdId :
            rowOrFields.Expense_x0020_IDId !== undefined && rowOrFields.Expense_x0020_IDId !== null ? rowOrFields.Expense_x0020_IDId :
              rowOrFields.Expense_x0020_IdId !== undefined && rowOrFields.Expense_x0020_IdId !== null ? rowOrFields.Expense_x0020_IdId :
                undefined;

      const rawExpenseCol =
        rowOrFields.ExpenseID !== undefined && rowOrFields.ExpenseID !== null ? rowOrFields.ExpenseID :
          rowOrFields.ExpenseId !== undefined && rowOrFields.ExpenseId !== null ? rowOrFields.ExpenseId :
            rowOrFields.Expense_x0020_ID !== undefined && rowOrFields.Expense_x0020_ID !== null ? rowOrFields.Expense_x0020_ID :
              rowOrFields.ClaimReference || rowOrFields.Claim_x0020_Reference || rowOrFields.Title || undefined;

      let claimReference: string | undefined = undefined;
      let expenseItemId: string | number | undefined = lookupId;

      if (rawExpenseCol !== undefined && rawExpenseCol !== null) {
        if (typeof rawExpenseCol === 'object') {
          if (rawExpenseCol.Id !== undefined && expenseItemId === undefined) expenseItemId = rawExpenseCol.Id;
          if (rawExpenseCol.Title) claimReference = String(rawExpenseCol.Title);
        } else {
          const strVal = String(rawExpenseCol).trim();
          if (strVal) {
            claimReference = strVal;
            if (expenseItemId === undefined && /^\d+$/.test(strVal)) {
              expenseItemId = Number(strVal);
            }
          }
        }
      }

      return { claimReference, expenseItemId };
    };

    for (let i = 0; i < candidateListUrls.length; i++) {
      const baseUrl = candidateListUrls[i];
      try {
        let reqUrl = `${baseUrl}/items?$select=*,File/Name,File/ServerRelativeUrl,File/Length&$expand=File&$orderby=Created desc&$top=500`;
        let resp = await this.context.spHttpClient.get(reqUrl, SPHttpClient.configurations.v1);
        if (!resp.ok) {
          recordHttpError(reqUrl, resp.status, await resp.text().catch(() => ''));
          reqUrl = `${baseUrl}/items?$select=*,FileRef,FileLeafRef&$orderby=Created desc&$top=500`;
          resp = await this.context.spHttpClient.get(reqUrl, SPHttpClient.configurations.v1);
          if (!resp.ok) {
            recordHttpError(reqUrl, resp.status, await resp.text().catch(() => ''));
          }
        }
        if (resp.ok) {
          const json = await resp.json();
          const rows = json.value || (json.d && json.d.results) || [];
          const results: Array<{
            name: string;
            size: number;
            type: string;
            serverRelativeUrl: string;
            url: string;
            travelIdKeys: string[];
            claimReference?: string;
            expenseItemId?: string | number;
          }> & { httpStatus?: number; errorMessage?: string } = [];

          rows.forEach((row: any) => {
            const fileObj = row.File || {};
            const fileName = fileObj.Name || row.FileLeafRef || row.LinkFilename || row.Title;
            const sRel = fileObj.ServerRelativeUrl || row.FileRef || '';
            if (!fileName || !sRel) return;
            // Skip folders (FSObjType === 1)
            if (row.FSObjType === 1) return;

            const travelIdKeys: string[] = [];
            Object.keys(row).forEach(k => {
              if (/travel/i.test(k) && !/odata/i.test(k)) {
                const v = row[k];
                if (v !== null && v !== undefined) {
                  if (typeof v === 'object') {
                    if (v.Id !== undefined) travelIdKeys.push(String(v.Id).trim().toLowerCase());
                    if (v.Title !== undefined) travelIdKeys.push(String(v.Title).trim().toLowerCase());
                  } else if (String(v).trim() !== '') {
                    travelIdKeys.push(String(v).trim().toLowerCase());
                  }
                }
              }
            });

            const fullUrl = sRel.startsWith('http')
              ? sRel
              : `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
            const lowerName = String(fileName).toLowerCase();
            const mime = lowerName.endsWith('.pdf')
              ? 'application/pdf'
              : lowerName.endsWith('.png')
                ? 'image/png'
                : (lowerName.endsWith('.jpg') || lowerName.endsWith('.jpeg'))
                  ? 'image/jpeg'
                  : 'application/octet-stream';

            const docMeta = extractDocMeta(row);
            results.push({
              name: String(fileName),
              size: Number(fileObj.Length || row.File_x0020_Size || 102400),
              type: mime,
              serverRelativeUrl: sRel,
              url: fullUrl,
              travelIdKeys: travelIdKeys.filter((v, idx, arr) => v && arr.indexOf(v) === idx),
              claimReference: docMeta.claimReference,
              expenseItemId: docMeta.expenseItemId
            });
          });

          results.httpStatus = 200;
          return results;
        }
      } catch (err) {
        console.error(`[SPService] getExpenseDocsFiles probe exception on ${baseUrl}:`, err);
      }
    }

    // Fallback via GetFolderByServerRelativeUrl(...)/Files
    try {
      const folderFilesUrl = `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folderRelUrl.replace(/'/g, "''")}')/Files?$expand=ListItemAllFields`;
      const fResp = await this.context.spHttpClient.get(
        folderFilesUrl,
        SPHttpClient.configurations.v1
      );
      if (fResp.ok) {
        const fJson = await fResp.json();
        const files = fJson.value || (fJson.d && fJson.d.results) || [];
        const mapped: Array<{
          name: string;
          size: number;
          type: string;
          serverRelativeUrl: string;
          url: string;
          travelIdKeys: string[];
          claimReference?: string;
          expenseItemId?: string | number;
        }> & { httpStatus?: number; errorMessage?: string } = files.map((f: any) => {
          const fields = f.ListItemAllFields || {};
          const travelIdKeys: string[] = [];
          Object.keys(fields).forEach(k => {
            if (/travel/i.test(k) && fields[k] !== null && fields[k] !== undefined && String(fields[k]).trim() !== '') {
              travelIdKeys.push(String(fields[k]).trim().toLowerCase());
            }
          });
          const sRel = f.ServerRelativeUrl || '';
          const fullUrl = sRel ? `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}` : '';
          const lowerName = String(f.Name || '').toLowerCase();
          const docMeta = extractDocMeta(fields);
          return {
            name: f.Name || 'Receipt.pdf',
            size: Number(f.Length || 102400),
            type: lowerName.endsWith('.pdf') ? 'application/pdf' : lowerName.endsWith('.png') ? 'image/png' : 'image/jpeg',
            serverRelativeUrl: sRel,
            url: fullUrl,
            travelIdKeys,
            claimReference: docMeta.claimReference,
            expenseItemId: docMeta.expenseItemId
          };
        });
        mapped.httpStatus = 200;
        return mapped;
      } else {
        recordHttpError(folderFilesUrl, fResp.status, await fResp.text().catch(() => ''));
      }
    } catch (err) {
      console.error('[SPService] getExpenseDocsFiles folder fallback exception:', err);
    }

    const emptyFallback: Array<{
      name: string;
      size: number;
      type: string;
      serverRelativeUrl: string;
      url: string;
      travelIdKeys: string[];
      claimReference?: string;
      expenseItemId?: string | number;
    }> & { httpStatus?: number; errorMessage?: string } = [];
    emptyFallback.httpStatus = lastErrorStatus || 500;
    emptyFallback.errorMessage = lastErrorText || 'Failed to load ExpenseDocs files';
    return emptyFallback;
  }

  /**
   * Unified attachment loader for an Expense claim:
   * 1. Checks AttachmentFiles on the SharePoint 'Expense' list item
   * 2. Detects the ExpenseDocs ExpenseID column name & type (Text, Number, or Lookup)
   *    and queries ExpenseDocs accordingly (or matches claimReference, item ID, and TravelNumber
   *    if the type cannot be determined).
   * Always logs URL, HTTP status, and response text on non-OK responses and returns HTTP status to UI.
   */
  public async loadClaimAttachments(
    claimReference?: string,
    expenseItemId?: number | string,
    travelNumber?: string
  ): Promise<{
    attachments: Array<{
      name: string;
      size: number;
      type: string;
      serverRelativeUrl: string;
      url: string;
    }>;
    status: number;
    error?: string;
    columnName?: string;
    columnType?: string;
  }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const folderRelUrl = this.getExpenseDocsFolderRelUrl(siteUrl);
    const origin = (typeof window !== 'undefined' && window.location.origin)
      ? window.location.origin.replace(/\/$/, '')
      : (siteUrl.match(/https?:\/\/[^/]+/)?.[0] || 'https://nestgroup.sharepoint.com');

    const cleanClaimRef = String(claimReference || '').trim();
    const cleanTravelNo = String(travelNumber && travelNumber !== 'N/A' ? travelNumber : '').trim();
    let numericItemId =
      expenseItemId !== undefined && expenseItemId !== null && !isNaN(Number(expenseItemId)) && Number(expenseItemId) > 0
        ? Number(expenseItemId)
        : 0;

    let trackedErrorStatus: number | undefined = undefined;
    let trackedErrorText: string | undefined = undefined;
    const recordFailure = (url: string, status: number, responseText: string): void => {
      console.error('[SPService] loadClaimAttachments non-OK response:', {
        url,
        status,
        responseText
      });
      if (trackedErrorStatus === undefined || status === 403) {
        trackedErrorStatus = status;
        trackedErrorText = responseText || `HTTP ${status}`;
      }
    };

    const collected: Array<{
      name: string;
      size: number;
      type: string;
      serverRelativeUrl: string;
      url: string;
    }> = [];
    const pushUnique = (att: { name: string; size: number; type: string; serverRelativeUrl: string; url: string }): void => {
      if (!collected.some(x => x.name === att.name && x.serverRelativeUrl === att.serverRelativeUrl)) {
        collected.push(att);
      }
    };

    // 1. Resolve Expense list title & numeric item ID if missing, then query AttachmentFiles
    let expenseListTitle = Endpoints.Lists.ExpenseClaims || 'Expense';
    try {
      const schema = await this.getExpenseListSchema();
      if (schema && schema.listTitle) {
        expenseListTitle = schema.listTitle;
      }
    } catch (schemaErr: any) {
      console.error('[SPService] loadClaimAttachments getExpenseListSchema error:', schemaErr);
    }

    const escExpenseTitle = expenseListTitle.replace(/'/g, "''");
    if (!numericItemId && cleanClaimRef) {
      const lookupUrl = `${siteUrl}/_api/web/lists/getByTitle('${escExpenseTitle}')/items?$select=Id,Title&$filter=Title eq '${cleanClaimRef.replace(/'/g, "''")}'&$top=1`;
      try {
        const lookupResp = await this.context.spHttpClient.get(lookupUrl, SPHttpClient.configurations.v1);
        if (lookupResp.ok) {
          const lookupJson = await lookupResp.json();
          const found = (lookupJson.value || (lookupJson.d && lookupJson.d.results) || [])[0];
          if (found && found.Id) numericItemId = Number(found.Id);
        } else {
          recordFailure(lookupUrl, lookupResp.status, await lookupResp.text().catch(() => ''));
        }
      } catch (err) {
        console.error('[SPService] loadClaimAttachments item lookup exception:', { url: lookupUrl, error: err });
      }
    }

    if (numericItemId > 0) {
      const attUrl = `${siteUrl}/_api/web/lists/getByTitle('${escExpenseTitle}')/items(${numericItemId})/AttachmentFiles`;
      try {
        const attResp = await this.context.spHttpClient.get(attUrl, SPHttpClient.configurations.v1);
        if (attResp.ok) {
          const attJson = await attResp.json();
          const rawFiles = attJson.value || (attJson.d && attJson.d.results) || [];
          rawFiles.forEach((f: any) => {
            const sRel = f.ServerRelativeUrl || (f.ServerRelativePath && f.ServerRelativePath.DecodedUrl) || '';
            const fullUrl = sRel
              ? (sRel.startsWith('http') ? sRel : `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`).replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc')
              : '';
            const fName = f.FileName || 'Receipt.pdf';
            pushUnique({
              name: fName,
              size: 102400,
              type: fName.toLowerCase().endsWith('.pdf') ? 'application/pdf' : fName.toLowerCase().endsWith('.png') ? 'image/png' : 'image/jpeg',
              serverRelativeUrl: sRel,
              url: fullUrl
            });
          });
        } else {
          recordFailure(attUrl, attResp.status, await attResp.text().catch(() => ''));
        }
      } catch (err) {
        console.error('[SPService] loadClaimAttachments AttachmentFiles exception:', { url: attUrl, error: err });
      }
    }

    // 2. Detect ExpenseDocs column name & type (Text, Number/Integer, or Lookup)
    const docsCandidateBaseUrls = [
      `${siteUrl}/_api/web/GetList('${folderRelUrl.replace(/'/g, "''")}')`,
      `${siteUrl}/_api/web/lists/getByTitle('${(Endpoints.Lists as any).ExpenseDocs || 'ExpenseDocs'}')`,
      `${siteUrl}/_api/web/lists/getByTitle('Expense Docs')`
    ];

    let resolvedDocsBaseUrl: string | undefined = undefined;
    let docsFields: any[] = [];
    for (let i = 0; i < docsCandidateBaseUrls.length; i++) {
      const baseUrl = docsCandidateBaseUrls[i];
      const fieldsUrl = `${baseUrl}/fields?$filter=Hidden eq false&$select=Title,InternalName,TypeAsString`;
      try {
        const fieldsResp = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
        if (fieldsResp.ok) {
          const fieldsJson = await fieldsResp.json();
          docsFields = fieldsJson.value || (fieldsJson.d && fieldsJson.d.results) || [];
          resolvedDocsBaseUrl = baseUrl;
          break;
        } else {
          recordFailure(fieldsUrl, fieldsResp.status, await fieldsResp.text().catch(() => ''));
          if (fieldsResp.status === 403) {
            return {
              attachments: collected,
              status: 403,
              error: trackedErrorText
            };
          }
        }
      } catch (err) {
        console.error('[SPService] loadClaimAttachments fields probe exception:', { url: fieldsUrl, error: err });
      }
    }

    const expenseIdField = this.findMatchingField(
      docsFields,
      ['ExpenseID', 'ExpenseId', 'Expense_x0020_ID', 'Expense_x0020_Id', 'ExpenseClaimID', 'ClaimReference', 'Claim_x0020_Reference', 'ClaimRef'],
      ['expense', 'id']
    );
    const colName: string | undefined = expenseIdField?.InternalName;
    const colType: string | undefined = expenseIdField?.TypeAsString;

    console.log('[SPService] loadClaimAttachments detected ExpenseDocs column:', {
      columnName: colName,
      columnType: colType,
      claimReference: cleanClaimRef,
      expenseItemId: numericItemId,
      travelNumber: cleanTravelNo
    });

    const buildFilterClause = (): string | undefined => {
      if (!colName || !colType) return undefined;
      if (colType === 'Lookup') {
        return numericItemId > 0 ? `${colName}Id eq ${numericItemId}` : undefined;
      }
      if (colType === 'Number' || colType === 'Integer') {
        return numericItemId > 0 ? `${colName} eq ${numericItemId}` : undefined;
      }
      if (colType === 'Text' || colType === 'Note') {
        return cleanClaimRef ? `${colName} eq '${cleanClaimRef.replace(/'/g, "''")}'` : undefined;
      }
      return undefined;
    };

    const filterClause = buildFilterClause();
    if (resolvedDocsBaseUrl && filterClause) {
      const itemsUrl = `${resolvedDocsBaseUrl}/items?$select=*,File/Name,File/ServerRelativeUrl,File/Length&$expand=File&$filter=${encodeURIComponent(filterClause)}&$orderby=Created desc&$top=100`;
      try {
        const itemsResp = await this.context.spHttpClient.get(itemsUrl, SPHttpClient.configurations.v1);
        if (itemsResp.ok) {
          const itemsJson = await itemsResp.json();
          const rows = itemsJson.value || (itemsJson.d && itemsJson.d.results) || [];
          rows.forEach((row: any) => {
            if (row.FSObjType === 1) return;
            const fileObj = row.File || {};
            const fileName = fileObj.Name || row.FileLeafRef || row.LinkFilename || row.Title;
            const sRel = fileObj.ServerRelativeUrl || row.FileRef || '';
            if (!fileName || !sRel) return;
            const fullUrl = sRel.startsWith('http')
              ? sRel
              : `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
            const lowerName = String(fileName).toLowerCase();
            const mime = lowerName.endsWith('.pdf')
              ? 'application/pdf'
              : lowerName.endsWith('.png')
                ? 'image/png'
                : (lowerName.endsWith('.jpg') || lowerName.endsWith('.jpeg'))
                  ? 'image/jpeg'
                  : 'application/octet-stream';
            pushUnique({
              name: String(fileName),
              size: Number(fileObj.Length || row.File_x0020_Size || 102400),
              type: mime,
              serverRelativeUrl: sRel,
              url: fullUrl
            });
          });
          return {
            attachments: collected,
            status: 200,
            columnName: colName,
            columnType: colType
          };
        } else {
          const errText = await itemsResp.text().catch(() => '');
          recordFailure(itemsUrl, itemsResp.status, errText);
          return {
            attachments: collected,
            status: itemsResp.status,
            error: errText || `HTTP ${itemsResp.status}`,
            columnName: colName,
            columnType: colType
          };
        }
      } catch (err: any) {
        console.error('[SPService] loadClaimAttachments filtered query exception:', { url: itemsUrl, error: err });
        return {
          attachments: collected,
          status: trackedErrorStatus || 500,
          error: err?.message || String(err),
          columnName: colName,
          columnType: colType
        };
      }
    }

    // 3. Type could not be determined (or key missing for typed filter):
    //    query ExpenseDocs without filter and match on claimReference, item ID (including ExpenseIDId), and TravelNumber
    const allDocs = await this.getExpenseDocsFiles();
    const docsStatus = allDocs.httpStatus || 200;
    if (docsStatus !== 200) {
      return {
        attachments: collected,
        status: docsStatus,
        error: allDocs.errorMessage || `HTTP ${docsStatus}`,
        columnName: colName,
        columnType: colType
      };
    }

    const refLower = cleanClaimRef.toLowerCase();
    const travelLower = cleanTravelNo.toLowerCase();
    const itemIdStr = numericItemId > 0 ? String(numericItemId) : '';
    allDocs.forEach(doc => {
      const matchRef = Boolean(refLower && doc.claimReference && String(doc.claimReference).trim().toLowerCase() === refLower);
      const matchItemId = Boolean(itemIdStr && doc.expenseItemId !== undefined && doc.expenseItemId !== null && String(doc.expenseItemId).trim() === itemIdStr);
      const matchTravel = Boolean(travelLower && doc.travelIdKeys.indexOf(travelLower) !== -1);
      if (matchRef || matchItemId || matchTravel) {
        pushUnique({
          name: doc.name,
          size: doc.size,
          type: doc.type,
          serverRelativeUrl: doc.serverRelativeUrl,
          url: doc.url
        });
      }
    });

    return {
      attachments: collected,
      status: trackedErrorStatus === 403 && collected.length === 0 ? 403 : 200,
      error: trackedErrorStatus === 403 && collected.length === 0 ? trackedErrorText : undefined,
      columnName: colName,
      columnType: colType
    };
  }

  /**
   * Backfills ExpenseID (and TravelNumber) on existing files in ExpenseDocs
   */
  public async backfillExpenseDocs(
    knownFiles?: Array<{ name: string; expenseId?: string; travelNumber?: string }>
  ): Promise<{ updatedCount: number; errors: string[] }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const folderRelUrl = this.getExpenseDocsFolderRelUrl(siteUrl);
    const digest = await this.getRequestDigest(siteUrl);

    const defaultTargets = [
      { name: 'Chennia Station to customer office (1).pdf', expenseId: 'CLM-2026-0001', travelNumber: 'TR-26-27/6165' },
      { name: 'PHOTO-2022-12-11-21-01-59 (1) (1).pdf', expenseId: 'CLM-2026-0001', travelNumber: 'TR-26-27/6165' }
    ];
    const targets = knownFiles && knownFiles.length > 0 ? knownFiles : defaultTargets;
    let updatedCount = 0;
    const errors: string[] = [];

    for (let i = 0; i < targets.length; i++) {
      const target = targets[i];
      try {
        const fileRelUrl = `${folderRelUrl}/${target.name}`;
        const valUrl = `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${fileRelUrl.replace(/'/g, "''")}')/ListItemAllFields/validateUpdateListItem`;

        const formValues = [
          { FieldName: 'ExpenseID', FieldValue: target.expenseId || 'CLM-2026-0001' },
          { FieldName: 'Expense_x0020_ID', FieldValue: target.expenseId || 'CLM-2026-0001' }
        ];
        if (target.travelNumber) {
          formValues.push(
            { FieldName: 'TravelNumber', FieldValue: target.travelNumber },
            { FieldName: 'Travel_x0020_Number', FieldValue: target.travelNumber }
          );
        }

        const resp = await this.context.spHttpClient.post(valUrl, SPHttpClient.configurations.v1, {
          body: JSON.stringify({ formValues, bNewDocumentUpdate: true }),
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            ...(digest ? { 'X-RequestDigest': digest } : {})
          }
        });

        if (resp.ok) {
          updatedCount++;
          console.log(`[SPService] Successfully backfilled ExpenseDocs metadata for '${target.name}'`);
        } else {
          const errTxt = await resp.text();
          errors.push(`Failed '${target.name}': ${errTxt}`);
        }
      } catch (err: any) {
        errors.push(`Error '${target.name}': ${err?.message || err}`);
      }
    }

    return { updatedCount, errors };
  }

  /**
   * Uploads expense supporting files (PDF/image) to the ExpenseDocs library and sets metadata:
   * - ExpenseID: the claimReference of this claim (e.g. CLM-2026-0004), not a SharePoint item ID
   * - TravelNumber: the selected trip's Request # (e.g. TR-26-27/6916)
   * - RequesterEmail: the requester's email
   * - InvoiceNumber: the invoice number of that expense line, if there is one
   */
  public async uploadFilesToExpenseDocs(
    files: Array<{ file?: File | Blob; name: string; size?: number; type?: string; dataUrl?: string; invoiceNumber?: string }>,
    travelId: string | undefined,
    travelReference?: string,
    claimReference?: string,
    forcedTravelId?: string | number,
    requesterEmail?: string,
    invoiceNumber?: string,
    expenseItemId?: string | number
  ): Promise<{
    resolvedTravelId: string | number;
    uploadedFiles: Array<{ name: string; size: number; type: string; serverRelativeUrl: string; url: string }>;
  }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const folderRelUrl = this.getExpenseDocsFolderRelUrl(siteUrl);
    const origin = (typeof window !== 'undefined' && window.location.origin)
      ? window.location.origin.replace(/\/$/, '')
      : (siteUrl.match(/https?:\/\/[^/]+/)?.[0] || 'https://nestgroup.sharepoint.com');

    // Inspect ExpenseDocs library schema (by server-relative path, with fallback by Title)
    let docsSchema = await this.getListSchemaAndSamples(siteUrl, folderRelUrl, true);
    if (!docsSchema.fields || docsSchema.fields.length === 0) {
      const byTitle1 = await this.getListSchemaAndSamples(siteUrl, 'ExpenseDocs', false);
      if (byTitle1.fields.length > 0) {
        docsSchema = byTitle1;
      } else {
        const byTitle2 = await this.getListSchemaAndSamples(siteUrl, 'Expense Docs', false);
        if (byTitle2.fields.length > 0) docsSchema = byTitle2;
      }
    }

    const consistent = await this.resolveConsistentTravelIdValue(
      travelId,
      travelReference,
      docsSchema
    );
    const resolvedTravelId = forcedTravelId !== undefined && forcedTravelId !== '' ? forcedTravelId : consistent.value;
    const numericId = consistent.numericId;

    const expenseIdField = this.findMatchingField(
      docsSchema.fields,
      ['ExpenseID', 'ExpenseId', 'Expense_x0020_ID', 'Expense_x0020_Id', 'ExpenseClaimID', 'ClaimReference', 'Claim_x0020_Reference', 'ClaimRef'],
      ['expense', 'id']
    );
    const travelNumberField = this.findMatchingField(
      docsSchema.fields,
      ['TravelNumber', 'Travel_x0020_Number', 'TravelNo', 'TravelId', 'Travel_x0020_Id', 'Travel_x0020_ID', 'TravelID', 'TravelRequestId'],
      ['travel', 'number']
    );
    const travelIdField = this.findMatchingField(
      docsSchema.fields,
      ['TravelId', 'Travel_x0020_Id', 'Travel_x0020_ID', 'TravelID', 'TravelRequestId'],
      ['travel', 'id']
    );
    const requesterEmailField = this.findMatchingField(
      docsSchema.fields,
      ['RequesterEmail', 'Requester_x0020_Email', 'Requester', 'EmployeeEmail', 'Email'],
      ['requester', 'email']
    );
    const invoiceNumberField = this.findMatchingField(
      docsSchema.fields,
      ['InvoiceNumber', 'Invoice_x0020_Number', 'InvoiceNo', 'Invoice'],
      ['invoice']
    );

    const digest = await this.getRequestDigest(siteUrl);
    const uploadedFiles: Array<{ name: string; size: number; type: string; serverRelativeUrl: string; url: string }> = [];

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const buffer = await this.fileOrDataUrlToArrayBuffer(f);
      if (!buffer) {
        console.warn(`[SPService] Skipping ExpenseDocs upload for '${f.name}': empty buffer`);
        continue;
      }

      const safeFileName = (f.name || `Receipt_${Date.now()}.pdf`).replace(/[~#%&*{}\\:<>?/|"]/g, '_');
      const uploadUrl = `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folderRelUrl.replace(/'/g, "''")}')/Files/add(url='${safeFileName.replace(/'/g, "''")}',overwrite=true)?$expand=ListItemAllFields`;
      const altUploadUrl = `${siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${folderRelUrl.replace(/'/g, "''")}')/Files/addUsingPath(decodedurl='${safeFileName.replace(/'/g, "''")}',overwrite=true)?$expand=ListItemAllFields`;

      const uploadHeaders: { [key: string]: string } = {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=verbose'
      };
      if (digest) uploadHeaders['X-RequestDigest'] = digest;

      let uploadResp = await this.context.spHttpClient.post(uploadUrl, SPHttpClient.configurations.v1, {
        body: buffer,
        headers: uploadHeaders
      });

      if (!uploadResp.ok) {
        uploadResp = await this.context.spHttpClient.post(altUploadUrl, SPHttpClient.configurations.v1, {
          body: buffer,
          headers: uploadHeaders
        });
      }

      if (!uploadResp.ok) {
        const errText = await uploadResp.text();
        console.error(`[SPService] Failed uploading '${safeFileName}' to ExpenseDocs:`, errText);
        throw new Error(`ExpenseDocs upload failed (${uploadResp.status}): ${errText}`);
      }

      const uploadData = await uploadResp.json();
      const sRel = uploadData.ServerRelativeUrl || `${folderRelUrl}/${safeFileName}`;
      const listItemAllFields = uploadData.ListItemAllFields || {};
      let docItemId = listItemAllFields.Id || listItemAllFields.ID;
      let parentListId = docsSchema.listId;
      let itemMeta: any = {};

      if (!docItemId || !parentListId) {
        try {
          const itemMetaResp = await this.context.spHttpClient.get(
            `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${sRel.replace(/'/g, "''")}')/ListItemAllFields?$expand=ParentList`,
            SPHttpClient.configurations.v1
          );
          if (itemMetaResp.ok) {
            itemMeta = await itemMetaResp.json();
            docItemId = docItemId || itemMeta.Id || itemMeta.ID;
            parentListId = parentListId || (itemMeta.ParentList && itemMeta.ParentList.Id);
          }
        } catch {
          // ignore
        }
      }

      // If library fields are not yet discovered, query fields directly using the resolved list GUID
      if ((!docsSchema.fields || docsSchema.fields.length === 0) && parentListId) {
        try {
          const fResp = await this.context.spHttpClient.get(
            `${siteUrl}/_api/web/lists(guid'${parentListId}')/fields?$filter=Hidden eq false&$select=Title,InternalName,TypeAsString`,
            SPHttpClient.configurations.v1
          );
          if (fResp.ok) {
            const fJson = await fResp.json();
            docsSchema.fields = fJson.value || (fJson.d && fJson.d.results) || [];
          }
        } catch {
          // ignore
        }
      }

      // Helper to find exact property key in an object case-insensitively
      const findKeyInObj = (obj: any, candidates: string[]): string | undefined => {
        const normCandidates = candidates.map(c => (c || '').toLowerCase().replace(/_x0020_|_x002f_|[\s_/-]/g, ''));
        const keys = Object.keys(obj || {});
        for (let c of normCandidates) {
          for (let k of keys) {
            if ((k || '').toLowerCase().replace(/_x0020_|_x002f_|[\s_/-]/g, '') === c) {
              return k;
            }
          }
        }
        return undefined;
      };

      // Resolve column internal names for the 4 required fields
      const resolvedExpenseIdKey =
        expenseIdField?.InternalName ||
        findKeyInObj(itemMeta, ['ExpenseID', 'ExpenseId', 'Expense_x0020_ID', 'Expense_x0020_Id', 'ExpenseClaimID', 'ClaimReference', 'Claim_x0020_Reference']) ||
        'ExpenseID';

      const resolvedTravelNumberKey =
        travelNumberField?.InternalName ||
        findKeyInObj(itemMeta, ['TravelNumber', 'Travel_x0020_Number', 'TravelNo']) ||
        'TravelNumber';

      const resolvedRequesterEmailKey =
        requesterEmailField?.InternalName ||
        findKeyInObj(itemMeta, ['RequesterEmail', 'Requester_x0020_Email', 'Requester', 'EmployeeEmail', 'Email']) ||
        'RequesterEmail';

      const resolvedInvoiceNumberKey =
        invoiceNumberField?.InternalName ||
        findKeyInObj(itemMeta, ['InvoiceNumber', 'Invoice_x0020_Number', 'InvoiceNo', 'Invoice']) ||
        'InvoiceNumber';

      const selectedReqNo = String(travelReference || resolvedTravelId || travelId || '').trim();
      const thisInvoice = String((f as any).invoiceNumber || invoiceNumber || '').trim();
      const cleanRequesterEmail = String(requesterEmail || '').trim();
      const cleanClaimRef = String(claimReference || '').trim();

      const metaBody: any = {};
      const formValues: Array<{ FieldName: string; FieldValue: string }> = [];

      // 1. ExpenseID: handles Text, Number, or Lookup column types dynamically
      if (cleanClaimRef || expenseItemId !== undefined) {
        const isNumeric = expenseIdField && (expenseIdField.TypeAsString === 'Number' || expenseIdField.TypeAsString === 'Integer');
        const isLookup = expenseIdField && expenseIdField.TypeAsString === 'Lookup';
        const numId = expenseItemId !== undefined && !isNaN(Number(expenseItemId))
          ? Number(expenseItemId)
          : (!isNaN(Number(cleanClaimRef.replace(/\D/g, ''))) ? Number(cleanClaimRef.replace(/\D/g, '')) : 1);

        if (isLookup) {
          metaBody[`${resolvedExpenseIdKey}Id`] = numId;
          formValues.push({ FieldName: resolvedExpenseIdKey, FieldValue: String(numId) });
        } else if (isNumeric) {
          metaBody[resolvedExpenseIdKey] = numId;
          formValues.push({ FieldName: resolvedExpenseIdKey, FieldValue: String(numId) });
        } else {
          const primaryVal = cleanClaimRef || String(expenseItemId || numId);
          metaBody[resolvedExpenseIdKey] = primaryVal;
          formValues.push({ FieldName: resolvedExpenseIdKey, FieldValue: primaryVal });
          if (resolvedExpenseIdKey !== 'ExpenseID') {
            formValues.push({ FieldName: 'ExpenseID', FieldValue: primaryVal });
          }
        }
      }

      // 2. TravelNumber = the selected trip's Request # (e.g. TR-26-27/6916)
      if (selectedReqNo) {
        metaBody[resolvedTravelNumberKey] = selectedReqNo;
        formValues.push({ FieldName: resolvedTravelNumberKey, FieldValue: selectedReqNo });
        if (resolvedTravelNumberKey !== 'TravelNumber') {
          formValues.push({ FieldName: 'TravelNumber', FieldValue: selectedReqNo });
        }

        // Also populate TravelId if present in the library as a distinct column
        const hasTravelIdCol = travelIdField || findKeyInObj(itemMeta, ['TravelId', 'Travel_x0020_Id', 'Travel_x0020_ID']);
        if (hasTravelIdCol && resolvedTravelNumberKey !== 'TravelId' && resolvedTravelNumberKey !== 'Travel_x0020_Id') {
          const travelIdColName = travelIdField?.InternalName || 'TravelId';
          if (travelIdField && travelIdField.TypeAsString === 'Lookup' && numericId !== null) {
            metaBody[`${travelIdColName}Id`] = numericId;
          } else if (travelIdField && (travelIdField.TypeAsString === 'Number' || travelIdField.TypeAsString === 'Integer') && numericId !== null) {
            metaBody[travelIdColName] = numericId;
          } else {
            metaBody[travelIdColName] = selectedReqNo;
          }
          formValues.push({ FieldName: travelIdColName, FieldValue: selectedReqNo });
        }
      }

      // 3. RequesterEmail = the requester's email
      if (cleanRequesterEmail) {
        metaBody[resolvedRequesterEmailKey] = cleanRequesterEmail;
        formValues.push({ FieldName: resolvedRequesterEmailKey, FieldValue: cleanRequesterEmail });
        if (resolvedRequesterEmailKey !== 'RequesterEmail') {
          formValues.push({ FieldName: 'RequesterEmail', FieldValue: cleanRequesterEmail });
        }
      }

      // 4. InvoiceNumber = the invoice number of that expense line, if there is one
      if (thisInvoice) {
        metaBody[resolvedInvoiceNumberKey] = thisInvoice;
        formValues.push({ FieldName: resolvedInvoiceNumberKey, FieldValue: thisInvoice });
        if (resolvedInvoiceNumberKey !== 'InvoiceNumber') {
          formValues.push({ FieldName: 'InvoiceNumber', FieldValue: thisInvoice });
        }
      }

      // Update metadata on the uploaded ExpenseDocs item (validateUpdateListItem + mergeItem fallback)
      if (Object.keys(metaBody).length > 0 && (docItemId || sRel)) {
        console.log(`[SPService] Setting ExpenseDocs metadata for '${safeFileName}':`, metaBody);

        const listGuidPart = parentListId ? `lists(guid'${parentListId}')` : `lists/getByTitle('${docsSchema.listTitle || 'ExpenseDocs'}')`;
        const itemUrl = docItemId
          ? `${siteUrl}/_api/web/${listGuidPart}/items(${docItemId})`
          : `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${sRel.replace(/'/g, "''")}')/ListItemAllFields`;

        let updated = false;

        // Step 1: validateUpdateListItem (standard modern SPO API for document library fields)
        try {
          const valUrl = `${itemUrl}/validateUpdateListItem`;
          const valResp = await this.context.spHttpClient.post(valUrl, SPHttpClient.configurations.v1, {
            body: JSON.stringify({ formValues, bNewDocumentUpdate: true }),
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-type': 'application/json;odata=nometadata',
              ...(digest ? { 'X-RequestDigest': digest } : {})
            }
          });
          if (valResp.ok) {
            const valJson = await valResp.json();
            const results = valJson.value || (valJson.d && valJson.d.results) || [];
            console.log(`[SPService] ExpenseDocs validateUpdateListItem results for '${safeFileName}':`, results);
            const hasErr = results.some((r: any) => r.HasException);
            if (!hasErr) {
              updated = true;
            }
          }
        } catch (valErr) {
          console.warn(`[SPService] validateUpdateListItem warning for '${safeFileName}':`, valErr);
        }

        // Step 2: Fall back to mergeItem if needed
        if (!updated) {
          try {
            await this.mergeItem(itemUrl, metaBody, digest ? { 'X-RequestDigest': digest } : undefined);
            updated = true;
            console.log(`[SPService] Successfully updated metadata for '${safeFileName}' via mergeItem.`);
          } catch (mergeErr) {
            console.warn(`[SPService] Combined mergeItem failed for '${safeFileName}', attempting field-by-field:`, mergeErr);
            const metaKeys = Object.keys(metaBody);
            for (let k = 0; k < metaKeys.length; k++) {
              const key = metaKeys[k];
              const val = metaBody[key];
              try {
                await this.mergeItem(itemUrl, { [key]: val }, digest ? { 'X-RequestDigest': digest } : undefined);
                console.log(`[SPService] Field '${key}' updated successfully on '${safeFileName}'.`);
              } catch (singleErr) {
                console.warn(`[SPService] Field '${key}' update failed on '${safeFileName}':`, singleErr);
              }
            }
          }
        }
      }

      // Check-in file if library checked it out on upload, AFTER setting metadata so all values are saved
      if (uploadData.CheckOutType === 0) {
        try {
          await this.context.spHttpClient.post(
            `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${sRel.replace(/'/g, "''")}')/CheckIn(comment='Uploaded via HelpDesk with metadata',checkintype=1)`,
            SPHttpClient.configurations.v1,
            { headers: uploadHeaders }
          );
        } catch {
          // ignore check-in failure
        }
      }

      const fullUrl = `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
      uploadedFiles.push({
        name: safeFileName,
        size: f.size || buffer.byteLength,
        type: f.type || (safeFileName.toLowerCase().endsWith('.pdf') ? 'application/pdf' : 'image/jpeg'),
        serverRelativeUrl: sRel,
        url: fullUrl
      });
    }

    return { resolvedTravelId, uploadedFiles };
  }

  private extractSPErrorMessage(rawText: string): string {
    if (!rawText) return 'Unknown SharePoint error';
    try {
      const parsed = JSON.parse(rawText);
      const msg =
        (parsed && parsed['odata.error'] && parsed['odata.error'].message && parsed['odata.error'].message.value) ||
        (parsed && parsed.error && parsed.error.message && (parsed.error.message.value || parsed.error.message)) ||
        (parsed && parsed.Message);
      if (msg) return String(msg);
    } catch {
      // raw text is not JSON
    }
    return rawText;
  }

  private toSharePointIsoDate(val: any): string | undefined {
    if (!val) return undefined;
    const raw = String(val).trim();
    if (!raw) return undefined;
    // Normalize plain YYYY-MM-DD dates consistently without local TZ off-by-one shift
    const dateOnlyMatch = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (dateOnlyMatch) {
      return `${dateOnlyMatch[1]}-${dateOnlyMatch[2]}-${dateOnlyMatch[3]}T00:00:00Z`;
    }
    const d = new Date(raw);
    if (!isNaN(d.getTime())) {
      return d.toISOString();
    }
    return undefined;
  }

  /**
   * Inspects the existing SharePoint 'Expense' list columns (Title, InternalName, TypeAsString,
   * Required, EnforceUniqueValues, Choices) without hiding HTTP permission or 404 failures.
   */
  public async getExpenseListSchema(): Promise<{
    listId?: string;
    listTitle: string;
    fields: any[];
    allNonHiddenFields: any[];
  }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const preferredTitle = Endpoints.Lists.ExpenseClaims || 'Expense';
    const sitePath = siteUrl.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
    const candidates: Array<{ label: string; baseUrl: string }> = [
      { label: preferredTitle, baseUrl: `${siteUrl}/_api/web/lists/getByTitle('${preferredTitle.replace(/'/g, "''")}')` },
      { label: `${sitePath}/Lists/Expense`, baseUrl: `${siteUrl}/_api/web/GetList('${sitePath}/Lists/Expense')` },
      { label: 'Expense', baseUrl: `${siteUrl}/_api/web/lists/getByTitle('Expense')` },
      { label: 'Expense Claims', baseUrl: `${siteUrl}/_api/web/lists/getByTitle('Expense Claims')` }
    ].filter((c, idx, arr) => arr.findIndex(x => x.baseUrl === c.baseUrl) === idx);

    let lastErrorMsg = '';
    for (let i = 0; i < candidates.length; i++) {
      const candidate = candidates[i];
      const listTitle = candidate.label;
      const listMetaResp = await this.context.spHttpClient.get(
        `${candidate.baseUrl}?$select=Id,Title`,
        SPHttpClient.configurations.v1
      );

      if (listMetaResp.status === 404) {
        lastErrorMsg = `HTTP 404: SharePoint list '${listTitle}' not found at ${siteUrl}`;
        continue;
      }

      if (!listMetaResp.ok) {
        const errText = await listMetaResp.text();
        console.error(`[SPService] List metadata error for '${listTitle}':`, { status: listMetaResp.status, body: errText });
        throw new Error(`SharePoint list '${listTitle}' access failed (HTTP ${listMetaResp.status}): ${this.extractSPErrorMessage(errText)}`);
      }

      const listMetaJson = await listMetaResp.json();
      const listId = listMetaJson.Id || (listMetaJson.d && listMetaJson.d.Id);
      const resolvedTitle = listMetaJson.Title || (listMetaJson.d && listMetaJson.d.Title) || listTitle;

      // Query all non-hidden fields without restricting $select on subtype-specific properties
      // (avoids HTTP 400 on base SP.Field), while falling back gracefully if needed.
      const fullFieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${resolvedTitle.replace(/'/g, "''")}')/fields?$filter=Hidden eq false`;
      const fieldsResp = await this.context.spHttpClient.get(fullFieldsUrl, SPHttpClient.configurations.v1);

      if (!fieldsResp.ok) {
        const errText = await fieldsResp.text();
        console.error(`[SPService] GET fields failed for '${resolvedTitle}':`, { url: fullFieldsUrl, status: fieldsResp.status, body: errText });
        throw new Error(`Failed to read columns of SharePoint list '${resolvedTitle}' (HTTP ${fieldsResp.status}): ${this.extractSPErrorMessage(errText)}`);
      }

      const fieldsJson = await fieldsResp.json();
      const allNonHiddenFields: any[] = fieldsJson.value || (fieldsJson.d && fieldsJson.d.results) || [];
      const writableFields = allNonHiddenFields.filter((f: any) => !f.ReadOnlyField);

      const schemaTable = allNonHiddenFields.map((f: any) => ({
        InternalName: f.InternalName,
        Title: f.Title,
        Type: f.TypeAsString,
        Required: Boolean(f.Required),
        EnforceUniqueValues: Boolean(f.EnforceUniqueValues),
        ReadOnlyField: Boolean(f.ReadOnlyField),
        Choices: Array.isArray(f.Choices) ? f.Choices.join(' | ') : ''
      }));

      console.log(`[SPService] SharePoint list '${resolvedTitle}' schema table (GET ${fullFieldsUrl}):`);
      if (console.table) {
        console.table(schemaTable);
      } else {
        console.log(schemaTable);
      }

      return { listId, listTitle: resolvedTitle, fields: writableFields, allNonHiddenFields };
    }

    throw new Error(lastErrorMsg || `Could not locate SharePoint list '${preferredTitle}' at ${siteUrl}`);
  }

  /**
   * Queries EffectiveBasePermissions on the Expense list and verifies Contribute (AddListItems) permission.
   */
  public async checkExpenseListPermissions(siteUrl: string, listTitle: string): Promise<{
    high: number;
    low: number;
    viewListItems: boolean;
    addListItems: boolean;
    editListItems: boolean;
    deleteListItems: boolean;
    manageLists: boolean;
  }> {
    const cleanSite = siteUrl.replace(/\/$/, '');
    const esc = listTitle.replace(/'/g, "''");
    const permUrl = `${cleanSite}/_api/web/lists/getByTitle('${esc}')/EffectiveBasePermissions`;
    const permResp = await this.context.spHttpClient.get(permUrl, SPHttpClient.configurations.v1);
    const permText = await permResp.text();

    if (!permResp.ok) {
      const msg = `Failed to read EffectiveBasePermissions on '${listTitle}' (HTTP ${permResp.status}): ${this.extractSPErrorMessage(permText)}`;
      console.error(`[SPService] ${msg}`, { url: permUrl, status: permResp.status, body: permText });
      throw new Error(msg);
    }

    let parsed: any = {};
    try {
      parsed = JSON.parse(permText);
    } catch {
      parsed = {};
    }
    const basePerm = parsed.d ? (parsed.d.EffectiveBasePermissions || parsed.d) : parsed;
    const high = Number(basePerm.High || 0);
    const lowRaw = Number(basePerm.Low || 0);
    const lowUnsigned = lowRaw >>> 0;

    // SharePoint BasePermissions low-word bitmasks (SP.PermissionKind - 1)
    const viewListItems = (lowUnsigned & 1) !== 0;      // bit 0 (PermissionKind 1)
    const addListItems = (lowUnsigned & 2) !== 0;       // bit 1 (PermissionKind 2)
    const editListItems = (lowUnsigned & 4) !== 0;      // bit 2 (PermissionKind 3)
    const deleteListItems = (lowUnsigned & 8) !== 0;    // bit 3 (PermissionKind 4)
    const manageLists = (lowUnsigned & 2048) !== 0;     // bit 11 (PermissionKind 12)

    const summary = {
      url: permUrl,
      high,
      low: lowRaw,
      viewListItems,
      addListItems,
      editListItems,
      deleteListItems,
      manageLists
    };
    console.log(`[SPService] '${listTitle}' EffectiveBasePermissions:`, summary);

    if (!addListItems) {
      throw new Error(
        `Current user lacks Contribute/AddListItems permission on SharePoint list '${listTitle}' (EffectiveBasePermissions High=${high}, Low=${lowRaw}).`
      );
    }

    return { high, low: lowRaw, viewListItems, addListItems, editListItems, deleteListItems, manageLists };
  }

  private auditPayloadAgainstSchema(
    listTitle: string,
    writableFields: any[],
    payloadBody: any,
    existingItems: any[]
  ): void {
    const mismatches: string[] = [];
    const comparisonRows: Array<{
      PayloadKey: string;
      MatchedInternalName: string;
      SchemaType: string;
      SentValue: any;
      SentJSType: string;
      EnforceUnique: boolean;
      Status: string;
    }> = [];

    const payloadKeys = Object.keys(payloadBody);
    for (let k = 0; k < payloadKeys.length; k++) {
      const key = payloadKeys[k];
      const val = payloadBody[key];
      const baseIntName = key.endsWith('Id') ? key.slice(0, -2) : key;
      const fieldDef =
        writableFields.find((f: any) => f.InternalName === key) ||
        writableFields.find((f: any) => f.InternalName === baseIntName && (f.TypeAsString === 'User' || f.TypeAsString === 'UserMulti' || f.TypeAsString === 'Lookup'));

      if (!fieldDef) {
        mismatches.push(`Payload key '${key}' does not match any writable InternalName on list '${listTitle}'.`);
        comparisonRows.push({
          PayloadKey: key,
          MatchedInternalName: 'NOT FOUND',
          SchemaType: 'unknown',
          SentValue: typeof val === 'object' ? JSON.stringify(val) : val,
          SentJSType: typeof val,
          EnforceUnique: false,
          Status: 'MISMATCH: Unknown column'
        });
        continue;
      }

      let rowStatus = 'OK';

      if (fieldDef.TypeAsString === 'User' || fieldDef.TypeAsString === 'UserMulti') {
        if (!key.endsWith('Id')) {
          mismatches.push(`Person column '${fieldDef.InternalName}' must be sent as '${fieldDef.InternalName}Id' (numeric SharePoint User Id), not '${key}'.`);
          rowStatus = 'MISMATCH: Person must use Id key';
        } else if (typeof val === 'string') {
          mismatches.push(`Person column '${key}' was sent as text ('${val}') instead of numeric SharePoint User Id.`);
          rowStatus = 'MISMATCH: Person sent as string';
        }
      } else if (fieldDef.TypeAsString === 'Number' || fieldDef.TypeAsString === 'Currency' || fieldDef.TypeAsString === 'Integer') {
        if (typeof val !== 'number' || isNaN(val)) {
          mismatches.push(`Numeric column '${fieldDef.InternalName}' (${fieldDef.TypeAsString}) must be sent as a number, got ${typeof val} ('${val}').`);
          rowStatus = 'MISMATCH: Expected number';
        }
      } else if (fieldDef.TypeAsString === 'DateTime') {
        if (typeof val !== 'string' || !/^\d{4}-\d{2}-\d{2}T/.test(val)) {
          mismatches.push(`DateTime column '${fieldDef.InternalName}' should be ISO 8601 format, got '${val}'.`);
          rowStatus = 'MISMATCH: Invalid DateTime format';
        }
      } else if ((fieldDef.TypeAsString === 'Choice' || fieldDef.TypeAsString === 'MultiChoice') && Array.isArray(fieldDef.Choices) && fieldDef.Choices.length > 0 && !fieldDef.FillInChoice) {
        const sentChoices = (val && val.results) ? val.results : [val];
        for (let sc = 0; sc < sentChoices.length; sc++) {
          if (fieldDef.Choices.indexOf(sentChoices[sc]) === -1) {
            mismatches.push(`Choice column '${fieldDef.InternalName}' value '${sentChoices[sc]}' is not in allowed Choices [${fieldDef.Choices.join(', ')}].`);
            rowStatus = 'MISMATCH: Invalid Choice';
          }
        }
      }

      if (fieldDef.EnforceUniqueValues) {
        const valNorm = String(val || '').trim().toLowerCase();
        const duplicateRow = existingItems.find((row: any) => String(row[fieldDef.InternalName] || '').trim().toLowerCase() === valNorm);
        if (duplicateRow && valNorm !== '') {
          mismatches.push(
            `Column '${fieldDef.InternalName}' has EnforceUniqueValues=true and already contains value '${val}' on existing item Id=${duplicateRow.Id}.`
          );
          rowStatus = `MISMATCH: Duplicate unique value (Id=${duplicateRow.Id})`;
        }
      }

      comparisonRows.push({
        PayloadKey: key,
        MatchedInternalName: fieldDef.InternalName,
        SchemaType: fieldDef.TypeAsString,
        SentValue: typeof val === 'object' ? JSON.stringify(val) : val,
        SentJSType: typeof val,
        EnforceUnique: Boolean(fieldDef.EnforceUniqueValues),
        Status: rowStatus
      });
    }

    // Check any Required writable columns missing from payload
    const systemRequiredIgnore = ['ContentType', 'Attachments'];
    for (let i = 0; i < writableFields.length; i++) {
      const f = writableFields[i];
      if (!f.Required || systemRequiredIgnore.indexOf(f.InternalName) !== -1) continue;
      const expectedKey = (f.TypeAsString === 'User' || f.TypeAsString === 'UserMulti' || f.TypeAsString === 'Lookup')
        ? `${f.InternalName}Id`
        : f.InternalName;
      const val = payloadBody[expectedKey];
      if (val === undefined || val === null || val === '') {
        mismatches.push(`Required SharePoint column '${f.InternalName}' (${f.Title}, type ${f.TypeAsString}) is missing or empty in payload.`);
        comparisonRows.push({
          PayloadKey: `(missing) ${expectedKey}`,
          MatchedInternalName: f.InternalName,
          SchemaType: f.TypeAsString,
          SentValue: val,
          SentJSType: typeof val,
          EnforceUnique: Boolean(f.EnforceUniqueValues),
          Status: 'MISMATCH: Required column missing'
        });
      }
    }

    console.log(`[SPService] Field-by-field payload comparison against '${listTitle}':`);
    if (console.table) {
      console.table(comparisonRows);
    } else {
      console.log(comparisonRows);
    }

    if (mismatches.length > 0) {
      const summaryErr = `Schema validation failed for list '${listTitle}':\n- ${mismatches.join('\n- ')}`;
      console.error(`[SPService] ${summaryErr}`);
      throw new Error(summaryErr);
    }
  }

  /**
   * Generates the next unique sequential Claim Reference (CLM-YYYY-####, highest existing + 1)
   * directly from the SharePoint 'Expense' list.
   */
  public async getNextClaimReference(): Promise<string> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const year = new Date().getFullYear();
    const schema = await this.getExpenseListSchema();
    const esc = schema.listTitle.replace(/'/g, "''");

    const claimRefField = this.findMatchingField(schema.fields, ['ClaimReference', 'Claim_x0020_Reference', 'ClaimRef'], ['claim', 'ref']);
    const selectCols = ['Id', 'Title'];
    if (claimRefField && selectCols.indexOf(claimRefField.InternalName) === -1) {
      selectCols.push(claimRefField.InternalName);
    }

    const resp = await this.context.spHttpClient.get(
      `${siteUrl}/_api/web/lists/getByTitle('${esc}')/items?$select=${selectCols.join(',')}&$orderby=Id desc&$top=500`,
      SPHttpClient.configurations.v1
    );

    if (!resp.ok) {
      const errText = await resp.text();
      throw new Error(`Failed to query existing Claim References from '${schema.listTitle}' (HTTP ${resp.status}): ${this.extractSPErrorMessage(errText)}`);
    }

    const json = await resp.json();
    const items: any[] = json.value || (json.d && json.d.results) || [];

    let maxSeq = 0;
    const regex = /^CLM-(\d{4})-(\d+)$/i;
    for (let i = 0; i < items.length; i++) {
      const row = items[i];
      const candidates = [row.Title, claimRefField ? row[claimRefField.InternalName] : undefined];
      for (let j = 0; j < candidates.length; j++) {
        const val = String(candidates[j] || '').trim();
        const m = val.match(regex);
        if (m) {
          const itemYear = parseInt(m[1], 10);
          const itemSeq = parseInt(m[2], 10);
          if (itemYear === year && !isNaN(itemSeq) && itemSeq > maxSeq) {
            maxSeq = itemSeq;
          }
        }
      }
    }

    const nextSeq = maxSeq + 1;
    const padded = nextSeq < 10000 ? ('0000' + nextSeq).slice(-4) : String(nextSeq);
    return `CLM-${year}-${padded}`;
  }

  private async resolveEmployeeUserId(siteUrl: string, rawEmailCandidates: string[]): Promise<number> {
    const cleanSite = siteUrl.replace(/\/$/, '');
    const expanded: string[] = [];
    rawEmailCandidates.forEach(c => {
      const clean = String(c || '').trim();
      if (!clean) return;
      if (expanded.indexOf(clean) === -1) expanded.push(clean);
      if (clean.indexOf('|') === -1 && clean.indexOf('@') !== -1) {
        const claimsLogin = `i:0#.f|membership|${clean}`;
        if (expanded.indexOf(claimsLogin) === -1) expanded.push(claimsLogin);
      }
    });

    const ensureErrors: string[] = [];
    for (let i = 0; i < expanded.length; i++) {
      try {
        const id = await this.ensureUser(expanded[i]);
        if (id && !isNaN(id)) return id;
      } catch (ensureErr: any) {
        ensureErrors.push(`${expanded[i]}: ${ensureErr?.message || ensureErr}`);
      }
    }
    if (ensureErrors.length > 0) {
      console.warn('[SPService] ensureUser warnings before currentUser fallback:', ensureErrors);
    }

    // Final fallback: signed-in SharePoint currentUser
    const curUrl = `${cleanSite}/_api/web/currentUser?$select=Id,Email,LoginName,Title`;
    const curResp = await this.context.spHttpClient.get(curUrl, SPHttpClient.configurations.v1);
    const curText = await curResp.text();
    if (!curResp.ok) {
      throw new Error(
        `Could not resolve SharePoint User ID for Employee field. ensureUser errors: [${ensureErrors.join('; ')}]. GET ${curUrl} returned HTTP ${curResp.status}: ${this.extractSPErrorMessage(curText)}`
      );
    }
    let curData: any = {};
    try {
      curData = curText ? JSON.parse(curText) : {};
    } catch {
      curData = {};
    }
    const uid = curData.Id || (curData.d && curData.d.Id);
    if (uid && !isNaN(Number(uid))) {
      return Number(uid);
    }

    throw new Error(`Could not resolve SharePoint User ID for Employee field (tried: ${rawEmailCandidates.filter(Boolean).join(', ') || 'none'}).`);
  }

  /**
   * Creates a NEW Expense Claim item in the SharePoint 'Expense' list via HTTP POST.
   * Logs schema table, EffectiveBasePermissions, field-by-field audit, request, FULL response body,
   * verifies HTTP 201 Created, and queries the list afterward to confirm item count + Id + Title.
   */
  public async createExpenseClaimInSP(claimPayload: any): Promise<{
    itemId: number;
    itemIds?: number[];
    itemIdByEntryId?: { [entryId: string]: number };
    listTitle: string;
    resolvedTravelId: string | number;
    claimReference: string;
    statusCode: number;
    listItemCount: number;
  }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const expenseSchema = await this.getExpenseListSchema();
    const listTitle = expenseSchema.listTitle;
    const escTitle = listTitle.replace(/'/g, "''");
    const fields = expenseSchema.fields || [];

    // Step 4: Verify current user has Contribute (AddListItems) permission on the list
    await this.checkExpenseListPermissions(siteUrl, listTitle);

    // Probe ExpenseDocs schema only for Travel ID formatting consistency when linkedTravel exists
    let docsSchema: { listId?: string; listTitle?: string; fields: any[]; sampleItems: any[] } | undefined;
    try {
      const folderRelUrl = this.getExpenseDocsFolderRelUrl(siteUrl);
      docsSchema = await this.getListSchemaAndSamples(siteUrl, folderRelUrl, true);
    } catch (docsProbeErr: any) {
      console.warn('[SPService] Non-fatal ExpenseDocs schema probe warning:', docsProbeErr?.message || docsProbeErr);
      docsSchema = undefined;
    }

    const existingUrl = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$top=500&$orderby=Id desc&$select=*`;
    const sampleResp = await this.context.spHttpClient.get(existingUrl, SPHttpClient.configurations.v1);
    const sampleRawText = await sampleResp.text();
    if (!sampleResp.ok) {
      console.error('[SPService] Failed querying existing Expense items:', { url: existingUrl, status: sampleResp.status, body: sampleRawText });
      throw new Error(`Failed querying existing items in '${listTitle}' (HTTP ${sampleResp.status}): ${this.extractSPErrorMessage(sampleRawText)}`);
    }
    let sampleJson: any = {};
    try {
      sampleJson = sampleRawText ? JSON.parse(sampleRawText) : {};
    } catch {
      sampleJson = {};
    }
    const existingItems: any[] = sampleJson.value || (sampleJson.d && sampleJson.d.results) || [];

    // Compute guaranteed unique CLM-YYYY-#### Claim Reference (highest existing + 1)
    let resolvedClaimRef = String(claimPayload.claimReference || '').trim();
    const takenRefs: { [k: string]: boolean } = {};
    let maxSeq = 0;
    const currentYear = new Date().getFullYear();
    existingItems.forEach((row: any) => {
      const t = String(row.Title || '').trim();
      if (t) takenRefs[t.toLowerCase()] = true;
      const m = t.match(/^CLM-(\d{4})-(\d+)$/i);
      if (m && parseInt(m[1], 10) === currentYear) {
        const seq = parseInt(m[2], 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    });

    if (!/^CLM-\d{4}-\d+$/i.test(resolvedClaimRef) || takenRefs[resolvedClaimRef.toLowerCase()]) {
      const nextSeq = maxSeq + 1;
      resolvedClaimRef = `CLM-${currentYear}-${nextSeq < 10000 ? ('0000' + nextSeq).slice(-4) : String(nextSeq)}`;
    }

    const candidateTravelRef = String(
      claimPayload.travelNumber ||
      claimPayload.linkedTravel?.travelReference ||
      claimPayload.linkedTravel?.travelId ||
      ''
    ).trim();

    const hasLinkedTravel = Boolean(candidateTravelRef && candidateTravelRef !== 'N/A');

    let resolvedTravelId: string = '';
    let numericTravelId: number | null = null;
    if (hasLinkedTravel) {
      const consistent = await this.resolveConsistentTravelIdValue(
        claimPayload.linkedTravel?.travelId,
        candidateTravelRef,
        docsSchema,
        { fields, sampleItems: existingItems.slice(0, 5) }
      );
      resolvedTravelId = consistent.value || candidateTravelRef;
      numericTravelId = consistent.numericId;
    }

    console.log('[SPService] Generated Claim Reference & TravelNumber inputs:', {
      existingItemCount: existingItems.length,
      highestSequenceForYear: maxSeq,
      generatedClaimReference: resolvedClaimRef,
      linkedTravelInput: claimPayload.linkedTravel,
      resolvedTravelId,
      numericTravelId
    });

    const body: any = {};

    const matchChoiceExact = (f: any, preferred: string, synonymGroups?: { [key: string]: string[] }): string => {
      const rawPref = String(preferred || '').trim();
      if (!f || (f.TypeAsString !== 'Choice' && f.TypeAsString !== 'MultiChoice') || !Array.isArray(f.Choices) || f.Choices.length === 0) {
        return rawPref;
      }
      const lower = rawPref.toLowerCase();
      // 1. Exact case-insensitive match
      const exact = f.Choices.find((c: string) => String(c).trim().toLowerCase() === lower);
      if (exact) return exact;

      // 2. Synonym lookup if provided
      if (synonymGroups) {
        const groupKeys = Object.keys(synonymGroups);
        for (let g = 0; g < groupKeys.length; g++) {
          const synonyms = synonymGroups[groupKeys[g]].map(s => s.toLowerCase());
          if (lower === groupKeys[g].toLowerCase() || synonyms.indexOf(lower) !== -1) {
            for (let s = 0; s < synonyms.length; s++) {
              const synMatch = f.Choices.find((c: string) => String(c).trim().toLowerCase() === synonyms[s]);
              if (synMatch) return synMatch;
            }
          }
        }
      }

      // 3. Partial substring match
      const partial = f.Choices.find((c: string) => {
        const cl = String(c).trim().toLowerCase();
        return cl.indexOf(lower) !== -1 || lower.indexOf(cl) !== -1;
      });
      if (partial) return partial;

      if (f.FillInChoice) return rawPref;

      throw new Error(
        `Invalid value '${rawPref}' for Choice column '${f.InternalName}'. Allowed SharePoint choices: [${f.Choices.join(', ')}]`
      );
    };

    const assignTyped = (f: any, val: any, synonymGroups?: { [key: string]: string[] }): void => {
      if (!f || val === undefined || val === null || val === '') return;
      const intName = f.InternalName;
      if (f.TypeAsString === 'Number' || f.TypeAsString === 'Currency' || f.TypeAsString === 'Integer') {
        const n = Number(val);
        if (isNaN(n)) {
          throw new Error(`Column '${intName}' expects a number, received '${val}'.`);
        }
        body[intName] = n;
      } else if (f.TypeAsString === 'Lookup') {
        const n = Number(val);
        if (!isNaN(n)) body[`${intName}Id`] = n;
      } else if (f.TypeAsString === 'DateTime') {
        const iso = this.toSharePointIsoDate(val);
        if (!iso) {
          throw new Error(`Column '${intName}' expects a valid Date, received '${val}'.`);
        }
        body[intName] = iso;
      } else if (f.TypeAsString === 'Choice') {
        body[intName] = matchChoiceExact(f, String(val), synonymGroups);
      } else if (f.TypeAsString === 'MultiChoice') {
        body[intName] = { results: [matchChoiceExact(f, String(val), synonymGroups)] };
      } else {
        body[intName] = String(val);
      }
    };

    // 1. Claim Reference -> Title
    body['Title'] = resolvedClaimRef;
    const claimRefField = this.findMatchingField(fields, ['ClaimReference', 'Claim_x0020_Reference', 'ClaimRef'], ['claim', 'ref']);
    if (claimRefField && claimRefField.InternalName !== 'Title') {
      assignTyped(claimRefField, resolvedClaimRef);
    }

    // 2. TravelNumber: Must always be the Request # of the trip (TR-26-27/xxxx), never item ID or TRV-001
    const travelNoToSend = String(
      claimPayload.travelNumber ||
      claimPayload.linkedTravel?.travelReference ||
      resolvedTravelId ||
      ''
    ).trim();

    if (travelNoToSend && travelNoToSend !== 'N/A') {
      const travelNumberField = this.findMatchingField(
        fields,
        ['TravelNumber', 'Travel_x0020_Number', 'TravelNo', 'Travel_x0020_No', 'TravelRequestNo', 'TravelId', 'Travel_x0020_Id'],
        ['travel', 'num']
      );
      if (travelNumberField) {
        assignTyped(travelNumberField, travelNoToSend);
      }
    }

    // 3. Employee (Person column -> EmployeeId in SharePoint REST)
    const employeeField = this.findMatchingField(fields, ['Employee', 'Claimant', 'RequestedBy', 'EmployeeName'], ['employee']);
    const requesterEmail = String(
      claimPayload.claimant?.email ||
      this.context.pageContext?.user?.email ||
      this.context.pageContext?.user?.loginName ||
      ''
    ).trim();

    if (employeeField) {
      if (employeeField.TypeAsString === 'User' || employeeField.TypeAsString === 'UserMulti') {
        const resolvedUserId = await this.resolveEmployeeUserId(siteUrl, [
          requesterEmail,
          this.context.pageContext?.user?.loginName || '',
          this.context.pageContext?.user?.email || ''
        ]);
        if (employeeField.AllowMultipleValues || employeeField.TypeAsString === 'UserMulti') {
          body[`${employeeField.InternalName}Id`] = { results: [resolvedUserId] };
        } else {
          body[`${employeeField.InternalName}Id`] = resolvedUserId;
        }
      } else {
        assignTyped(employeeField, claimPayload.claimant?.name || requesterEmail || 'Employee');
      }
    }

    // 4. RequesterEmail
    const reqEmailField = this.findMatchingField(fields, ['RequesterEmail', 'Requester_x0020_Email', 'EmployeeEmail'], ['requester', 'email']);
    if (reqEmailField && requesterEmail) {
      assignTyped(reqEmailField, requesterEmail);
    }

    // 5. Expense line attributes -> ExpenseType, Amount (number), ExpenseDate, FromLocation, ToLocation, StartDate, EndDate, FoodType, OtherExpenseType, ExpenseNotes
    const expensesList: any[] = Array.isArray(claimPayload.expenses) ? claimPayload.expenses : [];
    const firstExp = expensesList[0] || {};
    const firstMeta = firstExp.meta || {};
    const travelOrLocalExp = expensesList.find(e => e.categoryKey === 'travel' || e.categoryKey === 'local') || firstExp;
    const travelOrLocalMeta = travelOrLocalExp.meta || firstMeta;
    const accomOrPerdiemExp = expensesList.find(e => e.categoryKey === 'accommodation' || e.categoryKey === 'perdiem');
    const accomOrPerdiemMeta = accomOrPerdiemExp ? (accomOrPerdiemExp.meta || {}) : {};
    const foodExp = expensesList.find(e => e.categoryKey === 'perdiem');
    const otherExp = expensesList.find(e => e.categoryKey === 'other');

    const expTypeField = this.findMatchingField(fields, ['ExpenseType', 'Expense_x0020_Type', 'Category'], ['expense', 'type']);
    const amountField = this.findMatchingField(fields, ['Amount', 'TotalAmount', 'TotalClaimAmount', 'Cost', 'Total_x0020_Amount']);
    const dateField = this.findMatchingField(fields, ['ExpenseDate', 'Expense_x0020_Date', 'Date'], ['expense', 'date']);
    const fromField = this.findMatchingField(fields, ['FromLocation', 'From_x0020_Location', 'From', 'Origin']);
    const toField = this.findMatchingField(fields, ['ToLocation', 'To_x0020_Location', 'To', 'Destination']);
    const checkInDateField = this.findMatchingField(fields, ['CheckInDate', 'Check_x0020_In_x0020_Date', 'CheckIn'], ['check', 'in']);
    const checkOutDateField = this.findMatchingField(fields, ['CheckOutDate', 'Check_x0020_Out_x0020_Date', 'CheckOut'], ['check', 'out']);
    const startDateField = this.findMatchingField(fields, ['StartDate', 'Start_x0020_Date'], ['start', 'date']);
    const endDateField = this.findMatchingField(fields, ['EndDate', 'End_x0020_Date'], ['end', 'date']);
    const modeField = this.findMatchingField(fields, ['ModeOfTransport', 'Mode_x0020_of_x0020_Transport', 'ModeOfTransp', 'TransportMode']);
    const classField = this.findMatchingField(fields, ['TravelClass', 'Class_x0020_Category', 'Class', 'Category']);
    const invoiceField = this.findMatchingField(fields, ['InvoiceNumber', 'Invoice_x0020_Number', 'InvoiceNo', 'Invoice'], ['invoice']);
    const merchantField = this.findMatchingField(fields, ['Merchant', 'MerchantName', 'Vendor', 'VendorName', 'Restaurant'], ['merchant']);
    const hotelField = this.findMatchingField(fields, ['HotelName', 'Hotel_x0020_Name', 'Hotel'], ['hotel']);
    const foodTypeField = this.findMatchingField(fields, ['FoodType', 'Food_x0020_Type', 'PerDiemType'], ['food', 'type']);
    const otherTypeField = this.findMatchingField(fields, ['OtherExpenseType', 'Other_x0020_Expense_x0020_Type', 'OtherType'], ['other', 'type']);
    const notesField = this.findMatchingField(fields, ['ExpenseNotes', 'Expense_x0020_Notes', 'Notes', 'Details', 'Description', 'Remarks'], ['expense', 'note']);
    const auditTrailField = this.findMatchingField(fields, ['AuditTrail', 'Audit_x0020_Trail'], ['audit', 'trail']);
    const claimStatusField = this.findMatchingField(fields, ['ClaimStatus', 'Claim_x0020_Status', 'Status', 'ApprovalStatus'], ['claim', 'status']);
    const isNotifyRowField = this.findMatchingField(fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
    if (!isNotifyRowField) {
      throw new Error(
        `SharePoint list '${listTitle}' is missing the required 'IsNotifyRow' (Yes/No) column. Cannot save expense claim without it.`
      );
    }

    const expenseTypeSynonyms: { [key: string]: string[] } = {
      'Travelling Expenses': ['Travelling Expenses', 'Travel', 'Travel Expenses', 'Travelling', 'Air / Rail / Bus'],
      'Local Conveyance': ['Local Conveyance', 'Local Travel', 'Conveyance', 'Cab / Auto'],
      'Accommodation': ['Accommodation', 'Hotel', 'Lodging', 'Stay'],
      'Food / Per Diem': ['Food / Per Diem', 'Food', 'Per Diem', 'Meals', 'Food & Per Diem'],
      'Other Expenses': ['Other Expenses', 'Other', 'Miscellaneous', 'Others']
    };

    if (expTypeField) {
      assignTyped(expTypeField, firstExp.category || 'Other Expenses', expenseTypeSynonyms);
    }

    const rawAmount = claimPayload.financials?.totalClaim !== undefined
      ? claimPayload.financials.totalClaim
      : expensesList.reduce((sum: number, e: any) => sum + Number(e.amount || 0), 0);
    const numericAmount = Number(rawAmount);
    if (isNaN(numericAmount) || numericAmount <= 0) {
      throw new Error(`Invalid Amount '${rawAmount}'. Amount must be a positive number.`);
    }
    if (amountField) {
      body[amountField.InternalName] = numericAmount;
    }

    const primaryDate =
      firstExp.date ||
      firstMeta.travelDate ||
      firstMeta.localDate ||
      firstMeta.checkIn ||
      firstMeta.startDate ||
      firstMeta.date ||
      claimPayload.submissionDate;
    if (dateField && primaryDate) {
      assignTyped(dateField, primaryDate);
    }

    const fromLocationVal = travelOrLocalMeta.origin || travelOrLocalMeta.from || firstMeta.hotel || '';
    if (fromField && fromLocationVal) {
      assignTyped(fromField, fromLocationVal);
    }

    const toLocationVal =
      travelOrLocalMeta.destination ||
      travelOrLocalMeta.to ||
      (claimPayload.linkedTravel?.destination && claimPayload.linkedTravel.destination !== 'N/A' ? claimPayload.linkedTravel.destination : '') ||
      '';
    if (toField && toLocationVal) {
      assignTyped(toField, toLocationVal);
    }

    const startDateVal = accomOrPerdiemMeta.checkIn || accomOrPerdiemMeta.startDate || '';
    if (startDateField && startDateVal) {
      assignTyped(startDateField, startDateVal);
    }

    const endDateVal = accomOrPerdiemMeta.checkOut || accomOrPerdiemMeta.endDate || '';
    if (endDateField && endDateVal) {
      assignTyped(endDateField, endDateVal);
    }

    if (modeField && travelOrLocalMeta.mode) {
      assignTyped(modeField, travelOrLocalMeta.mode);
    }

    if (foodTypeField && foodExp && foodExp.meta && foodExp.meta.type) {
      assignTyped(foodTypeField, foodExp.meta.type);
    }

    if (otherTypeField && otherExp && otherExp.meta && otherExp.meta.type) {
      assignTyped(otherTypeField, otherExp.meta.type);
    }

    if (notesField) {
      const notesSummary = expensesList.length > 0
        ? expensesList
          .map((e: any) => `${e.category}: ${e.details} (${claimPayload.financials?.currency || 'INR'} ${Number(e.amount || 0).toFixed(2)})`)
          .join(' | ')
        : '';
      if (notesSummary) {
        assignTyped(notesField, notesSummary);
      }
    }

    // 6. ClaimStatus = "Pending Travel Desk"
    if (claimStatusField) {
      const initialClaimStatus = String(claimPayload.status || 'Pending Travel Desk').trim() || 'Pending Travel Desk';
      assignTyped(claimStatusField, initialClaimStatus, {
        'Pending Travel Desk': ['Pending Travel Desk', 'Pending Travel Approval', 'Submitted', 'Pending']
      });
    }

    // 7. Persist initial AuditTrail JSON if column exists (records submitter role for RM/PM routing)
    if (auditTrailField && claimPayload.auditTrail) {
      assignTyped(auditTrailField, String(claimPayload.auditTrail));
    }

    // Build per-entry row payloads (1 SharePoint row per expense item sharing the same Title / CLM-YYYY-####)
    const rowsToCreate = expensesList.length > 0 ? expensesList : [firstExp];
    const baseBody: any = { ...body };
    // Strip all category-specific columns from baseBody so rows never bleed fields across categories
    [
      expTypeField,
      amountField,
      dateField,
      fromField,
      toField,
      checkInDateField,
      checkOutDateField,
      startDateField,
      endDateField,
      modeField,
      classField,
      invoiceField,
      merchantField,
      hotelField,
      foodTypeField,
      otherTypeField,
      notesField
    ].forEach(f => {
      if (f && f.InternalName && baseBody[f.InternalName] !== undefined) {
        delete baseBody[f.InternalName];
      }
    });

    const buildEntryBody = (entry: any, isSingleFallback: boolean): any => {
      if (isSingleFallback) return { ...body };
      const entryBody: any = { ...baseBody };
      const eMeta = entry.meta || {};
      const catKey = String(entry.categoryKey || '').toLowerCase();
      const catLabel = String(entry.category || '').toLowerCase();
      const isTravelOrLocal =
        catKey === 'travel' ||
        catKey === 'local' ||
        catLabel.indexOf('travel') !== -1 ||
        catLabel.indexOf('conveyance') !== -1;
      const isAccommodation = catKey === 'accommodation' || catLabel.indexOf('accommodation') !== -1;
      const isFood = catKey === 'perdiem' || catLabel.indexOf('food') !== -1 || catLabel.indexOf('per diem') !== -1;
      const isOther = catKey === 'other' || (!isTravelOrLocal && !isAccommodation && !isFood);

      const assignOn = (target: any, field: any, rawVal: any, synonyms?: { [key: string]: string[] }): void => {
        if (!field || rawVal === undefined || rawVal === null || rawVal === '') return;
        const typeStr = String(field.TypeAsString || '');
        if (typeStr === 'Choice' || typeStr === 'MultiChoice') {
          const choices: string[] = Array.isArray(field.Choices) ? field.Choices : [];
          let resolvedVal = String(rawVal);
          if (choices.length > 0) {
            const candidates = (synonyms && synonyms[resolvedVal]) ? synonyms[resolvedVal] : [resolvedVal];
            let matched: string | undefined;
            for (let c = 0; c < candidates.length && !matched; c++) {
              const cand = candidates[c].toLowerCase();
              matched = choices.find(ch => String(ch).toLowerCase() === cand);
            }
            if (matched) resolvedVal = matched;
            else if (!field.FillInChoice) return;
          }
          target[field.InternalName] = typeStr === 'MultiChoice' ? { results: [resolvedVal] } : resolvedVal;
        } else if (typeStr === 'DateTime') {
          const d = new Date(rawVal);
          if (!isNaN(d.getTime())) target[field.InternalName] = d.toISOString();
        } else if (typeStr === 'Number' || typeStr === 'Currency') {
          const n = Number(rawVal);
          if (!isNaN(n)) target[field.InternalName] = n;
        } else {
          target[field.InternalName] = String(rawVal);
        }
      };

      if (expTypeField) {
        assignOn(entryBody, expTypeField, entry.category || 'Other Expenses', expenseTypeSynonyms);
      }
      const entryAmt = Number(entry.amount || 0);
      if (amountField && !isNaN(entryAmt) && entryAmt > 0) {
        entryBody[amountField.InternalName] = entryAmt;
      }
      const eDate =
        entry.date ||
        eMeta.travelDate ||
        eMeta.localDate ||
        eMeta.checkIn ||
        eMeta.startDate ||
        eMeta.billDate ||
        eMeta.date ||
        claimPayload.submissionDate;
      if (dateField && eDate) assignOn(entryBody, dateField, eDate);

      if (isTravelOrLocal) {
        const eFrom = eMeta.origin || eMeta.from || '';
        const eTo = eMeta.destination || eMeta.to || '';
        if (fromField && eFrom) assignOn(entryBody, fromField, eFrom);
        if (toField && eTo) assignOn(entryBody, toField, eTo);
        if (modeField && eMeta.mode) assignOn(entryBody, modeField, eMeta.mode);
        if (classField && (eMeta.travelClass || eMeta.class)) {
          assignOn(entryBody, classField, eMeta.travelClass || eMeta.class);
        }
      } else if (isAccommodation) {
        if (fromField && (eMeta.location || eMeta.hotel)) {
          assignOn(entryBody, fromField, eMeta.location || eMeta.hotel);
        }
        if (hotelField && eMeta.hotel) assignOn(entryBody, hotelField, eMeta.hotel);
        if (checkInDateField && eMeta.checkIn) {
          assignOn(entryBody, checkInDateField, eMeta.checkIn);
        } else if (startDateField && eMeta.checkIn) {
          assignOn(entryBody, startDateField, eMeta.checkIn);
        }
        if (checkOutDateField && eMeta.checkOut) {
          assignOn(entryBody, checkOutDateField, eMeta.checkOut);
        } else if (endDateField && eMeta.checkOut) {
          assignOn(entryBody, endDateField, eMeta.checkOut);
        }
      } else if (isFood) {
        if (foodTypeField && eMeta.type) assignOn(entryBody, foodTypeField, eMeta.type);
        if (startDateField && eMeta.startDate) assignOn(entryBody, startDateField, eMeta.startDate);
        if (endDateField && eMeta.endDate) assignOn(entryBody, endDateField, eMeta.endDate);
      } else if (isOther) {
        if (otherTypeField && eMeta.type) assignOn(entryBody, otherTypeField, eMeta.type);
      }

      if (invoiceField && eMeta.invoice) {
        assignOn(entryBody, invoiceField, eMeta.invoice);
      }
      if (isAccommodation) {
        if (hotelField && eMeta.hotel) assignOn(entryBody, hotelField, eMeta.hotel);
        if (merchantField && eMeta.hotel && merchantField.InternalName !== hotelField?.InternalName) {
          assignOn(entryBody, merchantField, eMeta.hotel);
        }
      } else {
        const eMerchant = isFood
          ? (eMeta.restaurant || eMeta.merchant || '')
          : (eMeta.merchant || '');
        if (merchantField && eMerchant) {
          assignOn(entryBody, merchantField, eMerchant);
        }
      }
      if (notesField) {
        const entryNote = `${entry.category || 'Expense'}: ${entry.details || ''} (${claimPayload.financials?.currency || 'INR'} ${entryAmt.toFixed(2)})`;
        assignOn(entryBody, notesField, entryNote);
      }
      return entryBody;
    };

    const formatNotifyVal = (flag: boolean): boolean | string => {
      const t = String(isNotifyRowField.TypeAsString || '').toLowerCase();
      if (t === 'boolean') return flag;
      if (t === 'choice' && Array.isArray(isNotifyRowField.Choices) && isNotifyRowField.Choices.length > 0) {
        const hit = isNotifyRowField.Choices.find((c: string) => {
          const l = String(c).trim().toLowerCase();
          return flag ? (l === 'yes' || l === 'true' || l === '1') : (l === 'no' || l === 'false' || l === '0');
        });
        if (hit) return hit;
      }
      return flag ? 'Yes' : 'No';
    };

    const firstRowBody = rowsToCreate.length > 0 ? buildEntryBody(rowsToCreate[0], false) : body;
    // Set IsNotifyRow = true ONLY on the last row, false on all earlier rows
    firstRowBody[isNotifyRowField.InternalName] = formatNotifyVal(rowsToCreate.length <= 1);

    // Step 2: Field-by-field comparison against live SharePoint schema before sending POST
    this.auditPayloadAgainstSchema(listTitle, fields, firstRowBody, existingItems);

    // Step 1 & 4: POST new item to SharePoint list (NEVER PATCH/MERGE/PUT) with Request Digest & SPHttpClient.configurations.v1
    const postUrl = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items`;
    const digest = await this.getRequestDigest(siteUrl);
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata'
    };
    if (digest) {
      headers['X-RequestDigest'] = digest;
    }

    console.log('[SPService] SharePoint Expense POST Request:', {
      method: 'POST',
      url: postUrl,
      hasRequestDigest: Boolean(digest),
      totalEntries: rowsToCreate.length,
      body: firstRowBody
    });

    const postResp = await this.context.spHttpClient.post(postUrl, SPHttpClient.configurations.v1, {
      body: JSON.stringify(firstRowBody),
      headers
    });

    const respText = await postResp.text();
    console.log('[SPService] SharePoint Expense POST Response:', {
      method: 'POST',
      url: postUrl,
      status: postResp.status,
      statusText: postResp.statusText,
      responseBody: respText
    });

    let created: any = null;
    try {
      created = respText ? JSON.parse(respText) : null;
    } catch {
      created = null;
    }

    if (postResp.status !== 201) {
      const errDetail = this.extractSPErrorMessage(respText);
      const errMsg = `SharePoint POST to '${listTitle}' failed (HTTP ${postResp.status}): ${errDetail}`;
      console.error(`[SPService] ${errMsg}`, { method: 'POST', postUrl, payload: body, status: postResp.status, responseBody: respText });
      throw new Error(errMsg);
    }

    const itemId = created ? (created.Id || created.ID) : undefined;
    if (!itemId) {
      const missingIdMsg = `SharePoint POST to '${listTitle}' returned HTTP ${postResp.status} without a created item Id.`;
      console.error(`[SPService] ${missingIdMsg}`, { postUrl, responseBody: respText });
      throw new Error(missingIdMsg);
    }

    const createdItemIds: number[] = [Number(itemId)];
    const itemIdByEntryId: { [entryId: string]: number } = {};
    if (rowsToCreate[0]?.id) {
      itemIdByEntryId[String(rowsToCreate[0].id)] = Number(itemId);
    }

    // Create additional rows under the same Claim Reference (Title) sequentially (no Promise.all).
    // If any row fails, roll back all previously created rows so retries cannot create duplicates.
    try {
      for (let r = 1; r < rowsToCreate.length; r++) {
        const entry = rowsToCreate[r];
        const entryBody = buildEntryBody(entry, false);
        const isLastRow = r === rowsToCreate.length - 1;
        entryBody[isNotifyRowField.InternalName] = formatNotifyVal(isLastRow);

        const extraResp = await this.context.spHttpClient.post(postUrl, SPHttpClient.configurations.v1, {
          body: JSON.stringify(entryBody),
          headers
        });
        const extraText = await extraResp.text();
        if (extraResp.status !== 201) {
          throw new Error(
            `SharePoint POST for entry #${r + 1} (${entry.category || 'Expense'}) failed (HTTP ${extraResp.status}): ${this.extractSPErrorMessage(extraText)}`
          );
        }
        let extraCreated: any = null;
        try {
          extraCreated = extraText ? JSON.parse(extraText) : null;
        } catch {
          extraCreated = null;
        }
        const extraId = extraCreated ? (extraCreated.Id || extraCreated.ID) : undefined;
        if (extraId) {
          createdItemIds.push(Number(extraId));
          if (entry?.id) {
            itemIdByEntryId[String(entry.id)] = Number(extraId);
          }
        }
      }
    } catch (createErr: any) {
      // Roll back every row created so far (reverse order) and do not leave partial/notify rows behind
      const delHeaders: { [key: string]: string } = {
        'Accept': 'application/json;odata=nometadata',
        'odata-version': '',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      };
      if (digest) delHeaders['X-RequestDigest'] = digest;

      const rollbackErrors: string[] = [];
      for (let d = createdItemIds.length - 1; d >= 0; d--) {
        const delId = createdItemIds[d];
        try {
          const delResp = await this.context.spHttpClient.post(
            `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${delId})`,
            SPHttpClient.configurations.v1,
            { headers: delHeaders }
          );
          if (!delResp.ok) {
            rollbackErrors.push(`item #${delId} (HTTP ${delResp.status})`);
          }
        } catch (rbErr: any) {
          rollbackErrors.push(`item #${delId} (${rbErr?.message || rbErr})`);
        }
      }
      const rbNote = rollbackErrors.length > 0
        ? ` Rollback warning: ${rollbackErrors.join('; ')}.`
        : ' All previously saved rows were rolled back so you can safely retry.';
      throw new Error(`Expense claim save failed: ${createErr?.message || createErr}.${rbNote}`);
    }

    // Step 5: Query list after POST to verify total item count & new item's Id + Title
    let listItemCount = existingItems.length + 1;
    let verifiedTitle = resolvedClaimRef;
    try {
      const verifyResp = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=Id,Title&$orderby=Id desc&$top=500`,
        SPHttpClient.configurations.v1
      );
      if (verifyResp.ok) {
        const verifyJson = await verifyResp.json();
        const verifyRows: any[] = verifyJson.value || (verifyJson.d && verifyJson.d.results) || [];
        listItemCount = verifyRows.length;
        const foundCreated = verifyRows.find((r: any) => Number(r.Id) === Number(itemId));
        if (foundCreated && foundCreated.Title) {
          verifiedTitle = foundCreated.Title;
        }
      }
    } catch {
      // non-fatal post-create count verification
    }

    console.log('[SPService] Verified HTTP 201 Created in Expense list:', {
      listTitle,
      createdId: Number(itemId),
      createdTitle: verifiedTitle,
      travelNumber: resolvedTravelId,
      totalListItemCount: listItemCount
    });

    return {
      itemId: Number(itemId),
      itemIds: createdItemIds,
      itemIdByEntryId,
      listTitle,
      resolvedTravelId,
      claimReference: verifiedTitle,
      statusCode: postResp.status,
      listItemCount
    };
  }

  /**
   * Retrieves Expense Claims from the SharePoint 'Expense' list (with fallback to 'Expense Claims')
   * and matches supporting PDF/image files from the ExpenseDocs document library by Travel ID.
   */
  public async getExpenseClaims(): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const candidates = ['Expense', 'Expense Claims', 'ExpenseClaims'];

    let expenseDocs: Array<{
      name: string;
      size: number;
      type: string;
      serverRelativeUrl: string;
      url: string;
      travelIdKeys: string[];
      claimReference?: string;
      expenseItemId?: string | number;
    }> & { httpStatus?: number; errorMessage?: string } = [];
    let docsHttpStatus = 200;
    let docsHttpError: string | undefined = undefined;
    try {
      expenseDocs = await this.getExpenseDocsFiles();
      docsHttpStatus = expenseDocs.httpStatus || 200;
      docsHttpError = expenseDocs.errorMessage;
      if (docsHttpStatus !== 200) {
        console.error('[SPService] getExpenseClaims: ExpenseDocs query returned non-OK status:', {
          status: docsHttpStatus,
          error: docsHttpError
        });
      }
    } catch (docErr: any) {
      docsHttpStatus = docErr?.status || 500;
      docsHttpError = docErr?.message || String(docErr);
      console.error('[SPService] getExpenseClaims: Could not fetch ExpenseDocs files:', docErr);
    }

    for (let i = 0; i < candidates.length; i++) {
      const listTitle = candidates[i];
      try {
        const logNonOk = async (reqUrl: string, resp: SPHttpClientResponse): Promise<void> => {
          const respText = await resp.text().catch(() => '');
          console.error('[SPService] getExpenseClaims non-OK response:', {
            url: reqUrl,
            status: resp.status,
            responseText: respText
          });
        };

        let url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,Employee/Title,Employee/EMail,Author/Title,Author/EMail,AttachmentFiles&$expand=Employee,Author,AttachmentFiles&$orderby=Created desc&$top=500`;
        let response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        if (!response.ok) {
          await logNonOk(url, response);
          url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,Author/Title,Author/EMail,AttachmentFiles&$expand=Author,AttachmentFiles&$orderby=Created desc&$top=500`;
          response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        }
        if (!response.ok) {
          await logNonOk(url, response);
          url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,AttachmentFiles&$expand=AttachmentFiles&$orderby=Created desc&$top=500`;
          response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        }
        if (!response.ok) {
          await logNonOk(url, response);
          url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*&$orderby=Created desc&$top=500`;
          response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        }
        if (!response.ok) {
          await logNonOk(url, response);
        }

        if (response.ok) {
          const data = await response.json();
          const items = data.value || (data.d && data.d.results) || [];
          console.log(`[SPService] Successfully fetched ${items.length} items from SharePoint list '${listTitle}'`);

          return await Promise.all(items.map(async (item: any) => {
            const rawRef = item.ClaimReference || item.Claim_x0020_Reference || item.ClaimRef || item.Title || `CLM-2026-${('000' + item.Id).slice(-4)}`;
            const expenseType = item.ExpenseType || item.Expense_x0020_Type || item.Category || 'General';
            const amount = Number(item.Amount !== undefined ? item.Amount : (item.Cost || item.TotalAmount || item.TotalClaimAmount || 0));
            const empName = item.Employee
              ? (typeof item.Employee === 'object' ? item.Employee.Title || item.Employee.EMail : String(item.Employee))
              : (item.Author ? item.Author.Title : 'Employee');
            const empEmail = item.RequesterEmail ||
              ((item.Employee && typeof item.Employee === 'object' && item.Employee.EMail) ? item.Employee.EMail : '') ||
              (item.Author ? item.Author.EMail : '');
            const expDate = item.ExpenseDate || item.Expense_x0020_Date || (item.Created ? new Date(item.Created).toLocaleDateString('en-GB') : '');
            const checkIn = item.CheckInDate || '';
            const checkOut = item.CheckOutDate || '';
            const startDate = item.StartDate || '';
            const endDate = item.EndDate || '';
            const fromLoc = item.FromLocation || item.From || '';
            const toLoc = item.ToLocation || item.To || '';
            const mode = item.ModeOfTransport || item.ModeOfTransp || '';

            const rawTravelNumber =
              item.TravelNumber ||
              item.Travel_x0020_Number ||
              item.TravelNo ||
              item.Travel_x0020_No ||
              item.TravelId ||
              item.Travel_x0020_Id ||
              item.Travel_x0020_ID ||
              item.TravelRequestId ||
              item.TravelRequestNo ||
              '';
            const rawTravelRef =
              item.TravelRequestNo ||
              item.TravelReference ||
              item.Travel_x0020_Reference ||
              item.TravelRef ||
              rawTravelNumber ||
              'TR-Linked';

            let status = String(item.ClaimStatus || item.Status || item.ApprovalStatus || '').trim();
            if (!status || status.toLowerCase() === 'pending' || status.toLowerCase() === 'request submitted' || status.toLowerCase() === 'submitted') {
              status = 'Pending Travel Desk';
            }

            const mappedBillFile = String(
              item.MappedBillFileName ||
              item.Mapped_x0020_Bill_x0020_File_x0020_Name ||
              item.BillFileName ||
              ''
            ).trim();

            let rawAttachmentFiles: any[] = Array.isArray(item.AttachmentFiles)
              ? item.AttachmentFiles
              : (item.AttachmentFiles && Array.isArray(item.AttachmentFiles.results) ? item.AttachmentFiles.results : []);

            let attQueryStatus: number | undefined = undefined;
            if (rawAttachmentFiles.length === 0 && item.Attachments && item.Id) {
              const attUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${item.Id})/AttachmentFiles`;
              try {
                const attResp = await this.context.spHttpClient.get(
                  attUrl,
                  SPHttpClient.configurations.v1
                );
                if (attResp.ok) {
                  const attJson = await attResp.json();
                  rawAttachmentFiles = attJson.value || (attJson.d && attJson.d.results) || [];
                } else {
                  attQueryStatus = attResp.status;
                  await logNonOk(attUrl, attResp);
                }
              } catch (attErr) {
                console.error('[SPService] getExpenseClaims AttachmentFiles exception:', { url: attUrl, error: attErr });
              }
            }

            const mappedListAttachments = rawAttachmentFiles.map((f: any) => {
              const sRel = f.ServerRelativeUrl || (f.ServerRelativePath && f.ServerRelativePath.DecodedUrl) || '';
              const origin = (typeof window !== 'undefined' && window.location.origin)
                ? window.location.origin.replace(/\/$/, '')
                : (Endpoints.SiteUrl.match(/https?:\/\/[^/]+/)?.[0] || 'https://nestgroup.sharepoint.com');
              let fullUrl = '';
              if (sRel) {
                fullUrl = sRel.startsWith('http') ? sRel : `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`;
                fullUrl = fullUrl.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
              }
              return {
                name: f.FileName || 'Receipt.pdf',
                size: 102400,
                type: f.FileName && f.FileName.toLowerCase().endsWith('.pdf') ? 'application/pdf' : 'image/jpeg',
                serverRelativeUrl: sRel,
                url: fullUrl
              };
            });

            // Match uploaded ExpenseDocs files by Travel ID / Travel Number / Claim Reference / ExpenseIDId (item.Id)
            const matchKeys = [rawTravelNumber, rawTravelRef, rawRef]
              .map(k => String(k || '').trim().toLowerCase())
              .filter(Boolean);
            const itemIdStr = item.Id !== undefined && item.Id !== null ? String(item.Id).trim() : '';
            const matchedDocs = expenseDocs.filter(doc =>
              doc.travelIdKeys.some(tk => matchKeys.indexOf(tk) !== -1) ||
              (doc.claimReference && String(doc.claimReference).trim().toLowerCase() === String(rawRef).trim().toLowerCase()) ||
              (itemIdStr && doc.expenseItemId !== undefined && doc.expenseItemId !== null && String(doc.expenseItemId).trim() === itemIdStr)
            ).map(doc => ({
              name: doc.name,
              size: doc.size,
              type: doc.type,
              serverRelativeUrl: doc.serverRelativeUrl,
              url: doc.url
            }));

            const combinedAttachments: any[] = [...matchedDocs];
            mappedListAttachments.forEach(la => {
              if (!combinedAttachments.some(ca => ca.name === la.name && ca.serverRelativeUrl === la.serverRelativeUrl)) {
                combinedAttachments.push(la);
              }
            });

            // Bills specifically linked to this SharePoint Expense row by ExpenseIDId (preferred)
            const rowSpecificDocs = expenseDocs.filter(
              doc =>
                itemIdStr &&
                doc.expenseItemId !== undefined &&
                doc.expenseItemId !== null &&
                String(doc.expenseItemId).trim() === itemIdStr
            );
            const fallbackBillNames = (
              mappedBillFile
                ? [mappedBillFile]
                : rowSpecificDocs.length > 0
                ? rowSpecificDocs.map(d => d.name)
                : mappedListAttachments.map(a => a.name)
            ).filter(Boolean);
            const resolvedMappedBillName = fallbackBillNames[0] || undefined;

            const merchantVal = String(
              item.Merchant || item.Vendor || item.VendorName || item.Restaurant || item.HotelName || item.Hotel || ''
            ).trim();
            const invoiceVal = String(
              item.InvoiceNumber || item.Invoice_x0020_Number || item.InvoiceNo || item.Invoice || ''
            ).trim();
            const expTypeLower = String(expenseType || '').toLowerCase();
            const resolvedCategoryKey =
              expTypeLower.indexOf('local') !== -1 || expTypeLower.indexOf('conveyance') !== -1
                ? 'local'
                : expTypeLower.indexOf('travel') !== -1
                ? 'travel'
                : expTypeLower.indexOf('accommodation') !== -1 || expTypeLower.indexOf('hotel') !== -1
                ? 'accommodation'
                : expTypeLower.indexOf('food') !== -1 || expTypeLower.indexOf('per diem') !== -1
                ? 'perdiem'
                : 'other';

            return {
              id: item.Id,
              spListTitle: listTitle,
              claimReference: String(rawRef).trim(),
              submissionDate: item.Created || new Date().toISOString(),
              status,
              attachmentLoadStatus: combinedAttachments.length > 0 ? 200 : (attQueryStatus || docsHttpStatus),
              attachmentLoadError: combinedAttachments.length > 0 ? undefined : docsHttpError,
              claimant: {
                name: empName,
                email: empEmail,
                department: item.Department || ''
              },
              linkedTravel: {
                travelId: String(rawTravelNumber || item.Id),
                travelReference: String(rawTravelRef),
                destination: toLoc || fromLoc || 'Corporate Travel',
                purpose: item.Purpose || expenseType,
                currency: item.Currency || 'INR'
              },
              expenseType,
              expenseDate: expDate,
              fromLocation: fromLoc,
              toLocation: toLoc,
              modeOfTransport: mode,
              checkInDate: checkIn,
              checkOutDate: checkOut,
              raisedMode: item.RaisedMode || item.Raised_x0020_Mode || undefined,
              onBehalfEmployee: item.OnBehalfEmployee || item.On_x0020_Behalf_x0020_Employee || undefined,
              groupEmployees: item.GroupEmployees || item.Group_x0020_Employees || undefined,
              auditTrail: item.AuditTrail || item.Audit_x0020_Trail || undefined,
              settlementStatus: item.SettlementStatus || item.Settlement_x0020_Status || undefined,
              expenses: [
                {
                  id: `exp-${item.Id}`,
                  category: expenseType,
                  categoryKey: resolvedCategoryKey,
                  details: item.ExpenseNotes || item.Details || item.Description || `${expenseType}${fromLoc && toLoc ? ` (${fromLoc} to ${toLoc})` : ''}${checkIn ? ` [${checkIn} to ${checkOut}]` : ''}`,
                  amount: amount,
                  date: expDate,
                  mappedBillFileName: resolvedMappedBillName,
                  meta: {
                    ...(merchantVal ? { merchant: merchantVal } : {}),
                    ...(invoiceVal ? { invoice: invoiceVal } : {}),
                    ...(resolvedCategoryKey === 'travel' || resolvedCategoryKey === 'local'
                      ? {
                          ...(mode ? { mode } : {}),
                          ...(fromLoc ? { origin: fromLoc } : {}),
                          ...(toLoc ? { destination: toLoc } : {})
                        }
                      : {}),
                    ...(resolvedCategoryKey === 'accommodation'
                      ? {
                          ...(checkIn ? { checkIn } : {}),
                          ...(checkOut ? { checkOut } : {}),
                          ...(merchantVal ? { hotel: merchantVal } : {}),
                          ...(fromLoc ? { location: fromLoc } : {})
                        }
                      : {}),
                    ...(resolvedCategoryKey === 'perdiem'
                      ? {
                          ...(item.FoodType ? { type: item.FoodType } : {}),
                          ...(startDate ? { startDate } : {}),
                          ...(endDate ? { endDate } : {})
                        }
                      : {}),
                    ...(fallbackBillNames.length > 0
                      ? { billFiles: fallbackBillNames, billFile: fallbackBillNames.join(', ') }
                      : {})
                  }
                }
              ],
              financials: {
                totalClaim: amount,
                advanceDeducted: Number(item.AdvanceDeducted || 0),
                netPayable: amount - Number(item.AdvanceDeducted || 0),
                currency: item.Currency || 'INR'
              },
              attachments: combinedAttachments
            };
          }));
        }
      } catch (err) {
        console.warn(`[SPService] Probing list '${listTitle}' failed:`, err);
      }
    }

    return [];
  }

  /**
   * Retrieves all SharePoint item IDs belonging to a Claim Reference (Title).
   */
  public async getItemIdsByClaimReference(
    claimReference: string,
    knownListTitle?: string
  ): Promise<number[]> {
    if (!claimReference || !claimReference.trim()) return [];
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const listTitle = knownListTitle || (await this.getExpenseListSchema()).listTitle;
    const escTitle = listTitle.replace(/'/g, "''");
    const escRef = claimReference.trim().replace(/'/g, "''");

    try {
      const resp = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=Id,Title&$filter=Title eq '${escRef}'&$top=200`,
        SPHttpClient.configurations.v1
      );
      if (!resp.ok) return [];
      const json = await resp.json();
      const rows = json.value || (json.d && json.d.results) || [];
      const ids: number[] = [];
      rows.forEach((r: any) => {
        const idNum = Number(r?.Id);
        if (!isNaN(idNum) && idNum > 0 && ids.indexOf(idNum) === -1) {
          ids.push(idNum);
        }
      });
      return ids;
    } catch {
      return [];
    }
  }

  /**
   * Updates status of an Expense claim in SharePoint list 'Expense'.
   * When multiple rows share the same Title/ClaimReference (multi-row claims),
   * ALL matching rows are updated so no entry is left on a stale status.
   */
  /**
   * Updates status (and optional extra fields in the same MERGE) of an Expense claim in SharePoint.
   * Fetches EVERY row with the same Title (regardless of ExpenseType), guarantees exactly one row
   * has IsNotifyRow = true, updates all non-notify rows sequentially FIRST, and updates the notify
   * row strictly LAST. Rolls back updated rows if any row fails so the notify row is never touched.
   * Never writes LastNotifiedStatus.
   */
  public async updateExpenseClaimStatus(
    itemId: number | string | undefined,
    newStatus: string,
    claimReference?: string,
    extraFields?: Record<string, any>
  ): Promise<{ ok: boolean; itemId: number; itemIds: number[]; listTitle: string; updatedField: string; appliedStatus: string }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const schema = await this.getExpenseListSchema();
    const listTitle = schema.listTitle;
    const escTitle = listTitle.replace(/'/g, "''");

    const isNotifyRowField = this.findMatchingField(schema.fields, ['IsNotifyRow', 'Is_x0020_Notify_x0020_Row']);
    if (!isNotifyRowField) {
      throw new Error(
        `SharePoint list '${listTitle}' is missing the required 'IsNotifyRow' (Yes/No) column. Cannot update claim status safely without it.`
      );
    }
    const notifyCol = isNotifyRowField.InternalName;
    const formatNotifyVal = (flag: boolean): boolean | string => {
      const t = String(isNotifyRowField.TypeAsString || '').toLowerCase();
      if (t === 'boolean') return flag;
      if (t === 'choice' && Array.isArray(isNotifyRowField.Choices) && isNotifyRowField.Choices.length > 0) {
        const hit = isNotifyRowField.Choices.find((c: string) => {
          const l = String(c).trim().toLowerCase();
          return flag ? (l === 'yes' || l === 'true' || l === '1') : (l === 'no' || l === 'false' || l === '0');
        });
        if (hit) return hit;
      }
      return flag ? 'Yes' : 'No';
    };
    const isTruthyNotify = (val: any): boolean => {
      if (val === true) return true;
      const l = String(val || '').trim().toLowerCase();
      return l === 'true' || l === 'yes' || l === '1';
    };

    const statusField = this.findMatchingField(
      schema.fields,
      ['ClaimStatus', 'Claim_x0020_Status', 'Status', 'ApprovalStatus'],
      ['claim', 'status']
    ) || this.findMatchingField(schema.fields, ['Status', 'ApprovalStatus']);

    if (!statusField) {
      throw new Error(
        `SharePoint list '${listTitle}' does not have a ClaimStatus/Status column (available columns: ${schema.fields.map((f: any) => f.InternalName).join(', ')}).`
      );
    }
    const colName = statusField.InternalName;

    const numericId = itemId !== undefined && itemId !== null && !isNaN(Number(itemId)) && Number(itemId) > 0
      ? Number(itemId)
      : 0;

    // Fetch EVERY row sharing the same claim ID (Title), regardless of ExpenseType
    let fetchedRows: Array<{ id: number; prevStatus: any; prevNotify: boolean }> = [];
    if (claimReference && claimReference.trim()) {
      const escRef = claimReference.trim().replace(/'/g, "''");
      const queryUrl = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=Id,Title,${encodeURIComponent(colName)},${encodeURIComponent(notifyCol)}&$filter=Title eq '${escRef}'&$top=200`;
      const qResp = await this.context.spHttpClient.get(queryUrl, SPHttpClient.configurations.v1);
      if (qResp.ok) {
        const qJson = await qResp.json();
        const rows: any[] = qJson.value || (qJson.d && qJson.d.results) || [];
        fetchedRows = rows
          .map(r => ({
            id: Number(r?.Id),
            prevStatus: r?.[colName],
            prevNotify: isTruthyNotify(r?.[notifyCol])
          }))
          .filter(r => !isNaN(r.id) && r.id > 0);
      }
    }

    if (numericId > 0 && !fetchedRows.some(r => r.id === numericId)) {
      const singleResp = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${numericId})?$select=Id,Title,${encodeURIComponent(colName)},${encodeURIComponent(notifyCol)}`,
        SPHttpClient.configurations.v1
      );
      if (singleResp.ok) {
        const r = await singleResp.json();
        const rid = Number(r?.Id);
        if (!isNaN(rid) && rid > 0) {
          fetchedRows.push({
            id: rid,
            prevStatus: r?.[colName],
            prevNotify: isTruthyNotify(r?.[notifyCol])
          });
        }
      }
    }

    if (fetchedRows.length === 0) {
      throw new Error(
        `Claim '${claimReference || itemId || 'Unknown'}' does not exist in SharePoint list '${listTitle}' (only cached locally). Submit a claim to SharePoint first.`
      );
    }

    // Deduplicate and sort by Id ascending
    const uniqueMap: { [id: number]: { id: number; prevStatus: any; prevNotify: boolean } } = {};
    fetchedRows.forEach(r => { uniqueMap[r.id] = r; });
    const sortedRows = Object.keys(uniqueMap)
      .map(k => uniqueMap[Number(k)])
      .sort((a, b) => a.id - b.id);

    // Guarantee EXACTLY ONE notify row: prefer the highest-Id row already marked true; otherwise highest-Id row
    const existingNotifyRows = sortedRows.filter(r => r.prevNotify);
    const notifyRowId =
      existingNotifyRows.length > 0
        ? existingNotifyRows[existingNotifyRows.length - 1].id
        : sortedRows[sortedRows.length - 1].id;

    // Order strictly: all non-notify rows FIRST, the single notify row LAST
    const orderedRows = [
      ...sortedRows.filter(r => r.id !== notifyRowId),
      ...sortedRows.filter(r => r.id === notifyRowId)
    ];

    // Resolve exact Choice value if ClaimStatus/Status is a Choice column
    let valueToWrite = newStatus;
    if ((statusField.TypeAsString === 'Choice' || statusField.TypeAsString === 'MultiChoice') && Array.isArray(statusField.Choices) && statusField.Choices.length > 0) {
      const choices: string[] = statusField.Choices;
      const lower = newStatus.toLowerCase();
      let matched = choices.find(c => String(c).trim().toLowerCase() === lower);

      if (!matched) {
        const synMap: { [k: string]: string[] } = {
          'pending travel desk': ['Pending Travel Desk'],
          'pending finance manager': ['Pending Finance Manager', 'Pending Finance Approval'],
          'pending finance': ['Pending Finance Manager', 'Pending Finance Approval'],
          'pending reporting manager': ['Pending Reporting Manager'],
          'pending purchase admin': ['Pending Purchase Admin'],
          'approved': ['Approved'],
          'settled': ['Settled', 'Paid', 'Expense Claim Settled'],
          'rejected': ['Rejected'],
          'finance approved': ['Finance Approved', 'Approved by Finance', 'Settled', 'Paid', 'Completed'],
          'travel approved': ['Pending Finance Manager', 'Travel Approved', 'Approved by Travel Desk', 'Pending Finance Approval'],
          'rejected by finance': ['Rejected by Finance', 'Finance Rejected', 'Rejected'],
          'rejected by travel desk': ['Rejected by Travel Desk', 'Travel Rejected', 'Rejected']
        };
        const syns = synMap[lower] || [newStatus];
        for (let s = 0; s < syns.length; s++) {
          const hit = choices.find(c => String(c).trim().toLowerCase() === syns[s].toLowerCase());
          if (hit) {
            matched = hit;
            break;
          }
        }
      }

      if (matched) {
        valueToWrite = matched;
      } else if (!statusField.FillInChoice) {
        throw new Error(
          `Status '${newStatus}' is not an allowed Choice on column '${statusField.InternalName}'. Allowed choices: [${choices.join(', ')}]`
        );
      }
    }

    const basePayload: any = {};
    if (extraFields) {
      Object.keys(extraFields).forEach(k => {
        if (k.toLowerCase() !== 'lastnotifiedstatus') {
          const val = extraFields[k];
          basePayload[k] = typeof val === 'boolean' || typeof val === 'number' ? String(val) : val;
        }
      });
    }
    basePayload[colName] = statusField.TypeAsString === 'MultiChoice' ? { results: [valueToWrite] } : valueToWrite;

    const digest = await this.getRequestDigest(siteUrl);
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const updatedBackups: Array<{ id: number; prevStatus: any; prevNotify: boolean }> = [];
    const targetIds = orderedRows.map(r => r.id);

    try {
      for (let i = 0; i < orderedRows.length; i++) {
        const row = orderedRows[i];
        const isNotifyRow = row.id === notifyRowId;
        const rowPayload: any = {
          ...basePayload,
          [notifyCol]: formatNotifyVal(isNotifyRow)
        };

        const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${row.id})`;
        const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
          headers,
          body: JSON.stringify(rowPayload)
        });

        if (!res.ok) {
          const errText = await res.text();
          throw new Error(
            `SharePoint status update failed on item #${row.id} (${colName}='${valueToWrite}') (HTTP ${res.status}): ${this.extractSPErrorMessage(errText)}`
          );
        }
        updatedBackups.push(row);
      }
    } catch (updateErr: any) {
      // Stop immediately (notify row not touched if an earlier row failed) and roll back updated rows
      const rollbackErrors: string[] = [];
      for (let r = updatedBackups.length - 1; r >= 0; r--) {
        const b = updatedBackups[r];
        try {
          const revertBody: any = {
            [colName]: b.prevStatus,
            [notifyCol]: formatNotifyVal(b.prevNotify)
          };
          const rbResp = await this.context.spHttpClient.post(
            `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${b.id})`,
            SPHttpClient.configurations.v1,
            { headers, body: JSON.stringify(revertBody) }
          );
          if (!rbResp.ok) {
            rollbackErrors.push(`item #${b.id} (HTTP ${rbResp.status})`);
          }
        } catch (rbErr: any) {
          rollbackErrors.push(`item #${b.id} (${rbErr?.message || rbErr})`);
        }
      }
      const rbNote =
        rollbackErrors.length > 0
          ? ` Rollback errors: ${rollbackErrors.join('; ')}.`
          : updatedBackups.length > 0
          ? ' Previously updated rows were rolled back.'
          : ' Notify row was not updated.';
      throw new Error(`${updateErr?.message || updateErr}.${rbNote}`);
    }

    console.log(`[SPService] Updated ${targetIds.length} row(s) [${targetIds.join(', ')}] (notify row last: #${notifyRowId}) (${claimReference || ''}) ${colName} to '${valueToWrite}' in '${listTitle}'`);
    return {
      ok: true,
      itemId: targetIds[0],
      itemIds: targetIds,
      listTitle,
      updatedField: colName,
      appliedStatus: valueToWrite
    };
  }
}



