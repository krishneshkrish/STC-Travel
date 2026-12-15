/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable require-atomic-updates */
/* eslint-disable max-lines */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { Endpoints } from '../constants/endpoints';
import { AuthService } from './AuthService';
import { UserRole } from './RoleHelper';
import { CurrencyHelper } from './CurrencyHelper';


export interface ITicketSubmitData {
  Title: string;
  Description: string;
  Category: string;
  Subcategory: string;
  Severity: string;
}

export interface ISharePointTicket {
  Id: number;
  Ticket?: string;
  TicketId?: string;
  TicketID?: string;
  Title?: string;
  Category?: string;
  Subcategory?: string;
  Description?: string;
  Status?: string;
  Severity?: string;
  Created: string;
  Modified: string;
  AttachmentFiles?: Array<{ ServerRelativeUrl: string }>;
  Author?: {
    Title: string;
    EMail: string;
    Department?: string;
    Office?: string;
  };
  AssignedAgent?: {
    Title: string;
    EMail: string;
    Id: number;
  };
  _attachmentUrl?: string;
  ResponseDueTime?: string;
  ResolutionDueTime?: string;
  ResponseTimeRemaining?: string;
  ResolutionTimeRemaining?: string;
  ActualResponseMinute?: string | number;
  ActualResolutionMinutes?: string | number;
}

export interface ISLADetail {
  Id: number;
  Priority: string;
  Description: string;
  ResponseTime: string;
  ResolutionTime: string;
}

export interface ICategory {
  Id: number;
  Title: string;
}

export interface IMasterItem {
  Id: number;
  Title: string;
}

export interface ISubCategory {
  Id: number;
  Title: string;
  CategoryId: number;
  CategoryTitle?: string;
}

export interface ISeverityLevel {
  Id: number;
  Title: string;
}

export interface IMaterialType {
  Id: number;
  Title: string;
}

export interface IRoleConfig {
  Id: number;
  Title: string;
}

export interface IEmailDetail {
  Id: number;
  Title: string;
  RoleId: number;
  RoleTitle?: string;
}

export interface IFAQ {
  Id: number;
  Title: string; // The Question
  Answer: string;
  Category: string;
  Visibility: string;
  Status: string;
  Order?: number;
}

export interface ITravelRequest {
  id: string;
  travelNumber: string; // TravelRequestNo or Title
  title: string;
  requestedBy: string; // RequestedBy
  tripType: string; // TripType
  modeOfTransport: string; // Mode of Transport
  travelClass?: string; // Class/Category
  destination: string; // Destination
  departureDate: string; // DepartureDate
  returnDate: string; // ReturnDate
  purpose: string; // Purpose of Travel
  projectCode?: string; // ProjectCode
  projectName?: string; // Project name
  subproject?: string; // subproject
  department: string; // Department
  du?: string; // DU
  businessUnit?: string; // Buisiness unit
  reportingManager?: string; // Reporting manager
  travelAdvanceRequired: boolean; // Travel Advance Required
  travelArrangedByCompany: boolean; // Travel Arranged by company
  accommodationArrangedByCompany: boolean; // Accomodation arranged by company
  anticipatedCost: number; // Anticipated Travel cost
  forexExchange: string; // Forex exchange
  vendor?: string; // Vendor
  status: string; // Status
  created: string;
  updated: string;
  authorEmail?: string;
  // Aliases for component convenience
  employeeName?: string;
  employeeId?: string;
  designation?: string;
  estimatedCost: number;
  currency: string;
  accommodationRequired?: string;
  advanceRequired?: number;
  advanceAmount?: number;
  bookingDetails?: string;
  origin?: string;
  travelType?: string;
  typeOfTravel?: string; // BRD v1.1: TypeOfTravel ('Business' | 'Deputation')
  totalCost?: number; // BRD v1.1: TotalCost (International only)
  hrDocuments?: string; // BRD v1.1: HRDocuments
  visibleInTravelDesk?: boolean; // BRD v1.1: VisibleInTravelDesk
  originalAnticipatedCost?: number; // BRD v1.1: OriginalAnticipatedCost
  originalAdvanceAmount?: number; // BRD v1.1: OriginalAdvanceAmount
  raisedMode?: string; // BRD v1.1: RaisedMode
  onBehalfEmployee?: string; // BRD v1.1: OnBehalfEmployee
  groupEmployees?: string; // BRD v1.1: GroupEmployees
  auditTrail?: string; // BRD v1.1: AuditTrail
  project?: string;
  justification?: string;
}

export interface ITravelRequestInput {
  title?: string;
  travelRequestNo?: string;
  requestedBy: string;
  tripType: string;
  modeOfTransport: string;
  travelClass?: string;
  destination: string;
  departureDate: string;
  returnDate: string;
  purpose: string;
  projectCode?: string;
  projectName?: string;
  subproject?: string;
  department: string;
  du?: string;
  businessUnit?: string;
  reportingManager?: string;
  travelAdvanceRequired?: boolean;
  advanceAmount?: number;
  travelArrangedByCompany?: boolean;
  accommodationArrangedByCompany?: boolean;
  anticipatedCost: number;
  forexExchange: string;
  vendor?: string;
  status?: string;
  // Aliases for component convenience
  employeeName?: string;
  employeeId?: string;
  designation?: string;
  travelType?: string;
  origin?: string;
  project?: string;
  justification?: string;
  accommodationRequired?: string;
  advanceRequired?: number;
  estimatedCost?: number;
  currency?: string;
}

export interface IProjectData {
  id: string;
  account?: string;
  projectName: string;
  projectCode: string;
  subproject?: string;
  department?: string;
  du?: string;
  businessUnit?: string;
}

export class SPService {
  private context: WebPartContext;
  private static globalFieldTypesCache: { it?: any, nonIT?: any } = {};
  private static assignedAgentFieldNameCache: string | null = null;
  private static slaFieldsCache: {
    priorityField: string;
    descriptionField: string;
    responseTimeField: string;
    resolutionTimeField: string;
  } | null = null;
  private resolvedListTitle: string | null = null;
  private resolvedPurchaseTransactionsListTitle: string | null = null;
  private resolvedPRLookupField: string | null = null;
  private resolvedPTStatusField: string | null = null;
  private resolvedPTCommentsField: string | undefined = undefined;
  private resolvedPTApproverCommentsField: string | undefined = undefined;
  private resolvedPTConversationCommentsField: string | undefined = undefined;
  private resolvedPRConversationsListTitle: string | null = null;
  private resolvedPRConversationsLookupField: string | null = null;
  private resolvedPRConversationsCommentsField: string | null = null;
  private static ticketFieldsCache: {
    hasResponseDueTime: boolean;
    hasResolutionDueTime: boolean;
    hasResponseTimeRemaining: boolean;
    hasResolutionTimeRemaining: boolean;
    hasActualResponseMinute: boolean;
    hasActualResolutionMinutes: boolean;
  } | null = null;
  private resolvedUserLogsFields: { timestamp: string; user: string; role: string; action: string } | null = null;
  private resolvedPurchaseOrderListTitle: string | null = null;
  private resolvedITPurchaseOrderListTitle: string | null = null;
  private resolvedPOFieldMap: any = null;
  private resolvedPOFieldTypes: any = null;
  private resolvedITPOFieldMap: any = null;
  private resolvedITPOFieldTypes: any = null;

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

  private async postItem(url: string, body: any, customHeaders?: { [key: string]: string }): Promise<any> {
    const cleanBody: any = { ...body };
    if (cleanBody.__metadata) {
      delete cleanBody.__metadata;
    }
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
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
      console.error(`Error in postItem to ${url}:`, err);
      throw new Error(`SharePoint Error (${res.status}): ${err}`);
    }
    return res.status !== 204 ? await res.json() : null;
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

  private async deleteItem(url: string): Promise<void> {
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'DELETE'
    };
    const apiIdx = url.indexOf('/_api/');
    if (apiIdx !== -1) {
      const targetSite = url.substring(0, apiIdx);
      const digest = await this.getRequestDigest(targetSite);
      if (digest) {
        headers['X-RequestDigest'] = digest;
      }
    }
    const spOpts: ISPHttpClientOptions = {
      headers: headers
    };
    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!res.ok) throw new Error(await res.text());
  }

  public async checkTicketSlaFields(): Promise<{
    hasResponseDueTime: boolean;
    hasResolutionDueTime: boolean;
    hasResponseTimeRemaining: boolean;
    hasResolutionTimeRemaining: boolean;
    hasActualResponseMinute: boolean;
    hasActualResolutionMinutes: boolean;
  }> {
    if (SPService.ticketFieldsCache) {
      return SPService.ticketFieldsCache;
    }
    try {
      const siteUrl = Endpoints.SiteUrl;
      const listTitle = Endpoints.Lists.Tickets;
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName`;
      const response = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data: { value: Array<{ InternalName: string }> } = await response.json();
        const fields = data.value || [];
        const names = fields.map(f => f.InternalName);
        SPService.ticketFieldsCache = {
          hasResponseDueTime: names.indexOf('ResponseDueTime') !== -1,
          hasResolutionDueTime: names.indexOf('ResolutionDueTime') !== -1,
          hasResponseTimeRemaining: names.indexOf('ResponseTimeRemaining') !== -1,
          hasResolutionTimeRemaining: names.indexOf('ResolutionTimeRemaining') !== -1,
          hasActualResponseMinute: names.indexOf('ActualResponseMinute') !== -1,
          hasActualResolutionMinutes: names.indexOf('ActualResolutionMinutes') !== -1
        };
        console.log("🎫 Detected SLA Fields in Tickets list:", SPService.ticketFieldsCache);
        return SPService.ticketFieldsCache;
      }
    } catch (e) {
      console.error("Error checking SLA fields on Tickets list:", e);
    }
    return {
      hasResponseDueTime: false,
      hasResolutionDueTime: false,
      hasResponseTimeRemaining: false,
      hasResolutionTimeRemaining: false,
      hasActualResponseMinute: false,
      hasActualResolutionMinutes: false
    };
  }

  private async getAssignedAgentFieldName(): Promise<string> {
    if (SPService.assignedAgentFieldNameCache !== null) {
      return SPService.assignedAgentFieldNameCache;
    }

    try {
      const siteUrl = Endpoints.SiteUrl;
      const listTitle = Endpoints.Lists.Tickets;
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title`;
      const response = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data: { value: Array<{ Title: string; InternalName: string }> } = await response.json();
        const fields = data.value || [];
        console.log("🎫 Available fields in IT Tickets list:", fields.map(f => `${f.Title} (${f.InternalName})`));

        for (let i = 0; i < fields.length; i++) {
          if (fields[i].Title === 'Assigned Person') {
            SPService.assignedAgentFieldNameCache = fields[i].InternalName;
            console.log(`Resolved 'Assigned Agent' internal column name to: ${fields[i].InternalName}`);
            return fields[i].InternalName;
          }
        }
      } else {
        const errorText = await response.text();
        console.error("Failed to query Tickets fields, response status:", response.status, errorText);
      }
    } catch (e) {
      console.error("Error finding Assigned Agent field name:", e);
    }

    console.warn("⚠️ Assigned Agent field could not be resolved in SharePoint list. Defaulting to empty string.");
    SPService.assignedAgentFieldNameCache = ''; // Cache the empty string to prevent re-querying
    return '';
  }

  public async createTicket(ticketData: ITicketSubmitData, file: File | undefined): Promise<void> {
    const listTitle = Endpoints.Lists.Tickets;
    const siteUrl = Endpoints.SiteUrl;

    // 1. Create the list item
    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(ticketData)
    };

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error creating ticket: ${errorText}`);
    }

    const createdItem = await response.json();
    const itemId = createdItem.Id;

    // 2. Add the attachment if there is a file
    if (file) {
      await this.uploadAttachment(listTitle, itemId, file);

      // 3. Update the Hyperlink column
      const listUrlName = listTitle.replace(/\s/g, '');
      const attachmentUrl = `${siteUrl}/Lists/${listUrlName}/Attachments/${itemId}/${encodeURIComponent(file.name)}`;

      await this.updateAttachmentLink(listTitle, itemId, attachmentUrl, file.name);
    }
  }

  private async updateAttachmentLink(listTitle: string, itemId: number, url: string, description: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify({
        // SharePoint uses _x0020_ for spaces in column internal names
        Attachment_x0020_Link: {
          Description: description,
          Url: url
        }
      }),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error('Failed to update attachment link column:', errorText);
    }
  }

  /**
   * Fetches the total item count of the 'IT Tickets' list directly from SharePoint list metadata.
   */
  public async getTicketsTotalCount(): Promise<number> {
    try {
      const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
      const listTitle = Endpoints.Lists.Tickets;
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle.replace(/'/g, "''")}')?$select=ItemCount`;
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const count = typeof data.ItemCount === 'number' ? data.ItemCount : (data.d && typeof data.d.ItemCount === 'number' ? data.d.ItemCount : 0);
        if (typeof count === 'number') {
          return count;
        }
      }
    } catch (err) {
      console.warn('[SPService] Failed to fetch IT Tickets list ItemCount:', err);
    }
    return 0;
  }

  public async getUserTickets(filterEmail?: string): Promise<ISharePointTicket[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.Tickets;

    const agentField = await this.getAssignedAgentFieldName();
    const slaFields = await this.checkTicketSlaFields();

    let selectFields = `Id,TicketID,Title,Category,Subcategory,Description,Status,Severity,Created,Modified,Attachments,Author/Title,Author/EMail,Author/Department,Author/Office`;
    if (slaFields.hasResponseDueTime) selectFields += `,ResponseDueTime`;
    if (slaFields.hasResolutionDueTime) selectFields += `,ResolutionDueTime`;
    if (slaFields.hasResponseTimeRemaining) selectFields += `,ResponseTimeRemaining`;
    if (slaFields.hasResolutionTimeRemaining) selectFields += `,ResolutionTimeRemaining`;
    if (slaFields.hasActualResponseMinute) selectFields += `,ActualResponseMinute`;
    if (slaFields.hasActualResolutionMinutes) selectFields += `,ActualResolutionMinutes`;

    let expandFields = `AttachmentFiles,Author`;

    if (agentField) {
      selectFields += `,${agentField}/Title,${agentField}/EMail,${agentField}/Id`;
      expandFields += `,${agentField}`;
    }

    let ticketsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$top=5000&$select=${selectFields}&$expand=${expandFields}&$orderby=Created desc`;

    if (filterEmail) {
      const cleanEmail = filterEmail.replace(/'/g, "''");
      ticketsUrl += `&$filter=Author/EMail eq '${encodeURIComponent(cleanEmail)}'`;
    }

    const ticketsResponse = await this.context.spHttpClient.get(
      ticketsUrl,
      SPHttpClient.configurations.v1
    );

    if (!ticketsResponse.ok) {
      const errorText = await ticketsResponse.text();
      throw new Error(`Error fetching tickets: ${errorText}`);
    }

    const ticketsData = await ticketsResponse.json();

    console.log('📋 Raw SharePoint tickets response:', ticketsData);
    console.log(`✅ Total tickets fetched: ${(ticketsData.value || []).length}`);

    // Map attachment URL from native SharePoint attachment files
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const items = (ticketsData.value || []).map((item: any) => {
      let attachmentUrl: string | undefined = undefined;
      if (item.AttachmentFiles && item.AttachmentFiles.length > 0) {
        // Use the ServerRelativeUrl from the first attachment directly (relative path)
        attachmentUrl = item.AttachmentFiles[0].ServerRelativeUrl;
      }

      // Map dynamic agent field to static name 'AssignedAgent'
      let AssignedAgent = undefined;
      if (agentField) {
        const rawAgent = item[agentField];
        AssignedAgent = rawAgent ? {
          Title: rawAgent.Title || '',
          EMail: rawAgent.EMail || '',
          Id: rawAgent.Id || 0
        } : undefined;
      }

      console.log(`  🎫 Ticket ID: ${item.TicketID || item.Id} | Title: ${item.Title} | Status: ${item.Status} | Severity: ${item.Severity} | Attachment: ${attachmentUrl || 'none'} | Assigned To: ${AssignedAgent ? AssignedAgent.Title : 'None'}`);

      return {
        ...item,
        _attachmentUrl: attachmentUrl,
        AssignedAgent,
        ActualResponseMinute: item.ActualResponseMinute,
        ActualResolutionMinutes: item.ActualResolutionMinutes
      };
    });

    return items;
  }

  public async updateTicket(itemId: number, ticketData: ITicketSubmitData, file: File | undefined): Promise<void> {
    const listTitle = Endpoints.Lists.Tickets;
    const siteUrl = Endpoints.SiteUrl;

    // 1. Update the list item using MERGE
    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(ticketData),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error updating ticket: ${errorText}`);
    }

    // 2. Add the attachment if there is a file
    if (file) {
      await this.uploadAttachment(listTitle, itemId, file);

      // 3. Update the Hyperlink column
      const listUrlName = listTitle.replace(/\s/g, '');
      const attachmentUrl = `${siteUrl}/Lists/${listUrlName}/Attachments/${itemId}/${encodeURIComponent(file.name)}`;

      await this.updateAttachmentLink(listTitle, itemId, attachmentUrl, file.name);
    }
  }

  public async updateTicketStatus(ticketId: number, status: string): Promise<void> {
    const listTitle = Endpoints.Lists.Tickets;
    const siteUrl = Endpoints.SiteUrl;

    // 1. Fetch current status of the ticket from SharePoint for service-level validation
    const getUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${ticketId})?$select=Status`;
    const getResponse = await this.context.spHttpClient.get(
      getUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata'
        }
      }
    );

    if (getResponse.ok) {
      const currentTicket = await getResponse.json();
      const currentStatus = currentTicket.Status;
      const statusOrder = ['New', 'Assigned', 'In Progress', 'Pending', 'Resolved', 'Closed'];
      const currentIndex = statusOrder.indexOf(currentStatus);
      const targetIndex = statusOrder.indexOf(status);

      if (currentIndex !== -1 && targetIndex !== -1 && targetIndex < currentIndex) {
        throw new Error(`Error: Cannot roll back ticket status from "${currentStatus}" to "${status}". Transitions must be forward-only.`);
      }
    }

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${ticketId})`;

    const body = {
      Status: status
    };

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error(`Failed to update ticket status to ${status}:`, errorText);
      throw new Error(`Failed to update ticket status: ${errorText}`);
    }
  }

  public async addTicketTransaction(ticketId: number, status?: string, notes?: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TicketTransactions;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body: any = {
      Title: `Transaction for Ticket #${ticketId}`,
      TicketIdId: ticketId,
      Commands: notes || ''
    };

    if (status) {
      body.Status = status;
    }

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error('Failed to create ticket transaction:', errorText);
      throw new Error(`Failed to create ticket transaction: ${errorText}`);
    }
  }

  public async addPurchaseTransactionComment(prId: number, comment: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const lookupField = await this.getPRLookupFieldName();
    const commentsField = await this.getPTCommentsFieldName() || 'ApproverComments';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    // Determine field type of lookupField
    let isLookup = true;
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;
      const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (fieldsRes.ok) {
        const fieldsData = await fieldsRes.json();
        const f = (fieldsData.value || []).find((field: any) => field.InternalName === lookupField);
        if (f && f.TypeAsString !== 'Lookup') {
          isLookup = false;
        }
      }
    } catch (e) {
      console.warn("Failed to determine lookup field type, assuming Lookup:", e);
    }

    const body: any = {
      Title: `Comment for PR #${prId}`
    };

    body[commentsField] = comment;

    if (isLookup) {
      body[`${lookupField}Id`] = prId;
    } else {
      body[lookupField] = String(prId);
    }

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error(`Failed to add purchase transaction comment:`, errorText);
      throw new Error(`Failed to add comment: ${errorText}`);
    }
  }

  public async getPRConversationsListTitle(): Promise<string> {
    if (this.resolvedPRConversationsListTitle) return this.resolvedPRConversationsListTitle;

    const siteUrl = Endpoints.SiteUrl;
    const defaultTitle = 'PR Conversations';

    try {
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
      const response = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const lists = data.value || [];

        const candidateNames = ['PR Conversations', 'Purchase Request Conversations', 'Purchase Conversations', 'PR Comments', 'Purchase Comments', 'Purchase Request Comments'];
        let found = lists.find((l: any) => 
          candidateNames.some(name => name.toLowerCase() === l.Title.toLowerCase())
        );

        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('conversation') !== -1 ||
            l.Title.toLowerCase().indexOf('comment') !== -1
          );
        }

        if (found) {
          console.log(`✅ [AUTO-RESOLVE] Resolved PR Conversations list title to: '${found.Title}'`);
          this.resolvedPRConversationsListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("⚠️ Failed to auto-resolve PR Conversations list title, using default:", e);
    }

    this.resolvedPRConversationsListTitle = defaultTitle;
    return defaultTitle;
  }

  public async getPRConversationsLookupFieldName(listTitle: string): Promise<string> {
    if (this.resolvedPRConversationsLookupField) return this.resolvedPRConversationsLookupField;

    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const candidates = ['PRNumber', 'PR', 'PRId', 'PurchaseRequestId', 'PurchaseRequest', 'PRLookup'];
        
        let foundField = fields.find((f: any) => 
          f.TypeAsString === 'Lookup' && 
          (f.Title.toLowerCase().indexOf('purchase') !== -1 || f.Title.toLowerCase().indexOf('pr') !== -1)
        );

        if (!foundField) {
          for (const cand of candidates) {
            foundField = fields.find((f: any) => 
              f.Title.toLowerCase() === cand.toLowerCase() || 
              f.InternalName.toLowerCase() === cand.toLowerCase()
            );
            if (foundField) break;
          }
        }

        if (foundField) {
          console.log(`✅ [AUTO-RESOLVE] Resolved PR Conversations Lookup field to: '${foundField.InternalName}'`);
          this.resolvedPRConversationsLookupField = foundField.InternalName;
          return foundField.InternalName;
        }
      }
    } catch (e) {
      console.warn("Failed to auto-resolve PR Conversations lookup field:", e);
    }

    this.resolvedPRConversationsLookupField = 'PRNumber';
    return 'PRNumber';
  }

  public async getPRConversationsCommentsFieldName(listTitle: string): Promise<string> {
    if (this.resolvedPRConversationsCommentsField) return this.resolvedPRConversationsCommentsField;

    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const candidates = ['Comments', 'Comment', 'Message', 'MessageText', 'ApproverComments', 'Commands'];
        for (const cand of candidates) {
          const foundField = fields.find((f: any) => 
            f.Title.toLowerCase() === cand.toLowerCase() || 
            f.InternalName.toLowerCase() === cand.toLowerCase()
          );
          if (foundField) {
            console.log(`✅ [AUTO-RESOLVE] Resolved PR Conversations Comments field to: '${foundField.InternalName}'`);
            this.resolvedPRConversationsCommentsField = foundField.InternalName;
            return foundField.InternalName;
          }
        }
      }
    } catch (e) {
      console.warn("Failed to auto-resolve PR Conversations Comments field:", e);
    }

    this.resolvedPRConversationsCommentsField = 'Comments';
    return 'Comments';
  }

  public async getPTApproverCommentsFieldName(): Promise<string | undefined> {
    if (this.resolvedPTApproverCommentsField !== undefined) return this.resolvedPTApproverCommentsField;

    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const candidateNames = ['Approver Comments', 'ApproverComments', 'Approver_x0020_Comments'];
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (f) {
            const titleLower = f.Title ? f.Title.toLowerCase() : '';
            const internalNameLower = f.InternalName ? f.InternalName.toLowerCase() : '';
            
            if (candidateNames.some(name => name.toLowerCase() === titleLower || name.toLowerCase() === internalNameLower)) {
              console.log(`✅ Resolved PT Approver Comments field to: '${f.InternalName}'`);
              this.resolvedPTApproverCommentsField = f.InternalName;
              return f.InternalName;
            }
          }
        }

        if (fields.some((f: any) => f.InternalName === 'ApproverComments')) {
          this.resolvedPTApproverCommentsField = 'ApproverComments';
          return 'ApproverComments';
        }
      }
    } catch (e) {
      console.warn("Failed to resolve PT Approver Comments field:", e);
    }

    this.resolvedPTApproverCommentsField = 'ApproverComments';
    return 'ApproverComments';
  }

  public async getPTConversationCommentsFieldName(): Promise<string> {
    if (this.resolvedPTConversationCommentsField) return this.resolvedPTConversationCommentsField;

    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const candidateNames = ['comments', 'Comments'];
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (f) {
            const titleLower = f.Title ? f.Title.toLowerCase() : '';
            const internalNameLower = f.InternalName ? f.InternalName.toLowerCase() : '';
            
            if (candidateNames.some(name => name.toLowerCase() === titleLower || name.toLowerCase() === internalNameLower)) {
              console.log(`✅ Resolved PT Conversation Comments field to: '${f.InternalName}'`);
              this.resolvedPTConversationCommentsField = f.InternalName;
              return f.InternalName;
            }
          }
        }
      }
    } catch (e) {
      console.warn("Failed to resolve PT Conversation Comments field:", e);
    }

    this.resolvedPTConversationCommentsField = 'comments';
    return 'comments';
  }

  public async getPRConversations(prId: number): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const lookupField = await this.getPRLookupFieldName();
    const commentsField = await this.getPTConversationCommentsFieldName();

    let isLookup = true;
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;
      const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (fieldsRes.ok) {
        const fieldsData = await fieldsRes.json();
        const f = (fieldsData.value || []).find((field: any) => field.InternalName === lookupField);
        if (f && f.TypeAsString !== 'Lookup') {
          isLookup = false;
        }
      }
    } catch (e) {
      console.warn("Failed to determine lookup field type, assuming Lookup:", e);
    }

    let filter = '';
    if (isLookup) {
      filter = `&$filter=${lookupField}Id eq ${prId}`;
    } else {
      filter = `&$filter=(${lookupField} eq ${prId}) or (${lookupField} eq '${prId}')`;
    }

    const selectFields = ['Id', 'Title', 'Created', 'Author/Title', commentsField];
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${selectFields.join(',')}&$expand=Author${filter}&$orderby=Created asc`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(errorText);
      }
      const data = await response.json();
      return (data.value || [])
        .filter((item: any) => item[commentsField] && item[commentsField].trim() !== '')
        .map((item: any) => {
          return {
            ...item,
            ApproverComments: item[commentsField] || ''
          };
        });
    } catch (e) {
      console.error("Error fetching PR conversations from transactions:", e);
      return [];
    }
  }

  public async addPRConversationComment(prId: number, comment: string): Promise<void> {
    let pr: any = { id: prId };
    try {
      const allPrs = await this.getPurchaseRequests();
      for (let i = 0; i < allPrs.length; i++) {
        if (Number(allPrs[i].id) === prId) {
          pr = allPrs[i];
          break;
        }
      }
    } catch (e) {
      console.warn("Failed to fetch PR details for conversation transaction log:", e);
    }

    await this.addPurchaseTransaction(pr, pr.status || 'Request submitted', comment);
  }

  private async uploadAttachment(listTitle: string, itemId: number, file: File, targetSiteUrl?: string): Promise<void> {
    const siteUrl = targetSiteUrl || Endpoints.SiteUrl;
    const attachmentUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})/AttachmentFiles/add(FileName='${file.name}')`;

    const fileBuffer = await this.getFileBuffer(file);
    const digest = await this.getRequestDigest(siteUrl);

    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=verbose'
    };
    if (digest) {
      headers['X-RequestDigest'] = digest;
    }

    const spOpts: ISPHttpClientOptions = {
      body: fileBuffer,
      headers: headers
    };

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      attachmentUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error(`Failed to upload attachment ${file.name}:`, errorText);
      throw new Error(`Failed to upload attachment: ${errorText}`);
    }
  }

  private getFileBuffer(file: File): Promise<ArrayBuffer> {
    return new Promise((resolve, reject) => {
      const fileReader = new FileReader();
      fileReader.onerror = () => reject(fileReader.error);
      fileReader.onload = () => resolve(fileReader.result as ArrayBuffer);
      fileReader.readAsArrayBuffer(file);
    });
  }

  public async getTicketTransactions(ticketId: string): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TicketTransactions;

    let filter = '';
    const cleanId = ticketId.replace(/Ticket#/gi, '').trim();
    if (/^\d+$/.test(cleanId)) {
      filter = `&$filter=TicketId/Id eq ${cleanId}`;
    }

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,TicketId/Id,TicketId/Title,Status,Commands,Commentedby/Title,Modifiedby/Title,Modifiedon,Author/Title,Editor/Title&$expand=Author,Editor,TicketId,Modifiedby,Commentedby${filter}`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        // Fallback in case of expansion errors (e.g. if custom fields are not Person fields)
        const fallbackUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,TicketId/Id,TicketId/Title,Status,Commands,Commandedby,Modifiedby,Modifiedon,Author/Title,Editor/Title&$expand=Author,Editor,TicketId${filter}`;
        const fallbackResponse = await this.context.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1);
        if (!fallbackResponse.ok) {
          const errText = await fallbackResponse.text();
          throw new Error(errText);
        }
        const data = await fallbackResponse.json();
        return this.filterTransactions(data.value || [], ticketId);
      }
      const data = await response.json();
      return this.filterTransactions(data.value || [], ticketId);
    } catch (error) {
      console.error("Error fetching ticket transactions:", error);
      return [];
    }
  }

  private filterTransactions(items: any[], ticketId: string): any[] {
    console.log("Raw transactions fetched:", items);
    const cleanTicketId = ticketId.replace(/Ticket#/gi, '').trim();
    return items.filter(item => {
      let idVal = '';
      if (item.TicketId) {
        if (typeof item.TicketId === 'object') {
          idVal = String(item.TicketId.Id || '');
        } else {
          idVal = String(item.TicketId);
        }
      }
      if (!idVal) {
        idVal = item.TicketID || item.TicketIdDisplay || '';
      }
      if (!idVal) return false;
      const normalize = (val: string): string => String(val).toLowerCase().replace(/#/g, '').trim();
      return normalize(idVal) === normalize(ticketId) || normalize(idVal) === normalize(cleanTicketId);
    });
  }

  private async getSlaFieldNames(): Promise<{
    priorityField: string;
    descriptionField: string;
    responseTimeField: string;
    resolutionTimeField: string;
  }> {
    if (SPService.slaFieldsCache) {
      return SPService.slaFieldsCache;
    }
    try {
      const siteUrl = Endpoints.SiteUrl;
      const listTitle = Endpoints.Lists.SLADetails;
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title`;
      const response = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data: { value: Array<{ Title: string; InternalName: string }> } = await response.json();
        const fields = data.value || [];

        let priorityField = '';
        let descriptionField = '';
        let responseTimeField = '';
        let resolutionTimeField = '';

        for (let i = 0; i < fields.length; i++) {
          const title = fields[i].Title;
          const internal = fields[i].InternalName;

          if (internal === 'LinkTitle' || internal === 'LinkTitleNoMenu') {
            continue;
          }

          if (title === 'Priority') {
            priorityField = internal;
          } else if (title === 'Description') {
            descriptionField = internal;
          } else if (title === 'Response Time') {
            responseTimeField = internal;
          } else if (title === 'Resolution Time') {
            resolutionTimeField = internal;
          }
        }

        // Fallbacks if display titles don't match internal expectations
        if (!priorityField) {
          const hasInternalPriority = fields.some(f => f.InternalName === 'Priority');
          priorityField = hasInternalPriority ? 'Priority' : 'Title';
        }
        if (!descriptionField) {
          const hasInternalDesc = fields.some(f => f.InternalName === 'Description');
          descriptionField = hasInternalDesc ? 'Description' : 'Title';
        }
        if (!responseTimeField) {
          responseTimeField = 'Response_x0020_Time';
        }
        if (!resolutionTimeField) {
          resolutionTimeField = 'Resolution_x0020_Time';
        }

        console.log("Resolved SLA Field Names:", { priorityField, descriptionField, responseTimeField, resolutionTimeField });

        SPService.slaFieldsCache = { priorityField, descriptionField, responseTimeField, resolutionTimeField };
        return SPService.slaFieldsCache;
      }
    } catch (e) {
      console.error("Error finding SLA field names:", e);
    }
    return {
      priorityField: 'Title', // Renamed Title is standard in SharePoint lists for primary column
      descriptionField: 'Description',
      responseTimeField: 'Response_x0020_Time',
      resolutionTimeField: 'Resolution_x0020_Time'
    };
  }

  public async getSLADetails(): Promise<ISLADetail[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SLADetails;
    const fields = await this.getSlaFieldNames();
    const selectFields = `Id,${fields.priorityField},${fields.descriptionField},${fields.responseTimeField},${fields.resolutionTimeField}`;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${selectFields}&$orderby=Id asc`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching SLA details: ${errorText}`);
    }

    const data = await response.json();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return (data.value || []).map((item: any) => ({
      Id: item.Id,
      Priority: item[fields.priorityField] || '',
      Description: item[fields.descriptionField] || '',
      ResponseTime: item[fields.responseTimeField] || '',
      ResolutionTime: item[fields.resolutionTimeField] || ''
    }));
  }

  public async createSLADetail(detail: Omit<ISLADetail, 'Id'>): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SLADetails;
    const fields = await this.getSlaFieldNames();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body = {
      [fields.priorityField]: detail.Priority,
      [fields.descriptionField]: detail.Description,
      [fields.responseTimeField]: detail.ResponseTime,
      [fields.resolutionTimeField]: detail.ResolutionTime
    };

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body)
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error creating SLA detail: ${errorText}`);
    }
  }

  public async updateSLADetail(id: number, detail: Omit<ISLADetail, 'Id'>): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SLADetails;
    const fields = await this.getSlaFieldNames();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    const body = {
      [fields.priorityField]: detail.Priority,
      [fields.descriptionField]: detail.Description,
      [fields.responseTimeField]: detail.ResponseTime,
      [fields.resolutionTimeField]: detail.ResolutionTime
    };

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error updating SLA detail: ${errorText}`);
    }
  }

  public async deleteSLADetail(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SLADetails;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    const spOpts: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error deleting SLA detail: ${errorText}`);
    }
  }

  public async getRoleConfigurations(): Promise<IRoleConfig[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.RoleConfiguration;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title&$orderby=Title`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching role configurations: ${errorText}`);
    }
    const data = await response.json();
    return (data.value || []).map((item: any) => ({
      Id: item.Id,
      Title: item.Title || ''
    }));
  }

  public async createRoleConfiguration(roleName: string): Promise<IRoleConfig> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.RoleConfiguration;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body = {
      Title: roleName
    };
    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      }
    };

    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error creating role configuration: ${errorText}`);
    }
    return await response.json();
  }

  public async deleteRoleConfiguration(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.RoleConfiguration;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    const spOpts: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      }
    };

    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error deleting role configuration: ${errorText}`);
    }
  }

  public async getEmailDetails(): Promise<IEmailDetail[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.EmailDetails;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title,RoleId,Role/Id,Role/Title&$expand=Role&$orderby=Title`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching email details: ${errorText}`);
    }
    const data = await response.json();
    return (data.value || []).map((item: any) => ({
      Id: item.Id,
      Title: item.Title || '',
      RoleId: item.RoleId || (item.Role ? item.Role.Id : 0),
      RoleTitle: item.Role ? item.Role.Title : 'Unassigned'
    }));
  }

  public async createEmailDetail(email: string, roleId: number): Promise<IEmailDetail> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.EmailDetails;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body = {
      Title: email,
      RoleId: roleId
    };
    return await this.postItem(url, body);
  }

  public async updateEmailDetail(id: number, email: string, roleId: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.EmailDetails;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    const body = {
      Title: email,
      RoleId: roleId
    };
    await this.mergeItem(url, body);
  }

  public async deleteEmailDetail(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.EmailDetails;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    await this.deleteItem(url);
  }

  public async getCategories(): Promise<ICategory[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.Categories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title&$orderby=Title`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching categories: ${errorText}`);
    }
    const data = await response.json();
    return data.value || [];
  }

  public async createCategory(title: string): Promise<ICategory> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.Categories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const body = { Title: title };
    return await this.postItem(url, body);
  }

  public async deleteCategory(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.Categories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    await this.deleteItem(url);
  }

  public async getSubCategories(): Promise<ISubCategory[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SubCategories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title,CategoriesId,Categories/Id,Categories/Title&$expand=Categories&$orderby=Title`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching subcategories: ${errorText}`);
    }
    const data = await response.json();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return (data.value || []).map((item: any) => ({
      Id: item.Id,
      Title: item.Title,
      CategoryId: item.CategoriesId || (item.Categories ? item.Categories.Id : 0),
      CategoryTitle: item.Categories ? item.Categories.Title : 'Unassigned'
    }));
  }

  public async createSubCategory(title: string, categoryId: number): Promise<ISubCategory> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SubCategories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body = {
      Title: title,
      CategoriesId: categoryId
    };
    return await this.postItem(url, body);
  }

  public async updateSubCategory(id: number, title: string, categoryId: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SubCategories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    const body = {
      Title: title,
      CategoriesId: categoryId
    };
    await this.mergeItem(url, body);
  }

  public async deleteSubCategory(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SubCategories;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    await this.deleteItem(url);
  }

  public async getSeverityLevels(): Promise<ISeverityLevel[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SeverityLevels;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title&$orderby=Id asc`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching severity levels: ${errorText}`);
    }
    const data = await response.json();
    return data.value || [];
  }

  public async createSeverityLevel(title: string): Promise<ISeverityLevel> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SeverityLevels;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const body = { Title: title };
    return await this.postItem(url, body);
  }

  public async deleteSeverityLevel(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.SeverityLevels;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    await this.deleteItem(url);
  }

  public async getMaterialTypes(): Promise<IMaterialType[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.MaterialType;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title&$orderby=Id asc`;

    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching material types: ${errorText}`);
    }
    const data = await response.json();
    return data.value || [];
  }

  public async createMaterialType(title: string): Promise<IMaterialType> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.MaterialType;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const body = { Title: title };
    return await this.postItem(url, body);
  }

  public async deleteMaterialType(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.MaterialType;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    await this.deleteItem(url);
  }

  public async getCurrentSharePointUserId(): Promise<{ Id: number; Email: string; DisplayName: string }> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/currentUser`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`Failed to fetch current SharePoint user: ${response.statusText}`);
    }
    const data = await response.json();
    return {
      Id: data.Id,
      Email: data.Email || this.context.pageContext.user.email || this.context.pageContext.user.loginName,
      DisplayName: data.Title || this.context.pageContext.user.displayName
    };
  }

  private async getAgentListFields(): Promise<{ name: string; type: string }[]> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('Agent Assignment Queue')/fields?$select=InternalName,TypeAsString`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`Failed to fetch list fields: ${response.statusText}`);
    }
    const data = await response.json();
    return (data.value || []).map((f: any) => ({
      name: f.InternalName,
      type: f.TypeAsString
    }));
  }

  public async getAgentAvailability(): Promise<boolean> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Agent Assignment Queue';

    // 1. Get current SharePoint user
    const spUser = await this.getCurrentSharePointUserId();

    // 2. Get list fields to see which column to query
    let fields: { name: string; type: string }[] = [];
    try {
      fields = await this.getAgentListFields();
    } catch (error) {
      console.warn("Could not fetch fields of 'Agent Assignment Queue', falling back to direct query.", error);
    }

    // 3. Find the best field to filter on
    let personField: { name: string; type: string } | undefined = undefined;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].type === 'User' && fields[i].name !== 'Author' && fields[i].name !== 'Editor') {
        personField = fields[i];
        break;
      }
    }

    let filter = '';
    if (personField) {
      filter = `$filter=${personField.name}Id eq ${spUser.Id}`;
    } else {
      // Check if there is an Email or AgentEmail column, otherwise fallback to Title
      let emailField: { name: string; type: string } | undefined = undefined;
      for (let i = 0; i < fields.length; i++) {
        if (fields[i].name.toLowerCase().indexOf('email') !== -1) {
          emailField = fields[i];
          break;
        }
      }
      if (emailField) {
        filter = `$filter=${emailField.name} eq '${spUser.Email}'`;
      } else {
        filter = `$filter=Title eq '${spUser.Email}'`;
      }
    }

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?${filter}&$select=Id,IsActive`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);

    if (!response.ok) {
      const errText = await response.text();
      throw new Error(`Failed to load agent availability: ${errText}`);
    }

    const data = await response.json();
    if (data.value && data.value.length > 0) {
      return !!data.value[0].IsActive;
    }

    return false;
  }

  public async setAgentAvailability(isActive: boolean): Promise<boolean> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Agent Assignment Queue';

    // 1. Get current SharePoint user
    const spUser = await this.getCurrentSharePointUserId();

    // 2. Get list fields
    let fields: { name: string; type: string }[] = [];
    try {
      fields = await this.getAgentListFields();
    } catch (error) {
      console.warn("Could not fetch fields of 'Agent Assignment Queue', falling back to direct query.", error);
    }

    let personField: { name: string; type: string } | undefined = undefined;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].type === 'User' && fields[i].name !== 'Author' && fields[i].name !== 'Editor') {
        personField = fields[i];
        break;
      }
    }

    let filter = '';
    if (personField) {
      filter = `$filter=${personField.name}Id eq ${spUser.Id}`;
    } else {
      let emailField: { name: string; type: string } | undefined = undefined;
      for (let i = 0; i < fields.length; i++) {
        if (fields[i].name.toLowerCase().indexOf('email') !== -1) {
          emailField = fields[i];
          break;
        }
      }
      if (emailField) {
        filter = `$filter=${emailField.name} eq '${spUser.Email}'`;
      } else {
        filter = `$filter=Title eq '${spUser.Email}'`;
      }
    }

    // 3. Find if record exists
    const getUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?${filter}&$select=Id,IsActive`;
    const getResponse = await this.context.spHttpClient.get(getUrl, SPHttpClient.configurations.v1);

    if (!getResponse.ok) {
      const errText = await getResponse.text();
      throw new Error(`Failed to check agent record: ${errText}`);
    }

    const getData = await getResponse.json();

    const headers = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata'
    };

    if (getData.value && getData.value.length > 0) {
      // 4a. Update existing record
      const itemId = getData.value[0].Id;
      const updateUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;

      const body: any = {
        IsActive: isActive
      };

      const spOpts: ISPHttpClientOptions = {
        body: JSON.stringify(body),
        headers: {
          ...headers,
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        }
      };

      const response = await this.context.spHttpClient.post(updateUrl, SPHttpClient.configurations.v1, spOpts);
      if (!response.ok) {
        const errText = await response.text();
        throw new Error(`Failed to update availability status: ${errText}`);
      }
    } else {
      // 4b. Create new record
      const createUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

      const body: any = {
        Title: spUser.DisplayName,
        IsActive: isActive
      };

      if (personField) {
        body[`${personField.name}Id`] = spUser.Id;
      } else {
        let emailField: { name: string; type: string } | undefined = undefined;
        for (let i = 0; i < fields.length; i++) {
          if (fields[i].name.toLowerCase().indexOf('email') !== -1) {
            emailField = fields[i];
            break;
          }
        }
        if (emailField) {
          body[emailField.name] = spUser.Email;
        }
      }

      const spOpts: ISPHttpClientOptions = {
        body: JSON.stringify(body),
        headers: headers
      };

      const response = await this.context.spHttpClient.post(createUrl, SPHttpClient.configurations.v1, spOpts);
      if (!response.ok) {
        const errText = await response.text();
        throw new Error(`Failed to create availability record: ${errText}`);
      }
    }

    return isActive;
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

  public async getQueueAgents(): Promise<Array<{ Id: number; Email: string; DisplayName: string; IsActive: boolean }>> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Agent Assignment Queue';

    let fields: { name: string; type: string }[] = [];
    try {
      fields = await this.getAgentListFields();
    } catch (error) {
      console.warn("Could not fetch fields of 'Agent Assignment Queue' for listing agents:", error);
    }

    let personField: string | undefined = undefined;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].type === 'User' && fields[i].name !== 'Author' && fields[i].name !== 'Editor') {
        personField = fields[i].name;
        break;
      }
    }

    let emailField = 'Title';
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].name.toLowerCase().indexOf('email') !== -1) {
        emailField = fields[i].name;
        break;
      }
    }

    let select = `Id,Title,IsActive`;
    let expand = '';
    if (personField) {
      select += `,${personField}/Id,${personField}/Title,${personField}/EMail`;
      expand = `&$expand=${personField}`;
    }
    if (emailField && emailField !== 'Title') {
      select += `,${emailField}`;
    }

    const hasLastAssigned = fields.some(f => f.name === 'LastAssigned');
    if (hasLastAssigned) {
      select += `,LastAssigned`;
    }

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${select}${expand}`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      const errText = await response.text();
      throw new Error(`Failed to load queue agents: ${errText}`);
    }
    const data = await response.json();
    return (data.value || []).map((item: any) => {
      let email = item[emailField] || '';
      let displayName = item.Title || '';
      
      if (personField && item[personField]) {
        email = item[personField].EMail || email;
        displayName = item[personField].Title || displayName;
      }

      return {
        Id: item.Id,
        Email: email,
        DisplayName: displayName,
        IsActive: !!item.IsActive
      };
    });
  }

  public async addQueueAgent(email: string, displayName: string): Promise<any> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Agent Assignment Queue';

    const userId = await this.ensureUser(email);

    let fields: { name: string; type: string }[] = [];
    try {
      fields = await this.getAgentListFields();
    } catch (e) {
      console.warn("Could not fetch fields of 'Agent Assignment Queue':", e);
    }

    let personField: string | undefined = undefined;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].type === 'User' && fields[i].name !== 'Author' && fields[i].name !== 'Editor') {
        personField = fields[i].name;
        break;
      }
    }

    let emailField = 'Title';
    for (let i = 0; i < fields.length; i++) {
      if (fields[i].name.toLowerCase().indexOf('email') !== -1) {
        emailField = fields[i].name;
        break;
      }
    }

    const payload: any = {
      Title: displayName,
      IsActive: true
    };

    if (personField) {
      payload[`${personField}Id`] = userId;
    }
    if (emailField && emailField !== 'Title') {
      payload[emailField] = email;
    }

    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const body = JSON.stringify(payload);
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': ''
      },
      body
    });
    if (!response.ok) {
      throw new Error(`Failed to add agent to queue: ${await response.text()}`);
    }
    return await response.json();
  }

  public async deleteQueueAgent(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Agent Assignment Queue';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'X-HTTP-Method': 'DELETE',
        'IF-MATCH': '*'
      }
    });
    if (!response.ok) {
      throw new Error(`Failed to delete agent from queue: ${await response.text()}`);
    }
  }

  public async reassignAgent(ticketId: number, agentEmail: string, agentName: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const ticketList = Endpoints.Lists.Tickets;
    const queueList = 'Agent Assignment Queue';

    const userId = await this.ensureUser(agentEmail);

    const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${ticketList}')/fields?$select=InternalName,Title,TypeAsString`;
    const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
    if (!fieldsRes.ok) {
      throw new Error(`Failed to fetch IT Tickets list fields: ${fieldsRes.statusText}`);
    }
    const fieldsData = await fieldsRes.json();
    const ticketFields = fieldsData.value || [];

    let assignedPersonInternalName = '';
    let assignedAgentInternalName = '';

    for (let i = 0; i < ticketFields.length; i++) {
      const f = ticketFields[i];
      if (f.Title === 'Assigned Person') {
        assignedPersonInternalName = f.InternalName;
      } else if (f.Title === 'Assigned Agent' || f.InternalName === 'AssignedAgent') {
        assignedAgentInternalName = f.InternalName;
      }
    }

    if (!assignedPersonInternalName) assignedPersonInternalName = 'AssignedPerson';

    const ticketBody: any = {};
    ticketBody[`${assignedPersonInternalName}Id`] = userId;
    
    if (assignedAgentInternalName) {
      const agentFieldObj = ticketFields.find((f: any) => f.InternalName === assignedAgentInternalName);
      if (agentFieldObj && agentFieldObj.TypeAsString === 'User') {
        ticketBody[`${assignedAgentInternalName}Id`] = userId;
      } else {
        ticketBody[assignedAgentInternalName] = agentName;
      }
    } else {
      const hasAssignedAgent = ticketFields.some((f: any) => f.InternalName === 'AssignedAgent');
      if (hasAssignedAgent) {
        ticketBody.AssignedAgent = agentName;
      }
    }

    const ticketItemUrl = `${siteUrl}/_api/web/lists/getByTitle('${ticketList}')/items(${ticketId})`;
    await this.mergeItem(ticketItemUrl, ticketBody);

    const queueFields = await this.getAgentListFields();
    let queuePersonField = '';
    let queueEmailField = 'Title';

    for (let i = 0; i < queueFields.length; i++) {
      const f = queueFields[i];
      if (f.type === 'User' && f.name !== 'Author' && f.name !== 'Editor') {
        queuePersonField = f.name;
      }
      if (f.name.toLowerCase().indexOf('email') !== -1) {
        queueEmailField = f.name;
      }
    }

    let filter = '';
    if (queuePersonField) {
      filter = `$filter=${queuePersonField}Id eq ${userId}`;
    } else {
      filter = `$filter=${queueEmailField} eq '${agentEmail.replace(/'/g, "''")}'`;
    }

    const getQueueUrl = `${siteUrl}/_api/web/lists/getByTitle('${queueList}')/items?${filter}&$select=Id`;
    const getQueueRes = await this.context.spHttpClient.get(getQueueUrl, SPHttpClient.configurations.v1);
    if (getQueueRes.ok) {
      const queueData = await getQueueRes.json();
      const items = queueData.value || [];
      if (items.length > 0) {
        const queueItemId = items[0].Id;
        const updateQueueUrl = `${siteUrl}/_api/web/lists/getByTitle('${queueList}')/items(${queueItemId})`;
        
        const queueBody: any = {
          LastAssigned: new Date().toISOString()
        };
        await this.mergeItem(updateQueueUrl, queueBody);
      }
    }
  }

  public async getPurchaseRequestListTitle(): Promise<string> {
    if (this.resolvedListTitle) return this.resolvedListTitle;

    const siteUrl = Endpoints.SiteUrl;
    const defaultTitle = Endpoints.Lists.PurchaseRequests;

    try {
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
      const response = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const lists = data.value || [];

        // 1. Look for exact case-insensitive match
        let found = lists.find((l: any) => l.Title.toLowerCase() === defaultTitle.toLowerCase());

        // 2. If not found, look for list containing 'purchase'
        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('purchase') !== -1
          );
        }

        // 3. If not found, look for list containing 'pr'
        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('pr') !== -1
          );
        }

        if (found) {
          console.log(`✅ [AUTO-RESOLVE] Resolved list title to: '${found.Title}' (requested: '${defaultTitle}')`);
          this.resolvedListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("⚠️ Failed to auto-resolve list title, using default:", e);
    }

    this.resolvedListTitle = defaultTitle;
    return defaultTitle;
  }

  public async getPurchaseRequestFieldMap(): Promise<any> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`;

    try {
      const response = await this.context.spHttpClient.get(
        fieldsUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error("Failed to fetch list fields");
      }

      const data = await response.json();
      const fields = data.value || [];

      // Match columns dynamically based on display names or internal names
      const findInternalName = (displayNames: string[], defaultFallback: string): string => {
        for (let i = 0; i < displayNames.length; i++) {
          const name = displayNames[i].toLowerCase();
          const found = fields.find((f: any) =>
            (f.Title && f.Title.toLowerCase() === name) || (f.InternalName && f.InternalName.toLowerCase() === name)
          );
          if (found) return found.InternalName;
        }
        return fields.some((f: any) => f.InternalName === defaultFallback) ? defaultFallback : 'Title';
      };

      const findOptionalInternalName = (displayNames: string[]): string | undefined => {
        for (let i = 0; i < displayNames.length; i++) {
          const name = displayNames[i].toLowerCase();
          const found = fields.find((f: any) =>
            (f.Title && f.Title.toLowerCase() === name) || (f.InternalName && f.InternalName.toLowerCase() === name)
          );
          if (found) return found.InternalName;
        }
        return undefined;
      };

      const resolvedRequester = findOptionalInternalName(['Requester', 'RequesterId', 'Requester Name', 'Requestor']);
      const foundRequester = resolvedRequester ? fields.find((f: any) => f.InternalName === resolvedRequester) : null;
      const isRequesterUserField = !!(foundRequester && (foundRequester.TypeAsString === 'User' || foundRequester.TypeAsString === 'UserMulti'));

      const fieldMap = {
        materialType: findInternalName(['Type of material', 'Typeofmaterial', 'Type of Material', 'Material Type'], 'Typeofmaterial'),
        prNumber: findInternalName(['PR number', 'PRnumber', 'PR No', 'PRNo'], 'PRnumber'),
        requestedDate: findInternalName(['Requested Date', 'RequestedDate', 'Request Date', 'RequestDate'], 'RequestedDate'),
        division: findInternalName(['Division'], 'Division'),
        department: findInternalName(['Department'], 'Department'),
        businessUnit: findInternalName(['Buisiness Unit', 'BuisinessUnit', 'Business Unit', 'BusinessUnit'], 'BuisinessUnit'),
        totalValue: findInternalName(['Estimated Value', 'EstimatedValue', 'Estimated_x0020_Value', 'Total Value', 'TotalValue', 'Value'], 'Value'),
        currency: findInternalName(['Currency'], 'Currency'),
        purpose: findInternalName(['Purpose of Purchase / Business Justification', 'PurposeofPurchase_x002f_Business', 'Purpose of Purchase', 'PurposeOfPurchase'], 'PurposeofPurchase_x002f_Business'),
        requestType: findInternalName(['Request Type', 'RequestType', 'Request_x0020_Type'], 'RequestType'),
        requiredBy: findInternalName(['Required By', 'RequiredBy', 'Required_x0020_By', 'NeededBy', 'Needed By'], 'RequiredBy'),
        quoteAmount: findOptionalInternalName(['Quote Amount', 'QuoteAmount', 'Quote_x0020_Amount']),
        isEditable: findOptionalInternalName(['IsEditable', 'Is Editable', 'Is_x0020_Editable', 'Editable']),
        requester: resolvedRequester,
        isRequesterUserField
      };

      console.log('📌 Resolved dynamic field mapping for Purchase Requests:', fieldMap);
      return fieldMap;
    } catch (error) {
      console.warn('⚠️ Error resolving fields dynamically, using defaults:', error);
      return {
        materialType: 'Typeofmaterial',
        prNumber: 'PRnumber',
        requestedDate: 'RequestedDate',
        division: 'Division',
        department: 'Department',
        businessUnit: 'BuisinessUnit',
        totalValue: 'EstimatedValue',
        currency: 'Currency',
        purpose: 'PurposeofPurchase_x002f_Business',
        requestType: 'RequestType',
        requiredBy: 'RequiredBy',
        isEditable: 'IsEditable',
        requester: 'Requester',
        isRequesterUserField: true
      };
    }
  }

  public async getPurchaseTransactionsListTitle(): Promise<string> {
    if (this.resolvedPurchaseTransactionsListTitle) return this.resolvedPurchaseTransactionsListTitle;

    const siteUrl = Endpoints.SiteUrl;
    const defaultTitle = Endpoints.Lists.PurchaseTransactions || 'Purchase Transactions';

    try {
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
      const response = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const lists = data.value || [];

        // 1. Look for exact case-insensitive match
        let found = lists.find((l: any) => l.Title.toLowerCase() === defaultTitle.toLowerCase());

        // 2. If not found, look for list containing 'purchase' and 'transaction'
        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('purchase') !== -1 && l.Title.toLowerCase().indexOf('transaction') !== -1
          );
        }

        // 3. If not found, look for list containing 'transaction'
        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('transaction') !== -1
          );
        }

        if (found) {
          console.log(`✅ [AUTO-RESOLVE] Resolved Purchase Transactions list title to: '${found.Title}'`);
          this.resolvedPurchaseTransactionsListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("⚠️ Failed to auto-resolve Purchase Transactions list title, using default:", e);
    }

    this.resolvedPurchaseTransactionsListTitle = defaultTitle;
    return defaultTitle;
  }

  public async getRequestTypeChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const fieldMap = await this.getPurchaseRequestFieldMap();
    const fieldName = fieldMap.requestType || 'RequestType';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields/getByInternalNameOrTitle('${fieldName}')`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        if (data.Choices && data.Choices.length > 0) {
          return data.Choices;
        }
      }
    } catch (e) {
      console.warn("Failed to fetch Request Type choices:", e);
    }
    // Fallback choices
    return ['IT', 'Non-IT', 'Capex', 'Opex'];
  }

  public async getPRLookupFieldName(): Promise<string> {
    if (this.resolvedPRLookupField) return this.resolvedPRLookupField;

    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        // 1. Look for a field matching common lookup names first
        const candidateNames = [
          'prnumber', 'pr_x0020_number', 'pr_x0020_no', 'prno', 'pr_x0020_no_',
          'purchaserequest', 'purchase_x0020_request', 'purchase_x0020_requestid',
          'purchase_x0020_request_x0020_no', 'purchaserequestlookup'
        ];
        let foundField = undefined;
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (f && f.TypeAsString === 'Lookup' && candidateNames.indexOf(f.InternalName.toLowerCase()) !== -1) {
            foundField = f;
            break;
          }
        }

        // 2. Fallback to any Lookup field containing 'pr', 'purchase', or 'request'
        if (!foundField) {
          for (let i = 0; i < fields.length; i++) {
            const f = fields[i];
            const internalNameLower = f ? f.InternalName.toLowerCase() : '';
            if (f && f.TypeAsString === 'Lookup' && (
              internalNameLower.indexOf('pr') !== -1 ||
              internalNameLower.indexOf('purchase') !== -1 ||
              internalNameLower.indexOf('request') !== -1
            )) {
              foundField = f;
              break;
            }
          }
        }

        // 3. Fallback to any Lookup field at all
        if (!foundField) {
          for (let i = 0; i < fields.length; i++) {
            const f = fields[i];
            if (f && f.TypeAsString === 'Lookup') {
              foundField = f;
              break;
            }
          }
        }

        if (foundField) {
          console.log(`✅ [AUTO-RESOLVE] Resolved Purchase Transactions PR Lookup field to: '${foundField.InternalName}'`);
          this.resolvedPRLookupField = foundField.InternalName;
          return foundField.InternalName;
        }
      }
    } catch (e) {
      console.warn("Failed to auto-resolve PR lookup field, using fallback 'PRNumber':", e);
    }

    // Default fallback
    this.resolvedPRLookupField = 'PRNumber';
    return 'PRNumber';
  }

  public async getPTStatusFieldName(): Promise<string> {
    if (this.resolvedPTStatusField) return this.resolvedPTStatusField;

    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        // Find field with Title === 'Status'
        for (let i = 0; i < fields.length; i++) {
          if (fields[i] && fields[i].Title === 'Status') {
            console.log(`✅ [AUTO-RESOLVE] Resolved Purchase Transactions Status field to: '${fields[i].InternalName}'`);
            this.resolvedPTStatusField = fields[i].InternalName;
            return fields[i].InternalName;
          }
        }
      }
    } catch (e) {
      console.warn("Failed to auto-resolve PT Status field, using fallback 'Status':", e);
    }

    // Default fallback
    this.resolvedPTStatusField = 'Status';
    return 'Status';
  }

  public async getPTCommentsFieldName(): Promise<string | undefined> {
    if (this.resolvedPTCommentsField !== undefined) return this.resolvedPTCommentsField;

    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const candidateNames = ['Approver Comments', 'ApproverComments', 'Approver_x0020_Comments', 'Comments'];
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (f) {
            const titleLower = f.Title ? f.Title.toLowerCase() : '';
            const internalNameLower = f.InternalName ? f.InternalName.toLowerCase() : '';
            
            if (candidateNames.some(name => name.toLowerCase() === titleLower || name.toLowerCase() === internalNameLower)) {
              console.log(`✅ [AUTO-RESOLVE] Resolved Purchase Transactions Approver Comments field to: '${f.InternalName}'`);
              this.resolvedPTCommentsField = f.InternalName;
              return f.InternalName;
            }
          }
        }

        // Check if field named 'ApproverComments' exists
        const hasApproverComments = fields.some((f: any) => f.InternalName === 'ApproverComments' || f.Title === 'ApproverComments');
        if (hasApproverComments) {
          this.resolvedPTCommentsField = 'ApproverComments';
          return 'ApproverComments';
        }
      }
    } catch (e) {
      console.warn("Failed to auto-resolve PT Comments field:", e);
    }

    this.resolvedPTCommentsField = undefined;
    return undefined;
  }

  public async getPurchaseTransactions(prId: number, prNumber: string, materialType: string): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const lookupField = await this.getPRLookupFieldName();
    const statusField = await this.getPTStatusFieldName();
    const commentsField = await this.getPTCommentsFieldName();

    // Determine field type of lookupField
    let isLookup = true;
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;
      const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (fieldsRes.ok) {
        const fieldsData = await fieldsRes.json();
        const f = (fieldsData.value || []).find((field: any) => field.InternalName === lookupField);
        if (f && f.TypeAsString !== 'Lookup') {
          isLookup = false;
        }
      }
    } catch (e) {
      console.warn("Failed to determine lookup field type, assuming Lookup:", e);
    }

    // Filter strictly by the lookup column corresponding to the Purchase Request
    let filter = '';
    if (isLookup) {
      filter = `&$filter=${lookupField}Id eq ${prId}`;
    } else {
      filter = `&$filter=(${lookupField} eq ${prId}) or (${lookupField} eq '${prId}')`;
    }
    
    const selectFields = ['Id', 'Title', statusField, 'Created', 'Author/Title'];
    if (commentsField) {
      selectFields.push(commentsField);
    }
    
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${selectFields.join(',')}&$expand=Author${filter}&$orderby=Created asc`;

    const normalizeItems = (items: any[]): any[] => {
      return (items || []).map((item: any) => {
        return {
          ...item,
          Status: item[statusField] || item.Status,
          ApproverComments: commentsField ? (item[commentsField] || '') : ''
        };
      });
    };

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        const errorText = await response.text();
        console.error(`❌ [getPurchaseTransactions] Query failed (${response.status}): ${errorText}`);
        throw new Error(`Query failed: ${errorText}`);
      }
      const data = await response.json();
      return normalizeItems(data.value);
    } catch (error) {
      console.error("Error fetching purchase transactions:", error);
      return [];
    }
  }

  public async addPurchaseTransaction(pr: any, status: string, comment?: string): Promise<number | undefined> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseTransactionsListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    // 1. Fetch the exact schema fields from the live list to ensure zero Bad Request failures
    let fields: any[] = [];
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`;
      const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (fieldsRes.ok) {
        const fieldsData = await fieldsRes.json();
        fields = fieldsData.value || [];
      }
    } catch (e) {
      console.warn("Failed to fetch list fields for dynamic post, falling back to basic mapping:", e);
    }

    // Helpers to find the exact internal name by candidate names using ES5-compatible loops
    const findField = (candidates: string[]): any => {
      for (let c = 0; c < candidates.length; c++) {
        const candidate = candidates[c].toLowerCase();
        for (let i = 0; i < fields.length; i++) {
          const f = fields[i];
          if (f && (f.InternalName.toLowerCase() === candidate || (f.Title && f.Title.toLowerCase() === candidate))) {
            return f;
          }
        }
      }
      return null;
    };

    // 2. Resolve field names dynamically
    const statusFieldObj = findField(['status', 'ptstatus', 'transactionstatus']);
    const statusField = statusFieldObj ? statusFieldObj.InternalName : 'Status';

    const lookupFieldObj = findField([
      'prnumber', 'pr_x0020_number', 'pr_x0020_no', 'prno', 'pr_x0020_no_',
      'purchaserequest', 'purchase_x0020_request', 'purchase_x0020_requestid',
      'purchase_x0020_request_x0020_no', 'purchaserequestlookup', 'pr', 'prlookup'
    ]);
    const lookupField = lookupFieldObj ? lookupFieldObj.InternalName : 'PRNumber';
    const isLookup = lookupFieldObj ? lookupFieldObj.TypeAsString === 'Lookup' : true;

    const buFieldObj = findField(['buisinessunit', 'businessunit', 'business_x0020_unit', 'bu']);
    const valueFieldObj = findField(['value', 'estimatedvalue', 'estimated_x0020_value', 'totalvalue', 'total_x0020_value', 'amount']);
    const currencyFieldObj = findField(['currency', 'spendcurrency']);
    const purposeFieldObj = findField(['purposeofpurchase_x002f_business', 'purpose', 'purpose_x0020_of_x0020_purchase', 'justification', 'businessjustification']);
    const requesterFieldObj = findField(['requester', 'requesterid', 'requestor', 'purchasemanager']);
    const commentsFieldObj = findField(['comments', 'Comments']);
    const commentsField = commentsFieldObj ? commentsFieldObj.InternalName : 'comments';

    // 3. Get current SharePoint user ID for Requester field
    let currentUserId: number | null = null;
    try {
      const spUser = await this.getCurrentSharePointUserId();
      currentUserId = spUser.Id;
    } catch (e) {
      console.warn("Could not get current SharePoint user ID:", e);
    }

    // 4. Build exact body containing ONLY verified fields
    const body: any = {
      Title: pr.prNumber || pr.materialType || pr.Title || 'N/A',
    };

    // Populate Status
    body[statusField] = status;
    let hasStatusField = false;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i] && fields[i].InternalName === 'Status') {
        hasStatusField = true;
        break;
      }
    }
    if (statusField !== 'Status' && hasStatusField) {
      body.Status = status;
    }

    // Populate PR Lookup
    if (pr.id) {
      if (isLookup) {
        body[`${lookupField}Id`] = Number(pr.id);
      } else {
        body[lookupField] = String(pr.prNumber || pr.id);
      }
    }

    // Populate Requester
    let hasRequesterIdField = false;
    for (let i = 0; i < fields.length; i++) {
      if (fields[i] && fields[i].InternalName === 'RequesterId') {
        hasRequesterIdField = true;
        break;
      }
    }
    if (requesterFieldObj && currentUserId !== null) {
      const requesterKey = requesterFieldObj.TypeAsString === 'User' || requesterFieldObj.TypeAsString === 'UserMulti'
        ? `${requesterFieldObj.InternalName}Id`
        : requesterFieldObj.InternalName;
      body[requesterKey] = requesterFieldObj.TypeAsString === 'User' || requesterFieldObj.TypeAsString === 'UserMulti'
        ? currentUserId
        : (this.context.pageContext.user.email || 'System');
    } else if (currentUserId !== null && hasRequesterIdField) {
      body.RequesterId = currentUserId;
    }

    // Populate Business Unit
    if (buFieldObj) {
      body[buFieldObj.InternalName] = pr.businessUnit || '';
    }

    // Populate Value
    if (valueFieldObj) {
      body[valueFieldObj.InternalName] = Number(pr.totalValue) || 0;
    }

    // Populate Currency
    if (currencyFieldObj) {
      body[currencyFieldObj.InternalName] = pr.currency || 'USD';
    }

    // Populate Purpose
    if (purposeFieldObj) {
      body[purposeFieldObj.InternalName] = pr.purpose || '';
    }

    // Populate Comment/Message
    if (comment !== undefined) {
      body[commentsField] = comment;
    }

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      }
    };

    try {
      const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
      if (!response.ok) {
        const errorText = await response.text();
        console.error("Failed to add transaction record to list, trying fallback minimal post:", errorText);

        // Fallback minimal post with only Title and Status
        const fallbackBody: any = {
          Title: pr.prNumber || pr.materialType || pr.Title || 'N/A',
        };
        fallbackBody[statusField] = status;

        if (pr.id) {
          if (isLookup) {
            fallbackBody[`${lookupField}Id`] = Number(pr.id);
          } else {
            fallbackBody[lookupField] = String(pr.prNumber || pr.id);
          }
        }

        if (comment !== undefined) {
          fallbackBody[commentsField] = comment;
        }

        const fallbackOpts: ISPHttpClientOptions = {
          body: JSON.stringify(fallbackBody),
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata'
          }
        };

        const fallbackResponse = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, fallbackOpts);
        if (!fallbackResponse.ok) {
          const fallbackErrorText = await fallbackResponse.text();
          throw new Error(`Fallback post failed: ${fallbackErrorText}`);
        } else {
          console.log("Successfully posted fallback minimal transaction record.");
          try {
            const created = await fallbackResponse.json();
            return created.Id || created.id || undefined;
          } catch (jsonErr) {
            console.warn("Failed to parse fallback transaction response JSON:", jsonErr);
            return undefined;
          }
        }
      } else {
        console.log("Successfully added fully-populated transaction record.");
        try {
          const created = await response.json();
          return created.Id || created.id || undefined;
        } catch (jsonErr) {
          console.warn("Failed to parse transaction response JSON:", jsonErr);
          return undefined;
        }
      }
    } catch (error) {
      console.error("Failed to add purchase transaction:", error);
      return undefined;
    }
  }

  private resolvedBudgetDataListTitle: string | null = null;

  public async getBudgetDataListTitle(): Promise<string> {
    if (this.resolvedBudgetDataListTitle) return this.resolvedBudgetDataListTitle;

    const siteUrl = Endpoints.SiteUrl;
    const defaultTitle = Endpoints.Lists.BudgetData || 'Budget Data';

    try {
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
      const response = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const lists = data.value || [];

        // 1. Look for exact case-insensitive match
        let found = lists.find((l: any) => l.Title.toLowerCase() === defaultTitle.toLowerCase());

        // 2. If not found, look for list containing 'budget'
        if (!found) {
          found = lists.find((l: any) =>
            l.Title.toLowerCase().indexOf('budget') !== -1
          );
        }

        if (found) {
          console.log(`✅ [AUTO-RESOLVE] Resolved Budget Data list title to: '${found.Title}'`);
          this.resolvedBudgetDataListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("⚠️ Failed to auto-resolve Budget Data list title, using default:", e);
    }

    this.resolvedBudgetDataListTitle = defaultTitle;
    return defaultTitle;
  }

  private async getBudgetFields(): Promise<{ budgetKey: string; actualSpendKey: string; balanceKey: string }> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getBudgetDataListTitle();
    let budgetKey = 'Budget';
    let actualSpendKey = 'ActualSpend';
    let balanceKey = 'Balance';

    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;
      const fieldsResponse = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
      if (fieldsResponse.ok) {
        const fieldsData = await fieldsResponse.json();
        const fields = fieldsData.value || [];
        for (let i = 0; i < fields.length; i++) {
          const internalName = fields[i].InternalName;
          const title = (fields[i].Title || '').toLowerCase();
          const internalLower = internalName.toLowerCase();
          
          if (internalLower === 'budget' || title === 'budget') {
            budgetKey = internalName;
          } else if (
            internalLower === 'actualspend' || 
            internalLower === 'actual_spend' || 
            internalLower === 'actual_x0020_spend' || 
            title === 'actual spend' || 
            title === 'actualspend' ||
            title.indexOf('actual spend') !== -1
          ) {
            actualSpendKey = internalName;
          } else if (
            internalLower === 'balance' || 
            internalLower === 'balancespend' || 
            internalLower === 'balance_spend' || 
            internalLower === 'balance_x0020_spend' || 
            title === 'balance' || 
            title === 'balance spend' ||
            title.indexOf('balance spend') !== -1
          ) {
            balanceKey = internalName;
          }
        }
      }
    } catch (e) {
      console.warn("Failed to check Budget Data schema:", e);
    }
    return { budgetKey, actualSpendKey, balanceKey };
  }

  public async getBudgetData(): Promise<{ budget: number; actualSpend: number; balance: number }> {
    try {
      const siteUrl = Endpoints.SiteUrl;
      const listTitle = await this.getBudgetDataListTitle();
      const { budgetKey, actualSpendKey, balanceKey } = await this.getBudgetFields();
      const itemsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title,${budgetKey},${actualSpendKey},${balanceKey}`;
      const response = await this.context.spHttpClient.get(itemsUrl, SPHttpClient.configurations.v1);
      if (!response.ok) {
        throw new Error(`Failed to fetch budget details: ${await response.text()}`);
      }
      const data = await response.json();
      const items = data.value || [];
      if (items.length > 0) {
        const firstItem = items[0];
        return {
          budget: firstItem[budgetKey] !== null && firstItem[budgetKey] !== undefined ? Number(firstItem[budgetKey]) : 0,
          actualSpend: firstItem[actualSpendKey] !== null && firstItem[actualSpendKey] !== undefined ? Number(firstItem[actualSpendKey]) : 0,
          balance: firstItem[balanceKey] !== null && firstItem[balanceKey] !== undefined ? Number(firstItem[balanceKey]) : 0
        };
      }
    } catch (e) {
      console.error("Failed to get yearly budget details from list, falling back to defaults:", e);
    }
    
    // Fallback:
    const savedBudget = localStorage.getItem('yearlyBudgetAllocation');
    const budgetVal = savedBudget ? Number(savedBudget) : 5000000;
    return {
      budget: budgetVal,
      actualSpend: 0,
      balance: budgetVal
    };
  }

  public async getYearlyBudget(): Promise<number> {
    try {
      const data = await this.getBudgetData();
      return data.budget;
    } catch (e) {
      console.error("Failed to get yearly budget:", e);
      const saved = localStorage.getItem('yearlyBudgetAllocation');
      return saved ? Number(saved) : 5000000;
    }
  }

  public async recalculateAndUpdateBudgetActuals(): Promise<{ budget: number; actualSpend: number; balance: number }> {
    try {
      const currentBudgetData = await this.getBudgetData();
      const prs = await this.getPurchaseRequests();
      const approvedPrs = prs.filter(p => {
        const s = (p.status || '').toLowerCase();
        return s === 'purchase initiated' || s === 'closed';
      });
      const totalSpend = approvedPrs.reduce((sum, p) => {
        const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
        return sum + CurrencyHelper.getINRAmount(amt, p.currency);
      }, 0);
      const balanceVal = currentBudgetData.budget - totalSpend;
      await this.updateYearlyBudget(currentBudgetData.budget, totalSpend, balanceVal);
      return {
        budget: currentBudgetData.budget,
        actualSpend: totalSpend,
        balance: balanceVal
      };
    } catch (e) {
      console.error("Failed to recalculate and update budget actuals:", e);
      throw e;
    }
  }

  public async updateYearlyBudget(budgetVal: number, actualSpendVal: number = 0, balanceVal: number = 0): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getBudgetDataListTitle();
    const { budgetKey, actualSpendKey, balanceKey } = await this.getBudgetFields();
    
    let itemId: number | null = null;

    try {
      const itemsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id`;
      const response = await this.context.spHttpClient.get(itemsUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = data.value || [];
        if (items.length > 0) {
          itemId = items[0].Id;
        }
      }
    } catch (e) {
      console.warn("Failed to check existing budget item, attempting create/update defaults:", e);
    }

    const body: any = {
      Title: 'Yearly Budget'
    };
    body[budgetKey] = budgetVal;
    body[actualSpendKey] = actualSpendVal;
    body[balanceKey] = balanceVal;

    if (itemId !== null) {
      const updateUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;
      await this.mergeItem(updateUrl, body);
    } else {
      const createUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
      await this.postItem(createUrl, body);
    }
    
    localStorage.setItem('yearlyBudgetAllocation', String(budgetVal));
  }

  public async getPurchaseRequests(): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();

    // Get the dynamic field map first
    const fieldMap = await this.getPurchaseRequestFieldMap();

    // Construct select fields
    const selectFields = ['Id', 'Title', 'Created', 'Modified', 'Status', 'Author/Title', 'Author/EMail'];
    const expandFields = ['Author'];

    if (fieldMap.requester && fieldMap.requester !== 'Author') {
      if (fieldMap.isRequesterUserField) {
        selectFields.push(`${fieldMap.requester}/Title`);
        selectFields.push(`${fieldMap.requester}/EMail`);
        expandFields.push(fieldMap.requester);
      } else {
        selectFields.push(fieldMap.requester);
      }
    }

    for (const key in fieldMap) {
      if (Object.prototype.hasOwnProperty.call(fieldMap, key) && key !== 'requester' && key !== 'isRequesterUserField') {
        const val = fieldMap[key];
        if (typeof val === 'string' && selectFields.indexOf(val) === -1) {
          selectFields.push(val);
        }
      }
    }

    const itemsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${selectFields.join(',')}&$expand=${expandFields.join(',')}&$orderby=Created desc`;

    const response = await this.context.spHttpClient.get(
      itemsUrl,
      SPHttpClient.configurations.v1
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error fetching purchase requests: ${errorText}`);
    }

    const data = await response.json();
    return (data.value || []).map((item: any) => {
      const createdDate = new Date(item.Created);
      const modifiedDate = new Date(item.Modified);

      let paddedId = String(item.Id);
      while (paddedId.length < 3) {
        paddedId = '0' + paddedId;
      }
      const yy1 = String(createdDate.getFullYear()).slice(-2);
      const yy2 = String(createdDate.getFullYear() + 1).slice(-2);
      const defaultPrNumber = `PR-${yy1}-${yy2}/${paddedId}`;

      let resolvedAuthorEmail = item.Author ? item.Author.EMail : '';
      if (fieldMap.requester) {
        if (fieldMap.isRequesterUserField && item[fieldMap.requester]) {
          resolvedAuthorEmail = item[fieldMap.requester].EMail || resolvedAuthorEmail;
        } else if (!fieldMap.isRequesterUserField && item[fieldMap.requester]) {
          resolvedAuthorEmail = item[fieldMap.requester] || resolvedAuthorEmail;
        }
      }

      return {
        id: String(item.Id),
        prNumber: item[fieldMap.prNumber] || defaultPrNumber,
        materialType: item[fieldMap.materialType] || item.Title || 'N/A',
        requestedDate: item[fieldMap.requestedDate] ? new Date(item[fieldMap.requestedDate]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '',
        division: item[fieldMap.division] || '',
        department: item[fieldMap.department] || '',
        businessUnit: item[fieldMap.businessUnit] || '',
        totalValue: item[fieldMap.totalValue] || 0,
        currency: item[fieldMap.currency] || '',
        purpose: item[fieldMap.purpose] || '',
        requestType: item[fieldMap.requestType] || '',
        requiredBy: item[fieldMap.requiredBy] ? new Date(item[fieldMap.requiredBy]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '',
        requiredByRaw: item[fieldMap.requiredBy] || '',
        status: item.Status || 'Request submitted',
        created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        authorEmail: resolvedAuthorEmail,
        quoteAmount: fieldMap.quoteAmount && item[fieldMap.quoteAmount] !== undefined ? item[fieldMap.quoteAmount] : null,
        isEditable: (() => {
          if (!fieldMap.isEditable || item[fieldMap.isEditable] === undefined || item[fieldMap.isEditable] === null) {
            return 'Yes';
          }
          const val = item[fieldMap.isEditable];
          if (typeof val === 'boolean') {
            return val ? 'Yes' : 'No';
          }
          return String(val);
        })()
      };
    });
  }

  public async createPurchaseRequest(prData: {
    materialType: string;
    requestedDate: string;
    division: string;
    department: string;
    businessUnit: string;
    totalValue: number;
    currency: string;
    purpose: string;
    requestType: string;
    requiredBy?: string;
    quoteAmount?: number;
  }, file?: File): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const fieldMap = await this.getPurchaseRequestFieldMap();

    // Enforce role-based request type restriction at the service level
    let isAuthorized = false;
    try {
      const authService = new AuthService(this.context);
      const userInfo = await authService.getCurrentUserInfo();
      isAuthorized = userInfo.role === UserRole.PurchasePerson;
    } catch (e) {
      console.warn("⚠️ Failed to verify user role for request type restriction, defaulting to false:", e);
    }
    const finalRequestType = isAuthorized ? prData.requestType : 'IT';

    // Generate the next sequential ID on-the-fly
    let nextId = 1;
    try {
      const lastItemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id&$orderby=Id desc&$top=1`;
      const lastItemResponse = await this.context.spHttpClient.get(
        lastItemUrl,
        SPHttpClient.configurations.v1
      );
      if (lastItemResponse.ok) {
        const lastItemData = await lastItemResponse.json();
        if (lastItemData.value && lastItemData.value.length > 0) {
          nextId = lastItemData.value[0].Id + 1;
        }
      }
    } catch (e) {
      console.warn("⚠️ Failed to resolve next ID for PR number, defaulting to incremental search:", e);
    }

    const currentYear = new Date().getFullYear();
    const yy1 = String(currentYear).slice(-2);
    const yy2 = String(currentYear + 1).slice(-2);
    const financialYear = `${yy1}-${yy2}`;

    let paddedId = String(nextId);
    while (paddedId.length < 3) {
      paddedId = '0' + paddedId;
    }
    const prNumberValue = `PR-${financialYear}/${paddedId}`;

    // Get current SharePoint user details for Requester field
    let currentUserId: number | null = null;
    let currentUserEmail = '';
    try {
      const spUser = await this.getCurrentSharePointUserId();
      currentUserId = spUser.Id;
      currentUserEmail = spUser.Email;
    } catch (e) {
      console.warn("⚠️ Could not get current SharePoint user for PR creation:", e);
    }

    const body: any = {};
    body.Title = prData.materialType;

    if (fieldMap.materialType && fieldMap.materialType !== 'Title') {
      body[fieldMap.materialType] = prData.materialType;
    }
    if (fieldMap.prNumber) body[fieldMap.prNumber] = prNumberValue;
    if (fieldMap.requestedDate) body[fieldMap.requestedDate] = prData.requestedDate;
    if (fieldMap.division) body[fieldMap.division] = prData.division;
    if (fieldMap.department) body[fieldMap.department] = prData.department;
    if (fieldMap.businessUnit) body[fieldMap.businessUnit] = prData.businessUnit;
    if (fieldMap.totalValue) body[fieldMap.totalValue] = Math.round(prData.totalValue * 100) / 100;
    if (fieldMap.currency) body[fieldMap.currency] = prData.currency;
    if (fieldMap.purpose) body[fieldMap.purpose] = prData.purpose;
    if (fieldMap.requestType) body[fieldMap.requestType] = finalRequestType;
    if (fieldMap.requiredBy && prData.requiredBy) body[fieldMap.requiredBy] = prData.requiredBy;
    if (fieldMap.quoteAmount && prData.quoteAmount !== undefined) {
      body[fieldMap.quoteAmount] = Math.round(prData.quoteAmount * 100) / 100;
    }
    const isNonIT = finalRequestType && finalRequestType.toLowerCase().indexOf('non') !== -1;
    body.Status = (isNonIT && file) ? 'Quote Generated' : 'Request submitted';

    if (fieldMap.requester && fieldMap.requester !== 'Author') {
      if (fieldMap.isRequesterUserField && currentUserId !== null) {
        const key = fieldMap.requester.endsWith('Id') ? fieldMap.requester : `${fieldMap.requester}Id`;
        body[key] = currentUserId;
      } else if (!fieldMap.isRequesterUserField) {
        body[fieldMap.requester] = currentUserEmail || this.context.pageContext.user.email || '';
      }
    }

    console.log('📌 createPurchaseRequest - Payload sent to SharePoint:', body);

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body)
    };

    const response = await this.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error creating purchase request: ${errorText}`);
    }

    try {
      const createdItem = await response.json();
      const prId = Number(createdItem.Id || createdItem.id);
      
      const prDetails = {
        id: prId,
        prNumber: prNumberValue,
        materialType: prData.materialType,
        businessUnit: prData.businessUnit,
        totalValue: prData.totalValue,
        currency: prData.currency,
        purpose: prData.purpose
      };

      if (isNonIT && file) {
        // 1. Upload attachment to the Purchase Request
        await this.uploadPurchaseRequestAttachment(prId, file);

        // 2. Create first transaction record "Request Submitted"
        const tx1Id = await this.addPurchaseTransaction(prDetails, 'Request Submitted');
        if (tx1Id) {
          await this.uploadPurchaseTransactionAttachment(Number(tx1Id), file);
        }

        // 3. Create second transaction record "Quote Uploaded"
        const tx2Id = await this.addPurchaseTransaction(prDetails, 'Quote Uploaded');
        if (tx2Id) {
          await this.uploadPurchaseTransactionAttachment(Number(tx2Id), file);
        }
      } else {
        // Standard IT flow
        await this.addPurchaseTransaction(prDetails, 'Request submitted');
      }
    } catch (e) {
      console.warn("Could not log initial purchase transaction or upload quote attachment:", e);
    }
    await this.recalculateAndUpdateBudgetActuals().catch(err => console.warn("Recalculation failed during creation:", err));
  }

  public async updatePurchaseRequest(prId: number, prData: {
    materialType: string;
    division: string;
    department: string;
    businessUnit: string;
    totalValue: number;
    currency: string;
    purpose: string;
    requestType: string;
    requiredBy?: string;
    quoteAmount?: number;
  }, file?: File): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const itemUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${prId})`;

    const fieldMap = await this.getPurchaseRequestFieldMap();

    const body: any = {};
    body.Title = prData.materialType;

    if (fieldMap.materialType && fieldMap.materialType !== 'Title') {
      body[fieldMap.materialType] = prData.materialType;
    }
    if (fieldMap.division) body[fieldMap.division] = prData.division;
    if (fieldMap.department) body[fieldMap.department] = prData.department;
    if (fieldMap.businessUnit) body[fieldMap.businessUnit] = prData.businessUnit;
    if (fieldMap.totalValue) body[fieldMap.totalValue] = Math.round(prData.totalValue * 100) / 100;
    if (fieldMap.currency) body[fieldMap.currency] = prData.currency;
    if (fieldMap.purpose) body[fieldMap.purpose] = prData.purpose;
    if (fieldMap.requestType) body[fieldMap.requestType] = prData.requestType;
    if (fieldMap.requiredBy) body[fieldMap.requiredBy] = prData.requiredBy || null;
    if (fieldMap.quoteAmount) {
      body[fieldMap.quoteAmount] = prData.quoteAmount !== undefined && prData.quoteAmount !== null ? Math.round(prData.quoteAmount * 100) / 100 : null;
    }

    const isNonIT = prData.requestType && prData.requestType.toLowerCase().indexOf('non') !== -1;
    if (isNonIT && file) {
      body.Status = 'Quote Generated';
    }

    console.log('📌 updatePurchaseRequest - Payload sent to SharePoint:', body);

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Error updating purchase request: ${errorText}`);
    }

    if (file) {
      try {
        await this.uploadPurchaseRequestAttachment(prId, file);
        const prDetails = {
          id: prId,
          materialType: prData.materialType,
          businessUnit: prData.businessUnit,
          totalValue: prData.totalValue,
          currency: prData.currency,
          purpose: prData.purpose
        };

        const txId = await this.addPurchaseTransaction(prDetails, isNonIT ? 'Quote Uploaded' : 'Attachment Uploaded');
        if (txId) {
          await this.uploadPurchaseTransactionAttachment(Number(txId), file);
        }
      } catch (e) {
        console.warn("Could not upload attachment during PR update:", e);
      }
    }
    await this.recalculateAndUpdateBudgetActuals().catch(err => console.warn("Recalculation failed during update:", err));
  }

  public async updatePurchaseRequestStatus(prId: number, status: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${prId})`;

    // Fetch the PR details first to log a snapshot to transactions
    let prDetails: any = null;
    try {
      const fieldMap = await this.getPurchaseRequestFieldMap();
      const getUrl = `${url}?$select=Id,Title,Status,${fieldMap.materialType},${fieldMap.businessUnit},${fieldMap.totalValue},${fieldMap.currency},${fieldMap.purpose}`;
      const getResponse = await this.context.spHttpClient.get(getUrl, SPHttpClient.configurations.v1);
      if (getResponse.ok) {
        const item = await getResponse.json();
        prDetails = {
          id: item.Id || item.id || prId,
          materialType: item[fieldMap.materialType] || item.Title || '',
          businessUnit: item[fieldMap.businessUnit] || '',
          totalValue: item[fieldMap.totalValue] || 0,
          currency: item[fieldMap.currency] || '',
          purpose: item[fieldMap.purpose] || ''
        };
      }
    } catch (e) {
      console.warn("Failed to fetch PR details for transaction log:", e);
    }

    const body = {
      Status: status
    };

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      console.error(`Failed to update purchase request status to ${status}:`, errorText);
      throw new Error(`Failed to update purchase request status: ${errorText}`);
    }

    if (prDetails) {
      try {
        await this.addPurchaseTransaction(prDetails, status);
      } catch (e) {
        console.warn("Failed to log status update transaction:", e);
      }
    }
    await this.recalculateAndUpdateBudgetActuals().catch(err => console.warn("Recalculation failed during status update:", err));
  }

  public async updatePurchaseRequestQuote(prId: number, quoteAmount: number, status?: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${prId})`;
    const fieldMap = await this.getPurchaseRequestFieldMap();

    const body: any = {};
    if (status) {
      body.Status = status;
    }
    if (fieldMap.quoteAmount) {
      body[fieldMap.quoteAmount] = Math.round(quoteAmount * 100) / 100;
    }

    console.log('📌 updatePurchaseRequestQuote - Payload sent to SharePoint:', body);

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Failed to update purchase request quote: ${errorText}`);
    }
    await this.recalculateAndUpdateBudgetActuals().catch(err => console.warn("Recalculation failed during quote update:", err));
  }

  public async updatePurchaseRequestAmounts(prId: number, totalValue: number, quoteAmount: number | undefined): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseRequestListTitle();
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${prId})`;
    const fieldMap = await this.getPurchaseRequestFieldMap();

    const body: any = {};
    if (fieldMap.totalValue) {
      body[fieldMap.totalValue] = Math.round(totalValue * 100) / 100;
    }
    if (fieldMap.quoteAmount) {
      body[fieldMap.quoteAmount] = quoteAmount !== undefined && quoteAmount !== null ? Math.round(quoteAmount * 100) / 100 : null;
    }

    console.log('📌 updatePurchaseRequestAmounts - Payload sent to SharePoint:', body);

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };

    const response = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      spOpts
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Failed to update purchase request amounts: ${errorText}`);
    }
    await this.recalculateAndUpdateBudgetActuals().catch(err => console.warn("Recalculation failed during amount update:", err));
  }

  public async getPurchaseOrderListTitle(requestType?: string): Promise<string> {
    const isIT = requestType && requestType.toLowerCase() === 'it';
    if (isIT) {
      if (this.resolvedITPurchaseOrderListTitle) return this.resolvedITPurchaseOrderListTitle;
    } else {
      if (this.resolvedPurchaseOrderListTitle) return this.resolvedPurchaseOrderListTitle;
    }
    
    const siteUrl = Endpoints.SiteUrl;
    const defaultTitle = isIT ? 'PO_IT' : 'Purchase Order';
    
    try {
      const listsUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
      const response = await this.context.spHttpClient.get(
        listsUrl,
        SPHttpClient.configurations.v1
      );
      if (response.ok) {
        const data = await response.json();
        const lists = data.value || [];
        
        console.log("[SPService] Available SharePoint lists:", lists.map((l: any) => l.Title));

        if (isIT) {
          // Try exact matches first
          let found = lists.find((l: any) => 
            l.Title.toLowerCase() === 'po_it' || 
            l.Title.toLowerCase() === 'po it' || 
            l.Title.toLowerCase() === 'purchase order it' ||
            l.Title.toLowerCase() === 'purchaseorderit'
          );
          
          // Try fuzzy matches
          if (!found) {
            found = lists.find((l: any) =>
              (l.Title.toLowerCase().indexOf('po') !== -1 && l.Title.toLowerCase().indexOf('it') !== -1) ||
              l.Title.toLowerCase().indexOf('purchase order it') !== -1
            );
          }
          
          if (found) {
            console.log(`[SPService] Dynamically resolved IT Purchase Order list to: '${found.Title}'`);
            this.resolvedITPurchaseOrderListTitle = found.Title;
            return found.Title;
          }
        } else {
          let found = lists.find((l: any) => l.Title.toLowerCase() === defaultTitle.toLowerCase() || l.Title.toLowerCase() === 'po' || l.Title.toLowerCase() === 'po details' || l.Title.toLowerCase() === 'po form');
          if (!found) {
            found = lists.find((l: any) =>
              l.Title.toLowerCase().indexOf('purchase order') !== -1 ||
              l.Title.toLowerCase().indexOf('po') !== -1
            );
          }
          if (found) {
            console.log(`[SPService] Dynamically resolved Purchase Order list to: '${found.Title}'`);
            this.resolvedPurchaseOrderListTitle = found.Title;
            return found.Title;
          }
        }
      }
    } catch (e) {
      console.warn(`Failed to auto-resolve ${isIT ? 'IT ' : ''}Purchase Order list title:`, e);
    }
    
    if (isIT) {
      this.resolvedITPurchaseOrderListTitle = defaultTitle;
    } else {
      this.resolvedPurchaseOrderListTitle = defaultTitle;
    }
    return defaultTitle;
  }
 
  public async getPOFieldMap(listTitle?: string): Promise<any> {
    const isIT = listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1);
    if (isIT && this.resolvedITPOFieldMap) return this.resolvedITPOFieldMap;
    if (!isIT && this.resolvedPOFieldMap) return this.resolvedPOFieldMap;

    const siteUrl = Endpoints.SiteUrl;
    const resolvedListTitle = listTitle || await this.getPurchaseOrderListTitle();
    
    const fallbackMap = {
      vendor: 'VendorDetails',
      poReference: 'PurchaseOrderReferenceNumber',
      prLookup: 'PRRef_x003a_number',
      quotationReference: 'YourQuotationReferenceNumber',
      poDate: 'PODate',
      vendorCode: 'VendorCode',
      attn: 'ATTN',
      purchaseType: 'PurchaseType',
      deliverySchedule: 'DeliverySchedule',
      termsOfPayment: 'TermsOfPayment',
      freightForwarded: 'FreightForwarded',
      insurance: 'Insurance',
      gstNo: 'GSTNo',
      gstPercent: 'GST_x0025_',
      slNo: 'SLno',
      partNo: 'Partno',
      modelNo: 'Modelno',
      description: 'Description',
      unit: 'Unit',
      orderQuantity: 'OrderQuantity',
      unitRate: 'Unitrate',
      amount: 'Amount'
    };

    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${resolvedListTitle}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`;
      const response = await this.context.spHttpClient.get(
        fieldsUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];

        const findField = (searchTerms: string[]): any => {
          for (let i = 0; i < searchTerms.length; i++) {
            const term = searchTerms[i].toLowerCase().replace(/[^a-z0-9]/g, '');
            const found = fields.find((f: any) => 
              (f.Title && f.Title.toLowerCase().replace(/[^a-z0-9]/g, '') === term) ||
              (f.InternalName && f.InternalName.toLowerCase().replace(/[^a-z0-9]/g, '') === term)
            );
            if (found) return found;
          }
          // Fallback to partial title check in search order
          for (let i = 0; i < searchTerms.length; i++) {
            const term = searchTerms[i].toLowerCase();
            const found = fields.find((f: any) => 
              f.Title && f.Title.toLowerCase().indexOf(term) !== -1
            );
            if (found) return found;
          }
          return null;
        };

        if (isIT) {
          const resolvedIT = {
            vendor: findField(['Vendor Details', 'VendorDetails', 'Vendor', 'Title'])?.InternalName || 'Title',
            poReference: findField(['PurchaseOrderRefNumber', 'PurchaseOrderReferenceNumber', 'Purchase Order Reference number', 'PO Reference number', 'PO Reference', 'ReferenceNumber'])?.InternalName || 'PurchaseOrderRefNumber',
            prLookup: findField(['PR Ref: number', 'PR Ref number', 'PRRef_x003a_number', 'PRRef', 'PRLookup', 'PR_x0020_Ref', 'PR'])?.InternalName || 'PRRef_x003a_number',
            quotationReference: findField(['YourQuotationRefNumber', 'Your Quotation Reference number', 'Quotation Ref number', 'Quotation Reference', 'QuotationReference'])?.InternalName || 'YourQuotationRefNumber',
            poDate: findField(['PO Date', 'PODate', 'POgeneratedDate'])?.InternalName || 'PODate',
            vendorCode: findField(['Vendor Code', 'VendorCode'])?.InternalName || 'VendorCode',
            internalRef: findField(['Internal Ref', 'InternalRef', 'Internal Reference', 'InternalReference'])?.InternalName || 'InternalRef',
            address: findField(['Address'])?.InternalName || 'Address',
            deliverySchedule: findField(['Delivery Shedule', 'Delivery Schedule', 'DeliveryShedule', 'DeliverySchedule'])?.InternalName || 'DeliveryShedule',
            termsOfPayment: findField(['Terms of Payment', 'TermsOfPayment', 'Payment Terms'])?.InternalName || 'TermsofPayment',
            licence: findField(['Licence', 'License'])?.InternalName || 'Licence',
            banker: findField(['Banker'])?.InternalName || 'Banker',
            insurance: findField(['Insurance'])?.InternalName || 'Insurance',
            importLicence: findField(['Import Licence', 'ImportLicence', 'Import License', 'ImportLicense'])?.InternalName || 'ImportLicence',
            inspection: findField(['Inspection'])?.InternalName || 'Inspection',
            
            slNo: findField(['SI No', 'SL no', 'SLno', 'SlNo', 'SINo', 'Sl No'])?.InternalName || 'SLno',
            productHeader: findField(['Product'])?.InternalName || 'Product',
            productName: findField(['Product name', 'Productname', 'ProductName', 'Product_x0020_name'])?.InternalName || 'Product_x0020_name',
            description: findField(['Description of Product', 'Description', 'Product Description'])?.InternalName || 'DescriptionofProduct',
            orderQuantity: findField(['Qty', 'Quantity', 'OrderQuantity'])?.InternalName || 'Qty',
            unitRate: findField(['Unit Price', 'UnitPrice', 'Rate', 'Unitrate', 'UnitRate', 'Price'])?.InternalName || 'UnitPrice',
            amount: findField(['Total amount', 'Totalamount', 'Amount'])?.InternalName || 'Totalamount',
            gstNo: findField(['GST No', 'GSTNo', 'GSTIN', 'GST no:', 'GST no', 'GSTno'])?.InternalName || 'GSTno',
            gstPercent: findField(['GST%', 'GSTPercent', 'GST_x0025_', 'GST Percentage'])?.InternalName || 'GST_x0025_'
          };

          const fieldTypes: any = {};
          fields.forEach((f: any) => {
            if (f.InternalName) {
              fieldTypes[f.InternalName] = f.TypeAsString;
            }
          });
          this.resolvedITPOFieldTypes = fieldTypes;
          SPService.globalFieldTypesCache.it = fieldTypes;
          if (resolvedIT.prLookup === 'PRRef_x003a_number' && fieldTypes.PurchaseOrderRefNumber === 'Lookup') {
            resolvedIT.prLookup = 'PurchaseOrderRefNumber';
          }
          this.resolvedITPOFieldMap = resolvedIT;
          console.log("[SPService] Resolved PO_IT list fields:", resolvedIT);
          return resolvedIT;
        } else {
          const resolved = {
            vendor: findField(['Vendor Details', 'VendorDetails', 'Vendor'])?.InternalName || fallbackMap.vendor,
            poReference: findField(['PurchaseOrderReferenceNumber', 'Purchase Order Reference number', 'PO Reference number', 'PO Reference', 'PR Number', 'ReferenceNumber'])?.InternalName || fallbackMap.poReference,
            prLookup: findField(['PR Ref: number', 'PR Ref number', 'PRRef_x003a_number', 'PRRef'])?.InternalName || fallbackMap.prLookup,
            quotationReference: findField(['Quotation Ref: number', 'Quotation Ref number', 'Your Quotation Reference number', 'Quotation Reference', 'QuotationReference', 'YourQuotationReferenceNumber'])?.InternalName || fallbackMap.quotationReference,
            poDate: findField(['PO generated Date', 'PO generated time', 'POgeneratedtime', 'PO Date', 'PODate'])?.InternalName || fallbackMap.poDate,
            vendorCode: findField(['Vendor Code', 'VendorCode'])?.InternalName || fallbackMap.vendorCode,
            attn: findField(['ATTN'])?.InternalName || fallbackMap.attn,
            purchaseType: findField(['Purchase Type', 'PurchaseType'])?.InternalName || fallbackMap.purchaseType,
            deliverySchedule: findField(['Delivery Schedule', 'DeliverySchedule', 'DeliveryShedule', 'Delivery Shedule'])?.InternalName || fallbackMap.deliverySchedule,
            termsOfPayment: findField(['Terms of Payment', 'Payment Terms', 'TermsOfPayment'])?.InternalName || fallbackMap.termsOfPayment,
            freightForwarded: findField(['Freight Forwarded', 'FreightForwarded', 'FreightForwaded', 'Freight Forwaded'])?.InternalName || fallbackMap.freightForwarded,
            insurance: findField(['Insurance'])?.InternalName || fallbackMap.insurance,
            gstNo: findField(['GST No', 'GSTNo', 'GSTIN', 'GST no:', 'GST no'])?.InternalName || fallbackMap.gstNo,
            slNo: findField(['SL no', 'Serial Number', 'SLno', 'SlNo'])?.InternalName || fallbackMap.slNo,
            partNo: findField(['Part no', 'Part Number', 'Partno', 'PartNo'])?.InternalName || fallbackMap.partNo,
            modelNo: findField(['Model no', 'Model Number', 'Modelno', 'ModelNo'])?.InternalName || fallbackMap.modelNo,
            description: findField(['Description'])?.InternalName || fallbackMap.description,
            unit: findField(['Unit'])?.InternalName || fallbackMap.unit,
            orderQuantity: findField(['Order Quantity', 'Quantity', 'OrderQuantity', 'Qty'])?.InternalName || fallbackMap.orderQuantity,
            unitRate: findField(['Unit/rate', 'Rate', 'Unitrate', 'UnitRate', 'Price'])?.InternalName || fallbackMap.unitRate,
            amount: findField(['Amount'])?.InternalName || fallbackMap.amount,
            gstPercent: findField(['GST%', 'GSTPercent', 'GST_x0025_', 'GST Percentage'])?.InternalName || 'GST_x0025_'
          };

          const fieldTypes: any = {};
          fields.forEach((f: any) => {
            if (f.InternalName) {
              fieldTypes[f.InternalName] = f.TypeAsString;
            }
          });
          this.resolvedPOFieldTypes = fieldTypes;
          SPService.globalFieldTypesCache.nonIT = fieldTypes;
          if (resolved.prLookup === 'PRRef_x003a_number' && fieldTypes.PurchaseOrderReferenceNumber === 'Lookup') {
            resolved.prLookup = 'PurchaseOrderReferenceNumber';
          }
          console.log("[SPService] Resolved Purchase Order list fields:", resolved);
          this.resolvedPOFieldMap = resolved;
          return resolved;
        }
      }
    } catch (e) {
      console.warn("Failed to resolve PO field mapping dynamically, using fallbacks:", e);
    }

    if (isIT) {
      const fallbackMapIT = {
        vendor: 'Title',
        poReference: 'PurchaseOrderRefNumber',
        prLookup: 'PRRef_x003a_number',
        quotationReference: 'YourQuotationRefNumber',
        poDate: 'PODate',
        vendorCode: 'VendorCode',
        internalRef: 'InternalRef',
        address: 'Address',
        deliverySchedule: 'DeliveryShedule',
        termsOfPayment: 'TermsofPayment',
        licence: 'Licence',
        banker: 'Banker',
        insurance: 'Insurance',
        importLicence: 'ImportLicence',
        inspection: 'Inspection',
        gstPercent: 'GST_x0025_',
        slNo: 'SLno',
        productHeader: 'Product',
        productName: 'Product_x0020_name',
        description: 'DescriptionofProduct',
        orderQuantity: 'Qty',
        unitRate: 'UnitPrice',
        amount: 'Totalamount'
      };
      this.resolvedITPOFieldMap = fallbackMapIT;
      return fallbackMapIT;
    } else {
      this.resolvedPOFieldMap = fallbackMap;
      return fallbackMap;
    }
  }

  public async ensureListFieldsExist(listTitle: string): Promise<void> {
    const isIT = listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1);
    const siteUrl = Endpoints.SiteUrl;
    
    try {
      const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title`;
      const response = await this.context.spHttpClient.get(
        fieldsUrl,
        SPHttpClient.configurations.v1
      );
      
      if (!response.ok) {
        throw new Error(`Failed to retrieve fields for list ${listTitle}`);
      }

      const data = await response.json();
      const existingFields = data.value || [];

      const hasField = (name: string): boolean => {
        const cleanName = name.toLowerCase().replace(/[^a-z0-9]/g, '');
        return existingFields.some((f: any) => 
          (f.InternalName && f.InternalName.toLowerCase().replace(/[^a-z0-9]/g, '') === cleanName) ||
          (f.Title && f.Title.toLowerCase().replace(/[^a-z0-9]/g, '') === cleanName)
        );
      };

      const requiredFields = isIT ? [
        { name: 'PurchaseOrderRefNumber', kind: 2 },
        { name: 'YourQuotationRefNumber', kind: 2 },
        { name: 'PODate', kind: 2 },
        { name: 'VendorCode', kind: 2 },
        { name: 'InternalRef', kind: 2 },
        { name: 'Address', kind: 2 },
        { name: 'DeliveryShedule', kind: 2 },
        { name: 'TermsofPayment', kind: 2 },
        { name: 'Licence', kind: 2 },
        { name: 'Banker', kind: 2 },
        { name: 'Insurance', kind: 2 },
        { name: 'ImportLicence', kind: 2 },
        { name: 'Inspection', kind: 2 },
        { name: 'Product', kind: 2 },
        { name: 'SLno', kind: 9 },
        { name: 'Product_x0020_name', kind: 2 },
        { name: 'DescriptionofProduct', kind: 2 },
        { name: 'Qty', kind: 9 },
        { name: 'UnitPrice', kind: 9 },
        { name: 'Totalamount', kind: 9 },
        { name: 'GSTno', kind: 2 },
        { name: 'PRRef_x003a_number', kind: 2 }
      ] : [
        { name: 'VendorDetails', kind: 2 },
        { name: 'PurchaseOrderReferenceNumber', kind: 2 },
        { name: 'YourQuotationReferenceNumber', kind: 2 },
        { name: 'PODate', kind: 2 },
        { name: 'VendorCode', kind: 2 },
        { name: 'ATTN', kind: 2 },
        { name: 'PurchaseType', kind: 2 },
        { name: 'DeliverySchedule', kind: 2 },
        { name: 'TermsOfPayment', kind: 2 },
        { name: 'FreightForwarded', kind: 2 },
        { name: 'Insurance', kind: 2 },
        { name: 'GSTNo', kind: 2 },
        { name: 'SLno', kind: 9 },
        { name: 'Partno', kind: 2 },
        { name: 'Modelno', kind: 2 },
        { name: 'Description', kind: 2 },
        { name: 'Unit', kind: 2 },
        { name: 'OrderQuantity', kind: 9 },
        { name: 'Unitrate', kind: 9 },
        { name: 'Amount', kind: 9 }
      ];

      for (const field of requiredFields) {
        if (!hasField(field.name)) {
          console.log(`[SPService] Column '${field.name}' not found. Creating it in '${listTitle}'...`);
          const createUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields`;
          let fieldBody: any = {
            'Title': field.name === 'GST_x0025_' ? 'GST%' : field.name,
            'FieldTypeKind': field.kind,
            'Required': false
          };
          if (field.kind === 6) {
            fieldBody = {
              '__metadata': { 'type': 'SP.FieldChoice' },
              'Title': field.name === 'GST_x0025_' ? 'GST%' : field.name,
              'FieldTypeKind': 6,
              'Required': false,
              'Choices': { 'results': ['18', '12', '5'] },
              'EditFormat': 0
            };
          }
          const createResponse = await this.context.spHttpClient.post(
            createUrl,
            SPHttpClient.configurations.v1,
            {
              headers: {
                'Accept': 'application/json;odata=nometadata',
                'Content-Type': 'application/json;odata=nometadata'
              },
              body: JSON.stringify(fieldBody)
            }
          );
          if (createResponse.ok) {
            console.log(`[SPService] Successfully created column '${field.name}'`);
          } else {
            const errBody = await createResponse.text();
            console.error(`[SPService] Failed to create column '${field.name}':`, errBody);
          }
        }
      }
      
      if (isIT) {
        this.resolvedITPOFieldMap = null;
      } else {
        this.resolvedPOFieldMap = null;
      }

    } catch (e) {
      console.warn("Failed to check/create list columns automatically:", e);
    }
  }

  public async getPurchaseOrderItems(prId: number, requestType?: string): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseOrderListTitle(requestType);
    const fieldMap = await this.getPOFieldMap(listTitle);
    const isIT = (requestType && requestType.toLowerCase() === 'it') || (listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1));

    const prLookupField = fieldMap.prLookup || 'PRRef_x003a_number';
    const fieldType = (isIT ? (this.resolvedITPOFieldTypes && this.resolvedITPOFieldTypes[prLookupField]) : (this.resolvedPOFieldTypes && this.resolvedPOFieldTypes[prLookupField])) || '';
    
    let prFilter = '';
    if (fieldType === 'Lookup') {
      const lookupIdKey = prLookupField.endsWith('Id') ? prLookupField : prLookupField + 'Id';
      prFilter = `${lookupIdKey} eq ${prId}`;
    } else if (fieldType === 'Number' || fieldType === 'Integer') {
      prFilter = `${prLookupField} eq ${prId}`;
    } else {
      prFilter = `${prLookupField} eq '${prId}'`;
    }

    try {
      const getUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$filter=${prFilter}`;
      const response = await this.context.spHttpClient.get(getUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        return data.value || [];
      }
    } catch (e) {
      console.warn("Failed to get PO items:", e);
    }
    return [];
  }

  public async deletePurchaseOrderItems(prId: number, requestType?: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = await this.getPurchaseOrderListTitle(requestType);
    const fieldMap = await this.getPOFieldMap(listTitle);
    const isIT = (requestType && requestType.toLowerCase() === 'it') || (listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1));

    const prLookupField = fieldMap.prLookup || 'PRRef_x003a_number';
    const fieldType = (isIT ? (this.resolvedITPOFieldTypes && this.resolvedITPOFieldTypes[prLookupField]) : (this.resolvedPOFieldTypes && this.resolvedPOFieldTypes[prLookupField])) || '';
    
    let prFilter = '';
    if (fieldType === 'Lookup') {
      const lookupIdKey = prLookupField.endsWith('Id') ? prLookupField : prLookupField + 'Id';
      prFilter = `${lookupIdKey} eq ${prId}`;
    } else if (fieldType === 'Number' || fieldType === 'Integer') {
      prFilter = `${prLookupField} eq ${prId}`;
    } else {
      prFilter = `${prLookupField} eq '${prId}'`;
    }

    try {
      const getUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id&$filter=${prFilter}`;
      const response = await this.context.spHttpClient.get(getUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = data.value || [];
        for (const item of items) {
          const deleteUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${item.Id})`;
          await this.deleteItem(deleteUrl);
        }
      }
    } catch (e) {
      console.warn("Failed to delete existing PO items:", e);
    }
  }

  public async createPurchaseOrder(poDetails: any, items: any[], requestType?: string): Promise<void> {
    const listTitle = await this.getPurchaseOrderListTitle(requestType);
    
    // 1. Ensure all missing columns are created in the list
    await this.ensureListFieldsExist(listTitle);

    const siteUrl = Endpoints.SiteUrl;
    const fieldMap = await this.getPOFieldMap(listTitle);
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const isIT = (requestType && requestType.toLowerCase() === 'it') || (listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1));

    const formatValue = (key: string, value: any): any => {
      const internalName = fieldMap[key];
      if (!internalName) return value;
      const type = (isIT ? (this.resolvedITPOFieldTypes && this.resolvedITPOFieldTypes[internalName]) : (this.resolvedPOFieldTypes && this.resolvedPOFieldTypes[internalName])) || '';
      
      const isNumericField = 
        type === 'Number' || type === 'Currency' || type === 'Integer' ||
        (type === '' && (
          ['slno', 'qty', 'unitprice', 'totalamount', 'orderquantity', 'unitrate', 'amount'].indexOf(key.toLowerCase()) !== -1 ||
          ['slno', 'qty', 'unitprice', 'totalamount', 'orderquantity', 'unitrate', 'amount'].indexOf(internalName.toLowerCase()) !== -1
        ));

      if (isNumericField) {
        const num = Number(value);
        return isNaN(num) ? 0 : num;
      }
      
      if (type === 'DateTime' || key.toLowerCase().indexOf('date') !== -1 || internalName.toLowerCase().indexOf('date') !== -1) {
        if (!value) return null;
        try {
          const d = new Date(value);
          if (!isNaN(d.getTime())) {
            // Strip milliseconds from the ISO string to prevent SharePoint OData deserialization crash
            return d.toISOString().split('.')[0] + 'Z';
          }
        } catch {
          // ignore
        }
        return value;
      }
      
      return value !== undefined && value !== null ? String(value) : '';
    };

    // Iterate through items and post each item as a separate row
    for (const item of items) {
      const body: any = {};
      
      // Set default Title
      body.Title = poDetails.poReference || 'Purchase Order';

      // Set PR Lookup field using smart type detection
      const prLookupField = fieldMap.prLookup;
      if (prLookupField && poDetails.prId) {
        const fieldType = (isIT ? (this.resolvedITPOFieldTypes && this.resolvedITPOFieldTypes[prLookupField]) : (this.resolvedPOFieldTypes && this.resolvedPOFieldTypes[prLookupField])) || '';
        if (fieldType === 'Lookup') {
          const lookupIdKey = prLookupField.endsWith('Id') ? prLookupField : prLookupField + 'Id';
          body[lookupIdKey] = Number(poDetails.prId);
        } else {
          body[prLookupField] = formatValue('prLookup', poDetails.prId);
        }
      }

      if (isIT) {
        body[fieldMap.vendor] = formatValue('vendor', poDetails.vendor);
        const poRefField = fieldMap.poReference;
        const poRefType = (this.resolvedITPOFieldTypes && this.resolvedITPOFieldTypes[poRefField]) || '';
        if (poRefType !== 'Lookup') {
          body[poRefField] = formatValue('poReference', poDetails.poReference);
        }
        body[fieldMap.quotationReference] = formatValue('quotationReference', poDetails.quotationReference);
        body[fieldMap.poDate] = formatValue('poDate', poDetails.poDate);
        body[fieldMap.vendorCode] = formatValue('vendorCode', poDetails.vendorCode);
        body[fieldMap.internalRef] = formatValue('internalRef', poDetails.internalRef);
        body[fieldMap.address] = formatValue('address', poDetails.address);
        body[fieldMap.deliverySchedule] = formatValue('deliverySchedule', poDetails.deliverySchedule);
        body[fieldMap.termsOfPayment] = formatValue('termsOfPayment', poDetails.termsOfPayment);
        body[fieldMap.licence] = formatValue('licence', poDetails.licence);
        body[fieldMap.banker] = formatValue('banker', poDetails.banker);
        body[fieldMap.insurance] = formatValue('insurance', poDetails.insurance);
        body[fieldMap.importLicence] = formatValue('importLicence', poDetails.importLicence);
        body[fieldMap.inspection] = formatValue('inspection', poDetails.inspection);
        if (fieldMap.gstNo) {
          body[fieldMap.gstNo] = formatValue('gstNo', poDetails.gstNo);
        }


        if (fieldMap.productHeader) {
          body[fieldMap.productHeader] = formatValue('productHeader', poDetails.product);
        }

        body[fieldMap.slNo] = formatValue('slNo', item.slNo);
        if (fieldMap.productName) {
          body[fieldMap.productName] = formatValue('productName', item.product);
        }
        body[fieldMap.description] = formatValue('description', item.description);
        body[fieldMap.orderQuantity] = formatValue('orderQuantity', item.orderQuantity);
        body[fieldMap.unitRate] = formatValue('unitRate', item.unitRate);
        body[fieldMap.amount] = formatValue('amount', item.amount);
      } else {
        body[fieldMap.vendor] = formatValue('vendor', poDetails.vendor);
        const poRefField = fieldMap.poReference;
        const poRefType = (this.resolvedPOFieldTypes && this.resolvedPOFieldTypes[poRefField]) || '';
        if (poRefType !== 'Lookup') {
          body[poRefField] = formatValue('poReference', poDetails.poReference);
        }
        body[fieldMap.quotationReference] = formatValue('quotationReference', poDetails.quotationReference);
        body[fieldMap.poDate] = formatValue('poDate', poDetails.poDate);
        body[fieldMap.vendorCode] = formatValue('vendorCode', poDetails.vendorCode);
        body[fieldMap.attn] = formatValue('attn', poDetails.attn);
        body[fieldMap.purchaseType] = formatValue('purchaseType', poDetails.purchaseType);
        body[fieldMap.deliverySchedule] = formatValue('deliverySchedule', poDetails.deliverySchedule);
        body[fieldMap.termsOfPayment] = formatValue('termsOfPayment', poDetails.termsOfPayment);
        body[fieldMap.freightForwarded] = formatValue('freightForwarded', poDetails.freightForwarded);
        body[fieldMap.insurance] = formatValue('insurance', poDetails.insurance);
        body[fieldMap.gstNo] = formatValue('gstNo', poDetails.gstNo);


        body[fieldMap.slNo] = formatValue('slNo', item.slNo);
        body[fieldMap.partNo] = formatValue('partNo', item.partNo);
        body[fieldMap.modelNo] = formatValue('modelNo', item.modelNo);
        body[fieldMap.description] = formatValue('description', item.description);
        body[fieldMap.unit] = formatValue('unit', item.unit);
        body[fieldMap.orderQuantity] = formatValue('orderQuantity', item.orderQuantity);
        body[fieldMap.unitRate] = formatValue('unitRate', item.unitRate);
        body[fieldMap.amount] = formatValue('amount', item.amount);
      }

      const headers = {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata'
      };

      const response = await this.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        {
          headers,
          body: JSON.stringify(body)
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        console.error("Failed to save PO row. Payload:", body, "Error:", errorText);
        throw new Error(`Failed to save PO row for item ${item.slNo}: ${errorText}. Request Payload: ${JSON.stringify(body)}`);
      }
    }
  }

  public async getFAQs(): Promise<IFAQ[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.FAQs;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title,Answer,Category,Visibility,Status,Order&$orderby=Order asc,Id desc`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Error fetching FAQs: ${errorText}`);
      }
      const data = await response.json();
      return data.value || [];
    } catch (error) {
      console.error("Failed to fetch FAQs from SharePoint. Returning mock fallback.", error);
      // Fallback mock data in case the SharePoint list is not provisioned yet
      return [
        {
          Id: 1,
          Title: "How to reset your password",
          Answer: "To reset your password, visit the Microsoft Self-Service Password Reset portal at https://passwordreset.microsoftonline.com, verify your identity using dynamic MFA, and complete the password change process.",
          Category: "Access",
          Visibility: "Public",
          Status: "Published",
          Order: 1
        },
        {
          Id: 2,
          Title: "VPN setup guide",
          Answer: "To set up the corporate VPN, download and install the Cisco Secure Client, configure the connection URL to vpn.company.com, enter your corporate credentials, and approve the Microsoft Authenticator MFA request.",
          Category: "Network",
          Visibility: "Public",
          Status: "Published",
          Order: 2
        },
        {
          Id: 3,
          Title: "Security incident protocol",
          Answer: "If you detect or suspect a security breach, disconnect your machine from the network immediately, lock the screen, and notify the Security Operations Center (SOC) at soc@company.com or via emergency extension 9911.",
          Category: "Security",
          Visibility: "Private",
          Status: "Published",
          Order: 3
        }
      ];
    }
  }

  public async createFAQ(faq: Omit<IFAQ, 'Id'>): Promise<IFAQ> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.FAQs;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    const body = {
      Title: faq.Title,
      Answer: faq.Answer,
      Category: faq.Category,
      Visibility: faq.Visibility,
      Status: faq.Status,
      Order: faq.Order || 0
    };
    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata' }
    };
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) throw new Error(`Error creating FAQ: ${await response.text()}`);
    return await response.json();
  }

  public async updateFAQ(id: number, faq: Partial<IFAQ>): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.FAQs;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    const body: any = {};
    if (faq.Title !== undefined) body.Title = faq.Title;
    if (faq.Answer !== undefined) body.Answer = faq.Answer;
    if (faq.Category !== undefined) body.Category = faq.Category;
    if (faq.Visibility !== undefined) body.Visibility = faq.Visibility;
    if (faq.Status !== undefined) body.Status = faq.Status;
    if (faq.Order !== undefined) body.Order = faq.Order;

    const spOpts: ISPHttpClientOptions = {
      body: JSON.stringify(body),
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      }
    };
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) throw new Error(`Error updating FAQ: ${await response.text()}`);
  }

  public async deleteFAQ(id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.FAQs;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    const spOpts: ISPHttpClientOptions = {
      headers: { 'Accept': 'application/json;odata=nometadata', 'IF-MATCH': '*', 'X-HTTP-Method': 'DELETE' }
    };
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
    if (!response.ok) throw new Error(`Error deleting FAQ: ${await response.text()}`);
  }

  public async getPurchaseRequestAttachments(itemId: number): Promise<Array<{ FileName: string; ServerRelativeUrl: string }>> {
    const listTitle = await this.getPurchaseRequestListTitle();
    const url = `${Endpoints.SiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})/AttachmentFiles`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) throw new Error(`Failed to fetch attachments: ${await response.text()}`);
    return (await response.json()).value || [];
  }

  public async uploadPurchaseRequestAttachment(itemId: number, file: File): Promise<void> {
    await this.uploadAttachment(await this.getPurchaseRequestListTitle(), itemId, file);
  }

  public async uploadPurchaseTransactionAttachment(itemId: number, file: File): Promise<void> {
    const listTitle = await this.getPurchaseTransactionsListTitle();
    await this.uploadAttachment(listTitle, itemId, file);
  }

  public async deletePurchaseRequestAttachment(itemId: number, fileName: string): Promise<void> {
    const listTitle = await this.getPurchaseRequestListTitle();
    const url = `${Endpoints.SiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})/AttachmentFiles/getByFileName('${encodeURIComponent(fileName)}')`;
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, { headers: { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' } });
    if (!response.ok) throw new Error(`Failed to delete attachment ${fileName}: ${await response.text()}`);
  }

  public async getDivisionChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Division';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Title&$orderby=Title`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = (data.value || []).map((item: any) => item.Title).filter(Boolean);
        if (items.length > 0) return items;
      }
    } catch (e) {
      console.warn("Failed to fetch Division choices:", e);
    }
    return ['STC_TVM', 'STC_BLR', 'STC_UK', 'SRC_JAP'];
  }

  public async getDepartmentChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Department';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Title&$orderby=Title`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = (data.value || []).map((item: any) => item.Title).filter(Boolean);
        if (items.length > 0) return items;
      }
    } catch (e) {
      console.warn("Failed to fetch Department choices:", e);
    }
    return ['HR', 'Finance', 'IT', 'Engineering'];
  }

  public async getBusinessUnitChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = 'Business Unit';
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Title&$orderby=Title`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = (data.value || []).map((item: any) => item.Title).filter(Boolean);
        if (items.length > 0) return items;
      }
    } catch (e) {
      console.warn("Failed to fetch Business Unit choices:", e);
    }
    return ['Cyber Security', 'Automotive', 'AI'];
  }

  public async getMaterialTypeChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.MaterialType;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Title&$orderby=Title`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const items = (data.value || []).map((item: any) => item.Title).filter(Boolean);
        if (items.length > 0) {
          // Ensure Others is always last
          const withoutOthers = items.filter((item: string) => item.toLowerCase() !== 'others');
          return [...withoutOthers, 'Others'];
        }
      }
    } catch (e) {
      console.warn("Failed to fetch Material Type choices from 'Material Type' list:", e);
    }
    return ['Hardware', 'Software', 'Licences', 'Others'];
  }

  public async getTicketStatusChoices(): Promise<string[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.Tickets;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields/getByInternalNameOrTitle('Status')`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        if (data.Choices && data.Choices.length > 0) {
          return data.Choices;
        }
      }
    } catch (e) {
      console.warn("Failed to fetch Ticket Status choices from column metadata:", e);
    }
    return ['New', 'Assigned', 'In Progress', 'Pending', 'Resolved', 'Closed'];
  }

  public async getMasterData(listTitle: string): Promise<IMasterItem[]> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id,Title&$orderby=Title`;
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) throw new Error(`Failed to fetch master data from ${listTitle}: ${await response.text()}`);
    const data = await response.json();
    return data.value || [];
  }

  public async addMasterData(listTitle: string, title: string): Promise<IMasterItem> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
    const body = JSON.stringify({ Title: title });
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': ''
      },
      body
    });
    if (!response.ok) throw new Error(`Failed to add item to ${listTitle}: ${await response.text()}`);
    const data = await response.json();
    return data;
  }

  public async deleteMasterData(listTitle: string, id: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'X-HTTP-Method': 'DELETE',
        'IF-MATCH': '*'
      }
    });
    if (!response.ok) throw new Error(`Failed to delete item from ${listTitle}: ${await response.text()}`);
  }

  public async getUserLogsFields(): Promise<{ timestamp: string; user: string; role: string; action: string }> {
    if (this.resolvedUserLogsFields) return this.resolvedUserLogsFields;

    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('User Logs')/fields?$select=InternalName,Title,TypeAsString`;
    
    const result = {
      timestamp: 'Timestamp',
      user: 'User',
      role: 'Role',
      action: 'Action'
    };

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        const fields = data.value || [];
        
        const findField = (options: string[]): string | undefined => {
          for (const opt of options) {
            const match = fields.find((f: any) => 
              f.InternalName.toLowerCase() === opt.toLowerCase() || 
              f.Title.toLowerCase() === opt.toLowerCase()
            );
            if (match) return match.InternalName;
          }
          return undefined;
        };

        const resolvedTimestamp = findField(['timestamp', 'Time', 'Created']);
        const resolvedUser = findField(['user', 'UserName', 'Author']);
        const resolvedRole = findField(['role', 'UserRole']);
        const resolvedAction = findField(['action', 'Title']);

        if (resolvedTimestamp) result.timestamp = resolvedTimestamp;
        if (resolvedUser) result.user = resolvedUser;
        if (resolvedRole) result.role = resolvedRole;
        if (resolvedAction) result.action = resolvedAction;
      }
    } catch (e) {
      console.warn("⚠️ Failed to dynamically resolve 'User Logs' schema, using fallbacks:", e);
    }

    this.resolvedUserLogsFields = result;
    return result;
  }

  public async logUserAction(action: string): Promise<void> {
    try {
      const siteUrl = Endpoints.SiteUrl;
      const url = `${siteUrl}/_api/web/lists/getByTitle('User Logs')/items`;
      const fields = await this.getUserLogsFields();
      
      const authService = new AuthService(this.context);
      const userInfo = await authService.getCurrentUserInfo();

      const body: any = {};
      
      body[fields.timestamp] = new Date().toISOString();
      body[fields.user] = userInfo.displayName || userInfo.email;
      body[fields.role] = userInfo.role;
      body[fields.action] = action;

      if (!body.Title) {
        body.Title = action;
      }

      const spOpts: ISPHttpClientOptions = {
        body: JSON.stringify(body),
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        }
      };

      const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, spOpts);
      if (!response.ok) {
        const errorText = await response.text();
        console.error("❌ Failed to write audit log in 'User Logs' list. Status:", response.status, errorText);
      }
    } catch (e) {
      console.error("❌ Failed to write audit log in 'User Logs' list:", e);
    }
  }

  public async getUserLogs(): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const fields = await this.getUserLogsFields();
    
    const selectFields = ['Id', 'Created'];
    const resolvedFields = [fields.timestamp, fields.user, fields.role, fields.action];
    resolvedFields.forEach(f => {
      if (f && selectFields.indexOf(f) === -1) {
        selectFields.push(f);
      }
    });

    const url = `${siteUrl}/_api/web/lists/getByTitle('User Logs')/items?$select=${selectFields.join(',')}&$orderby=Created desc`;
    
    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(errorText);
      }
      const data = await response.json();
      return (data.value || []).map((item: any) => {
        const rawDate = item[fields.timestamp] || item.Created;
        let dateStr = '';
        try {
          const d = new Date(rawDate);
          if (isNaN(d.getTime())) {
            dateStr = rawDate;
          } else {
            const year = d.getFullYear();
            const month = this.padZero(d.getMonth() + 1);
            const day = this.padZero(d.getDate());
            let hours = d.getHours();
            const minutes = this.padZero(d.getMinutes());
            const ampm = hours >= 12 ? 'PM' : 'AM';
            hours = hours % 12;
            hours = hours ? hours : 12;
            const hoursStr = this.padZero(hours);
            dateStr = `${year}-${month}-${day} ${hoursStr}:${minutes} ${ampm}`;
          }
        } catch {
          dateStr = String(rawDate);
        }

        return {
          id: item.Id,
          timestamp: dateStr,
          user: item[fields.user] || 'Unknown',
          role: item[fields.role] || 'End User',
          action: item[fields.action] || 'Performed activity'
        };
      });
    } catch (e) {
      console.error("❌ Failed to fetch user audit logs:", e);
      return [];
    }
  }

  public async getLatestPOFile(prNumber: string, prId?: number): Promise<{ file?: { Name: string; ServerRelativeUrl: string }; debugLog: string }> {
    const webUrl = Endpoints.SiteUrl;
    
    // Derive server-relative URL from Endpoints.SiteUrl
    let serverRelativeUrl = '';
    const match = webUrl.match(/https?:\/\/[^/]+(.*)/);
    serverRelativeUrl = match ? match[1] : '';
    
    // Safety: Trim trailing slash and handle double slashes
    const cleanUrl = (serverRelativeUrl === '/' ? '' : serverRelativeUrl).replace(/\/$/, '');
    
    const paths = [
      `${cleanUrl}/Shared Documents/PO`.replace(/\/+/g, '/'),
      `${cleanUrl}/Documents/PO`.replace(/\/+/g, '/')
    ];

    let debugLog = `Search started for PR Number: "${prNumber}", PR ID: ${prId}\n`;
    debugLog += `Web URL: "${webUrl}", Server Relative URL: "${serverRelativeUrl}"\n`;
    debugLog += `Paths to search: ${JSON.stringify(paths)}\n\n`;

    for (const path of paths) {
      try {
        const url = `${webUrl.replace(/\/$/, '')}/_api/web/getFolderByServerRelativeUrl('${path.replace(/'/g, "''")}')/Files?$select=Name,ServerRelativeUrl,TimeCreated`;
        debugLog += `Querying path: "${path}"...\n`;
        debugLog += `Calling URL: "${url}"\n`;
        
        const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        debugLog += `HTTP status: ${response.status} (${response.statusText})\n`;
        
        if (response.ok) {
          const data = await response.json();
          const files = (data && data.value) ? data.value : [];
          debugLog += `Total files found in folder: ${files.length}\n`;
          
          if (files.length > 0) {
            // Log all file names in folder for debugging
            debugLog += `Files list:\n` + files.map((f: any) => ` - ${f.Name} (Created: ${f.TimeCreated})`).join('\n') + `\n`;

            const filteredFiles = files.filter((f: any) => {
              const nameLower = f.Name.toLowerCase();
              const prNumLower = prNumber.toLowerCase();
              
              // Only match PDF files (ends with .pdf)
              const hasPdfExt = nameLower.substring(nameLower.length - 4) === '.pdf';
              if (!hasPdfExt) return false;

              // 1. Exact match
              if (nameLower.indexOf(prNumLower) !== -1) return true;

              // 2. Match with slashes replaced by underscores (e.g. PR-26-27/046 -> PR-26-27_046)
              const underScorePR = prNumLower.replace(/\//g, '_');
              if (nameLower.indexOf(underScorePR) !== -1) return true;

              // 3. Clean match (no symbols/hyphens/underscores at all)
              const cleanName = nameLower.replace(/[^a-z0-9]/g, '');
              const cleanPRNum = prNumLower.replace(/[^a-z0-9]/g, '');
              if (cleanName.indexOf(cleanPRNum) !== -1) return true;

              // 4. Match using the raw or padded ID (e.g. _046_ or _46_ or _0046_)
              if (prId !== undefined) {
                const idStr = String(prId);
                const paddedId2 = ('0' + idStr).slice(-2);
                const paddedId3 = ('00' + idStr).slice(-3);
                
                if (nameLower.indexOf(`_${idStr}_`) !== -1 || 
                    nameLower.indexOf(`_${paddedId2}_`) !== -1 || 
                    nameLower.indexOf(`_${paddedId3}_`) !== -1 ||
                    nameLower.indexOf(`_${idStr}.`) !== -1 ||
                    nameLower.indexOf(`_${paddedId2}.`) !== -1 ||
                    nameLower.indexOf(`_${paddedId3}.`) !== -1) {
                  return true;
                }
              }

              return false;
            });

            debugLog += `Matched files count after filtering: ${filteredFiles.length}\n`;

            if (filteredFiles.length > 0) {
              filteredFiles.sort((a: any, b: any) => {
                return new Date(b.TimeCreated).getTime() - new Date(a.TimeCreated).getTime();
              });
              
              const selected = filteredFiles[0];
              debugLog += `Selected latest matching file: "${selected.Name}" (${selected.ServerRelativeUrl})\n`;
              return {
                file: {
                  Name: selected.Name,
                  ServerRelativeUrl: selected.ServerRelativeUrl
                },
                debugLog
              };
            } else {
              debugLog += `No files in "${path}" matched the PR criteria.\n`;
            }
          } else {
            debugLog += `Folder "${path}" is empty.\n`;
          }
        } else {
          try {
            const errText = await response.text();
            debugLog += `Error response body: ${errText}\n`;
          } catch {
            // Ignore error parsing
          }
        }
      } catch (e) {
        debugLog += `Exception occurred for path "${path}": ${e instanceof Error ? e.message : String(e)}\n`;
      }
      debugLog += `\n`;
    }
    
    debugLog += `Search finished. No matching PO file was found.`;
    return { debugLog };
  }

  private padZero(num: number): string {
    return ("0" + num).slice(-2);
  }

  public getResolvedFieldTypes(isIT: boolean): any {
    return isIT ? SPService.globalFieldTypesCache.it : SPService.globalFieldTypesCache.nonIT;
  }

  public async ensureGstSlabsListExists(): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const checkUrl = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')`;
    try {
      const checkResponse = await this.context.spHttpClient.get(checkUrl, SPHttpClient.configurations.v1);
      if (checkResponse.ok) {
        // List exists, verify if GST_x0025_ field exists.
        const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/fields?$filter=InternalName eq 'GST_x0025_' or Title eq 'GST%'`;
        const fieldsResp = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
        if (fieldsResp.ok) {
          const fieldsData = await fieldsResp.json();
          if (fieldsData.value && fieldsData.value.length > 0) {
            return; // Column already exists
          }
        }
        // Column doesn't exist, create it
        const createFieldUrl = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/fields`;
        await this.context.spHttpClient.post(createFieldUrl, SPHttpClient.configurations.v1, {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata'
          },
          body: JSON.stringify({
            'Title': 'GST%',
            'FieldTypeKind': 9, // Number
            'Required': false
          })
        });
        return;
      }
    } catch (e) {
      console.warn("Error checking GST_Slabs list existence:", e);
    }

    // Create the list
    const createListUrl = `${siteUrl}/_api/web/lists`;
    const listBody = JSON.stringify({
      'Title': 'GST_Slabs',
      'BaseTemplate': 100, // Custom List
      'Description': 'GST Slabs for Helpdesk Tool'
    });
    
    const createListResponse = await this.context.spHttpClient.post(createListUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': ''
      },
      body: listBody
    });

    if (!createListResponse.ok) {
      const err = await createListResponse.text();
      if (err.indexOf('already exists') === -1) {
        throw new Error(`Failed to create GST_Slabs list: ${err}`);
      }
    }

    // Add the GST_x0025_ field
    const createFieldUrl = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/fields`;
    const fieldBody = JSON.stringify({
      'Title': 'GST%',
      'FieldTypeKind': 9, // Number
      'Required': false
    });
    await this.context.spHttpClient.post(createFieldUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata'
      },
      body: fieldBody
    });
  }

  public async getGstSlabs(): Promise<any[]> {
    await this.ensureGstSlabsListExists().catch(err => console.warn("Failed to ensure GST_Slabs list:", err));
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/items?$select=Id,Title,GST_x0025_&$orderby=Title`;
    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) {
        // Fallback to select just Id,Title if GST_x0025_ is missing
        const fallbackUrl = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/items?$select=Id,Title&$orderby=Title`;
        const fbResponse = await this.context.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1);
        if (!fbResponse.ok) throw new Error(`Failed to fetch GST Slabs: ${await fbResponse.text()}`);
        const fbData = await fbResponse.json();
        return (fbData.value || []).map((item: any) => ({
          Id: item.Id,
          Title: item.Title,
          GstPercent: Number(item.Title) || 0
        }));
      }
      const data = await response.json();
      return (data.value || []).map((item: any) => ({
        Id: item.Id,
        Title: item.Title,
        GstPercent: (item.GST_x0025_ !== undefined && item.GST_x0025_ !== null) ? Number(item.GST_x0025_) : (Number(item.Title) || 0)
      }));
    } catch (e) {
      console.warn("Failed to fetch GST Slabs via HTTP GET, returning empty array:", e);
      return [];
    }
  }

  public async addGstSlab(value: number): Promise<any> {
    await this.ensureGstSlabsListExists().catch(err => console.warn("Failed to ensure GST_Slabs list:", err));
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/items`;
    
    try {
      const body = JSON.stringify({
        Title: String(value),
        GST_x0025_: value
      });
      const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          'odata-version': ''
        },
        body
      });
      if (response.ok) return await response.json();
    } catch (e) {
      console.warn("Failed to add GST Slab with GST_x0025_ column, falling back to Title only:", e);
    }

    const fallbackBody = JSON.stringify({
      Title: String(value)
    });
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': ''
      },
      body: fallbackBody
    });
    if (!response.ok) throw new Error(`Failed to add GST Slab: ${await response.text()}`);
    return await response.json();
  }

  public async updateGstSlab(id: number, value: number): Promise<void> {
    await this.ensureGstSlabsListExists().catch(err => console.warn("Failed to ensure GST_Slabs list:", err));
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/items(${id})`;
    
    try {
      const body = JSON.stringify({
        Title: String(value),
        GST_x0025_: value
      });
      const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          'odata-version': '',
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        },
        body
      });
      if (response.ok) return;
    } catch (e) {
      console.warn("Failed to update GST Slab with GST_x0025_ column, falling back to Title only:", e);
    }

    const fallbackBody = JSON.stringify({
      Title: String(value)
    });
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': '',
        'X-HTTP-Method': 'MERGE',
        'IF-MATCH': '*'
      },
      body: fallbackBody
    });
    if (!response.ok) throw new Error(`Failed to update GST Slab: ${await response.text()}`);
  }

  public async deleteGstSlab(id: number): Promise<void> {
    await this.ensureGstSlabsListExists().catch(err => console.warn("Failed to ensure GST_Slabs list:", err));
    const siteUrl = Endpoints.SiteUrl;
    const url = `${siteUrl}/_api/web/lists/getByTitle('GST_Slabs')/items(${id})`;
    const response = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'X-HTTP-Method': 'DELETE',
        'IF-MATCH': '*'
      }
    });
    if (!response.ok) throw new Error(`Failed to delete GST Slab: ${await response.text()}`);
  }

  public async savePOAmountDetails(prId: number, totalAmount: number, gstPercent: number, gstAmount: number, grandTotal: number): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    // Check if entry for this PR already exists in "PO Amount details" list
    // If it exists, update it. If not, create it.
    const queryUrl = `${siteUrl}/_api/web/lists/getByTitle('PO Amount details')/items?$filter=PRRef_x003a_numberId eq ${prId}&$select=Id`;
    try {
      const response = await this.context.spHttpClient.get(queryUrl, SPHttpClient.configurations.v1);
      let existingId: number | null = null;
      if (response.ok) {
        const data = await response.json();
        if (data.value && data.value.length > 0) {
          existingId = data.value[0].Id;
        }
      }

      const body = {
        Title: `PR-${prId} PO Amount Details`,
        PRRef_x003a_numberId: prId,
        TotalAmount: String(totalAmount.toFixed(2)),
        GST_x0025_: String(gstPercent),
        GSTAmount: String(gstAmount.toFixed(2)),
        GrandTotal: String(grandTotal.toFixed(2))
      };

      let url = `${siteUrl}/_api/web/lists/getByTitle('PO Amount details')/items`;
      let headers: any = {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': ''
      };

      if (existingId !== null) {
        url = `${siteUrl}/_api/web/lists/getByTitle('PO Amount details')/items(${existingId})`;
        headers = {
          ...headers,
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        };
      }

      const postResponse = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers,
        body: JSON.stringify(body)
      });

      if (!postResponse.ok) {
        const errText = await postResponse.text();
        throw new Error(`Failed to save PO Amount Details: ${errText}`);
      }
    } catch (error) {
      console.error("Error saving PO Amount details:", error);
      throw error;
    }
  }

  // ==================== TRAVEL MODULE SERVICES ====================

  private resolvedTravelRequestListTitle: string | null = null;
  private resolvedTravelRequestFieldMap: any = null;
  private resolvedTravelRequestFieldTypes: { [key: string]: string } = {};
  private resolvedTravelRequestValidColumns: string[] = [];
  private resolvedTravelRequestSiteUrl: string = Endpoints.PersonalSiteUrl || Endpoints.SiteUrl;
  private resolvedTravelStatusChoices: string[] | null = null;

  public async getTravelStatusChoices(): Promise<string[]> {
    if (this.resolvedTravelStatusChoices && this.resolvedTravelStatusChoices.length > 0) {
      return this.resolvedTravelStatusChoices;
    }

    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const statusCols = [fieldMap.status, 'field_23', 'Status'].filter(Boolean) as string[];

    const sitesToTry = [Endpoints.SiteUrl, siteUrl].filter(Boolean) as string[];

    for (let sIdx = 0; sIdx < sitesToTry.length; sIdx++) {
      const s = sitesToTry[sIdx];
      for (let cIdx = 0; cIdx < statusCols.length; cIdx++) {
        const col = statusCols[cIdx];
        try {
          const url = `${s}/_api/web/lists/getByTitle('${listTitle}')/fields/getByInternalNameOrTitle('${col}')`;
          const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
          if (res.ok) {
            const data = await res.json();
            const choices: string[] = data.Choices || (data.Choices && data.Choices.results) || [];
            if (choices.length > 0) {
              console.log(`[SPService] Loaded official TravelRequest Status choices from SharePoint (${s}, col: ${col}):`, choices);
              this.resolvedTravelStatusChoices = choices;
              return choices;
            }
          }
        } catch (err) {
          // ignore
        }
      }
    }

    const fallback = ['Request submitted', 'Reporting manager Approved', 'Finance Approved', 'Admin approved', 'MD approved', 'Booked', 'Completed', 'Rejected'];
    this.resolvedTravelStatusChoices = fallback;
    return fallback;
  }

  public async getTravelRequestSiteUrl(): Promise<string> {
    await this.getTravelRequestListTitle();
    return this.resolvedTravelRequestSiteUrl || Endpoints.SiteUrl;
  }

  public async getTravelRequestListTitle(): Promise<string> {
    if (this.resolvedTravelRequestListTitle) return this.resolvedTravelRequestListTitle;
    const defaultTitle = Endpoints.Lists.TravelRequests || 'TravelRequest';

    const sitesToProbe: string[] = [];
    const addSite = (s?: string) => {
      if (s && sitesToProbe.indexOf(s) === -1) sitesToProbe.push(s);
    };
    addSite(Endpoints.SiteUrl);
    if (this.context && this.context.pageContext && this.context.pageContext.web) {
      addSite(this.context.pageContext.web.absoluteUrl);
    }
    addSite(Endpoints.PersonalSiteUrl);

    for (let i = 0; i < sitesToProbe.length; i++) {
      const site = sitesToProbe[i];
      try {
        const listsUrl = `${site}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
        const response = await this.context.spHttpClient.get(listsUrl, SPHttpClient.configurations.v1);
        if (response.ok) {
          const data = await response.json();
          const lists = data.value || (data.d && data.d.results) || [];
          for (let j = 0; j < lists.length; j++) {
            const t = (lists[j].Title || '').toLowerCase().replace(/[\s_]/g, '');
            if (t === 'travelrequest' || t === 'travelrequests') {
              console.log(`[SPService] Discovered TravelRequest list '${lists[j].Title}' at site: ${site}`);
              this.resolvedTravelRequestListTitle = lists[j].Title;
              this.resolvedTravelRequestSiteUrl = site;
              return lists[j].Title;
            }
          }
        }
      } catch (err) {
        console.warn(`[SPService] Probe for TravelRequest at ${site} encountered error:`, err);
      }
    }

    this.resolvedTravelRequestListTitle = defaultTitle;
    this.resolvedTravelRequestSiteUrl = Endpoints.SiteUrl;
    return defaultTitle;
  }

  public async getTravelRequestFieldMap(): Promise<{ [key: string]: string }> {
    if (this.resolvedTravelRequestFieldMap) return this.resolvedTravelRequestFieldMap;

    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();

    const map: any = {
      title: 'Title'
    };
    const fieldTypes: { [key: string]: string } = {
      Title: 'Text'
    };
    const validCols: string[] = ['Title'];

    const candidateSites = [Endpoints.SiteUrl, siteUrl].filter(Boolean) as string[];
    let fields: any[] = [];
    let activeSiteUrl = siteUrl;

    for (let sIdx = 0; sIdx < candidateSites.length; sIdx++) {
      const s = candidateSites[sIdx];
      try {
        const fieldsUrl = `${s}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden`;
        const response = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
        if (response.ok) {
          const data = await response.json();
          if (data.value && data.value.length > 0) {
            fields = data.value;
            activeSiteUrl = s;
            this.resolvedTravelRequestSiteUrl = s;
            break;
          }
        }
      } catch (e) {
        console.warn(`[SPService] Could not fetch fields from ${s}:`, e);
      }
    }

    if (fields.length > 0) {
      fields.forEach((f: any) => {
        if (f.InternalName) {
          fieldTypes[f.InternalName] = f.TypeAsString;
          if (!f.ReadOnlyField && !f.Hidden) {
            validCols.push(f.InternalName);
          }
        }
      });

      // Detect if this list uses the field_1..field_24 schema from imported Excel
      let hasFieldSchema = false;
      for (let i = 0; i < fields.length; i++) {
        if (fields[i].InternalName === 'field_23' || fields[i].InternalName === 'field_1') {
          hasFieldSchema = true;
          break;
        }
      }

      if (hasFieldSchema) {
        map.travelNumber = 'field_1';
        map.requestedBy = 'field_2';
        map.tripType = 'field_3';
        map.modeOfTransport = 'field_4';
        map.travelClass = 'field_5';
        map.destination = 'field_6';
        map.departureDate = 'field_7';
        map.returnDate = 'field_8';
        map.purpose = 'field_9';
        map.projectCode = 'field_10';
        map.projectName = 'field_11';
        map.subproject = 'field_12';
        map.department = 'field_13';
        map.du = 'field_14';
        map.businessUnit = 'field_15';
        map.reportingManager = 'field_16';
        map.travelAdvanceRequired = 'field_17';
        map.travelArrangedByCompany = 'field_18';
        map.accommodationArrangedByCompany = 'field_19';
        map.anticipatedCost = 'field_20';
        map.forexExchange = 'field_21';
        map.vendor = 'field_22';
        map.status = 'field_23';
        map.advanceAmount = 'field_24';
        map.bookingDetails = 'field_24';

        for (let fn = 1; fn <= 24; fn++) {
          const colName = `field_${fn}`;
          if (validCols.indexOf(colName) === -1) {
            validCols.push(colName);
          }
        }
        console.log(`[SPService] Successfully bound field_1..field_24 schema to TravelRequest at ${activeSiteUrl}`);
      } else {
        const findField = (predicates: string[]): string | undefined => {
          for (let i = 0; i < predicates.length; i++) {
            const pNorm = predicates[i].toLowerCase().replace(/[\s_x0020/]/g, '');
            for (let j = 0; j < fields.length; j++) {
              const f = fields[j];
              const intName = (f.InternalName || '').toLowerCase().replace(/[\s_x0020/]/g, '');
              const title = (f.Title || '').toLowerCase().replace(/[\s_x0020/]/g, '');
              if (intName === pNorm || title === pNorm) return f.InternalName;
            }
          }
          for (let i = 0; i < predicates.length; i++) {
            const pNorm = predicates[i].toLowerCase().replace(/[\s_x0020/]/g, '');
            if (pNorm.length < 6 || pNorm === 'advance' || pNorm === 'travel') continue;
            for (let j = 0; j < fields.length; j++) {
              const f = fields[j];
              const intName = (f.InternalName || '').toLowerCase().replace(/[\s_x0020/]/g, '');
              const title = (f.Title || '').toLowerCase().replace(/[\s_x0020/]/g, '');
              if (intName.indexOf(pNorm) !== -1 || title.indexOf(pNorm) !== -1) return f.InternalName;
            }
          }
          return undefined;
        };

        const assignIfFound = (logicalKey: string, predicates: string[]): void => {
          const foundName = findField(predicates);
          if (foundName) {
            map[logicalKey] = foundName;
          }
        };

        assignIfFound('travelNumber', ['TravelRequestNo', 'TravelNumber', 'TravelId', 'TravelRef']);
        assignIfFound('requestedBy', ['RequestedBy', 'EmployeeName', 'RequesterName', 'Name']);
        assignIfFound('tripType', ['TripType', 'Trip']);
        assignIfFound('modeOfTransport', ['Mode of Transport', 'ModeofTransport', 'Mode_x0020_of_x0020_Transport', 'TransportMode']);
        assignIfFound('travelClass', ['Class/Category', 'Class_x002f_Category', 'Class', 'Category']);
        assignIfFound('destination', ['Destination', 'To']);
        assignIfFound('departureDate', ['DepartureDate', 'FromDate', 'TravelDate', 'StartDate']);
        assignIfFound('returnDate', ['ReturnDate', 'ToDate', 'EndDate']);
        assignIfFound('purpose', ['Purpose of Travel', 'PurposeofTravel', 'Purpose_x0020_of_x0020_Travel', 'Reason']);
        assignIfFound('projectCode', ['ProjectCode', 'Project Code']);
        assignIfFound('projectName', ['Project name', 'Projectname', 'Project_x0020_name', 'Project']);
        assignIfFound('subproject', ['subproject', 'SubProject', 'Sub project']);
        assignIfFound('department', ['Department', 'Dept']);
        assignIfFound('du', ['DU', 'DeliveryUnit']);
        assignIfFound('businessUnit', ['Buisiness unit', 'Buisinessunit', 'Buisiness_x0020_unit', 'Business unit', 'BusinessUnit']);
        assignIfFound('reportingManager', ['Reporting manager', 'Reportingmanager', 'Reporting_x0020_manager', 'Manager']);
        assignIfFound('travelAdvanceRequired', ['Travel Advance Required', 'TravelAdvanceRequired', 'Travel_x0020_Advance_x0020_Required', 'AdvanceRequired']);
        assignIfFound('advanceAmount', ['AdvanceAmount', 'TravelAdvanceAmount', 'AdvanceAmt', 'AdvanceCost', 'AdvanceRequiredAmount', 'Advance_x0020_Amount']);
        if (map.advanceAmount && map.travelAdvanceRequired && map.advanceAmount === map.travelAdvanceRequired) {
          delete map.advanceAmount;
        }
        assignIfFound('travelArrangedByCompany', ['Travel Arranged by company', 'TravelArrangedbycompany', 'Travel_x0020_Arranged_x0020_by_x0020_company']);
        assignIfFound('accommodationArrangedByCompany', ['Accomodation arranged by company', 'Accomodationarrangedbycompany', 'Accomodation_x0020_arranged_x0020_by_x0020_company', 'Accommodation arranged by company', 'AccommodationArrangedByCompany']);
        assignIfFound('anticipatedCost', ['Anticipated Travel cost', 'AnticipatedTravelcost', 'Anticipated_x0020_Travel_x0020_cost', 'EstimatedCost', 'TotalCost']);
        assignIfFound('forexExchange', ['Forex exchange', 'Forexexchange', 'Forex_x0020_exchange', 'Currency']);
        assignIfFound('vendor', ['Vendor', 'TravelVendor']);
        assignIfFound('status', ['Status', 'TravelStatus', 'RequestStatus']);
        assignIfFound('bookingDetails', ['BookingDetails', 'Booking Details', 'BookingInfo']);

        console.log(`[SPService] Successfully mapped travel fields from ${activeSiteUrl}:`, map);
      }
    } else {
      console.warn(`[SPService] Could not dynamically load fields from SharePoint list '${listTitle}', using standard baseline.`);
      map.travelNumber = 'field_1';
      map.requestedBy = 'field_2';
      map.tripType = 'field_3';
      map.modeOfTransport = 'field_4';
      map.travelClass = 'field_5';
      map.destination = 'field_6';
      map.departureDate = 'field_7';
      map.returnDate = 'field_8';
      map.purpose = 'field_9';
      map.projectCode = 'field_10';
      map.projectName = 'field_11';
      map.subproject = 'field_12';
      map.department = 'field_13';
      map.du = 'field_14';
      map.businessUnit = 'field_15';
      map.reportingManager = 'field_16';
      map.travelAdvanceRequired = 'field_17';
      map.advanceAmount = 'field_24';
      map.travelArrangedByCompany = 'field_18';
      map.accommodationArrangedByCompany = 'field_19';
      map.anticipatedCost = 'field_20';
      map.forexExchange = 'field_21';
      map.vendor = 'field_22';
      map.status = 'field_23';
      map.bookingDetails = 'field_24';

      for (let fn = 1; fn <= 24; fn++) {
        validCols.push(`field_${fn}`);
      }
    }

    this.resolvedTravelRequestFieldMap = map;
    this.resolvedTravelRequestFieldTypes = fieldTypes;
    this.resolvedTravelRequestValidColumns = validCols;
    return map;
  }

  public async getTravelRequests(userEmail?: string, isElevated: boolean = false): Promise<ITravelRequest[]> {
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const siteUrl = await this.getTravelRequestSiteUrl();

    const sitesToTry: string[] = [];
    const addSite = (s?: string) => {
      if (s && sitesToTry.indexOf(s) === -1) sitesToTry.push(s);
    };
    addSite(Endpoints.SiteUrl);
    if (this.context && this.context.pageContext && this.context.pageContext.web) {
      addSite(this.context.pageContext.web.absoluteUrl);
    }
    addSite(siteUrl);
    addSite(this.resolvedTravelRequestSiteUrl);

    const titlesToTry = [listTitle, 'TravelRequest', 'Travel Requests', 'TravelRequests'];
    const uniqueTitles: string[] = [];
    for (let t = 0; t < titlesToTry.length; t++) {
      if (titlesToTry[t] && uniqueTitles.indexOf(titlesToTry[t]) === -1) {
        uniqueTitles.push(titlesToTry[t]);
      }
    }

    for (let sIdx = 0; sIdx < sitesToTry.length; sIdx++) {
      const currentSite = sitesToTry[sIdx];
      for (let lIdx = 0; lIdx < uniqueTitles.length; lIdx++) {
        const currentList = uniqueTitles[lIdx];
        try {
          let url = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items?$top=500&$expand=Author&$select=*,Author/Title,Author/EMail&$orderby=Created desc`;
          let response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
          if (!response.ok) {
            url = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items?$top=500&$orderby=Created desc`;
            response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
          }
          if (response.ok) {
            const data = await response.json();
            const items = data.value || (data.d && data.d.results) || [];
            console.log(`✅ [SPService] Fetched ${items.length} travel requests from ${currentSite} (list: ${currentList})`);
            this.resolvedTravelRequestSiteUrl = currentSite;
            this.resolvedTravelRequestListTitle = currentList;

            const mapped: ITravelRequest[] = [];
            for (let i = 0; i < items.length; i++) {
              mapped.push(this.mapRawTravelItem(items[i], fieldMap));
            }

            if (isElevated || !userEmail) {
              try {
                localStorage.setItem('nest_local_travel_requests', JSON.stringify(mapped));
              } catch {
                // ignore
              }
              return mapped;
            }

            // Filtering for non-elevated user: match by email or employee name
            const filtered: ITravelRequest[] = [];
            const lowerUser = userEmail.toLowerCase().trim();
            const userPrefix = lowerUser.split('@')[0].replace(/[._-]/g, ' ');
            for (let i = 0; i < mapped.length; i++) {
              const r = mapped[i];
              const author = (r.authorEmail || '').toLowerCase().trim();
              const reqBy = (r.requestedBy || r.employeeName || '').toLowerCase().trim();
              if (
                !lowerUser ||
                author === lowerUser ||
                author.indexOf(lowerUser) !== -1 ||
                reqBy === lowerUser ||
                reqBy.indexOf(lowerUser) !== -1 ||
                (userPrefix && reqBy.indexOf(userPrefix) !== -1)
              ) {
                filtered.push(r);
              }
            }
            try {
              localStorage.setItem('nest_local_travel_requests', JSON.stringify(filtered));
            } catch {
              // ignore
            }
            return filtered;
          }
        } catch (e) {
          console.warn(`[SPService] Error fetching travel requests from ${currentSite} (${currentList}):`, e);
        }
      }
    }

    console.warn(`[SPService] Could not load travel requests from SharePoint, returning local store.`);
    return this.getLocalStoredTravelRequests(userEmail, isElevated);
  }

  public async getTravelRequestById(id: number | string, travelNumber?: string): Promise<ITravelRequest | null> {
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const siteUrl = await this.getTravelRequestSiteUrl();

    const sitesToTry: string[] = [];
    const addSite = (s?: string) => {
      if (s && sitesToTry.indexOf(s) === -1) sitesToTry.push(s);
    };
    addSite(Endpoints.SiteUrl);
    if (this.context && this.context.pageContext && this.context.pageContext.web) {
      addSite(this.context.pageContext.web.absoluteUrl);
    }
    addSite(siteUrl);
    addSite(this.resolvedTravelRequestSiteUrl);

    const titlesToTry = [listTitle, 'TravelRequest', 'Travel Requests', 'TravelRequests'];
    const uniqueTitles: string[] = [];
    for (let t = 0; t < titlesToTry.length; t++) {
      if (titlesToTry[t] && uniqueTitles.indexOf(titlesToTry[t]) === -1) {
        uniqueTitles.push(titlesToTry[t]);
      }
    }

    const numId = Number(id);
    for (let sIdx = 0; sIdx < sitesToTry.length; sIdx++) {
      const currentSite = sitesToTry[sIdx];
      for (let lIdx = 0; lIdx < uniqueTitles.length; lIdx++) {
        const currentList = uniqueTitles[lIdx];
        try {
          if (!isNaN(numId) && numId > 0 && numId < 100000) {
            const url = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items(${numId})`;
            const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
            if (response.ok) {
              const item = await response.json();
              const raw = item.d || item;
              const mapped = this.mapRawTravelItem(raw, fieldMap);
              this.saveLocalStoredTravelRequest(mapped);
              return mapped;
            }
          }

          // Fallback query with filter (by Id, Title, or travelNumber)
          const filterParts: string[] = [];
          if (!isNaN(numId) && numId > 0 && numId < 100000) {
            filterParts.push(`Id eq ${numId}`);
          }
          if (travelNumber) {
            filterParts.push(`Title eq '${travelNumber}'`);
          }
          if (String(id).indexOf('TR-') !== -1) {
            filterParts.push(`Title eq '${id}'`);
          }

          for (let f = 0; f < filterParts.length; f++) {
            const filterUrl = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items?$filter=${encodeURIComponent(filterParts[f])}`;
            const filterResp = await this.context.spHttpClient.get(filterUrl, SPHttpClient.configurations.v1);
            if (filterResp.ok) {
              const filterData = await filterResp.json();
              const list = filterData.value || (filterData.d && filterData.d.results) || [];
              if (list.length > 0) {
                const mapped = this.mapRawTravelItem(list[0], fieldMap);
                this.saveLocalStoredTravelRequest(mapped);
                return mapped;
              }
            }
          }
        } catch (e) {
          console.warn(`[SPService] Failed to get travel request ${id} from ${currentSite} (${currentList}):`, e);
        }
      }
    }

    const localList = this.getLocalStoredTravelRequests(undefined, true);
    for (let i = 0; i < localList.length; i++) {
      if (String(localList[i].id) === String(id) || (travelNumber && localList[i].travelNumber === travelNumber)) {
        return localList[i];
      }
    }
    return null;
  }

  private mapRawTravelItem(item: any, fieldMap: any): ITravelRequest {
    const toBool = (val: any, defaultVal: boolean = false): boolean => {
      if (val === undefined || val === null) return defaultVal;
      if (typeof val === 'boolean') return val;
      const s = String(val).trim().toLowerCase();
      if (s === 'yes' || s === 'true' || s === '1') return true;
      if (s === 'no' || s === 'false' || s === '0') return false;
      return defaultVal;
    };

    const safeFormatDate = (val: any): string => {
      if (!val) return '';
      try {
        const s = String(val).trim();
        const parts = s.split(/[-/ ]+/);
        if (parts.length === 3 && parts[0].length <= 2 && parts[2].length === 4) {
          const day = parts[0];
          const mKey = parts[1].toLowerCase().slice(0, 3);
          const months: { [k: string]: string } = {
            jan: 'Jan', feb: 'Feb', mar: 'Mar', apr: 'Apr', may: 'May', jun: 'Jun',
            jul: 'Jul', aug: 'Aug', sep: 'Sep', oct: 'Oct', nov: 'Nov', dec: 'Dec'
          };
          const mNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
          let monthName = months[mKey];
          if (!monthName && !isNaN(Number(parts[1]))) {
            const mIdx = Number(parts[1]) - 1;
            if (mIdx >= 0 && mIdx < 12) monthName = mNames[mIdx];
          }
          if (monthName) {
            return `${('0' + day).slice(-2)} ${monthName} ${parts[2]}`;
          }
        }
        const d = new Date(val);
        if (!isNaN(d.getTime())) {
          return d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
        }
        return s;
      } catch {
        return String(val);
      }
    };

    const createdDate = item.Created ? new Date(item.Created) : new Date();
    const modifiedDate = item.Modified ? new Date(item.Modified) : createdDate;
    let paddedId = String(item.Id);
    while (paddedId.length < 3) {
      paddedId = '0' + paddedId;
    }
    const yy1 = String(createdDate.getFullYear()).slice(-2);
    const yy2 = String(createdDate.getFullYear() + 1).slice(-2);
    const defaultTravelNum = `TR-${yy1}-${yy2}/${paddedId}`;

    // 1. Direct detection of field_1..field_24 schema from SharePoint TravelRequest list
    const isFieldSchema = item.field_1 !== undefined || item.field_23 !== undefined || item.field_2 !== undefined;
    if (isFieldSchema) {
      const tNum = String(item.field_1 || item.Title || defaultTravelNum).trim();
      const reqBy = String(item.field_2 || (item.Author && item.Author.Title) || 'Employee').trim();
      const tType = String(item.field_3 || 'Domestic').trim();
      const mode = String(item.field_4 || 'Flight').trim();
      const trClass = item.field_5 ? String(item.field_5).trim() : 'Economy';
      const dest = String(item.field_6 || '').trim();
      const depDate = safeFormatDate(item.field_7);
      const retDate = safeFormatDate(item.field_8);
      const purp = String(item.field_9 || '').trim();
      const pCode = String(item.field_10 || '').trim();
      const pName = String(item.field_11 || '').trim();
      const subProj = item.field_12 ? String(item.field_12).trim() : '';
      const dept = String(item.field_13 || '').trim();
      const du = String(item.field_14 || '').trim();
      const bu = String(item.field_15 || '').trim();
      const repMgr = String(item.field_16 || '').trim();
      const advReq = toBool(item.field_17, false);
      const coArr = toBool(item.field_18, true);
      const accArr = toBool(item.field_19, true);
      const cost = Number(item.field_20) || 0;
      const forex = String(item.field_21 || 'INR').trim();
      let vendor = String(item.field_22 || item.Vendor || item.vendor || '').trim();
      if (!vendor) {
        try {
          vendor = localStorage.getItem(`travel_vendor_${item.Id}`) || '';
        } catch {
          // ignore
        }
      }

      // STATUS is field_23
      let rawStatus = item.field_23;
      if (rawStatus && typeof rawStatus === 'object') {
        rawStatus = rawStatus.Value || rawStatus.Title || rawStatus.ValueText || '';
      }
      let statusStr = String(rawStatus !== undefined && rawStatus !== null ? rawStatus : '').trim();
      if (!statusStr) {
        statusStr = 'Request submitted';
      }

      let advAmt = (item.field_24 !== undefined && item.field_24 !== null && item.field_24 !== '' && !isNaN(Number(item.field_24))) ? Number(item.field_24) : undefined;
      let bookingStr = String(item.BookingDetails || item.Booking_x0020_Details || item.bookingDetails || item.BookingInfo || '').trim();
      if (!bookingStr && item.field_24 && typeof item.field_24 === 'string' && isNaN(Number(item.field_24))) {
        bookingStr = item.field_24.trim();
      }
      if (!bookingStr) {
        try {
          bookingStr = localStorage.getItem(`travel_booking_${item.Id}`) || '';
        } catch {
          // ignore
        }
      }
      if (advAmt === undefined && purp) {
        const advMatch = purp.match(/Advance Requested:\s*[₹Rs.]*\s*([0-9,.]+)/i);
        if (advMatch && advMatch[1]) {
          const parsed = parseFloat(advMatch[1].replace(/,/g, ''));
          if (!isNaN(parsed) && parsed > 0) advAmt = parsed;
        }
      }

      console.log(`[SPService] Mapped ticket ${tNum} (ID: ${item.Id}) with backend status: "${statusStr}" (field_23)`);

      return {
        id: String(item.Id),
        travelNumber: tNum,
        title: item.Title || tNum,
        requestedBy: reqBy,
        employeeName: reqBy,
        employeeId: '',
        designation: String(item.Designation || item.designation || item.jobTitle || '').trim(),
        tripType: tType,
        modeOfTransport: mode,
        travelClass: trClass,
        destination: dest,
        departureDate: depDate,
        returnDate: retDate,
        purpose: purp,
        projectCode: pCode,
        projectName: pName,
        subproject: subProj,
        department: dept,
        du: du,
        businessUnit: bu,
        reportingManager: repMgr,
        travelAdvanceRequired: advReq,
        advanceAmount: advAmt,
        travelArrangedByCompany: coArr,
        accommodationArrangedByCompany: accArr,
        anticipatedCost: cost,
        estimatedCost: cost,
        forexExchange: forex,
        currency: forex,
        vendor: vendor,
        status: statusStr,
        bookingDetails: bookingStr,
        created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        authorEmail: (item.Author && item.Author.EMail) || '',
        origin: String(item.Origin || item.origin || item.FromLocation || '').trim() || undefined,
        typeOfTravel: String(item.TypeOfTravel || item.Type_x0020_of_x0020_Travel || item.TravelCategory || '').trim() || undefined,
        totalCost: item.TotalCost !== undefined && item.TotalCost !== null && !isNaN(Number(item.TotalCost)) ? Number(item.TotalCost) : undefined,
        hrDocuments: item.HRDocuments !== undefined && item.HRDocuments !== null ? String(item.HRDocuments) : undefined,
        visibleInTravelDesk: item.VisibleInTravelDesk !== undefined && item.VisibleInTravelDesk !== null ? toBool(item.VisibleInTravelDesk, false) : undefined,
        originalAnticipatedCost: item.OriginalAnticipatedCost !== undefined && item.OriginalAnticipatedCost !== null && !isNaN(Number(item.OriginalAnticipatedCost)) ? Number(item.OriginalAnticipatedCost) : undefined,
        originalAdvanceAmount: item.OriginalAdvanceAmount !== undefined && item.OriginalAdvanceAmount !== null && !isNaN(Number(item.OriginalAdvanceAmount)) ? Number(item.OriginalAdvanceAmount) : undefined,
        raisedMode: item.RaisedMode !== undefined && item.RaisedMode !== null ? String(item.RaisedMode).trim() : undefined,
        onBehalfEmployee: item.OnBehalfEmployee !== undefined && item.OnBehalfEmployee !== null ? String(item.OnBehalfEmployee).trim() : undefined,
        groupEmployees: item.GroupEmployees !== undefined && item.GroupEmployees !== null ? String(item.GroupEmployees) : undefined,
        auditTrail: item.AuditTrail !== undefined && item.AuditTrail !== null ? String(item.AuditTrail) : undefined
      };
    }

    // 2. Generic fallback mapping using dynamic fieldMap
    const getVal = (itm: any, possibleKeys: (string | undefined)[]): any => {
      for (let k = 0; k < possibleKeys.length; k++) {
        const pKey = possibleKeys[k];
        if (!pKey) continue;
        const targetKey = pKey.toLowerCase().replace(/[\s_x0020/]/g, '');
        const itemKeys = Object.keys(itm);
        for (let ik = 0; ik < itemKeys.length; ik++) {
          const itemKey = itemKeys[ik];
          const normItemKey = itemKey.toLowerCase().replace(/[\s_x0020/]/g, '');
          if (normItemKey === targetKey && itm[itemKey] !== null && itm[itemKey] !== undefined) {
            return itm[itemKey];
          }
        }
      }
      return undefined;
    };

    const tNum = getVal(item, [fieldMap.travelNumber, 'TravelRequestNo', 'TravelNumber', 'Title']) || defaultTravelNum;
    const reqBy = getVal(item, [fieldMap.requestedBy, 'RequestedBy', 'EmployeeName', 'RequesterName']) || (item.Author && item.Author.Title) || 'Employee';
    const repMgr = getVal(item, [fieldMap.reportingManager, 'Reportingmanager', 'Reporting manager', 'Manager']) || '';
    const tType = getVal(item, [fieldMap.tripType, 'TripType']) || 'Domestic';
    const mode = getVal(item, [fieldMap.modeOfTransport, 'ModeofTransport', 'Mode of Transport']) || 'Flight';
    const dest = getVal(item, [fieldMap.destination, 'Destination']) || '';
    const depDateRaw = getVal(item, [fieldMap.departureDate, 'DepartureDate', 'FromDate']);
    const retDateRaw = getVal(item, [fieldMap.returnDate, 'ReturnDate', 'ToDate']);
    const purpose = getVal(item, [fieldMap.purpose, 'PurposeofTravel', 'Purpose of Travel', 'Purpose']) || '';
    const pCode = getVal(item, [fieldMap.projectCode, 'ProjectCode']) || '';
    const pName = getVal(item, [fieldMap.projectName, 'Projectname', 'Project name', 'Project']) || '';
    const subProj = getVal(item, [fieldMap.subproject, 'subproject', 'SubProject']) || '';
    const dept = getVal(item, [fieldMap.department, 'Department']) || '';
    const du = getVal(item, [fieldMap.du, 'DU']) || '';
    const bu = getVal(item, [fieldMap.businessUnit, 'Buisinessunit', 'Buisiness unit', 'BusinessUnit']) || '';

    const advReq = toBool(getVal(item, [fieldMap.travelAdvanceRequired, 'TravelAdvanceRequired', 'Travel Advance Required']), false);
    const advAmtRaw = getVal(item, [fieldMap.advanceAmount, 'AdvanceAmount', 'AdvanceAmt']);
    const coArr = toBool(getVal(item, [fieldMap.travelArrangedByCompany, 'TravelArrangedbycompany', 'Travel Arranged by company']), true);
    const accArr = toBool(getVal(item, [fieldMap.accommodationArrangedByCompany, 'Accomodationarrangedbycompany', 'Accomodation arranged by company', 'AccommodationArrangedByCompany']), true);
    const costRaw = getVal(item, [fieldMap.anticipatedCost, 'AnticipatedTravelcost', 'Anticipated Travel cost', 'EstimatedCost']);
    const forex = getVal(item, [fieldMap.forexExchange, 'Forexexchange', 'Forex exchange']) || 'INR';
    const vendor = getVal(item, [fieldMap.vendor, 'Vendor']) || '';
    const statusRaw = getVal(item, [
      fieldMap.status,
      'field_23',
      'Status',
      '_Status',
      'TravelStatus',
      'RequestStatus',
      'ApprovalStatus',
      'Approval_x0020_Status',
      'CurrentStatus',
      'WorkflowStatus',
      'status'
    ]);
    let status = '';
    if (statusRaw !== null && statusRaw !== undefined) {
      if (typeof statusRaw === 'object') {
        status = String(statusRaw.Value || statusRaw.Title || statusRaw.status || statusRaw.ValueText || '');
      } else {
        status = String(statusRaw).trim();
      }
    }

    // Guard: status must never equal trip type or mode of transport
    const lowerStatus = status.toLowerCase();
    if (
      !status ||
      lowerStatus === 'request submitted' ||
      lowerStatus === 'domestic' ||
      lowerStatus === 'international' ||
      lowerStatus === 'flight' ||
      lowerStatus === 'bus' ||
      lowerStatus === 'cab' ||
      lowerStatus === 'train'
    ) {
      const knownStatuses = [
        'MD Approved', 'MD approved',
        'Admin Approved', 'Admin approved',
        'Finance Approved', 'Finance approved',
        'Reporting manager Approved', 'Reporting manager approved', 'Rep.manager approved', 'Manager Approved',
        'Booked', 'Tickets Booked',
        'Completed', 'Travel Completed',
        'Rejected', 'Cancelled'
      ];
      const keys = Object.keys(item);
      for (let k = 0; k < keys.length; k++) {
        const val = item[keys[k]];
        if (typeof val === 'string') {
          const trimmedVal = val.trim();
          for (let s = 0; s < knownStatuses.length; s++) {
            if (trimmedVal.toLowerCase() === knownStatuses[s].toLowerCase()) {
              status = knownStatuses[s];
              console.log(`[SPService] Auto-detected status "${status}" in column "${keys[k]}"`);
              break;
            }
          }
        }
        if (status && status.toLowerCase() !== 'request submitted' && status.toLowerCase() !== 'domestic') break;
      }
    }
    if (!status || status.toLowerCase() === 'domestic' || status.toLowerCase() === 'international') {
      status = 'Request submitted';
    }
    const booking = getVal(item, [fieldMap.bookingDetails, 'BookingDetails', 'Booking Details']) || '';

    const cost = Number(costRaw) || 0;
    const advAmt = advAmtRaw !== undefined ? Number(advAmtRaw) : undefined;

    return {
      id: String(item.Id),
      travelNumber: tNum,
      title: item.Title || tNum,
      requestedBy: typeof reqBy === 'object' ? (reqBy.Title || 'Employee') : String(reqBy),
      employeeName: typeof reqBy === 'object' ? (reqBy.Title || 'Employee') : String(reqBy),
      employeeId: (fieldMap.employeeId && item[fieldMap.employeeId]) || '',
      designation: getVal(item, ['Designation', 'JobTitle', 'Role', 'designation']) || '',
      tripType: tType,
      modeOfTransport: mode,
      travelClass: (fieldMap.travelClass && item[fieldMap.travelClass]) || 'Economy',
      destination: dest,
      departureDate: depDateRaw ? new Date(depDateRaw).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '',
      returnDate: retDateRaw ? new Date(retDateRaw).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '',
      purpose: purpose,
      projectCode: pCode,
      projectName: pName,
      subproject: subProj,
      department: dept,
      du: du,
      businessUnit: bu,
      reportingManager: typeof repMgr === 'object' ? (repMgr.Title || '') : String(repMgr),
      travelAdvanceRequired: advReq,
      advanceAmount: advAmt,
      travelArrangedByCompany: coArr,
      accommodationArrangedByCompany: accArr,
      anticipatedCost: cost,
      estimatedCost: cost,
      forexExchange: forex,
      currency: forex,
      vendor: vendor,
      status: status,
      bookingDetails: booking,
      created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
      updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
      authorEmail: (item.Author && item.Author.EMail) || '',
      origin: getVal(item, ['Origin', 'FromLocation', 'From']) || undefined,
      typeOfTravel: getVal(item, ['TypeOfTravel', 'Type of Travel', 'Type_x0020_of_x0020_Travel']) || undefined,
      totalCost: (() => {
        const tc = getVal(item, ['TotalCost', 'Total Cost', 'Total_x0020_Cost']);
        return tc !== undefined && tc !== null && !isNaN(Number(tc)) ? Number(tc) : undefined;
      })(),
      hrDocuments: getVal(item, ['HRDocuments', 'HR Documents', 'HR_x0020_Documents']) || undefined,
      visibleInTravelDesk: (() => {
        const vis = getVal(item, ['VisibleInTravelDesk', 'Visible In Travel Desk']);
        return vis !== undefined && vis !== null ? toBool(vis, false) : undefined;
      })(),
      originalAnticipatedCost: (() => {
        const oc = getVal(item, ['OriginalAnticipatedCost', 'Original Anticipated Cost']);
        return oc !== undefined && oc !== null && !isNaN(Number(oc)) ? Number(oc) : undefined;
      })(),
      originalAdvanceAmount: (() => {
        const oa = getVal(item, ['OriginalAdvanceAmount', 'Original Advance Amount']);
        return oa !== undefined && oa !== null && !isNaN(Number(oa)) ? Number(oa) : undefined;
      })(),
      raisedMode: getVal(item, ['RaisedMode', 'Raised Mode']) || undefined,
      onBehalfEmployee: getVal(item, ['OnBehalfEmployee', 'On Behalf Employee']) || undefined,
      groupEmployees: getVal(item, ['GroupEmployees', 'Group Employees']) || undefined,
      auditTrail: getVal(item, ['AuditTrail', 'Audit Trail']) || undefined
    };
  }

  private getLocalStoredTravelRequests(userEmail?: string, isElevated: boolean = false): ITravelRequest[] {
    const raw = localStorage.getItem('nest_local_travel_requests');
    if (!raw) return [];
    try {
      const list: ITravelRequest[] = JSON.parse(raw);
      if (isElevated || !userEmail) return list;
      return list.filter(r => (r.authorEmail || '').toLowerCase() === userEmail.toLowerCase());
    } catch {
      return [];
    }
  }

  private saveLocalStoredTravelRequest(item: ITravelRequest): void {
    const list = this.getLocalStoredTravelRequests(undefined, true);
    let existingIndex = -1;
    for (let i = 0; i < list.length; i++) {
      if (list[i].id === item.id) {
        existingIndex = i;
        break;
      }
    }
    if (existingIndex >= 0) {
      list[existingIndex] = item;
    } else {
      list.unshift(item);
    }
    localStorage.setItem('nest_local_travel_requests', JSON.stringify(list));
  }

  public async createTravelRequest(travelData: ITravelRequestInput, files?: File[]): Promise<any> {
    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const fieldTypes = this.resolvedTravelRequestFieldTypes || {};
    const validCols = this.resolvedTravelRequestValidColumns || [];

    const currentYear = new Date().getFullYear();
    const yy1 = String(currentYear).slice(-2);
    const yy2 = String(currentYear + 1).slice(-2);
    const travelNumberValue = travelData.travelRequestNo || `TR-${yy1}-${yy2}/${Date.now().toString().slice(-4)}`;

    const body: any = {
      Title: travelNumberValue
    };

    const assignCol = (colName: string | undefined, val: any): void => {
      if (!colName || val === undefined || val === null) return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) {
        console.warn(`[SPService] Skipping column '${colName}' because it does not exist on SharePoint list.`);
        return;
      }
      const colType = fieldTypes[colName];
      if (colType === 'User' && typeof val === 'string') {
        console.warn(`[SPService] Column '${colName}' is a User lookup field, skipping primitive string '${val}'.`);
        return;
      }
      body[colName] = val;
    };

    const assignBoolCol = (colName: string | undefined, val: boolean | undefined, defaultVal: boolean = false): void => {
      if (!colName) return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) {
        console.warn(`[SPService] Skipping column '${colName}' because it does not exist on SharePoint list.`);
        return;
      }
      const bVal = val !== undefined ? Boolean(val) : defaultVal;
      const colType = fieldTypes[colName];
      if (colType === 'Boolean') {
        body[colName] = bVal;
      } else {
        // Choice, Text, Note, or unspecified default to 'Yes' / 'No' string
        body[colName] = bVal ? 'Yes' : 'No';
      }
    };

    const assignNumCol = (colName: string | undefined, val: any): void => {
      if (!colName || val === undefined || val === null || val === '') return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) {
        console.warn(`[SPService] Skipping column '${colName}' because it does not exist on SharePoint list.`);
        return;
      }
      const numVal = Number(val);
      if (isNaN(numVal)) return;
      const colType = fieldTypes[colName];
      // In SharePoint Online, cost and amount columns are frequently created as Single line of text (Edm.String)
      if (colType === 'Number') {
        body[colName] = numVal;
      } else {
        body[colName] = String(numVal);
      }
    };

    assignCol(fieldMap.travelNumber, travelNumberValue);
    assignCol(fieldMap.requestedBy, travelData.requestedBy || travelData.employeeName || this.context.pageContext.user.displayName || '');
    assignCol(fieldMap.tripType, travelData.tripType || 'Domestic');
    assignCol(fieldMap.modeOfTransport, travelData.modeOfTransport || 'Flight');
    if (travelData.travelClass) assignCol(fieldMap.travelClass, travelData.travelClass);
    assignCol(fieldMap.destination, travelData.destination || '');
    
    if (travelData.departureDate) {
      try {
        assignCol(fieldMap.departureDate, new Date(travelData.departureDate).toISOString());
      } catch {
        assignCol(fieldMap.departureDate, travelData.departureDate);
      }
    }
    if (travelData.returnDate) {
      try {
        assignCol(fieldMap.returnDate, new Date(travelData.returnDate).toISOString());
      } catch {
        assignCol(fieldMap.returnDate, travelData.returnDate);
      }
    }

    // Preserve advance amount note in purpose if list doesn't have an AdvanceAmount column
    let purposeText = travelData.purpose || '';
    if (travelData.travelAdvanceRequired && travelData.advanceAmount) {
      if (purposeText.indexOf('Advance Requested') === -1) {
        purposeText = `${purposeText ? purposeText + ' | ' : ''}Advance Requested: ₹${travelData.advanceAmount}`.trim();
      }
    }
    assignCol(fieldMap.purpose, purposeText);

    assignCol(fieldMap.projectCode, travelData.projectCode || '');
    assignCol(fieldMap.projectName, travelData.projectName || travelData.project || '');
    if (travelData.subproject) assignCol(fieldMap.subproject, travelData.subproject);
    assignCol(fieldMap.department, travelData.department || '');
    assignCol(fieldMap.du, travelData.du || '');
    assignCol(fieldMap.businessUnit, travelData.businessUnit || '');
    assignCol(fieldMap.reportingManager, travelData.reportingManager || '');
    
    assignBoolCol(fieldMap.travelAdvanceRequired, travelData.travelAdvanceRequired, false);

    if (fieldMap.advanceAmount && fieldMap.advanceAmount !== fieldMap.travelAdvanceRequired && travelData.advanceAmount !== undefined && travelData.advanceAmount !== null) {
      assignNumCol(fieldMap.advanceAmount, travelData.advanceAmount);
    }

    assignBoolCol(fieldMap.travelArrangedByCompany, travelData.travelArrangedByCompany, true);
    assignBoolCol(fieldMap.accommodationArrangedByCompany, travelData.accommodationArrangedByCompany, true);

    const costVal = travelData.anticipatedCost || travelData.estimatedCost || 0;
    assignNumCol(fieldMap.anticipatedCost, costVal);

    assignCol(fieldMap.forexExchange, travelData.forexExchange || travelData.currency || 'INR');
    if (travelData.vendor) assignCol(fieldMap.vendor, travelData.vendor);
    assignCol(fieldMap.status, travelData.status || 'Request submitted');

    const digest = await this.getRequestDigest(siteUrl);
    const customHeaders: { [key: string]: string } = digest ? { 'X-RequestDigest': digest } : {};
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;

    let createdItem: any = null;
    let postPayload = { ...body };
    let attempts = 0;
    const maxAttempts = 6;
    const stringCols: { [key: string]: boolean } = {};

    while (attempts < maxAttempts) {
      attempts++;
      try {
        console.log(`[SPService] Saving Travel Request to ${url} (attempt ${attempts}/${maxAttempts}):`, postPayload);
        createdItem = await this.postItem(url, postPayload, customHeaders);
        break;
      } catch (postErr: any) {
        const errMsg = String(postErr.message || postErr);

        // 1. Check for: Cannot convert the literal 'XYZ' to the expected type 'Edm.String'
        const stringMismatchMatch = errMsg.match(/Cannot convert the literal '([^']+)' to the expected type 'Edm\.String'/i);
        if (stringMismatchMatch) {
          const rejectedVal = stringMismatchMatch[1];
          console.warn(`[SPService] SharePoint expected Edm.String for literal '${rejectedVal}'. Converting numbers and booleans to strings and retrying (attempt ${attempts}/${maxAttempts})...`);
          for (const key of Object.keys(postPayload)) {
            if (typeof postPayload[key] === 'boolean') {
              postPayload[key] = postPayload[key] ? 'Yes' : 'No';
              stringCols[key] = true;
            } else if (typeof postPayload[key] === 'number') {
              postPayload[key] = String(postPayload[key]);
              stringCols[key] = true;
            } else if (String(postPayload[key]) === rejectedVal) {
              postPayload[key] = String(postPayload[key]);
              stringCols[key] = true;
            }
          }
          continue;
        }

        // 2. Check for: Cannot convert the literal 'XYZ' to the expected type 'Edm.Double' / 'Edm.Int32' / 'Edm.Decimal'
        const numMismatchMatch = errMsg.match(/Cannot convert the literal '([^']+)' to the expected type 'Edm\.(Double|Int32|Decimal|Int64)'/i);
        if (numMismatchMatch) {
          const rejectedVal = numMismatchMatch[1];
          console.warn(`[SPService] SharePoint expected Number for literal '${rejectedVal}'. Converting numeric strings to numbers and retrying (attempt ${attempts}/${maxAttempts})...`);
          for (const key of Object.keys(postPayload)) {
            if (!stringCols[key] && typeof postPayload[key] === 'string' && !isNaN(Number(postPayload[key])) && String(postPayload[key]) === rejectedVal) {
              postPayload[key] = Number(postPayload[key]);
            }
          }
          continue;
        }

        // 3. Check for: Cannot convert the literal 'Yes'/'No' to the expected type 'Edm.Boolean'
        if (/Cannot convert the literal '[^']+' to the expected type 'Edm\.Boolean'/i.test(errMsg)) {
          console.warn(`[SPService] SharePoint expected Edm.Boolean for column. Converting non-locked 'Yes'/'No' strings to boolean and retrying (attempt ${attempts}/${maxAttempts})...`);
          for (const key of Object.keys(postPayload)) {
            if (!stringCols[key]) {
              if (postPayload[key] === 'Yes' || postPayload[key] === 'True') postPayload[key] = true;
              if (postPayload[key] === 'No' || postPayload[key] === 'False') postPayload[key] = false;
            }
          }
          continue;
        }

        // 3. Check for User/Person field type error: Cannot convert a primitive value to the expected type 'Edm.Int32'
        if (/Cannot convert a primitive value to the expected type 'Edm.Int32'/i.test(errMsg)) {
          if (fieldMap.requestedBy && typeof postPayload[fieldMap.requestedBy] === 'string') {
            console.warn(`[SPService] Column '${fieldMap.requestedBy}' is a User lookup field, removing primitive value...`);
            delete postPayload[fieldMap.requestedBy];
          }
          if (fieldMap.reportingManager && typeof postPayload[fieldMap.reportingManager] === 'string') {
            console.warn(`[SPService] Column '${fieldMap.reportingManager}' is a User lookup field, removing primitive value...`);
            delete postPayload[fieldMap.reportingManager];
          }
          continue;
        }

        // 4. Match: The property 'XYZ' does not exist on type...
        const match = errMsg.match(/The property '([^']+)' does not exist/i);
        if (match && match[1] && Object.prototype.hasOwnProperty.call(postPayload, match[1])) {
          const badCol = match[1];
          console.warn(`[SPService] Property '${badCol}' rejected by SharePoint, removing and retrying (attempt ${attempts}/${maxAttempts})...`);
          delete postPayload[badCol];
          continue;
        }

        console.error(`[SPService] SharePoint create error on attempt ${attempts}:`, errMsg);
        // Save local backup so user data is not lost, but rethrow so UI alerts user
        const localItem: ITravelRequest = {
          id: String(Date.now()),
          travelNumber: travelNumberValue,
          title: travelNumberValue,
          requestedBy: travelData.requestedBy || travelData.employeeName || '',
          employeeName: travelData.requestedBy || travelData.employeeName || '',
          employeeId: travelData.employeeId,
          department: travelData.department,
          du: travelData.du,
          businessUnit: travelData.businessUnit,
          reportingManager: travelData.reportingManager,
          tripType: travelData.tripType,
          modeOfTransport: travelData.modeOfTransport,
          travelClass: travelData.travelClass,
          destination: travelData.destination,
          departureDate: travelData.departureDate,
          returnDate: travelData.returnDate,
          purpose: travelData.purpose,
          projectCode: travelData.projectCode,
          projectName: travelData.projectName || travelData.project,
          subproject: travelData.subproject,
          travelAdvanceRequired: Boolean(travelData.travelAdvanceRequired),
          advanceAmount: travelData.advanceAmount !== undefined ? Number(travelData.advanceAmount) : undefined,
          travelArrangedByCompany: travelData.travelArrangedByCompany !== undefined ? travelData.travelArrangedByCompany : true,
          accommodationArrangedByCompany: Boolean(travelData.accommodationArrangedByCompany),
          anticipatedCost: costVal,
          estimatedCost: costVal,
          forexExchange: travelData.forexExchange || travelData.currency || 'INR',
          currency: travelData.forexExchange || travelData.currency || 'INR',
          vendor: travelData.vendor,
          status: travelData.status || 'Submitted',
          created: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
          updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
          authorEmail: this.context.pageContext.user.email || ''
        };
        this.saveLocalStoredTravelRequest(localItem);
        throw new Error(`Failed to save Travel Request to SharePoint backend (${siteUrl}): ${errMsg}`);
      }
    }

    const newId = createdItem ? (createdItem.Id || createdItem.ID) : undefined;
    if (!newId) {
      throw new Error("SharePoint created the item but did not return a valid ID.");
    }

    // Upload any attachments
    if (files && files.length > 0) {
      for (let f = 0; f < files.length; f++) {
        const file = files[f];
        try {
          await this.uploadAttachment(listTitle, newId, file, siteUrl);
        } catch (attErr) {
          console.warn(`[SPService] Failed to upload travel attachment ${file.name} to SP, continuing:`, attErr);
        }
      }
    }

    // Add initial transaction
    try {
      await this.addTravelTransaction(newId, travelData.status || 'Request submitted', 'Travel request submitted.');
    } catch (txErr) {
      console.warn("[SPService] Could not log initial transaction to SP:", txErr);
    }

    return createdItem;
  }

  public async updateTravelRequestStatus(id: number, status: string, comment?: string, bookingDetails?: string, vendor?: string): Promise<void> {
    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const validCols = this.resolvedTravelRequestValidColumns || [];

    const body: any = {};
    if (fieldMap.status && (validCols.length === 0 || validCols.indexOf(fieldMap.status) !== -1)) {
      body[fieldMap.status] = status;
    }
    if (validCols.length === 0 || validCols.indexOf('field_23') !== -1) {
      body['field_23'] = status;
    }
    if (bookingDetails) {
      if (fieldMap.bookingDetails && (validCols.length === 0 || validCols.indexOf(fieldMap.bookingDetails) !== -1)) {
        body[fieldMap.bookingDetails] = bookingDetails;
      }
      if (validCols.length === 0 || validCols.indexOf('field_24') !== -1) {
        body['field_24'] = bookingDetails;
      }
    }
    if (vendor) {
      if (fieldMap.vendor && (validCols.length === 0 || validCols.indexOf(fieldMap.vendor) !== -1)) {
        body[fieldMap.vendor] = vendor;
      }
      if (validCols.length === 0 || validCols.indexOf('field_22') !== -1) {
        body['field_22'] = vendor;
      }
    }

    const digest = await this.getRequestDigest(siteUrl);
    const headers: { [key: string]: string } = digest ? { 'X-RequestDigest': digest } : {};
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    let attempts = 0;
    const maxAttempts = 4;
    let mergePayload = { ...body };

    while (attempts < maxAttempts && Object.keys(mergePayload).length > 0) {
      attempts++;
      try {
        await this.mergeItem(url, mergePayload, headers);
        break;
      } catch (err: any) {
        const errMsg = String(err.message || err);
        const match = errMsg.match(/The property '([^']+)' does not exist/i);
        if (match && match[1] && Object.prototype.hasOwnProperty.call(mergePayload, match[1])) {
          console.warn(`[SPService] Removing invalid property '${match[1]}' and retrying status update...`);
          delete mergePayload[match[1]];
          continue;
        }
        console.warn(`[SPService] Failed to update status in SharePoint (${siteUrl}):`, err);
        break;
      }
    }

    // Always update local store cache to stay in sync
    const list = this.getLocalStoredTravelRequests(undefined, true);
    let item: ITravelRequest | undefined = undefined;
    for (let i = 0; i < list.length; i++) {
      if (list[i].id === String(id)) {
        item = list[i];
        break;
      }
    }
    if (item) {
      item.status = status;
      if (bookingDetails) {
        item.bookingDetails = bookingDetails;
        try { localStorage.setItem(`travel_booking_${id}`, bookingDetails); } catch { /* ignore */ }
      }
      if (vendor) {
        item.vendor = vendor;
        try { localStorage.setItem(`travel_vendor_${id}`, vendor); } catch { /* ignore */ }
      }
      item.updated = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
      this.saveLocalStoredTravelRequest(item);
    }

    // Add transaction audit entry (with booking details in comment if provided)
    const txComment = bookingDetails ? `${comment ? comment + ' | ' : ''}Booking Details: ${bookingDetails}` : comment;
    await this.addTravelTransaction(id, status, txComment);
  }

  /**
   * Triggers the Power Automate Multi-Stage Travel Approval Workflow via HTTP POST.
   */
  public async triggerTravelApprovalFlow(
    travel: ITravelRequest,
    reportingManagerEmail: string
  ): Promise<{ success: boolean; message?: string }> {
    const flowUrl = (Endpoints as any).Flows?.TravelApproval;
    if (!flowUrl) {
      throw new Error("Travel Approval Flow URL is not configured in Endpoints.");
    }

    const payload = {
      id: Number(travel.id),
      travelNumber: travel.travelNumber || travel.title || `TR-${travel.id}`,
      title: travel.title || travel.travelNumber || `Travel Request #${travel.id}`,
      requestedBy: travel.requestedBy || travel.employeeName || 'Employee',
      requesterEmail: travel.authorEmail || this.context.pageContext.user.email || this.context.pageContext.user.loginName || '',
      reportingManager: travel.reportingManager || '',
      reportingManagerEmail: reportingManagerEmail.trim(),
      tripType: travel.tripType || 'Domestic',
      modeOfTransport: travel.modeOfTransport || 'Flight',
      travelClass: travel.travelClass || '',
      destination: travel.destination || '',
      departureDate: travel.departureDate || '',
      returnDate: travel.returnDate || '',
      purpose: travel.purpose || '',
      projectCode: travel.projectCode || '',
      projectName: travel.projectName || travel.project || '',
      subproject: travel.subproject || '',
      department: travel.department || '',
      du: travel.du || '',
      businessUnit: travel.businessUnit || '',
      travelAdvanceRequired: Boolean(travel.travelAdvanceRequired),
      advanceAmount: Number(travel.advanceAmount || 0),
      travelArrangedByCompany: Boolean(travel.travelArrangedByCompany),
      accommodationArrangedByCompany: Boolean(travel.accommodationArrangedByCompany),
      anticipatedCost: Number(travel.anticipatedCost || travel.estimatedCost || 0),
      forexExchange: travel.forexExchange || travel.currency || 'INR',
      vendor: travel.vendor || '',
      status: travel.status || 'Submitted',
      appUrl: window.location.href.split('?')[0]
    };

    console.log("[SPService] Triggering Power Automate Travel Approval Flow with payload:", payload);

    try {
      const response = await fetch(flowUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        const errorText = await response.text();
        console.error("[SPService] Power Automate flow trigger returned error:", response.status, errorText);
        return {
          success: false,
          message: `Flow returned error ${response.status}: ${errorText || response.statusText}`
        };
      }

      return {
        success: true,
        message: "Approval workflow triggered successfully."
      };
    } catch (err: any) {
      console.error("[SPService] Network or execution error calling Power Automate flow:", err);
      return {
        success: false,
        message: err.message || "Failed to contact Power Automate flow endpoint."
      };
    }
  }

  /**
   * Triggers the Power Automate MD Approved notification flow via HTTP POST.
   */
  public async triggerTravelMDApprovedFlow(
    travel: ITravelRequest
  ): Promise<{ success: boolean; message?: string }> {
    const flowUrl = (Endpoints as any).Flows?.TravelMDApproved;
    if (!flowUrl) {
      return {
        success: false,
        message: "Travel MD Approved Flow URL is not configured in Endpoints."
      };
    }

    const payload = {
      travelId: travel.travelNumber || travel.title || `TR-${travel.id}`,
      id: Number(travel.id),
      requesterName: travel.requestedBy || travel.employeeName || 'Employee',
      requesterEmail: travel.authorEmail || '',
      destination: travel.destination || '',
      purpose: travel.purpose || '',
      status: 'MD approved'
    };

    try {
      const response = await fetch(flowUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        const errorText = await response.text();
        console.error("[SPService] Travel MD Approved flow returned error:", response.status, errorText);
        return {
          success: false,
          message: `Flow returned error ${response.status}: ${errorText || response.statusText}`
        };
      }

      return {
        success: true,
        message: "MD Approved workflow triggered successfully."
      };
    } catch (err: any) {
      console.error("[SPService] Network error calling Travel MD Approved flow:", err);
      return {
        success: false,
        message: err?.message || "Failed to contact Travel MD Approved flow endpoint."
      };
    }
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

  public async updateTravelRequestDetails(id: number, travelData: Partial<ITravelRequestInput>): Promise<void> {
    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();
    const fieldMap = await this.getTravelRequestFieldMap();
    const fieldTypes = this.resolvedTravelRequestFieldTypes || {};
    const validCols = this.resolvedTravelRequestValidColumns || [];

    const body: any = {};
    const assignCol = (colName: string | undefined, val: any): void => {
      if (!colName || val === undefined || val === null) return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) return;
      const colType = fieldTypes[colName];
      if (colType === 'User' && typeof val === 'string') return;
      body[colName] = val;
    };

    const assignBoolCol = (colName: string | undefined, val: boolean | undefined, defaultVal: boolean = false): void => {
      if (!colName) return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) return;
      const bVal = val !== undefined ? Boolean(val) : defaultVal;
      const colType = fieldTypes[colName];
      if (colType === 'Boolean') {
        body[colName] = bVal;
      } else {
        body[colName] = bVal ? 'Yes' : 'No';
      }
    };

    const assignNumCol = (colName: string | undefined, val: any): void => {
      if (!colName || val === undefined || val === null || val === '') return;
      if (validCols.length > 0 && validCols.indexOf(colName) === -1) return;
      const numVal = Number(val);
      if (isNaN(numVal)) return;
      const colType = fieldTypes[colName];
      if (colType === 'Number') {
        body[colName] = numVal;
      } else {
        body[colName] = String(numVal);
      }
    };

    if (travelData.tripType) assignCol(fieldMap.tripType, travelData.tripType);
    if (travelData.modeOfTransport) assignCol(fieldMap.modeOfTransport, travelData.modeOfTransport);
    if (travelData.travelClass) assignCol(fieldMap.travelClass, travelData.travelClass);
    if (travelData.destination) assignCol(fieldMap.destination, travelData.destination);
    if (travelData.departureDate) {
      try {
        assignCol(fieldMap.departureDate, new Date(travelData.departureDate).toISOString());
      } catch {
        assignCol(fieldMap.departureDate, travelData.departureDate);
      }
    }
    if (travelData.returnDate) {
      try {
        assignCol(fieldMap.returnDate, new Date(travelData.returnDate).toISOString());
      } catch {
        assignCol(fieldMap.returnDate, travelData.returnDate);
      }
    }
    if (travelData.purpose) assignCol(fieldMap.purpose, travelData.purpose);
    if (travelData.projectCode) assignCol(fieldMap.projectCode, travelData.projectCode);
    if (travelData.projectName || travelData.project) assignCol(fieldMap.projectName, travelData.projectName || travelData.project);
    if (travelData.subproject !== undefined) assignCol(fieldMap.subproject, travelData.subproject);
    if (travelData.department) assignCol(fieldMap.department, travelData.department);
    if (travelData.du) assignCol(fieldMap.du, travelData.du);
    if (travelData.businessUnit) assignCol(fieldMap.businessUnit, travelData.businessUnit);
    if (travelData.reportingManager) assignCol(fieldMap.reportingManager, travelData.reportingManager);
    if (travelData.travelAdvanceRequired !== undefined) assignBoolCol(fieldMap.travelAdvanceRequired, travelData.travelAdvanceRequired);
    if (fieldMap.advanceAmount && fieldMap.advanceAmount !== fieldMap.travelAdvanceRequired && travelData.advanceAmount !== undefined) {
      assignNumCol(fieldMap.advanceAmount, travelData.advanceAmount);
    }
    if (travelData.travelArrangedByCompany !== undefined) assignBoolCol(fieldMap.travelArrangedByCompany, travelData.travelArrangedByCompany);
    if (travelData.accommodationArrangedByCompany !== undefined) assignBoolCol(fieldMap.accommodationArrangedByCompany, travelData.accommodationArrangedByCompany);
    if (travelData.anticipatedCost !== undefined) {
      assignNumCol(fieldMap.anticipatedCost, travelData.anticipatedCost);
    }
    if (travelData.forexExchange) assignCol(fieldMap.forexExchange, travelData.forexExchange);
    if (travelData.vendor) assignCol(fieldMap.vendor, travelData.vendor);
    if (travelData.status) assignCol(fieldMap.status, travelData.status);

    const digest = await this.getRequestDigest(siteUrl);
    const headers: { [key: string]: string } = digest ? { 'X-RequestDigest': digest } : {};
    const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;

    let attempts = 0;
    const maxAttempts = 6;
    let mergePayload = { ...body };
    const stringCols: { [key: string]: boolean } = {};

    while (attempts < maxAttempts && Object.keys(mergePayload).length > 0) {
      attempts++;
      try {
        console.log(`[SPService] Updating Travel Request ${id} to ${url} (attempt ${attempts}/${maxAttempts}):`, mergePayload);
        await this.mergeItem(url, mergePayload, headers);
        break;
      } catch (err: any) {
        const errMsg = String(err.message || err);

        // 1. Check for: Cannot convert the literal 'XYZ' to the expected type 'Edm.String'
        const stringMismatchMatch = errMsg.match(/Cannot convert the literal '([^']+)' to the expected type 'Edm\.String'/i);
        if (stringMismatchMatch) {
          const rejectedVal = stringMismatchMatch[1];
          console.warn(`[SPService] SharePoint expected Edm.String for literal '${rejectedVal}' during update. Converting numbers and booleans to strings and retrying...`);
          for (const key of Object.keys(mergePayload)) {
            if (typeof mergePayload[key] === 'boolean') {
              mergePayload[key] = mergePayload[key] ? 'Yes' : 'No';
              stringCols[key] = true;
            } else if (typeof mergePayload[key] === 'number') {
              mergePayload[key] = String(mergePayload[key]);
              stringCols[key] = true;
            } else if (String(mergePayload[key]) === rejectedVal) {
              mergePayload[key] = String(mergePayload[key]);
              stringCols[key] = true;
            }
          }
          continue;
        }

        // 2. Check for: Cannot convert the literal 'XYZ' to the expected type 'Edm.Double' / 'Edm.Int32' / 'Edm.Decimal'
        const numMismatchMatch = errMsg.match(/Cannot convert the literal '([^']+)' to the expected type 'Edm\.(Double|Int32|Decimal|Int64)'/i);
        if (numMismatchMatch) {
          const rejectedVal = numMismatchMatch[1];
          console.warn(`[SPService] SharePoint expected Number for literal '${rejectedVal}' during update. Converting numeric strings to numbers and retrying...`);
          for (const key of Object.keys(mergePayload)) {
            if (!stringCols[key] && typeof mergePayload[key] === 'string' && !isNaN(Number(mergePayload[key])) && String(mergePayload[key]) === rejectedVal) {
              mergePayload[key] = Number(mergePayload[key]);
            }
          }
          continue;
        }

        // 3. Check for: Cannot convert the literal 'Yes'/'No' to the expected type 'Edm.Boolean'
        if (/Cannot convert the literal '[^']+' to the expected type 'Edm\.Boolean'/i.test(errMsg)) {
          console.warn(`[SPService] SharePoint expected Edm.Boolean during update. Converting non-locked 'Yes'/'No' strings to boolean and retrying...`);
          for (const key of Object.keys(mergePayload)) {
            if (!stringCols[key]) {
              if (mergePayload[key] === 'Yes' || mergePayload[key] === 'True') mergePayload[key] = true;
              if (mergePayload[key] === 'No' || mergePayload[key] === 'False') mergePayload[key] = false;
            }
          }
          continue;
        }

        const match = errMsg.match(/The property '([^']+)' does not exist/i);
        if (match && match[1] && Object.prototype.hasOwnProperty.call(mergePayload, match[1])) {
          console.warn(`[SPService] Removing invalid property '${match[1]}' and retrying details update...`);
          delete mergePayload[match[1]];
          continue;
        }
        console.warn(`[SPService] Failed to update travel request in SharePoint (${siteUrl}):`, err);
        break;
      }
    }

    const list = this.getLocalStoredTravelRequests(undefined, true);
    let item: ITravelRequest | undefined = undefined;
    for (let i = 0; i < list.length; i++) {
      if (list[i].id === String(id)) {
        item = list[i];
        break;
      }
    }
    if (item) {
      if (travelData.tripType) item.tripType = travelData.tripType;
      if (travelData.modeOfTransport) item.modeOfTransport = travelData.modeOfTransport;
      if (travelData.travelClass) item.travelClass = travelData.travelClass;
      if (travelData.destination) item.destination = travelData.destination;
      if (travelData.departureDate) item.departureDate = travelData.departureDate;
      if (travelData.returnDate) item.returnDate = travelData.returnDate;
      if (travelData.purpose) item.purpose = travelData.purpose;
      if (travelData.projectCode) item.projectCode = travelData.projectCode;
      if (travelData.projectName || travelData.project) item.projectName = travelData.projectName || travelData.project;
      if (travelData.subproject !== undefined) item.subproject = travelData.subproject;
      if (travelData.department) item.department = travelData.department;
      if (travelData.du) item.du = travelData.du;
      if (travelData.businessUnit) item.businessUnit = travelData.businessUnit;
      if (travelData.reportingManager) item.reportingManager = travelData.reportingManager;
      if (travelData.travelAdvanceRequired !== undefined) item.travelAdvanceRequired = Boolean(travelData.travelAdvanceRequired);
      if (travelData.advanceAmount !== undefined) item.advanceAmount = Number(travelData.advanceAmount);
      if (travelData.travelArrangedByCompany !== undefined) item.travelArrangedByCompany = Boolean(travelData.travelArrangedByCompany);
      if (travelData.accommodationArrangedByCompany !== undefined) item.accommodationArrangedByCompany = Boolean(travelData.accommodationArrangedByCompany);
      if (travelData.anticipatedCost !== undefined) {
        item.anticipatedCost = Number(travelData.anticipatedCost);
        item.estimatedCost = Number(travelData.anticipatedCost);
      }
      if (travelData.forexExchange) {
        item.forexExchange = travelData.forexExchange;
        item.currency = travelData.forexExchange;
      }
      if (travelData.vendor) item.vendor = travelData.vendor;
      item.updated = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
      this.saveLocalStoredTravelRequest(item);
    }
  }

  public async getTravelTransactions(travelId: number | string): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TravelTransactions || 'Travel Transactions';
    const tryQueries = [
      `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$filter=Title eq 'TR-${String(travelId).replace(/^TR-/i, '')}' or Title eq '${travelId}'&$orderby=Created desc`,
      `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$top=50&$orderby=Created desc`
    ];

    for (let i = 0; i < tryQueries.length; i++) {
      try {
        const response = await this.context.spHttpClient.get(tryQueries[i], SPHttpClient.configurations.v1);
        if (response.ok) {
          const data = await response.json();
          const items = data.value || (data.d && data.d.results) || [];
          if (items.length > 0 || i === 0) {
            const matched = i === 1
              ? items.filter((t: any) => String(t.Title || '').indexOf(String(travelId)) !== -1)
              : items;

            return matched.map((t: any) => ({
              id: t.Id,
              status: t.Status || t.Title,
              comments: t.Comments || t.Comment,
              author: t.Author ? (typeof t.Author === 'object' ? t.Author.Title : t.Author) : 'System',
              created: t.Created ? new Date(t.Created).toLocaleString('en-GB') : ''
            }));
          }
        }
      } catch (err) {
        console.warn(`[SPService] Query travel transactions attempt ${i} failed:`, err);
      }
    }

    // Fallback to local storage
    const raw = localStorage.getItem(`travel_tx_${travelId}`);
    return raw ? JSON.parse(raw) : [];
  }

  public async addTravelTransaction(travelId: number, status: string, comment?: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TravelTransactions || 'Travel Transactions';
    const body: any = {
      Title: String(travelId).startsWith('TR-') ? String(travelId) : `TR-${travelId}`,
      Status: status,
      Comments: comment || `Status updated to ${status}`
    };

    try {
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
      await this.postItem(url, body);
    } catch {
      // Local fallback
      const txs = await this.getTravelTransactions(travelId);
      txs.unshift({
        id: Date.now(),
        status,
        comments: comment || `Status changed to ${status}`,
        author: this.context.pageContext.user.displayName || 'Current User',
        created: new Date().toLocaleString('en-GB')
      });
      localStorage.setItem(`travel_tx_${travelId}`, JSON.stringify(txs));
    }
  }

  public async getTravelConversations(travelId: number): Promise<any[]> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TravelConversations || 'Travel Conversations';
    const queryUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$filter=Title eq 'TR-${String(travelId).replace(/^TR-/i, '')}' or Title eq '${travelId}'&$orderby=Created asc`;

    try {
      const response = await this.context.spHttpClient.get(queryUrl, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        return (data.value || []).map((c: any) => ({
          id: c.Id,
          comment: c.Comment || c.Comments,
          author: c.Author ? c.Author.Title : 'User',
          created: c.Created ? new Date(c.Created).toLocaleString('en-GB') : ''
        }));
      }
    } catch {
      // ignore
    }

    const raw = localStorage.getItem(`travel_conv_${travelId}`);
    return raw ? JSON.parse(raw) : [];
  }

  public async addTravelConversationComment(travelId: number, comment: string): Promise<void> {
    const siteUrl = Endpoints.SiteUrl;
    const listTitle = Endpoints.Lists.TravelConversations || 'Travel Conversations';
    const body: any = {
      Title: String(travelId).startsWith('TR-') ? String(travelId) : `TR-${travelId}`,
      Comment: comment
    };

    try {
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items`;
      await this.postItem(url, body);
    } catch {
      const convs = await this.getTravelConversations(travelId);
      convs.push({
        id: Date.now(),
        comment,
        author: this.context.pageContext.user.displayName || 'Current User',
        created: new Date().toLocaleString('en-GB')
      });
      localStorage.setItem(`travel_conv_${travelId}`, JSON.stringify(convs));
    }
  }

  public async getTravelRequestAttachments(travelId: number): Promise<Array<{ FileName: string; ServerRelativeUrl: string }>> {
    try {
      const siteUrl = await this.getTravelRequestSiteUrl();
      const listTitle = await this.getTravelRequestListTitle();
      const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${travelId})/AttachmentFiles`;
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (response.ok) {
        return (await response.json()).value || [];
      }
    } catch (e) {
      console.warn("Failed to fetch travel attachments:", e);
    }
    return [];
  }

  public async uploadTravelRequestAttachment(travelId: number, file: File): Promise<void> {
    const siteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = await this.getTravelRequestListTitle();
    await this.uploadAttachment(listTitle, travelId, file, siteUrl);
  }

  public async getProjectDataList(): Promise<IProjectData[]> {
    const webUrl = (this.context && this.context.pageContext && this.context.pageContext.web) ? this.context.pageContext.web.absoluteUrl : '';
    const candidateSites = [webUrl, Endpoints.SiteUrl, Endpoints.PersonalSiteUrl].filter(Boolean);
    const candidateLists = [
      'Projecdetails',
      'Projectdetails',
      'ProjectDetails',
      'Project Details',
      'Projec details',
      'Projec Details',
      'Project_Details',
      Endpoints.Lists.ProjectData,
      'ProjectData',
      'Project Data',
      'Project_Data'
    ].filter(Boolean);

    const parseSPValue = (val: any): string => {
      if (val === undefined || val === null) return '';
      if (typeof val === 'string') return val.trim();
      if (typeof val === 'number') return String(val).trim();
      if (typeof val === 'boolean') return String(val);
      if (Array.isArray(val)) {
        const parts: string[] = [];
        for (let idx = 0; idx < val.length; idx++) {
          const v = parseSPValue(val[idx]);
          if (v) parts.push(v);
        }
        return parts.join(', ');
      }
      if (typeof val === 'object') {
        if (val.Value !== undefined && val.Value !== null) return String(val.Value).trim();
        if (val.Title !== undefined && val.Title !== null) return String(val.Title).trim();
        if (val.Label !== undefined && val.Label !== null) return String(val.Label).trim();
        if (val.LookupValue !== undefined && val.LookupValue !== null) return String(val.LookupValue).trim();
      }
      return String(val).trim();
    };

    const extractPropValue = (item: any, priorityKeys: string[], regexPatterns: RegExp[], excludeValues?: string[]): string => {
      // 1. Direct priority keys
      for (let k = 0; k < priorityKeys.length; k++) {
        const key = priorityKeys[k];
        if (key && item[key] !== undefined && item[key] !== null) {
          const v = parseSPValue(item[key]);
          if (v && (!excludeValues || excludeValues.indexOf(v) === -1)) {
            return v;
          }
        }
      }

      // 2. Scan all item keys with normalized regex patterns
      const itemKeys = Object.keys(item);
      for (let i = 0; i < itemKeys.length; i++) {
        const k = itemKeys[i];
        if (
          k.indexOf('odata.') !== -1 ||
          k.indexOf('@odata.') !== -1 ||
          k === '__metadata' ||
          k === 'FileSystemObjectType' ||
          k === 'ServerRedirectedEmbedUri'
        ) {
          continue;
        }
        const normKey = k.toLowerCase().replace(/_x0020_/g, '').replace(/[^a-z0-9]/g, '');
        for (let p = 0; p < regexPatterns.length; p++) {
          if (regexPatterns[p].test(normKey)) {
            const v = parseSPValue(item[k]);
            if (v && (!excludeValues || excludeValues.indexOf(v) === -1)) {
              return v;
            }
          }
        }
      }
      return '';
    };

    const processList = async (siteUrl: string, listTitle: string): Promise<IProjectData[] | null> => {
      try {
        let accountKeys: string[] = [];
        let projectCodeKeys: string[] = [];
        let projectNameKeys: string[] = [];
        let deptKeys: string[] = [];
        let duKeys: string[] = [];
        let buKeys: string[] = [];

        // Query field metadata to discover exact internal column names
        try {
          const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false`;
          const fieldsRes = await this.context.spHttpClient.get(fieldsUrl, SPHttpClient.configurations.v1);
          if (fieldsRes.ok) {
            const fieldsData = await fieldsRes.json();
            const fields = fieldsData.value || [];
            for (let f = 0; f < fields.length; f++) {
              const fld = fields[f];
              const fTitle = (fld.Title || '').toLowerCase().trim();
              const fInt = fld.InternalName || '';
              const fEnt = fld.EntityPropertyName || fInt;

              // Account
              if (
                fTitle === 'account' ||
                fTitle === 'account name' ||
                fTitle === 'accountname' ||
                fTitle.indexOf('account') !== -1 ||
                fTitle === 'customer' ||
                fTitle === 'client'
              ) {
                if (accountKeys.indexOf(fInt) === -1) accountKeys.push(fInt);
                if (accountKeys.indexOf(fEnt) === -1) accountKeys.push(fEnt);
              }

              // Project Code
              if (
                (fTitle.indexOf('project') !== -1 && fTitle.indexOf('code') !== -1) ||
                fTitle === 'project code' ||
                fTitle === 'projectcode' ||
                fTitle === 'code' ||
                fTitle === 'proj code' ||
                fTitle === 'pcode'
              ) {
                if (projectCodeKeys.indexOf(fInt) === -1) projectCodeKeys.push(fInt);
                if (projectCodeKeys.indexOf(fEnt) === -1) projectCodeKeys.push(fEnt);
              }

              // Project Name (Subproject on form)
              if (
                (fTitle.indexOf('project') !== -1 && fTitle.indexOf('name') !== -1) ||
                fTitle === 'project name' ||
                fTitle === 'projectname' ||
                fTitle.indexOf('subproject') !== -1 ||
                fTitle.indexOf('sub project') !== -1 ||
                fTitle === 'project title' ||
                fTitle === 'proj name'
              ) {
                if (projectNameKeys.indexOf(fInt) === -1) projectNameKeys.push(fInt);
                if (projectNameKeys.indexOf(fEnt) === -1) projectNameKeys.push(fEnt);
              }

              // Department
              if (fTitle.indexOf('department') !== -1 || fTitle === 'dept') {
                if (deptKeys.indexOf(fInt) === -1) deptKeys.push(fInt);
              }
              // DU
              if (fTitle === 'du' || fTitle.indexOf('delivery unit') !== -1) {
                if (duKeys.indexOf(fInt) === -1) duKeys.push(fInt);
              }
              // BU
              if (fTitle === 'bu' || fTitle.indexOf('business unit') !== -1 || fTitle.indexOf('buisiness unit') !== -1) {
                if (buKeys.indexOf(fInt) === -1) buKeys.push(fInt);
              }
            }
          }
        } catch {
          // Ignore field metadata query error and proceed with defaults
        }

        // Add standard fallback column names
        accountKeys = accountKeys.concat(['Account', 'Account_x0020_Name', 'AccountName', 'Customer', 'Client']);
        projectCodeKeys = projectCodeKeys.concat(['ProjectCode', 'Project_x0020_Code', 'Projectcode', 'Project_Code', 'Project_x0020_code', 'ProjCode', 'PCode', 'Code']);
        projectNameKeys = projectNameKeys.concat(['ProjectName', 'Project_x0020_Name', 'Projectname', 'Project_Name', 'Project_x0020_name', 'ProjName', 'PName', 'Subproject', 'SubProject', 'ProjectTitle']);
        deptKeys = deptKeys.concat(['Department', 'Dept']);
        duKeys = duKeys.concat(['DU', 'DeliveryUnit', 'Delivery_x0020_Unit']);
        buKeys = buKeys.concat(['BusinessUnit', 'Business_x0020_Unit', 'Buisinessunit', 'Business unit']);

        // Fetch list items with $select=* to ensure custom and scalar fields are returned
        const itemsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*&$top=1000`;
        const res = await this.context.spHttpClient.get(itemsUrl, SPHttpClient.configurations.v1);
        if (res.ok) {
          const data = await res.json();
          const items = data.value || [];
          if (items.length > 0) {
            const mapped: IProjectData[] = [];
            for (let i = 0; i < items.length; i++) {
              const it = items[i];

              // 1. Account
              let account = extractPropValue(
                it,
                accountKeys,
                [/^account$/, /^accountname$/, /^customer$/, /^client$/]
              );
              if (!account && it.Title && typeof it.Title === 'string') {
                account = it.Title.trim();
              }

              // 2. Project Code (MUST NOT be equal to account, preventing "all PIE")
              const pCode = extractPropValue(
                it,
                projectCodeKeys,
                [/^projectcode$/, /^project.*code$/, /^projcode$/, /^pcode$/, /^code$/],
                account ? [account] : undefined
              );

              // 3. Project Name / Subproject (MUST NOT be equal to account, preventing "all PIE")
              const pName = extractPropValue(
                it,
                projectNameKeys,
                [/^projectname$/, /^project.*name$/, /^projname$/, /^pname$/, /^subproject$/, /^sub.*project$/],
                account ? [account] : undefined
              );

              const dept = extractPropValue(it, deptKeys, [/^department$/, /^dept$/]);
              const du = extractPropValue(it, duKeys, [/^du$/, /^deliveryunit$/]);
              const bu = extractPropValue(it, buKeys, [/^businessunit$/, /^buisinessunit$/, /^bu$/]);

              const finalAccount = account || 'NA';
              const finalCode = pCode || (pName && pName !== account ? pName : '') || '';
              const finalSubproject = pName || '';

              if (finalAccount !== 'NA' || finalCode) {
                mapped.push({
                  id: String(it.Id || i + 1),
                  account: finalAccount,
                  projectCode: finalCode || 'NA',
                  projectName: finalSubproject || '',
                  subproject: finalSubproject,
                  department: dept,
                  du: du,
                  businessUnit: bu
                });
              }
            }

            if (mapped.length > 0) {
              console.log(`[SPService] Successfully loaded ${mapped.length} projects from list "${listTitle}" at "${siteUrl}":`, mapped);
              return mapped;
            }
          }
        }
      } catch {
        // Continue
      }
      return null;
    };

    // 1. Candidate lists
    for (let s = 0; s < candidateSites.length; s++) {
      const siteUrl = candidateSites[s];
      for (let l = 0; l < candidateLists.length; l++) {
        const listTitle = candidateLists[l];
        const result = await processList(siteUrl, listTitle);
        if (result && result.length > 0) {
          return result;
        }
      }
    }

    // 2. Dynamic discovery: lists with 'projec' in title
    for (let s = 0; s < candidateSites.length; s++) {
      const siteUrl = candidateSites[s];
      try {
        const queryUrl = `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`;
        const res = await this.context.spHttpClient.get(queryUrl, SPHttpClient.configurations.v1);
        if (res.ok) {
          const data = await res.json();
          const allLists = data.value || [];
          for (let l = 0; l < allLists.length; l++) {
            const t = allLists[l].Title || '';
            const normT = t.toLowerCase().replace(/[\s_]/g, '');
            if (normT.indexOf('projec') !== -1 && candidateLists.indexOf(t) === -1) {
              const result = await processList(siteUrl, t);
              if (result && result.length > 0) {
                return result;
              }
            }
          }
        }
      } catch {
        // continue
      }
    }

    // Default fallback projects for offline/local testing
    return [
      { id: '1', account: 'Stellantis', projectCode: 'STELL-ECALL-01', projectName: 'eCALL Solution Deployment', subproject: 'eCALL Solution Deployment', du: 'DU-1', businessUnit: 'STC_TVM', department: 'Software Engineering' },
      { id: '2', account: 'Stellantis', projectCode: 'STELL-INFRA-02', projectName: 'Connected Vehicle Telematics', subproject: 'Connected Vehicle Telematics', du: 'DU-1', businessUnit: 'STC_TVM', department: 'Engineering' },
      { id: '3', account: 'Nest Digital', projectCode: 'DIG-TVM-01', projectName: 'Digital Transformation Core', subproject: 'Digital Transformation Core', du: 'DU-1', businessUnit: 'STC_TVM', department: 'Digital' },
      { id: '4', account: 'Nest Digital', projectCode: 'DIG-ENTERPRISE-02', projectName: 'Enterprise Cloud Migration', subproject: 'Enterprise Cloud Migration', du: 'DU-2', businessUnit: 'STC_TVM', department: 'Enterprise' },
      { id: '5', account: 'Internal Operations', projectCode: 'INT-OPS-01', projectName: 'STC Operations & Facilities', subproject: 'STC Operations & Facilities', du: 'DU-1', businessUnit: 'STC_TVM', department: 'Operations' }
    ];
  }

  public async getTravelProjectChoices(): Promise<string[]> {
    const list = await this.getProjectDataList();
    const names = list.map(l => l.account || l.projectName).filter(Boolean) as string[];
    const distinct: string[] = [];
    for (let i = 0; i < names.length; i++) {
      if (distinct.indexOf(names[i]) === -1) {
        distinct.push(names[i]);
      }
    }
    return distinct;
  }

  public async runBugTest(targetTicketNo?: string): Promise<{
    timestamp: string;
    environment: {
      locationHref: string;
      origin: string;
      webAbsoluteUrl: string;
      currentUserEmail: string;
      currentUserDisplayName: string;
    };
    sitesTested: Array<{
      siteUrl: string;
      status: 'OK' | 'ERROR' | 'CORS_OR_NETWORK_ERROR';
      httpCode?: number;
      listsCount?: number;
      travelListsFound: string[];
      errorDetails?: string;
    }>;
    itemsTest: {
      siteUrl?: string;
      listTitle?: string;
      success: boolean;
      httpCode?: number;
      itemsCount: number;
      latestItems: Array<{
        id: any;
        title: any;
        travelNumber?: any;
        status: any;
        author?: any;
        created?: any;
        allKeys: string[];
      }>;
      targetTicketFound?: any;
      targetTicketRawKeys?: { [key: string]: any };
      error?: string;
    };
    localStorageItems: any[];
    recommendation: string;
  }> {
    const timestamp = new Date().toISOString();
    const environment = {
      locationHref: typeof window !== 'undefined' ? window.location.href : '',
      origin: typeof window !== 'undefined' ? window.location.origin : '',
      webAbsoluteUrl: (this.context && this.context.pageContext && this.context.pageContext.web) ? this.context.pageContext.web.absoluteUrl : '',
      currentUserEmail: (this.context && this.context.pageContext && this.context.pageContext.user) ? this.context.pageContext.user.email : '',
      currentUserDisplayName: (this.context && this.context.pageContext && this.context.pageContext.user) ? this.context.pageContext.user.displayName : ''
    };

    const sitesToTest: string[] = [];
    const addSite = (s?: string) => {
      if (s && sitesToTest.indexOf(s) === -1) sitesToTest.push(s);
    };
    if (environment.webAbsoluteUrl) addSite(environment.webAbsoluteUrl);
    addSite(Endpoints.SiteUrl);
    addSite(Endpoints.PersonalSiteUrl);

    const sitesTested: any[] = [];
    let discoveredSiteUrl = '';
    let discoveredListTitle = '';

    for (let i = 0; i < sitesToTest.length; i++) {
      const sUrl = sitesToTest[i];
      const entry: any = {
        siteUrl: sUrl,
        status: 'PENDING',
        travelListsFound: []
      };

      try {
        const queryUrl = `${sUrl}/_api/web/lists?$select=Title,ItemCount&$filter=Hidden eq false`;
        const resp = await this.context.spHttpClient.get(queryUrl, SPHttpClient.configurations.v1);
        entry.httpCode = resp.status;
        if (resp.ok) {
          entry.status = 'OK';
          const data = await resp.json();
          const lists = data.value || (data.d && data.d.results) || [];
          entry.listsCount = lists.length;
          for (let j = 0; j < lists.length; j++) {
            const lt = lists[j].Title || '';
            const norm = lt.toLowerCase().replace(/[\s_]/g, '');
            if (norm.indexOf('travel') !== -1 || norm.indexOf('project') !== -1) {
              entry.travelListsFound.push(`${lt} (${lists[j].ItemCount || 0} items)`);
              if (norm === 'travelrequest' || norm === 'travelrequests') {
                if (!discoveredSiteUrl) {
                  discoveredSiteUrl = sUrl;
                  discoveredListTitle = lt;
                }
              }
            }
          }
        } else {
          entry.status = 'ERROR';
          const errText = await resp.text();
          entry.errorDetails = `HTTP ${resp.status}: ${errText.slice(0, 200)}`;
        }
      } catch (err: any) {
        entry.status = 'CORS_OR_NETWORK_ERROR';
        entry.errorDetails = String(err.message || err);
      }
      sitesTested.push(entry);
    }

    const itemsTest: any = {
      siteUrl: discoveredSiteUrl,
      listTitle: discoveredListTitle || 'TravelRequest',
      success: false,
      itemsCount: 0,
      latestItems: []
    };

    const candidateSites = [discoveredSiteUrl, environment.webAbsoluteUrl, Endpoints.SiteUrl, Endpoints.PersonalSiteUrl].filter(Boolean) as string[];
    const candidateTitles = [discoveredListTitle, 'TravelRequest', 'Travel Requests', 'TravelRequests'].filter(Boolean) as string[];

    for (let s = 0; s < candidateSites.length; s++) {
      const curSite = candidateSites[s];
      for (let t = 0; t < candidateTitles.length; t++) {
        const curTitle = candidateTitles[t];
        try {
          const fetchUrl = `${curSite}/_api/web/lists/getByTitle('${curTitle}')/items?$top=20&$orderby=Created desc`;
          const resp = await this.context.spHttpClient.get(fetchUrl, SPHttpClient.configurations.v1);
          itemsTest.httpCode = resp.status;
          if (resp.ok) {
            const data = await resp.json();
            const items = data.value || (data.d && data.d.results) || [];
            itemsTest.success = true;
            itemsTest.siteUrl = curSite;
            itemsTest.listTitle = curTitle;
            itemsTest.itemsCount = items.length;

            const mappedSummary: any[] = [];
            for (let k = 0; k < Math.min(items.length, 5); k++) {
              const it = items[k];
              mappedSummary.push({
                id: it.Id,
                title: it.Title,
                travelNumber: it.TravelRequestNo || it.TravelNumber || it.Title,
                status: it.field_23 || it.Status || it.TravelStatus || it.ApprovalStatus || it._Status || 'N/A',
                created: it.Created,
                allKeys: Object.keys(it).filter(key => key.indexOf('odata.') !== 0 && key !== '__metadata')
              });
            }
            itemsTest.latestItems = mappedSummary;

            // Search for targetTicketNo
            if (targetTicketNo) {
              const cleanTarget = targetTicketNo.trim().toLowerCase();
              for (let k = 0; k < items.length; k++) {
                const it = items[k];
                const idMatch = String(it.Id) === cleanTarget;
                const titleMatch = String(it.Title || '').toLowerCase() === cleanTarget;
                const reqNoMatch = String(it.field_1 || it.TravelRequestNo || '').toLowerCase() === cleanTarget;
                if (idMatch || titleMatch || reqNoMatch) {
                  itemsTest.targetTicketFound = it;
                  const cleanKeys: any = {};
                  Object.keys(it).forEach(key => {
                    if (key.indexOf('odata.') !== 0 && key !== '__metadata') {
                      cleanKeys[key] = it[key];
                    }
                  });
                  itemsTest.targetTicketRawKeys = cleanKeys;
                  break;
                }
              }
            }
            break;
          }
        } catch (err: any) {
          itemsTest.error = String(err.message || err);
        }
      }
      if (itemsTest.success) break;
    }

    const localStorageItems: any[] = this.getLocalStoredTravelRequests(undefined, true);

    let recommendation = '';
    if (itemsTest.success && itemsTest.itemsCount > 0) {
      recommendation = `Successfully connected to list '${itemsTest.listTitle}' at '${itemsTest.siteUrl}'. Found ${itemsTest.itemsCount} items.`;
      if (itemsTest.targetTicketFound) {
        const foundStatus = itemsTest.targetTicketFound.field_23 || itemsTest.targetTicketFound.Status || itemsTest.targetTicketFound.ApprovalStatus || 'Unknown';
        recommendation += ` Ticket ${targetTicketNo} was found with backend status: "${foundStatus}".`;
      }
    } else {
      const corsErrors = sitesTested.filter(st => st.status === 'CORS_OR_NETWORK_ERROR');
      if (corsErrors.length > 0) {
        recommendation = `Cross-origin request to ${corsErrors.map(c => c.siteUrl).join(', ')} failed due to browser CORS or authentication restrictions.`;
      } else {
        recommendation = `Could not reach TravelRequest list on probed sites. Check SharePoint list permissions or site URL.`;
      }
    }

    return {
      timestamp,
      environment,
      sitesTested,
      itemsTest,
      localStorageItems,
      recommendation
    };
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
          const trSite = await this.getTravelRequestSiteUrl();
          const trList = await this.getTravelRequestListTitle();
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

          // Auto-backfill check for existing files missing ExpenseID
          const targetNames = ['Chennia Station to customer office (1).pdf', 'PHOTO-2022-12-11-21-01-59 (1) (1).pdf'];
          const needsBackfill = results.some(
            r => targetNames.some(t => t.toLowerCase() === r.name.toLowerCase()) && !r.claimReference
          );
          if (needsBackfill) {
            this.backfillExpenseDocs().catch(bErr => console.warn('[SPService] Auto-backfill warning:', bErr));
          }

          if (typeof window !== 'undefined') {
            (window as any).backfillExpenseDocs = () => this.backfillExpenseDocs();
          }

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
    const startDateField = this.findMatchingField(fields, ['StartDate', 'Start_x0020_Date', 'CheckInDate', 'CheckIn'], ['start', 'date']);
    const endDateField = this.findMatchingField(fields, ['EndDate', 'End_x0020_Date', 'CheckOutDate', 'CheckOut'], ['end', 'date']);
    const modeField = this.findMatchingField(fields, ['ModeOfTransport', 'Mode_x0020_of_x0020_Transport', 'ModeOfTransp', 'TransportMode']);
    const foodTypeField = this.findMatchingField(fields, ['FoodType', 'Food_x0020_Type', 'PerDiemType'], ['food', 'type']);
    const otherTypeField = this.findMatchingField(fields, ['OtherExpenseType', 'Other_x0020_Expense_x0020_Type', 'OtherType'], ['other', 'type']);
    const notesField = this.findMatchingField(fields, ['ExpenseNotes', 'Expense_x0020_Notes', 'Notes', 'Details', 'Description', 'Remarks'], ['expense', 'note']);
    const claimStatusField = this.findMatchingField(fields, ['ClaimStatus', 'Claim_x0020_Status', 'Status', 'ApprovalStatus'], ['claim', 'status']);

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

    // 6. ClaimStatus = "Submitted"
    if (claimStatusField) {
      assignTyped(claimStatusField, 'Submitted', {
        'Submitted': ['Submitted', 'Pending Travel Approval', 'Pending']
      });
    }

    // Step 2: Field-by-field comparison against live SharePoint schema before sending POST
    this.auditPayloadAgainstSchema(listTitle, fields, body, existingItems);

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
      body
    });

    const postResp = await this.context.spHttpClient.post(postUrl, SPHttpClient.configurations.v1, {
      body: JSON.stringify(body),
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
            const checkIn = item.StartDate || item.CheckInDate || item.CheckIn || '';
            const checkOut = item.EndDate || item.CheckOutDate || item.CheckOut || '';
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
            if (!status || status.toLowerCase() === 'pending' || status.toLowerCase() === 'request submitted') {
              status = 'Submitted';
            }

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
              expenses: [
                {
                  id: `exp-${item.Id}`,
                  category: expenseType,
                  categoryKey: 'other',
                  details: item.ExpenseNotes || item.Details || item.Description || `${expenseType}${fromLoc && toLoc ? ` (${fromLoc} to ${toLoc})` : ''}${checkIn ? ` [${checkIn} to ${checkOut}]` : ''}`,
                  amount: amount,
                  date: expDate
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
   * Updates status of an Expense claim in SharePoint list 'Expense'.
   * Resolves numeric itemId by Title/ClaimReference if needed, matches Choice options on
   * ClaimStatus/Status, and throws an explicit HTTP error if SharePoint rejects or the item does not exist.
   */
  public async updateExpenseClaimStatus(
    itemId: number | string | undefined,
    newStatus: string,
    claimReference?: string
  ): Promise<{ ok: boolean; itemId: number; listTitle: string; updatedField: string; appliedStatus: string }> {
    const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
    const schema = await this.getExpenseListSchema();
    const listTitle = schema.listTitle;
    const escTitle = listTitle.replace(/'/g, "''");

    let numericId = itemId !== undefined && itemId !== null && !isNaN(Number(itemId)) && Number(itemId) > 0
      ? Number(itemId)
      : 0;

    // Resolve SharePoint Item Id by Claim Reference (Title) when id is missing
    if (!numericId && claimReference) {
      const lookupResp = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=Id,Title&$filter=Title eq '${claimReference.replace(/'/g, "''")}'&$top=1`,
        SPHttpClient.configurations.v1
      );
      if (lookupResp.ok) {
        const lookupJson = await lookupResp.json();
        const found = (lookupJson.value || (lookupJson.d && lookupJson.d.results) || [])[0];
        if (found && found.Id) {
          numericId = Number(found.Id);
        }
      }
    }

    if (!numericId) {
      throw new Error(
        `Claim '${claimReference || itemId || 'Unknown'}' does not exist in SharePoint list '${listTitle}' (only cached locally). Submit a claim to SharePoint first.`
      );
    }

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

    // Resolve exact Choice value if ClaimStatus/Status is a Choice column
    let valueToWrite = newStatus;
    if ((statusField.TypeAsString === 'Choice' || statusField.TypeAsString === 'MultiChoice') && Array.isArray(statusField.Choices) && statusField.Choices.length > 0) {
      const choices: string[] = statusField.Choices;
      const lower = newStatus.toLowerCase();
      let matched = choices.find(c => String(c).trim().toLowerCase() === lower);

      if (!matched) {
        const synMap: { [k: string]: string[] } = {
          'finance approved': ['Finance Approved', 'Approved by Finance', 'Settled', 'Approved', 'Paid', 'Completed'],
          'travel approved': ['Travel Approved', 'Approved by Travel Desk', 'Pending Finance', 'Pending Finance Approval', 'Approved'],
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

      if (!matched) {
        matched = choices.find(c => {
          const cl = String(c).trim().toLowerCase();
          return cl.indexOf(lower) !== -1 || lower.indexOf(cl) !== -1;
        });
      }

      if (matched) {
        valueToWrite = matched;
      } else if (!statusField.FillInChoice) {
        throw new Error(
          `Status '${newStatus}' is not an allowed Choice on column '${statusField.InternalName}'. Allowed choices: [${choices.join(', ')}]`
        );
      }
    }

    const colName = statusField.InternalName;
    const url = `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items(${numericId})`;
    const payloadObj: any = {};
    payloadObj[colName] = statusField.TypeAsString === 'MultiChoice' ? { results: [valueToWrite] } : valueToWrite;

    const digest = await this.getRequestDigest(siteUrl);
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };
    if (digest) headers['X-RequestDigest'] = digest;

    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers,
      body: JSON.stringify(payloadObj)
    });

    if (!res.ok) {
      const errText = await res.text();
      const errMsg = `SharePoint status update failed on item #${numericId} (${colName}='${valueToWrite}') (HTTP ${res.status}): ${this.extractSPErrorMessage(errText)}`;
      console.error(`[SPService] ${errMsg}`, { url, payloadObj, status: res.status, responseBody: errText });
      throw new Error(errMsg);
    }

    console.log(`[SPService] Updated claim #${numericId} (${claimReference || ''}) ${colName} to '${valueToWrite}' in '${listTitle}' (HTTP ${res.status})`);
    return { ok: true, itemId: numericId, listTitle, updatedField: colName, appliedStatus: valueToWrite };
  }
}



