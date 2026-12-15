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
        console.log("ðŸŽ« Detected SLA Fields in Tickets list:", SPService.ticketFieldsCache);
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
        console.log("ðŸŽ« Available fields in IT Tickets list:", fields.map(f => `${f.Title} (${f.InternalName})`));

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

    console.warn("âš ï¸ Assigned Agent field could not be resolved in SharePoint list. Defaulting to empty string.");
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

    console.log('ðŸ“‹ Raw SharePoint tickets response:', ticketsData);
    console.log(`âœ… Total tickets fetched: ${(ticketsData.value || []).length}`);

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

      console.log(`  ðŸŽ« Ticket ID: ${item.TicketID || item.Id} | Title: ${item.Title} | Status: ${item.Status} | Severity: ${item.Severity} | Attachment: ${attachmentUrl || 'none'} | Assigned To: ${AssignedAgent ? AssignedAgent.Title : 'None'}`);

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
          console.log(`âœ… [AUTO-RESOLVE] Resolved PR Conversations list title to: '${found.Title}'`);
          this.resolvedPRConversationsListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("âš ï¸ Failed to auto-resolve PR Conversations list title, using default:", e);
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
          console.log(`âœ… [AUTO-RESOLVE] Resolved PR Conversations Lookup field to: '${foundField.InternalName}'`);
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
            console.log(`âœ… [AUTO-RESOLVE] Resolved PR Conversations Comments field to: '${foundField.InternalName}'`);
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
              console.log(`âœ… Resolved PT Approver Comments field to: '${f.InternalName}'`);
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
              console.log(`âœ… Resolved PT Conversation Comments field to: '${f.InternalName}'`);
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
          console.log(`âœ… [AUTO-RESOLVE] Resolved list title to: '${found.Title}' (requested: '${defaultTitle}')`);
          this.resolvedListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("âš ï¸ Failed to auto-resolve list title, using default:", e);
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

      console.log('ðŸ“Œ Resolved dynamic field mapping for Purchase Requests:', fieldMap);
      return fieldMap;
    } catch (error) {
      console.warn('âš ï¸ Error resolving fields dynamically, using defaults:', error);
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
          console.log(`âœ… [AUTO-RESOLVE] Resolved Purchase Transactions list title to: '${found.Title}'`);
          this.resolvedPurchaseTransactionsListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("âš ï¸ Failed to auto-resolve Purchase Transactions list title, using default:", e);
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
          console.log(`âœ… [AUTO-RESOLVE] Resolved Purchase Transactions PR Lookup field to: '${foundField.InternalName}'`);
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
            console.log(`âœ… [AUTO-RESOLVE] Resolved Purchase Transactions Status field to: '${fields[i].InternalName}'`);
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
              console.log(`âœ… [AUTO-RESOLVE] Resolved Purchase Transactions Approver Comments field to: '${f.InternalName}'`);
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
        console.error(`âŒ [getPurchaseTransactions] Query failed (${response.status}): ${errorText}`);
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
          console.log(`âœ… [AUTO-RESOLVE] Resolved Budget Data list title to: '${found.Title}'`);
          this.resolvedBudgetDataListTitle = found.Title;
          return found.Title;
        }
      }
    } catch (e) {
      console.warn("âš ï¸ Failed to auto-resolve Budget Data list title, using default:", e);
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
      console.warn("âš ï¸ Failed to verify user role for request type restriction, defaulting to false:", e);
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
      console.warn("âš ï¸ Failed to resolve next ID for PR number, defaulting to incremental search:", e);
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
      console.warn("âš ï¸ Could not get current SharePoint user for PR creation:", e);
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

    console.log('ðŸ“Œ createPurchaseRequest - Payload sent to SharePoint:', body);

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

    console.log('ðŸ“Œ updatePurchaseRequest - Payload sent to SharePoint:', body);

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

    console.log('ðŸ“Œ updatePurchaseRequestQuote - Payload sent to SharePoint:', body);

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

    console.log('ðŸ“Œ updatePurchaseRequestAmounts - Payload sent to SharePoint:', body);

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
      console.warn("âš ï¸ Failed to dynamically resolve 'User Logs' schema, using fallbacks:", e);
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
        console.error("âŒ Failed to write audit log in 'User Logs' list. Status:", response.status, errorText);
      }
    } catch (e) {
      console.error("âŒ Failed to write audit log in 'User Logs' list:", e);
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
      console.error("âŒ Failed to fetch user audit logs:", e);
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


}

