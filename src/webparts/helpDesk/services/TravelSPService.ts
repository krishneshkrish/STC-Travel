/* eslint-disable @typescript-eslint/no-explicit-any */
/* eslint-disable require-atomic-updates */
/* eslint-disable max-lines */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { Endpoints } from '../constants/endpoints';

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
  reportingManagerEmail?: string; // ReportingManagerEmail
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
  project?: string;
  justification?: string;
  hrDocuments?: string;
  auditTrail?: string;
  originalAnticipatedCost?: number;
  totalCost?: number;
  originalAdvanceAmount?: number;
  raisedMode?: string;
  onBehalfEmployee?: string;
  groupEmployees?: string;
  visibleInTravelDesk?: boolean;
  typeOfTravel?: string;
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
  reportingManagerEmail?: string;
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
  typeOfTravel?: string;
  origin?: string;
  project?: string;
  justification?: string;
  accommodationRequired?: string;
  advanceRequired?: number;
  estimatedCost?: number;
  currency?: string;
  authorEmail?: string;
  authorName?: string;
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

export class TravelSPService {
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
        map.travelType = 'TypeOfTravel';
        map.origin = 'Origin';

        for (let fn = 1; fn <= 24; fn++) {
          const colName = `field_${fn}`;
          if (validCols.indexOf(colName) === -1) {
            validCols.push(colName);
          }
        }
        console.log(`[SPService] Successfully bound field_1..field_24 schema to TravelRequest at ${activeSiteUrl}`);
      } else {
        assignIfFound('travelNumber', ['TravelRequestNo', 'TravelNumber', 'TravelId', 'TravelRef']);
        assignIfFound('requestedBy', ['RequestedBy', 'EmployeeName', 'RequesterName', 'Name']);
        assignIfFound('tripType', ['TripType', 'Trip']);
        assignIfFound('typeOfTravel', ['TypeOfTravel']);
        assignIfFound('travelType', ['TypeOfTravel', 'Type of Travel', 'TypeofTravel', 'Type_x0020_of_x0020_Travel', 'TravelType']);
        assignIfFound('modeOfTransport', ['Mode of Transport', 'ModeofTransport', 'Mode_x0020_of_x0020_Transport', 'TransportMode']);
        assignIfFound('travelClass', ['Class/Category', 'Class_x002f_Category', 'Class', 'Category']);
        assignIfFound('origin', ['Origin', 'FromLocation', 'From']);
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

      assignIfFound('requesterEmail', ['RequesterEmail', 'Requester_x0020_Email', 'EmployeeEmail']);
      assignIfFound('reportingManagerEmail', ['ReportingManagerEmail', 'Reporting_x0020_Manager_x0020_Email', 'ManagerEmail']);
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
      map.travelType = 'TypeOfTravel';
      map.origin = 'Origin';

      for (let fn = 1; fn <= 24; fn++) {
        validCols.push(`field_${fn}`);
      }
      validCols.push('TypeOfTravel', 'Origin');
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
            console.log(`âœ… [SPService] Fetched ${items.length} travel requests from ${currentSite} (list: ${currentList})`);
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
              const groupMembers = (r.groupEmployees || '').toLowerCase().trim();
              if (
                !lowerUser ||
                author === lowerUser ||
                author.indexOf(lowerUser) !== -1 ||
                reqBy === lowerUser ||
                reqBy.indexOf(lowerUser) !== -1 ||
                (userPrefix && reqBy.indexOf(userPrefix) !== -1) ||
                (groupMembers && (groupMembers.indexOf(lowerUser) !== -1 || (userPrefix && groupMembers.indexOf(userPrefix) !== -1)))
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
            let url = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items(${numId})?$expand=Author&$select=*,Author/Title,Author/EMail`;
            let response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
            if (!response.ok) {
              url = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items(${numId})`;
              response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
            }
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
            let filterUrl = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items?$filter=${encodeURIComponent(filterParts[f])}&$expand=Author&$select=*,Author/Title,Author/EMail`;
            let filterResp = await this.context.spHttpClient.get(filterUrl, SPHttpClient.configurations.v1);
            if (!filterResp.ok) {
              filterUrl = `${currentSite}/_api/web/lists/getByTitle('${currentList}')/items?$filter=${encodeURIComponent(filterParts[f])}`;
              filterResp = await this.context.spHttpClient.get(filterUrl, SPHttpClient.configurations.v1);
            }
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
      const typeOfTravel = String(item.TypeOfTravel || '').trim();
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
        const advMatch = purp.match(/Advance Requested:\s*[â‚¹Rs.]*\s*([0-9,.]+)/i);
        if (advMatch && advMatch[1]) {
          const parsed = parseFloat(advMatch[1].replace(/,/g, ''));
          if (!isNaN(parsed) && parsed > 0) advAmt = parsed;
        }
      }

      const extractFieldText = (val: any): string => {
        if (val === undefined || val === null) return '';
        if (typeof val === 'object') return String(val.Value || val.Title || val.ValueText || '').trim();
        return String(val).trim();
      };
      let travelTypeStr = extractFieldText(
        (fieldMap.travelType && item[fieldMap.travelType]) ||
        item.TypeOfTravel ||
        item.TypeofTravel ||
        item.Type_x0020_of_x0020_Travel ||
        item.TravelType
      );
      if (!travelTypeStr && purp) {
        const ttMatch = purp.match(/Type of Travel:\s*(Business|Deputation)/i);
        if (ttMatch && ttMatch[1]) travelTypeStr = ttMatch[1];
      }
      let originStr = extractFieldText(
        (fieldMap.origin && item[fieldMap.origin]) ||
        item.Origin ||
        item.FromLocation
      );
      if (!originStr && purp) {
        const origMatch = purp.match(/Origin:\s*([^|\]]+)/i);
        if (origMatch && origMatch[1]) originStr = origMatch[1].trim();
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
        typeOfTravel: typeOfTravel,
        travelType: travelTypeStr || undefined,
        origin: originStr || undefined,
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
        raisedMode: extractFieldText(item.RaisedMode || item.Raised_x0020_Mode || item.raisedMode) || undefined,
        groupEmployees: extractFieldText(item.GroupEmployees || item.Group_x0020_Employees || item.groupEmployees) || undefined,
        status: statusStr,
        bookingDetails: bookingStr,
        created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
        authorEmail: (item.Author && item.Author.EMail) || ''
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
    const typeOfTravel = String(getVal(item, [fieldMap.typeOfTravel, 'TypeOfTravel']) || '').trim();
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
        'Approved',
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
    let fallbackTravelType = String(getVal(item, [fieldMap.travelType, 'TypeOfTravel', 'Type of Travel', 'TypeofTravel', 'TravelType']) || '').trim();
    if (!fallbackTravelType && purpose) {
      const ttMatch = String(purpose).match(/Type of Travel:\s*(Business|Deputation)/i);
      if (ttMatch && ttMatch[1]) fallbackTravelType = ttMatch[1];
    }
    let fallbackOrigin = String(getVal(item, [fieldMap.origin, 'Origin', 'FromLocation']) || '').trim();
    if (!fallbackOrigin && purpose) {
      const origMatch = String(purpose).match(/Origin:\s*([^|\]]+)/i);
      if (origMatch && origMatch[1]) fallbackOrigin = origMatch[1].trim();
    }

    return {
      id: String(item.Id),
      travelNumber: tNum,
      title: item.Title || tNum,
      requestedBy: typeof reqBy === 'object' ? (reqBy.Title || 'Employee') : String(reqBy),
      employeeName: typeof reqBy === 'object' ? (reqBy.Title || 'Employee') : String(reqBy),
      employeeId: (fieldMap.employeeId && item[fieldMap.employeeId]) || '',
      designation: getVal(item, ['Designation', 'JobTitle', 'Role', 'designation']) || '',
      tripType: tType,
      typeOfTravel: typeOfTravel,
      travelType: fallbackTravelType || undefined,
      origin: fallbackOrigin || undefined,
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
      raisedMode: String(getVal(item, ['RaisedMode', 'Raised_x0020_Mode', 'raisedMode']) || '').trim() || undefined,
      groupEmployees: String(getVal(item, ['GroupEmployees', 'Group_x0020_Employees', 'groupEmployees']) || '').trim() || undefined,
      status: status,
      bookingDetails: booking,
      created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
      updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
      authorEmail: (item.Author && item.Author.EMail) || ''
    };
  }

  private getLocalStoredTravelRequests(userEmail?: string, isElevated: boolean = false): ITravelRequest[] {
    const raw = localStorage.getItem('nest_local_travel_requests');
    if (!raw) return [];
    try {
      const list: ITravelRequest[] = JSON.parse(raw);
      if (isElevated || !userEmail) return list;
      const lowerUser = userEmail.toLowerCase().trim();
      const userPrefix = lowerUser.split('@')[0].replace(/[._-]/g, ' ');
      return list.filter(r => {
        const author = (r.authorEmail || '').toLowerCase().trim();
        const reqBy = (r.requestedBy || r.employeeName || '').toLowerCase().trim();
        return (
          author === lowerUser ||
          author.indexOf(lowerUser) !== -1 ||
          reqBy === lowerUser ||
          reqBy.indexOf(lowerUser) !== -1 ||
          (Boolean(userPrefix) && reqBy.indexOf(userPrefix) !== -1)
        );
      });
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
    const travelTypeValue = travelData.typeOfTravel || travelData.travelType;
    if (travelTypeValue) {
      assignCol(fieldMap.typeOfTravel || fieldMap.travelType || 'TypeOfTravel', travelTypeValue);
    }
    assignCol(fieldMap.modeOfTransport, travelData.modeOfTransport || 'Flight');
    if (travelData.travelClass) assignCol(fieldMap.travelClass, travelData.travelClass);
    if (travelData.origin) {
      assignCol(fieldMap.origin || 'Origin', travelData.origin);
    }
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

    assignCol(fieldMap.purpose, travelData.purpose || '');

    assignCol(fieldMap.projectCode, travelData.projectCode || '');
    assignCol(fieldMap.projectName, travelData.projectName || travelData.project || '');
    if (travelData.subproject) assignCol(fieldMap.subproject, travelData.subproject);
    assignCol(fieldMap.department, travelData.department || '');
    assignCol(fieldMap.du, travelData.du || '');
    assignCol(fieldMap.businessUnit, travelData.businessUnit || '');
    assignCol(fieldMap.reportingManager, travelData.reportingManager || '');

    assignBoolCol(fieldMap.travelAdvanceRequired, travelData.travelAdvanceRequired, false);

    if (
      Boolean(travelData.travelAdvanceRequired) &&
      fieldMap.advanceAmount &&
      fieldMap.advanceAmount !== fieldMap.travelAdvanceRequired &&
      travelData.advanceAmount !== undefined &&
      travelData.advanceAmount !== null
    ) {
      assignNumCol(fieldMap.advanceAmount, travelData.advanceAmount);
    }

    assignBoolCol(fieldMap.travelArrangedByCompany, travelData.travelArrangedByCompany, true);
    assignBoolCol(fieldMap.accommodationArrangedByCompany, travelData.accommodationArrangedByCompany, true);

    const costVal = travelData.anticipatedCost || travelData.estimatedCost || 0;
    assignNumCol(fieldMap.anticipatedCost, costVal);

    assignCol(fieldMap.forexExchange, travelData.forexExchange || travelData.currency || 'INR');
    if (travelData.vendor) assignCol(fieldMap.vendor, travelData.vendor);
    assignCol(fieldMap.status, travelData.status || 'Request submitted');

    const requesterEmailVal = (
      travelData.authorEmail ||
      (this.context && this.context.pageContext && this.context.pageContext.user && (this.context.pageContext.user.email || this.context.pageContext.user.loginName)) ||
      ''
    ).trim();
    if (requesterEmailVal) {
      assignCol(fieldMap.requesterEmail, requesterEmailVal);
    }

    const reportingManagerEmailVal = (travelData.reportingManagerEmail || '').trim();
    if (reportingManagerEmailVal) {
      assignCol(fieldMap.reportingManagerEmail, reportingManagerEmailVal);
    }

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
          travelType: travelData.travelType,
          origin: travelData.origin,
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
          advanceAmount: travelData.travelAdvanceRequired && travelData.advanceAmount !== undefined ? Number(travelData.advanceAmount) : undefined,
          travelArrangedByCompany: travelData.travelArrangedByCompany !== undefined ? travelData.travelArrangedByCompany : true,
          accommodationArrangedByCompany: Boolean(travelData.accommodationArrangedByCompany),
          anticipatedCost: costVal,
          estimatedCost: costVal,
          forexExchange: travelData.forexExchange || travelData.currency || 'INR',
          currency: travelData.forexExchange || travelData.currency || 'INR',
          vendor: travelData.vendor,
          status: travelData.status || 'Request submitted',
          created: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
          updated: new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
          authorEmail: travelData.authorEmail || (this.context && this.context.pageContext && this.context.pageContext.user && (this.context.pageContext.user.email || this.context.pageContext.user.loginName)) || ''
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
      await this.addTravelTransaction(
        newId,
        travelData.status || 'Request submitted',
        'Travel request submitted.',
        travelData.authorName || travelData.requestedBy || travelData.employeeName
      );
    } catch (txErr) {
      console.warn("[SPService] Could not log initial transaction to SP:", txErr);
    }

    return createdItem;
  }

  public async updateTravelRequestStatus(id: number, status: string, comment?: string, bookingDetails?: string, vendor?: string, authorName?: string): Promise<void> {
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
    const numId = Number(id);
    const isRealItem = !isNaN(numId) && numId > 0 && numId < 100000;

    if (isRealItem) {
      if (Object.keys(mergePayload).length === 0) {
        throw new Error(`No valid SharePoint columns available to update status for Travel Request #${id}.`);
      }

      let spUpdateSucceeded = false;
      while (attempts < maxAttempts && Object.keys(mergePayload).length > 0) {
        attempts++;
        try {
          await this.mergeItem(url, mergePayload, headers);
          spUpdateSucceeded = true;
          break;
        } catch (err: any) {
          const errMsg = String(err.message || err);
          const match = errMsg.match(/The property '([^']+)' does not exist/i);
          if (match && match[1] && Object.prototype.hasOwnProperty.call(mergePayload, match[1])) {
            console.warn(`[SPService] Removing invalid property '${match[1]}' and retrying status update...`);
            delete mergePayload[match[1]];
            continue;
          }
          console.error(`[SPService] Failed to update status in SharePoint (${siteUrl}):`, err);
          throw err;
        }
      }

      if (!spUpdateSucceeded) {
        throw new Error(`Failed to update Travel Request #${id} status in SharePoint (${siteUrl}): no valid properties remained to update.`);
      }
    } else {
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
    await this.addTravelTransaction(id, status, txComment, authorName);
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
    const travelTypeValue = travelData.typeOfTravel || travelData.travelType;
    if (travelTypeValue) {
      assignCol(fieldMap.typeOfTravel || fieldMap.travelType || 'TypeOfTravel', travelTypeValue);
    }
    if (travelData.modeOfTransport) assignCol(fieldMap.modeOfTransport, travelData.modeOfTransport);
    if (travelData.travelClass) assignCol(fieldMap.travelClass, travelData.travelClass);
    if (travelData.origin) assignCol(fieldMap.origin, travelData.origin);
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
    if (
      Boolean(travelData.travelAdvanceRequired) &&
      fieldMap.advanceAmount &&
      fieldMap.advanceAmount !== fieldMap.travelAdvanceRequired &&
      travelData.advanceAmount !== undefined
    ) {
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
      if (travelData.travelType) item.travelType = travelData.travelType;
      if (travelData.modeOfTransport) item.modeOfTransport = travelData.modeOfTransport;
      if (travelData.travelClass) item.travelClass = travelData.travelClass;
      if (travelData.origin) item.origin = travelData.origin;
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
      if (travelData.status) item.status = travelData.status;
      item.updated = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
      this.saveLocalStoredTravelRequest(item);
    }
  }

  public async verifySharePointExpenseList(): Promise<void> {
    const travelSiteUrl = await this.getTravelRequestSiteUrl();
    const sitesToTry: string[] = [];
    const addSite = (s?: string): void => {
      if (s && sitesToTry.indexOf(s) === -1) sitesToTry.push(s);
    };
    addSite(Endpoints.SiteUrl);
    addSite(travelSiteUrl);

    const listCandidates = [Endpoints.Lists.ExpenseClaims, 'Expense', 'Expense Claims', 'ExpenseClaims'];
    const uniqueLists: string[] = [];
    for (let i = 0; i < listCandidates.length; i++) {
      if (listCandidates[i] && uniqueLists.indexOf(listCandidates[i]) === -1) {
        uniqueLists.push(listCandidates[i]);
      }
    }

    let lastError = 'No Expense list returned a valid SharePoint response';
    for (let sIdx = 0; sIdx < sitesToTry.length; sIdx++) {
      const currentSite = sitesToTry[sIdx];
      for (let lIdx = 0; lIdx < uniqueLists.length; lIdx++) {
        const listTitle = uniqueLists[lIdx];
        const url = `${currentSite}/_api/web/lists/getByTitle('${listTitle}')/items?$select=Id&$top=1`;
        try {
          const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
          if (response.ok) {
            return;
          }
          lastError = `HTTP ${response.status} from ${listTitle}`;
        } catch (err: any) {
          lastError = err?.message || String(err);
        }
      }
    }

    throw new Error(`Unable to verify SharePoint expense claims (${lastError}).`);
  }

  public async getTravelTransactions(travelId: number | string, travelNumber?: string): Promise<any[]> {
    const travelSiteUrl = await this.getTravelRequestSiteUrl();
    const listTitle = Endpoints.Lists.TravelTransactions || 'Travel Transactions';

    const sitesToTry: string[] = [];
    const addSite = (s?: string): void => {
      if (s && sitesToTry.indexOf(s) === -1) sitesToTry.push(s);
    };
    addSite(Endpoints.SiteUrl);
    addSite(travelSiteUrl);
    if (this.resolvedTravelRequestSiteUrl) addSite(this.resolvedTravelRequestSiteUrl);

    const cleanId = String(travelId || '').trim();
    const numericPart = cleanId.replace(/^TR-/i, '');
    const trKey = `TR-${numericPart}`;
    const matchKeys: string[] = [];
    const addKey = (k?: string): void => {
      const trimmed = String(k || '').trim();
      if (trimmed && matchKeys.indexOf(trimmed) === -1) matchKeys.push(trimmed);
    };
    addKey(trKey);
    addKey(cleanId);
    if (travelNumber) addKey(travelNumber);

    const escapeOData = (val: string): string => val.replace(/'/g, "''");
    const filterExpr = matchKeys.map(k => `Title eq '${escapeOData(k)}'`).join(' or ');

    const matchesItem = (t: any): boolean => {
      const title = String(t.Title || '').trim();
      const tNumCol = String(t.TravelNumber || t.TravelId || t.RequestNumber || '').trim();
      const candidates = [title, tNumCol].filter(Boolean);
      for (let c = 0; c < candidates.length; c++) {
        const candLower = candidates[c].toLowerCase();
        for (let k = 0; k < matchKeys.length; k++) {
          const keyLower = matchKeys[k].toLowerCase();
          if (candLower === keyLower) return true;
          if (travelNumber && keyLower === String(travelNumber).trim().toLowerCase() && candLower.indexOf(keyLower) !== -1) {
            return true;
          }
          if (keyLower === trKey.toLowerCase()) {
            const re = new RegExp(`(^|[^0-9a-z])${keyLower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![0-9])`, 'i');
            if (re.test(candLower)) return true;
          }
        }
      }
      return false;
    };

    const mapTransaction = (t: any): any => ({
      id: t.Id,
      status: t.Status || t.Title,
      comments: t.Comments || t.Comment,
      author: t.Author ? (typeof t.Author === 'object' ? (t.Author.Title || 'System') : String(t.Author)) : 'System',
      created: t.Created ? new Date(t.Created).toLocaleString('en-GB') : ''
    });

    for (let sIdx = 0; sIdx < sitesToTry.length; sIdx++) {
      const siteUrl = sitesToTry[sIdx];
      const tryQueries = [
        `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,Author/Title&$expand=Author&$filter=${encodeURIComponent(filterExpr)}&$orderby=Created desc`,
        `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=*,Author/Title&$expand=Author&$top=50&$orderby=Created desc`
      ];

      for (let i = 0; i < tryQueries.length; i++) {
        try {
          const response = await this.context.spHttpClient.get(tryQueries[i], SPHttpClient.configurations.v1);
          if (response.ok) {
            const data = await response.json();
            const items = data.value || (data.d && data.d.results) || [];
            const matched = i === 1 ? items.filter(matchesItem) : items;
            if (matched.length > 0) {
              return matched.map(mapTransaction);
            }
          }
        } catch (err) {
          console.warn(`[SPService] Query travel transactions attempt ${i} at ${siteUrl} failed:`, err);
        }
      }
    }

    // Fallback to local storage
    const raw = localStorage.getItem(`travel_tx_${travelId}`);
    return raw ? JSON.parse(raw) : [];
  }

  public async addTravelTransaction(travelId: number, status: string, comment?: string, authorName?: string): Promise<void> {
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
        author: authorName || (this.context && this.context.pageContext && this.context.pageContext.user && this.context.pageContext.user.displayName) || 'Current User',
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

  public async addTravelConversationComment(travelId: number, comment: string, authorName?: string): Promise<void> {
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
        author: authorName || (this.context && this.context.pageContext && this.context.pageContext.user && this.context.pageContext.user.displayName) || 'Current User',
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

}

