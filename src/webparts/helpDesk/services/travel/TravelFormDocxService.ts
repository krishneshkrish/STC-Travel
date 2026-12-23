/* eslint-disable @typescript-eslint/no-explicit-any */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import * as JSZip from 'jszip';
import { saveAs } from 'file-saver';
import { ITravelRequest, TravelSPService } from '../TravelSPService';
import { EmployeeDirectoryService } from '../directory/EmployeeDirectoryService';
import { getDevGroupsOverride } from '../auth';
import { getDummyUserInfo } from '../dummyAuth';
import {
  TOUR_APPROVAL_TEMPLATE_BASE64,
  TRAVEL_JUSTIFICATION_TEMPLATE_BASE64
} from '../../assets/forms/travelFormTemplates';

const TRAVEL_DESK_GROUP_IDS_AND_NAMES = [
  '03f34204-f275-44cc-9072-6266588587c3',
  'STC_HelpDesk_TravelPersons',
  'HelpDesk_TravelPersons'
];

const ELIGIBLE_STATUSES = [
  'pending md approval',
  'approved',
  'md approved',
  'md_approved',
  'booked',
  'tickets booked',
  'completed',
  'travel completed'
];

const MONTH_INDEX: { [key: string]: number } = {
  jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
  jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
};

export interface ITravellerInfo {
  key: string;
  name: string;
  email: string;
  employeeCode: string;
  designation: string;
  isGroup: boolean;
  otherTeamMembers: string[];
}

export interface ITravelLeg {
  date: string;
  mode: string;
  from: string;
  to: string;
}

export interface IPreparedTravellerForms {
  traveller: ITravellerInfo;
  requestId: string;
  refNo: string;
  justificationData: Record<string, string>;
  tourApprovalData: Record<string, any>;
  justificationFileName: string;
  tourApprovalFileName: string;
  missingFields: {
    justification: string[];
    tourApproval: string[];
  };
}

export interface IPreparedDownloadBundle {
  requestId: string;
  status: string;
  isGroup: boolean;
  travellers: IPreparedTravellerForms[];
}

export const isTravelStatusEligibleForForms = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  if (!s) return false;
  if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    return false;
  }
  return ELIGIBLE_STATUSES.indexOf(s) !== -1;
};

/**
 * Removes characters invalid in Windows/macOS/Linux filenames.
 */
export const sanitizeFileNamePart = (raw: string, fallback: string = 'NA'): string => {
  const cleaned = (raw || '')
    .trim()
    .replace(/[\\/:*?"<>|]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^[._]+|[._]+$/g, '');
  return cleaned || fallback;
};

const base64ToUint8Array = (base64: string): Uint8Array => {
  const binary = window.atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
};

/**
 * Parses a date string from SharePoint into calendar Y/M/D in IST (Asia/Kolkata).
 */
const parseDatePartsIST = (raw?: string): { y: number; m: number; d: number } | null => {
  if (!raw) return null;
  const s = String(raw).trim();
  if (!s) return null;

  // Date-only ISO string (YYYY-MM-DD): treat directly as calendar date
  const dateOnly = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (dateOnly) {
    return { y: Number(dateOnly[1]), m: Number(dateOnly[2]), d: Number(dateOnly[3]) };
  }

  // DD MMM YYYY or DD-MM-YYYY or DD/MM/YYYY
  const dmy = s.match(/^(\d{1,2})[-/\s]+([A-Za-z]+|\d{1,2})[-/\s]+(\d{4})$/);
  if (dmy) {
    const d = Number(dmy[1]);
    const y = Number(dmy[3]);
    const mToken = dmy[2].toLowerCase().slice(0, 3);
    const m = /^\d+$/.test(dmy[2]) ? Number(dmy[2]) : (MONTH_INDEX[mToken] !== undefined ? MONTH_INDEX[mToken] + 1 : 0);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12 && y >= 1900) {
      return { y, m, d };
    }
  }

  // Full ISO timestamp or JS Date string: convert to IST using Intl.DateTimeFormat
  const parsed = new Date(s);
  if (isNaN(parsed.getTime())) return null;

  try {
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Kolkata',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(parsed);
    const day = Number(parts.find(p => p.type === 'day')?.value || 0);
    const month = Number(parts.find(p => p.type === 'month')?.value || 0);
    const year = Number(parts.find(p => p.type === 'year')?.value || 0);
    if (day && month && year) {
      return { y: year, m: month, d: day };
    }
  } catch {
    // Fallback offset +05:30
    const ist = new Date(parsed.getTime() + 5.5 * 60 * 60 * 1000);
    return { y: ist.getUTCFullYear(), m: ist.getUTCMonth() + 1, d: ist.getUTCDate() };
  }
  return null;
};

export const formatDateIST = (raw?: string): string => {
  const parts = parseDatePartsIST(raw);
  if (!parts) return '';
  const dd = ('0' + String(parts.d)).slice(-2);
  const mm = ('0' + String(parts.m)).slice(-2);
  return `${dd}-${mm}-${parts.y}`;
};

export const calculateInclusiveDaysIST = (depRaw?: string, retRaw?: string): string => {
  const d1 = parseDatePartsIST(depRaw);
  const d2 = parseDatePartsIST(retRaw);
  if (!d1 || !d2) return '';
  const utc1 = Date.UTC(d1.y, d1.m - 1, d1.d);
  const utc2 = Date.UTC(d2.y, d2.m - 1, d2.d);
  const diffDays = Math.round(Math.abs(utc2 - utc1) / (1000 * 60 * 60 * 24)) + 1;
  return diffDays > 0 ? String(diffDays) : '';
};

const formatAmount = (amount?: number, currency?: string): string => {
  if (amount === undefined || amount === null || isNaN(amount) || amount <= 0) {
    return '';
  }
  const formatted = amount.toLocaleString('en-IN');
  const curr = (currency || '').trim();
  return curr ? `${curr} ${formatted}` : formatted;
};

const parseGroupEmployees = (raw?: string): Array<{ name: string; email?: string }> => {
  if (!raw) return [];
  const trimmed = String(raw).trim();
  if (!trimmed) return [];
  if (trimmed.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        return parsed
          .map((item: any) => {
            if (typeof item === 'string') {
              return { name: item.trim(), email: '' };
            }
            if (item && typeof item === 'object') {
              return {
                name: String(item.name || item.displayName || item.email || '').trim(),
                email: String(item.email || '').trim()
              };
            }
            return { name: '', email: '' };
          })
          .filter(x => Boolean(x.name));
      }
    } catch {
      return [];
    }
  }
  return trimmed
    .split(/[;,\n]+/)
    .map(name => ({ name: name.trim(), email: '' }))
    .filter(x => Boolean(x.name));
};

const buildDocxBlob = (templateBase64: string, data: Record<string, any>): Blob => {
  const zip = new PizZip(base64ToUint8Array(templateBase64));
  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    nullGetter: () => ''
  });
  doc.render(data);
  return doc.getZip().generate({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  });
};

export class TravelFormDocxService {
  private context: WebPartContext;
  private spService: TravelSPService;

  constructor(context: WebPartContext) {
    this.context = context;
    this.spService = new TravelSPService(context);
  }

  /**
   * Re-checks Travel Desk group membership live at click time via Microsoft Graph.
   * Dev-only override is strictly stripped from production (--ship) builds.
   */
  public async verifyTravelDeskAccess(): Promise<boolean> {
    if (typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production') {
      const devOverride = getDevGroupsOverride();
      if (devOverride) {
        return devOverride.groups.some(g => TRAVEL_DESK_GROUP_IDS_AND_NAMES.indexOf(g) !== -1);
      }
      const dummyUser = getDummyUserInfo();
      return dummyUser.groups.some(g => TRAVEL_DESK_GROUP_IDS_AND_NAMES.indexOf(g) !== -1);
    }

    const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
    const response = await client.api('/me/memberOf').select('id,displayName').get();
    const groups: string[] = [];
    if (response && Array.isArray(response.value)) {
      response.value.forEach((g: { id?: string; displayName?: string }) => {
        if (g.id) groups.push(g.id);
        if (g.displayName) groups.push(g.displayName);
      });
    }
    return groups.some(g => TRAVEL_DESK_GROUP_IDS_AND_NAMES.indexOf(g) !== -1);
  }

  /**
   * Reads fresh item directly from SharePoint REST API (no localStorage fallback).
   */
  private async fetchFreshTravelItem(travelId: string): Promise<{ mapped: ITravelRequest; raw: Record<string, any> }> {
    const numericId = Number(travelId);
    if (!numericId || isNaN(numericId)) {
      throw new Error('Invalid travel request ID.');
    }

    const siteUrl = await this.spService.getTravelRequestSiteUrl();
    const listTitle = await this.spService.getTravelRequestListTitle();
    const fieldMap = await this.spService.getTravelRequestFieldMap();

    let url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${numericId})?$expand=Author&$select=*,Author/Title,Author/EMail`;
    let res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) {
      url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${numericId})`;
      res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    }
    if (!res.ok) {
      throw new Error(`Unable to fetch fresh travel request from SharePoint (HTTP ${res.status}).`);
    }

    const raw = await res.json();
    const rawItem: Record<string, any> = raw.d || raw;

    const toBool = (val: any, def: boolean): boolean => {
      if (val === undefined || val === null || val === '') return def;
      if (typeof val === 'boolean') return val;
      const s = String(val).trim().toLowerCase();
      if (s === 'yes' || s === 'true' || s === '1') return true;
      if (s === 'no' || s === 'false' || s === '0') return false;
      return def;
    };

    const extractText = (val: any): string => {
      if (val === undefined || val === null) return '';
      if (typeof val === 'object') return String(val.Value || val.Title || val.ValueText || '').trim();
      return String(val).trim();
    };

    const pick = (keys: (string | undefined)[]): any => {
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        if (!k) continue;
        if (rawItem[k] !== undefined && rawItem[k] !== null && rawItem[k] !== '') {
          return rawItem[k];
        }
      }
      return undefined;
    };

    const purpose = extractText(pick([fieldMap.purpose, 'field_9', 'Purpose of Travel', 'Purpose']));
    let origin = extractText(pick([fieldMap.origin, 'Origin', 'FromLocation']));
    if (!origin && purpose) {
      const m = purpose.match(/Origin:\s*([^|\]]+)/i);
      if (m && m[1]) origin = m[1].trim();
    }

    const travelAdvReq = toBool(pick([fieldMap.travelAdvanceRequired, 'field_17', 'Travel Advance Required']), false);
    const advAmtRaw = pick([fieldMap.advanceAmount, 'field_24', 'AdvanceAmount']);
    const advAmt =
      advAmtRaw !== undefined && !isNaN(Number(advAmtRaw)) ? Number(advAmtRaw) : undefined;
    const anticipatedRaw = pick([fieldMap.anticipatedCost, 'field_20', 'Anticipated Travel cost', 'EstimatedCost']);
    const anticipatedCost = anticipatedRaw !== undefined && !isNaN(Number(anticipatedRaw)) ? Number(anticipatedRaw) : 0;
    const totalCostRaw = pick(['TotalCost', 'totalCost']);
    const totalCost = totalCostRaw !== undefined && !isNaN(Number(totalCostRaw)) ? Number(totalCostRaw) : undefined;

    const status = extractText(pick([fieldMap.status, 'field_23', 'Status', 'TravelStatus', 'RequestStatus']));
    const travelNumber = extractText(pick([fieldMap.travelNumber, 'field_1', 'Title']));

    const mapped: ITravelRequest = {
      id: String(rawItem.Id || travelId),
      travelNumber: travelNumber || String(rawItem.Id || travelId),
      title: extractText(rawItem.Title) || travelNumber,
      requestedBy: extractText(pick([fieldMap.requestedBy, 'field_2', 'RequestedBy'])) || (rawItem.Author && rawItem.Author.Title) || '',
      tripType: extractText(pick([fieldMap.tripType, 'field_3', 'TripType'])) || 'Domestic',
      modeOfTransport: extractText(pick([fieldMap.modeOfTransport, 'field_4', 'Mode of Transport'])),
      travelClass: extractText(pick([fieldMap.travelClass, 'field_5', 'Class/Category'])),
      origin,
      destination: extractText(pick([fieldMap.destination, 'field_6', 'Destination'])),
      departureDate: extractText(pick([fieldMap.departureDate, 'field_7', 'DepartureDate'])),
      returnDate: extractText(pick([fieldMap.returnDate, 'field_8', 'ReturnDate'])),
      purpose,
      projectCode: extractText(pick([fieldMap.projectCode, 'field_10', 'ProjectCode'])),
      projectName: extractText(pick([fieldMap.projectName, 'field_11', 'Project name'])),
      subproject: extractText(pick([fieldMap.subproject, 'field_12', 'subproject'])),
      department: extractText(pick([fieldMap.department, 'field_13', 'Department'])),
      du: extractText(pick([fieldMap.du, 'field_14', 'DU'])),
      businessUnit: extractText(pick([fieldMap.businessUnit, 'field_15', 'Buisiness unit'])),
      reportingManager: extractText(pick([fieldMap.reportingManager, 'field_16', 'Reporting manager'])),
      travelAdvanceRequired: travelAdvReq,
      advanceAmount: advAmt,
      travelArrangedByCompany: toBool(pick([fieldMap.travelArrangedByCompany, 'field_18', 'Travel Arranged by company']), true),
      accommodationArrangedByCompany: toBool(pick([fieldMap.accommodationArrangedByCompany, 'field_19', 'Accomodation arranged by company']), true),
      anticipatedCost,
      estimatedCost: anticipatedCost,
      totalCost,
      forexExchange: extractText(pick([fieldMap.forexExchange, 'field_21', 'Forex exchange'])) || 'INR',
      currency: extractText(pick([fieldMap.forexExchange, 'field_21', 'Forex exchange'])) || 'INR',
      status,
      created: extractText(rawItem.Created),
      updated: extractText(rawItem.Modified),
      authorEmail: (rawItem.Author && rawItem.Author.EMail) || '',
      employeeId: extractText(pick([fieldMap.employeeId, 'EmployeeCode', 'EmployeeId'])),
      designation: extractText(pick(['Designation', 'JobTitle', 'designation'])),
      raisedMode: extractText(pick(['RaisedMode', 'Raised_x0020_Mode', 'raisedMode'])),
      onBehalfEmployee: extractText(pick(['OnBehalfEmployee', 'On_x0020_Behalf_x0020_Employee', 'onBehalfEmployee'])),
      groupEmployees: extractText(pick(['GroupEmployees', 'Group_x0020_Employees', 'groupEmployees']))
    };

    return { mapped, raw: rawItem };
  }

  /**
   * Read-only lookup for employeeCode / designation / company (businessUnit)
   * via EmployeeDirectoryService (Keka primary -> Graph fallback).
   */
  private async lookupDirectoryDetails(email?: string): Promise<{
    employeeCode: string;
    designation: string;
    company: string;
  }> {
    if (!email) return { employeeCode: '', designation: '', company: '' };
    try {
      const dir = EmployeeDirectoryService.fromContext(this.context);
      const profile = await dir.getEmployeeProfile(email);
      if (profile) {
        return {
          employeeCode: (profile.employeeId || '').trim(),
          designation: (profile.designation || '').trim(),
          company: (profile.businessUnit || '').trim()
        };
      }
    } catch {
      // Leave blank silently if directory lookup is unavailable
    }
    return { employeeCode: '', designation: '', company: '' };
  }

  /**
   * Re-checks role + fresh SharePoint status, resolves all travellers (individual or group),
   * prepares docxtemplater payloads, and returns missing-field warnings without saving anything.
   */
  public async prepareForms(travelId: string): Promise<IPreparedDownloadBundle> {
    const isTravelDesk = await this.verifyTravelDeskAccess();
    if (!isTravelDesk) {
      throw new Error('Access denied: only Travel Desk members can download travel forms.');
    }

    const { mapped } = await this.fetchFreshTravelItem(travelId);
    if (!isTravelStatusEligibleForForms(mapped.status)) {
      throw new Error(
        `Forms are only available from "Pending MD Approval" onward (excluding Rejected/Cancelled). Current status: "${mapped.status || 'Unknown'}".`
      );
    }

    const requestId = (mapped.travelNumber || mapped.title || mapped.id).trim();
    const safeRequestId = sanitizeFileNamePart(requestId, mapped.id);

    const groupList = parseGroupEmployees(mapped.groupEmployees);
    const isGroup = (mapped.raisedMode || '').toLowerCase() === 'group' || groupList.length > 0;

    let rawTravellers: Array<{ name: string; email: string }> = [];
    if (isGroup && groupList.length > 0) {
      rawTravellers = groupList.map(g => ({ name: g.name, email: g.email || '' }));
    } else {
      const primaryName = (mapped.onBehalfEmployee || mapped.requestedBy || '').trim();
      const primaryEmail = (mapped.authorEmail || '').trim();
      rawTravellers = [{ name: primaryName, email: primaryEmail }];
    }

    const submissionDate = formatDateIST(mapped.created);
    const depDate = formatDateIST(mapped.departureDate);
    const retDate = formatDateIST(mapped.returnDate);
    const anticipatedTravelDate =
      depDate && retDate ? `${depDate} to ${retDate}` : depDate || retDate || '';
    const totalDays = calculateInclusiveDaysIST(mapped.departureDate, mapped.returnDate);
    const division = (mapped.businessUnit || '').trim();
    const conferenceMeeting = [mapped.projectName, mapped.projectCode, mapped.subproject]
      .map(p => (p || '').trim())
      .filter((v, idx, arr) => Boolean(v) && arr.indexOf(v) === idx)
      .join(' - ');
    const destination = (mapped.destination || '')
      .split(',')
      .map(p => p.trim())
      .filter(Boolean)
      .join(', ');
    const origin = (mapped.origin || '').trim();
    const preferredMode = mapped.modeOfTransport
      ? `${mapped.modeOfTransport}${mapped.travelClass ? ` (${mapped.travelClass})` : ''}`
      : '';

    const isIntl = (mapped.tripType || '').trim().toLowerCase() === 'international';
    const costValue = isIntl && mapped.totalCost ? mapped.totalCost : mapped.anticipatedCost;
    const costCurrency = isIntl ? mapped.forexExchange || mapped.currency : mapped.currency || 'INR';
    const totalAnticipatedCost = formatAmount(costValue, costCurrency);

    const travelCo = mapped.travelArrangedByCompany !== false;
    const accomCo = mapped.accommodationArrangedByCompany !== false;

    const advanceRequired = mapped.travelAdvanceRequired ? 'Yes' : 'No';
    let rupees = 'Not Required';
    let forex = 'Not Required';
    const others = 'Not Required';
    let totalAdvance = 'Not Applicable';

    if (mapped.travelAdvanceRequired) {
      const advCurr = (mapped.forexExchange || 'INR').trim().toUpperCase();
      const advText = formatAmount(mapped.advanceAmount, advCurr);
      if (advCurr !== 'INR') {
        forex = advText;
        totalAdvance = advText;
      } else {
        rupees = advText;
        totalAdvance = advText;
      }
    }

    const travelPlan: ITravelLeg[] = [
      {
        date: depDate,
        mode: preferredMode,
        from: origin,
        to: destination
      },
      retDate
        ? {
            date: retDate,
            mode: preferredMode,
            from: destination,
            to: origin
          }
        : {
            date: '',
            mode: '',
            from: '',
            to: ''
          }
    ];

    const travellers: IPreparedTravellerForms[] = [];

    for (let i = 0; i < rawTravellers.length; i++) {
      const t = rawTravellers[i];
      let empCode = !isGroup ? (mapped.employeeId || '').trim() : '';
      let desig = !isGroup ? (mapped.designation || '').trim() : '';
      let company = '';

      if ((!empCode || !desig || !company) && t.email) {
        const dirInfo = await this.lookupDirectoryDetails(t.email);
        if (!empCode) empCode = dirInfo.employeeCode;
        if (!desig) desig = dirInfo.designation;
        if (!company) company = dirInfo.company;
      }

      if (!company) {
        company = (mapped.businessUnit || '').trim();
      }

      const otherTeamMembers = isGroup
        ? rawTravellers.filter((_, idx) => idx !== i).map(x => x.name).filter(Boolean)
        : [];
      const selfOrTeam =
        isGroup && otherTeamMembers.length > 0
          ? `With team: ${otherTeamMembers.join(', ')}`
          : 'Self only';

      const refNo = `RFMTVMP-${requestId}-${empCode}`;
      const safeEmpCode = sanitizeFileNamePart(empCode, `T${i + 1}`);

      const projectCodeDu = [mapped.projectCode, mapped.du]
        .map(p => (p || '').trim())
        .filter(Boolean)
        .join(' / ');

      const justificationData: Record<string, string> = {
        name: t.name,
        employeeCode: empCode,
        designation: desig,
        projectCodeDu,
        refNo,
        submissionDate,
        anticipatedTravelDate,
        conferenceMeeting,
        destination,
        totalAnticipatedCost,
        selfOrTeam,
        businessPurpose: mapped.purpose || '',
        benefitToCompany: '',
        meetingFocus: '',
        activityObjective: '',
        businessImpact: '',
        employeeName: t.name
      };

      const tourApprovalData: Record<string, any> = {
        refNo,
        company,
        division,
        name: t.name,
        designation: desig,
        purpose: mapped.purpose || '',
        origin,
        destination,
        dateOfJourney: depDate,
        returnDate: retDate,
        travelPlan,
        totalDays,
        travelCoTick: travelCo ? '✔' : '',
        travelSelfTick: travelCo ? '' : '✔',
        accomCoTick: accomCo ? '✔' : '',
        accomSelfTick: accomCo ? '' : '✔',
        advanceRequired,
        rupees,
        forex,
        others,
        totalAdvance,
        submissionDate,
        requestedBy: mapped.requestedBy || t.name,
        preferredMode,
        hotelArrangement: accomCo ? 'Company' : 'Self'
      };

      const missingJustification: string[] = [];
      if (!t.name) missingJustification.push('Name');
      if (!empCode) missingJustification.push('Employee Code');
      if (!desig) missingJustification.push('Designation');
      if (!submissionDate) missingJustification.push('Date of Submission');
      if (!anticipatedTravelDate) missingJustification.push('Anticipated Travel Date');
      if (!conferenceMeeting) missingJustification.push('Conference/Meeting');
      if (!destination) missingJustification.push('Destination City/Country');
      if (!totalAnticipatedCost) missingJustification.push('Total Anticipated cost of Travel');
      if (!mapped.purpose) missingJustification.push('Specific Business Purpose of Travel');
      missingJustification.push('How this trip will benefit the Company');
      missingJustification.push('Focus of the meeting');
      missingJustification.push('Activity/objective this Conference/Meeting will help accomplish');
      missingJustification.push('How the information obtained will impact the business objective/target');

      const missingTour: string[] = [];
      if (!company) missingTour.push('Company');
      if (!division) missingTour.push('Division');
      if (!t.name) missingTour.push('Name');
      if (!desig) missingTour.push('Designation');
      if (!mapped.purpose) missingTour.push('Purpose of travel');
      if (!origin) missingTour.push('Origin');
      if (!destination) missingTour.push('Destination');
      if (!depDate) missingTour.push('Date of journey');
      if (!retDate) missingTour.push('Return');
      if (!totalDays) missingTour.push('Total Number of days');
      if (!preferredMode) missingTour.push('Preferred onward and return mode');
      if (mapped.travelAdvanceRequired && !mapped.advanceAmount) {
        missingTour.push('Tour Advance Amount');
      }

      travellers.push({
        traveller: {
          key: `${i}-${safeEmpCode}`,
          name: t.name || `Traveller ${i + 1}`,
          email: t.email,
          employeeCode: empCode,
          designation: desig,
          isGroup,
          otherTeamMembers
        },
        requestId,
        refNo,
        justificationData,
        tourApprovalData,
        justificationFileName: `TravelJustification_${safeRequestId}_${safeEmpCode}.docx`,
        tourApprovalFileName: `TourApproval_${safeRequestId}_${safeEmpCode}.docx`,
        missingFields: {
          justification: missingJustification,
          tourApproval: missingTour
        }
      });
    }

    return {
      requestId,
      status: mapped.status,
      isGroup,
      travellers
    };
  }

  public downloadJustification(item: IPreparedTravellerForms): void {
    const blob = buildDocxBlob(TRAVEL_JUSTIFICATION_TEMPLATE_BASE64, item.justificationData);
    saveAs(blob, item.justificationFileName);
  }

  public downloadTourApproval(item: IPreparedTravellerForms): void {
    const blob = buildDocxBlob(TOUR_APPROVAL_TEMPLATE_BASE64, item.tourApprovalData);
    saveAs(blob, item.tourApprovalFileName);
  }

  public downloadBothForTraveller(item: IPreparedTravellerForms): void {
    this.downloadJustification(item);
    this.downloadTourApproval(item);
  }

  public async downloadAllAsZip(bundle: IPreparedDownloadBundle): Promise<void> {
    const zip = new JSZip();
    const safeRequestId = sanitizeFileNamePart(bundle.requestId, 'request');

    bundle.travellers.forEach((item, idx) => {
      const folderName = sanitizeFileNamePart(
        `${item.traveller.name}_${item.traveller.employeeCode || `T${idx + 1}`}`,
        `Traveller_${idx + 1}`
      );
      const folder = zip.folder(folderName);
      if (folder) {
        folder.file(
          item.justificationFileName,
          buildDocxBlob(TRAVEL_JUSTIFICATION_TEMPLATE_BASE64, item.justificationData)
        );
        folder.file(
          item.tourApprovalFileName,
          buildDocxBlob(TOUR_APPROVAL_TEMPLATE_BASE64, item.tourApprovalData)
        );
      }
    });

    const content = await zip.generateAsync({ type: 'blob' });
    saveAs(content, `TravelForms_${safeRequestId}.zip`);
  }
}
