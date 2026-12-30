import { IEmployeeProfile, IKekaRawEmployee } from '../../types/directory';

function extractText(val: unknown): string {
  if (!val) return '';
  let text = '';
  if (typeof val === 'string') {
    text = val.trim();
  } else if (typeof val === 'object') {
    const obj = val as { name?: string; title?: string; displayName?: string };
    text = (obj.name || obj.title || obj.displayName || '').trim();
  }
  const lower = text.toLowerCase();
  if (lower === 'not available' || lower === 'n/a' || lower === 'none' || lower === '-') {
    return '';
  }
  return text;
}

export function computeMissingProfileFields(
  profile: Omit<IEmployeeProfile, 'missingFields' | 'source'>
): string[] {
  const missing: string[] = [];
  if (!profile.displayName) missing.push('displayName');
  if (!profile.email) missing.push('email');
  if (!profile.department) missing.push('department');
  if (!profile.du) missing.push('du');
  if (!profile.businessUnit) missing.push('businessUnit');
  if (!profile.reportingManager || !profile.reportingManager.name) {
    missing.push('reportingManager');
  }
  return missing;
}

/**
 * Explicit mapping from Keka employee payload to IEmployeeProfile.
 */
export function mapKekaEmployeeToProfile(raw: IKekaRawEmployee): IEmployeeProfile {
  const displayName =
    (raw.displayName || '').trim() ||
    `${raw.firstName || ''} ${raw.lastName || ''}`.trim();
  const email = (raw.email || raw.workEmail || '').trim().toLowerCase();
  const employeeId = (raw.employeeNumber || raw.employeeId || raw.id || '').trim() || undefined;
  const department = extractText(raw.department) || undefined;
  const du = extractText(raw.du || raw.deliveryUnit) || undefined;
  const businessUnit = extractText(raw.businessUnit) || undefined;
  const location = extractText(raw.location) || undefined;
  const designation = extractText(raw.jobTitle) || undefined;

  const rawMgr = raw.reportingManager || raw.reportsTo || raw.manager;
  let reportingManager: IEmployeeProfile['reportingManager'];
  if (rawMgr) {
    const mgrName =
      (rawMgr.name || rawMgr.displayName || '').trim() ||
      `${(rawMgr as { firstName?: string }).firstName || ''} ${(rawMgr as { lastName?: string }).lastName || ''}`.trim();
    const mgrEmail = (rawMgr.email || '').trim().toLowerCase() || undefined;
    const mgrId =
      ((rawMgr as { employeeNumber?: string }).employeeNumber || rawMgr.id || '').trim() ||
      undefined;
    if (mgrName || mgrEmail) {
      reportingManager = {
        name: mgrName || mgrEmail || '',
        email: mgrEmail,
        employeeId: mgrId
      };
    }
  }

  const base = {
    employeeId,
    displayName,
    email,
    department,
    du,
    businessUnit,
    location,
    designation,
    reportingManager
  };

  return {
    ...base,
    source: 'keka',
    missingFields: computeMissingProfileFields(base)
  };
}

export interface ITravelEmployeeColumns {
  requestedBy: string; // field_2
  requesterEmail: string;
  department: string; // field_13
  du: string; // field_14
  businessUnit: string; // field_15
  reportingManager: string; // field_16
  reportingManagerEmail: string;
}

/**
 * Explicit mapping from IEmployeeProfile to existing TravelRequest SharePoint columns.
 * Prefers Reporting Manager email for field_16 when available, with name as fallback.
 */
export function mapProfileToTravelColumns(profile: IEmployeeProfile): ITravelEmployeeColumns {
  return {
    requestedBy: profile.displayName || profile.email,
    requesterEmail: profile.email,
    department: profile.department || '',
    du: profile.du || '',
    businessUnit: profile.businessUnit || '',
    reportingManager:
      (profile.reportingManager &&
        (profile.reportingManager.email || profile.reportingManager.name)) ||
      '',
    reportingManagerEmail: (profile.reportingManager && profile.reportingManager.email) || ''
  };
}
