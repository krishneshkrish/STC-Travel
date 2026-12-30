import { IAuditEntry } from '../../../../services/AuditTrailHelper';
import { IExpenseItem, IExpensePayload } from '../../../../services/ExpenseService';

export const EXPENSE_STATUS = {
  PENDING_TRAVEL_DESK: 'Pending Travel Desk',
  PENDING_FINANCE: 'Pending Finance Manager',
  PENDING_REPORTING_MANAGER: 'Pending Reporting Manager',
  PENDING_PURCHASE_ADMIN: 'Pending Purchase Admin',
  APPROVED: 'Approved',
  SETTLED: 'Settled',
  REJECTED: 'Rejected'
} as const;

export type ExpenseStatus = typeof EXPENSE_STATUS[keyof typeof EXPENSE_STATUS];

export const ALL_EXPENSE_STATUSES: ExpenseStatus[] = [
  EXPENSE_STATUS.PENDING_TRAVEL_DESK,
  EXPENSE_STATUS.PENDING_FINANCE,
  EXPENSE_STATUS.PENDING_REPORTING_MANAGER,
  EXPENSE_STATUS.PENDING_PURCHASE_ADMIN,
  EXPENSE_STATUS.APPROVED,
  EXPENSE_STATUS.SETTLED,
  EXPENSE_STATUS.REJECTED
];

export const EXPENSE_TYPES = [
  'Travelling Expenses',
  'Local Conveyance',
  'Accommodation',
  'Food / Per Diem',
  'Other Expenses'
] as const;

export type ExpenseTypeLabel = typeof EXPENSE_TYPES[number];

export const TRANSPORT_MODES = ['Flight', 'Train', 'Bus', 'Cab'] as const;
export const LOCAL_TRANSPORT_MODES = ['Cab', 'Auto', 'Metro', 'Bus'] as const;
export const FOOD_TYPES = ['Food', 'Per Diem'] as const;
export const OTHER_EXPENSE_TYPES = [
  'Customer Meeting',
  'Event Ticket',
  'Laundry',
  'Parking',
  'Other'
] as const;

export const MAX_BILL_FILE_SIZE_BYTES = 5 * 1024 * 1024; // 5 MB
export const ALLOWED_BILL_EXTENSIONS = ['.pdf', '.jpg', '.jpeg', '.png'];
export const ALLOWED_BILL_ACCEPT = '.pdf,.jpg,.jpeg,.png';

export type RaisedMode = 'Self' | 'OnBehalf' | 'Group';

export interface IExpenseDocRef {
  name: string;
  serverRelativeUrl: string;
  url: string;
  size: number;
  type: string;
  travelNumber?: string;
  claimReference?: string;
  expenseId?: string;
}

export interface IExpenseEntryRow {
  itemId: number;
  title: string; // Claim number (shared across all rows of a claim)
  expenseType: string;
  merchant: string;
  invoiceNumber: string;
  hotelName: string;
  fromLocation: string;
  toLocation: string;
  modeOfTransport: string;
  foodType: string;
  otherExpenseType: string;
  expenseDate: string;
  checkInDate: string;
  checkOutDate: string;
  startDate: string;
  endDate: string;
  amount: number;
  expenseNotes: string;
  mappedBillFileNames: string[];
  claimStatus: string;
  travelNumber: string;
  requesterEmail: string;
  employeeName: string;
  employeeEmail: string;
  raisedMode: RaisedMode;
  onBehalfEmployee: string;
  groupEmployeesRaw: string;
  auditTrailJson: string;
  created: string;
  createdByName: string;
  createdByEmail: string;
  modified: string;
  modifiedByName: string;
  bills: IExpenseDocRef[];
  hasMissingBill: boolean;
  missingBillNames: string[];
  isLegacySummaryRow: boolean;
}

export interface IExpenseClaimGroup {
  claimNumber: string; // Shared Title
  travelNumber: string;
  employeeName: string;
  employeeEmail: string;
  requesterEmail: string;
  raisedMode: RaisedMode;
  onBehalfEmployee: string;
  groupEmployeesRaw: string;
  claimStatus: string;
  isLegacyStatus: boolean;
  hasMixedStatuses: boolean;
  totalAmount: number;
  advanceAmount: number;
  netPayable: number; // Never below 0
  currency: string;
  entries: IExpenseEntryRow[];
  entryCount: number;
  expenseTypes: string[];
  auditEntries: IAuditEntry[];
  created: string;
  createdByName: string;
  modified: string;
  modifiedByName: string;
  allBills: IExpenseDocRef[];
  travelAdvanceLoadError?: string;
}

export interface IOnBehalfEmployeeOption {
  displayName: string;
  email: string;
  department?: string;
  businessUnit?: string;
  employeeId?: string;
}

export interface IApprovedTravelOption {
  id: number | string;
  travelNumber: string;
  destination: string;
  origin?: string;
  departureDate?: string;
  returnDate?: string;
  purpose?: string;
  advanceAmount: number;
  currency: string;
  employeeName: string;
  employeeEmail: string;
  department?: string;
}

export interface IOnBehalfDraftEntry {
  tempId: string;
  expenseType: ExpenseTypeLabel;
  amount: string;
  merchant: string;
  invoiceNumber: string;
  expenseDate: string;
  fromLocation: string;
  toLocation: string;
  modeOfTransport: string;
  hotelName: string;
  checkInDate: string;
  checkOutDate: string;
  startDate: string;
  endDate: string;
  foodType: string;
  otherExpenseType: string;
  expenseNotes: string;
  files: File[];
}

export function isCanonicalExpenseStatus(status?: string): boolean {
  if (!status) return false;
  return ALL_EXPENSE_STATUSES.indexOf(status.trim() as ExpenseStatus) !== -1;
}

export function isPendingTravelDesk(status?: string): boolean {
  return String(status || '').trim() === EXPENSE_STATUS.PENDING_TRAVEL_DESK;
}

export function isPendingReportingManager(status?: string): boolean {
  return String(status || '').trim() === EXPENSE_STATUS.PENDING_REPORTING_MANAGER;
}

/**
 * Shared role permission helper for downloading raw bill files.
 * - Hidden (`false`) for: Reporting Manager, Travel Person, Purchase Admin (`Admin Head`).
 * - Allowed (`true`) for: End User, Finance Manager (`Purchase Person`), Finance Team, and other authorized roles.
 */
export function canRoleDownloadBill(role?: string | null): boolean {
  const r = String(role || '').trim().toLowerCase();
  if (
    r === 'reporting manager' ||
    r === 'travel person' ||
    r === 'admin head' ||
    r === 'purchase admin'
  ) {
    return false;
  }
  return true;
}

/**
 * Shared post-Finance-approval routing helper.
 * Call this from the Finance Manager screen when approving a claim at `Pending Finance Manager`.
 *
 * Contract:
 * - `'OnBehalf'` -> `'Pending Purchase Admin'` (Reporting Manager step is skipped)
 * - `'Self'`     -> `'Pending Reporting Manager'`
 * - Any other/unset value defaults to `'Pending Reporting Manager'` (Group routing unchanged).
 *
 * Note for Finance owner: manager-raised Self claims are confirmed to skip RM,
 * so apply that check upstream if Finance decides to route directly to Purchase Admin.
 */
export function getNextStatusAfterFinanceApproval(raisedMode?: RaisedMode): ExpenseStatus {
  const normalized = String(raisedMode || '').trim().toLowerCase();
  if (normalized === 'onbehalf' || normalized === 'on behalf' || normalized === 'on-behalf') {
    return EXPENSE_STATUS.PENDING_PURCHASE_ADMIN;
  }
  return EXPENSE_STATUS.PENDING_REPORTING_MANAGER;
}

export function getExpenseStatusBadgeStyle(status: string): {
  bg: string;
  color: string;
  border: string;
} {
  const s = (status || '').trim();
  if (s === EXPENSE_STATUS.PENDING_TRAVEL_DESK) {
    return { bg: '#e0f2fe', color: '#075985', border: '#bae6fd' };
  }
  if (s === EXPENSE_STATUS.PENDING_FINANCE) {
    return { bg: '#ede9fe', color: '#5b21b6', border: '#ddd6fe' };
  }
  if (s === EXPENSE_STATUS.PENDING_REPORTING_MANAGER) {
    return { bg: '#fef3c7', color: '#92400e', border: '#fde68a' };
  }
  if (s === EXPENSE_STATUS.PENDING_PURCHASE_ADMIN) {
    return { bg: '#fae8ff', color: '#86198f', border: '#f5d0fe' };
  }
  if (s === EXPENSE_STATUS.APPROVED) {
    return { bg: '#dcfce7', color: '#15803d', border: '#bbf7d0' };
  }
  if (s === EXPENSE_STATUS.SETTLED) {
    return { bg: '#ccfbf1', color: '#0f766e', border: '#5eead4' };
  }
  if (s === EXPENSE_STATUS.REJECTED) {
    return { bg: '#fee2e2', color: '#991b1b', border: '#fecaca' };
  }
  // Legacy / unknown status
  return { bg: '#f1f5f9', color: '#475569', border: '#cbd5e1' };
}

export function parseMappedBillFileNames(raw?: string | null): string[] {
  if (!raw || typeof raw !== 'string') return [];
  const trimmed = raw.trim();
  if (!trimmed) return [];
  if (trimmed.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        return parsed.map(x => String(x || '').trim()).filter(Boolean);
      }
    } catch {
      // fall through to delimiter split
    }
  }
  return trimmed
    .split(/[;|,\n]+/)
    .map(s => s.trim())
    .filter(Boolean);
}

export function serializeMappedBillFileNames(names: string[]): string {
  const unique: string[] = [];
  names.forEach(n => {
    const clean = String(n || '').trim();
    if (clean && unique.indexOf(clean) === -1) {
      unique.push(clean);
    }
  });
  return JSON.stringify(unique);
}

export function validateBillFile(file: File): string | null {
  if (!file) return 'No file selected.';
  const lower = (file.name || '').toLowerCase();
  const hasAllowedExt = ALLOWED_BILL_EXTENSIONS.some(ext => lower.endsWith(ext));
  if (!hasAllowedExt) {
    return `"${file.name}" is not a supported file type. Allowed: PDF, JPG, JPEG, PNG.`;
  }
  if (file.size <= 0) {
    return `"${file.name}" is empty (0 bytes).`;
  }
  if (file.size > MAX_BILL_FILE_SIZE_BYTES) {
    const mb = (file.size / (1024 * 1024)).toFixed(2);
    return `"${file.name}" (${mb} MB) exceeds the 5 MB limit.`;
  }
  return null;
}

export function sanitizeFileName(name: string): string {
  return (name || `bill_${Date.now()}.pdf`).replace(/[~#%&*{}\\:<>?/|"]/g, '_').trim();
}

export function buildUniqueBillFileName(
  originalName: string,
  claimNumber: string,
  entryIndex: number,
  fileIndex: number
): string {
  const safeOriginal = sanitizeFileName(originalName);
  const dotIdx = safeOriginal.lastIndexOf('.');
  const base = dotIdx > 0 ? safeOriginal.substring(0, dotIdx) : safeOriginal;
  const ext = dotIdx > 0 ? safeOriginal.substring(dotIdx) : '';
  const safeClaim = claimNumber.replace(/[^a-zA-Z0-9-]/g, '_');
  const stamp = `${Date.now().toString(36)}_${Math.floor(Math.random() * 1000)}`;
  const trimmedBase = base.length > 60 ? base.substring(0, 60) : base;
  return `${safeClaim}_E${entryIndex + 1}_F${fileIndex + 1}_${stamp}_${trimmedBase}${ext}`;
}

export function formatINR(amount: number, currency: string = 'INR'): string {
  const safe = isNaN(amount) ? 0 : amount;
  const code = (currency || 'INR').toUpperCase();
  if (code === 'INR') {
    return `₹${safe.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  }
  return `${code} ${safe.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

export function formatDateShort(raw?: string): string {
  if (!raw) return '-';
  const d = new Date(raw);
  if (isNaN(d.getTime())) return raw;
  return d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
}

export function formatDateTimeShort(raw?: string): string {
  if (!raw) return '-';
  const d = new Date(raw);
  if (isNaN(d.getTime())) return raw;
  return d.toLocaleString('en-GB', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
}

export function isPdfFile(name: string, mime?: string): boolean {
  const l = (name || '').toLowerCase();
  const m = (mime || '').toLowerCase();
  return l.endsWith('.pdf') || m === 'application/pdf';
}

export function isImageFile(name: string, mime?: string): boolean {
  const l = (name || '').toLowerCase();
  const m = (mime || '').toLowerCase();
  return (
    l.endsWith('.png') ||
    l.endsWith('.jpg') ||
    l.endsWith('.jpeg') ||
    l.endsWith('.gif') ||
    l.endsWith('.webp') ||
    m.indexOf('image/') === 0
  );
}

// ---- Finance Expense Workflow Helpers (integrated with dev EXPENSE_STATUS) ----
export const ExpenseWorkflowStatus = {
  PendingTravelDesk: EXPENSE_STATUS.PENDING_TRAVEL_DESK,
  PendingFinance: EXPENSE_STATUS.PENDING_FINANCE,
  PendingReportingManager: EXPENSE_STATUS.PENDING_REPORTING_MANAGER,
  PendingPurchaseAdmin: EXPENSE_STATUS.PENDING_PURCHASE_ADMIN,
  Approved: EXPENSE_STATUS.APPROVED,
  Settled: EXPENSE_STATUS.SETTLED,
  Rejected: EXPENSE_STATUS.REJECTED
} as const;

export interface IExpenseTypeGroup {
  expenseType: string;
  subtotal: number;
  entries: Array<{
    item: IExpenseItem;
    index: number;
    mappedBillFileName: string;
  }>;
}

export const isPendingFinanceExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  if (!s || s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    return false;
  }
  return (
    s === 'pending finance manager' ||
    s === 'pending finance' ||
    s === 'pending finance review' ||
    s === 'pending finance approval'
  );
};

export const isPendingTravelDeskExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  if (!s || s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    return false;
  }
  return (
    s === 'pending travel desk' ||
    s === 'pending travel approval' ||
    s === 'submitted' ||
    s === 'pending'
  );
};

export const isPendingReportingManagerExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s === 'pending reporting manager' || s === 'finance approved';
};

export const isPendingPurchaseAdminExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s === 'pending purchase admin';
};

export const isFinalApprovedExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s === 'approved';
};

export const isSettledExpenseStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s === 'settled' || s === 'paid' || s === 'expense claim settled';
};

export const getMappedBillFileName = (
  item: IExpenseItem,
  claim: IExpensePayload,
  index: number
): string => {
  const meta = item.meta || {};
  const fromItem =
    (item as any).mappedBillFileName ||
    meta.mappedBillFileName ||
    meta.billFile ||
    meta.fileName ||
    '';
  if (fromItem && String(fromItem).trim()) {
    return String(fromItem).trim();
  }
  if (claim.attachments && claim.attachments[index] && claim.attachments[index].name) {
    return claim.attachments[index].name;
  }
  if (claim.attachments && claim.attachments.length === 1 && claim.attachments[0].name) {
    return claim.attachments[0].name;
  }
  return '';
};

export const groupExpenseItemsByType = (claim: IExpensePayload): IExpenseTypeGroup[] => {
  const items = Array.isArray(claim.expenses) ? claim.expenses : [];
  const groupOrder: string[] = [];
  const map: { [type: string]: IExpenseTypeGroup } = {};

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const typeLabel = (item.category || claim.expenseType || 'Other Expenses').trim();
    const mappedBill = getMappedBillFileName(item, claim, i);

    if (!map[typeLabel]) {
      map[typeLabel] = {
        expenseType: typeLabel,
        subtotal: 0,
        entries: []
      };
      groupOrder.push(typeLabel);
    }

    map[typeLabel].subtotal += Number(item.amount || 0);
    map[typeLabel].entries.push({
      item,
      index: i,
      mappedBillFileName: mappedBill
    });
  }

  return groupOrder.map(key => map[key]);
};

export const resolveAttachmentForExpenseItem = (
  mappedBillFileName: string,
  attachments: IExpensePayload['attachments'],
  itemIndex: number
): IExpensePayload['attachments'][0] | null => {
  if (!attachments || attachments.length === 0) return null;

  if (mappedBillFileName) {
    const targetLower = mappedBillFileName.trim().toLowerCase();
    for (let i = 0; i < attachments.length; i++) {
      if ((attachments[i].name || '').trim().toLowerCase() === targetLower) {
        return attachments[i];
      }
    }
    for (let i = 0; i < attachments.length; i++) {
      const attLower = (attachments[i].name || '').trim().toLowerCase();
      if (attLower && (attLower.indexOf(targetLower) !== -1 || targetLower.indexOf(attLower) !== -1)) {
        return attachments[i];
      }
    }
  }

  if (attachments[itemIndex]) {
    return attachments[itemIndex];
  }

  return attachments.length === 1 ? attachments[0] : null;
};
