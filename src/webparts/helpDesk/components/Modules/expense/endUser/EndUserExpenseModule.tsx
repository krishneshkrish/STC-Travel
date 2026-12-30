import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { appendAuditEntry } from '../../../../services/AuditTrailHelper';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import { ExpenseService, IExpenseItem, IExpensePayload, ExpenseCategoryKey } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { IKekaEmployee } from '../../../../services/KekaService';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { IEmployeeProfile } from '../../../../types/directory';
import { isTravelApprovedForExpense } from '../../TravelModule';
import { LocationAutocomplete } from '../../LocationAutocomplete';
import { DownloadClaimFormModal } from '../../DownloadClaimFormModal';
import { ExpenseResponsiveStyles } from '../components/ExpenseResponsiveStyles';
import styles from '../../../wireframe.module.scss';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

interface ILinkedTravelContext {
  id: string;
  ref: string;
  origin?: string;
  destination: string;
  purpose: string;
  currency: string;
  advance: number;
  anticipatedCost?: number;
  status: string;
  departureDate?: string;
  returnDate?: string;
  tripType?: string;
  travelType?: string;
  modeOfTransport?: string;
  travelClass?: string;
  employeeName: string;
  employeeEmail: string;
  department: string;
}

type AccommodationType = 'Guest House' | 'Accommodation with Bill' | 'Own Accommodation';
type FoodType = 'Per Diem' | 'Food with Bill';

// Named rate constant (to be confirmed)
const PER_DIEM_RATE = 700;

const ACCOMMODATION_TYPES: AccommodationType[] = [
  'Guest House',
  'Accommodation with Bill',
  'Own Accommodation'
];

const FOOD_TYPES: FoodType[] = ['Per Diem', 'Food with Bill'];

const TRAVEL_MODES = ['Flight', 'Train', 'Bus', 'Cab'] as const;
const TRAVEL_CLASSES_BY_MODE: Record<string, string[]> = {
  Flight: ['Economy', 'Premium Economy', 'Business', 'First Class'],
  Train: ['Sleeper (SL)', 'AC 3 Tier (3A)', 'AC 2 Tier (2A)', 'AC 1st Class (1A)', 'Chair Car (CC)', 'Executive Chair Car (EC)'],
  Bus: ['Non-AC', 'AC Seater', 'AC Sleeper', 'Volvo / Semi-Sleeper'],
  Cab: ['Hatchback', 'Sedan', 'SUV', 'Executive']
};
const getClassesForTravelMode = (mode: string): string[] =>
  TRAVEL_CLASSES_BY_MODE[mode] || ['Economy', 'Business'];
const LOCAL_MODES = ['Cab', 'Auto', 'Metro', 'Bus'] as const;
const OTHER_EXPENSE_TYPES = ['Customer Meeting', 'Event Ticket', 'Laundry', 'Parking', 'Other'] as const;

const EXPENSE_CATEGORIES: Array<{ key: ExpenseCategoryKey; label: string }> = [
  { key: 'travel', label: 'Travelling Expenses' },
  { key: 'local', label: 'Local Conveyance' },
  { key: 'accommodation', label: 'Accommodation' },
  { key: 'perdiem', label: 'Food / Per Diem' },
  { key: 'other', label: 'Other Expenses' }
];

const toIsoDateOnly = (val?: string): string => {
  const raw = (val || '').trim();
  if (!raw) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(raw)) {
    return raw.slice(0, 10);
  }
  const slashMatch = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (slashMatch) {
    const d = slashMatch[1].length < 2 ? `0${slashMatch[1]}` : slashMatch[1];
    const m = slashMatch[2].length < 2 ? `0${slashMatch[2]}` : slashMatch[2];
    return `${slashMatch[3]}-${m}-${d}`;
  }
  const parsed = new Date(raw);
  if (isNaN(parsed.getTime())) return '';
  const yyyy = parsed.getFullYear();
  const mm = String(parsed.getMonth() + 1);
  const dd = String(parsed.getDate());
  return `${yyyy}-${mm.length < 2 ? '0' + mm : mm}-${dd.length < 2 ? '0' + dd : dd}`;
};

const computeInclusiveDays = (startIso: string, endIso: string): number => {
  if (!startIso || !endIso) return 0;
  const sp = startIso.split('-').map(Number);
  const ep = endIso.split('-').map(Number);
  if (sp.length !== 3 || ep.length !== 3) return 0;
  const startUtc = Date.UTC(sp[0], sp[1] - 1, sp[2]);
  const endUtc = Date.UTC(ep[0], ep[1] - 1, ep[2]);
  if (endUtc < startUtc) return 0;
  return Math.floor((endUtc - startUtc) / 86400000) + 1;
};

const isDateWithinTrip = (dateIso: string, tripStartIso: string, tripEndIso: string): boolean => {
  if (!dateIso) return false;
  if (tripStartIso && dateIso < tripStartIso) return false;
  if (tripEndIso && dateIso > tripEndIso) return false;
  return true;
};

const fileToDataUrl = (file: File): Promise<string | undefined> => {
  return new Promise(resolve => {
    try {
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : undefined);
      reader.onerror = () => resolve(undefined);
      reader.readAsDataURL(file);
    } catch {
      resolve(undefined);
    }
  });
};

const getExpenseStatusBadgeStyle = (status?: string): { bg: string; color: string; border: string } => {
  const s = (status || '').toLowerCase().trim();
  if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    return { bg: '#fee2e2', color: '#991b1b', border: '#fca5a5' };
  }
  if (
    s === 'approved' ||
    s === 'settled' ||
    s === 'paid' ||
    s.indexOf('finance approved') !== -1
  ) {
    return { bg: '#dcfce7', color: '#15803d', border: '#86efac' };
  }
  if (s.indexOf('pending finance') !== -1 || s.indexOf('travel approved') !== -1) {
    return { bg: '#ede9fe', color: '#5b21b6', border: '#ddd6fe' };
  }
  if (s.indexOf('pending purchase admin') !== -1) {
    return { bg: '#fae8ff', color: '#86198f', border: '#f5d0fe' };
  }
  return { bg: '#fef3c7', color: '#92400e', border: '#fde68a' };
};

interface IExpenseTimelineStage {
  key: string;
  title: string;
  desc: string;
}

const EXPENSE_TIMELINE_STAGES: IExpenseTimelineStage[] = [
  { key: 'submitted', title: 'Submitted', desc: 'Expense claim submitted by End User' },
  { key: 'travelDesk', title: 'Travel Desk', desc: 'Verify separate bills by Expense Type & Approve' },
  { key: 'financeTeam', title: 'Finance Team', desc: 'Verify bills & net payable amount' },
  { key: 'reportingManager', title: 'Reporting Manager', desc: 'Manager review & approval' },
  { key: 'purchaseAdmin', title: 'Purchase Admin', desc: 'Final approval' },
  { key: 'approved', title: 'Approved', desc: 'Approved / Settled' }
];

const getExpenseTimelineState = (
  status?: string
): { curIdx: number; isFinalApproved: boolean; isRejected: boolean; rejectionStageIdx: number } => {
  const s = (status || '').toLowerCase().trim();
  if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    let rejIdx = 1;
    if (s.indexOf('finance') !== -1) rejIdx = 2;
    else if (s.indexOf('reporting') !== -1 || s.indexOf('manager') !== -1) rejIdx = 3;
    else if (s.indexOf('purchase admin') !== -1 || s.indexOf('admin') !== -1) rejIdx = 4;
    return { curIdx: rejIdx, isFinalApproved: false, isRejected: true, rejectionStageIdx: rejIdx };
  }
  if (s === 'approved' || s === 'settled' || s === 'paid' || s.indexOf('finance approved') !== -1 || s.indexOf('pending settlement') !== -1) {
    return { curIdx: 5, isFinalApproved: true, isRejected: false, rejectionStageIdx: -1 };
  }
  if (s.indexOf('pending purchase admin') !== -1 || s.indexOf('purchase admin') !== -1) {
    return { curIdx: 4, isFinalApproved: false, isRejected: false, rejectionStageIdx: -1 };
  }
  if (s.indexOf('pending reporting manager') !== -1 || s.indexOf('reporting manager') !== -1) {
    return { curIdx: 3, isFinalApproved: false, isRejected: false, rejectionStageIdx: -1 };
  }
  if (
    s.indexOf('travel approved') !== -1 ||
    s.indexOf('pending finance') !== -1 ||
    s.indexOf('finance review') !== -1
  ) {
    return { curIdx: 2, isFinalApproved: false, isRejected: false, rejectionStageIdx: -1 };
  }
  // Submitted / Pending Travel Desk / Request Submitted
  return { curIdx: 1, isFinalApproved: false, isRejected: false, rejectionStageIdx: -1 };
};

const formatDisplayDateTime = (raw?: string): string => {
  if (!raw) return '';
  const parsed = Date.parse(raw);
  if (isNaN(parsed)) return raw;
  return new Date(parsed).toLocaleString('en-GB', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
};

const isImageAttachment = (name: string, url?: string, type?: string): boolean => {
  const n = (name || '').toLowerCase();
  const u = (url || '').toLowerCase();
  const t = (type || '').toLowerCase();
  return (
    t.indexOf('image/') === 0 ||
    u.indexOf('data:image/') === 0 ||
    /\.(png|jpe?g|gif|webp|bmp|svg)(\?|$)/i.test(n) ||
    /\.(png|jpe?g|gif|webp|bmp|svg)(\?|$)/i.test(u)
  );
};

const isPdfAttachment = (name: string, url?: string, type?: string): boolean => {
  const n = (name || '').toLowerCase();
  const u = (url || '').toLowerCase();
  const t = (type || '').toLowerCase();
  return (
    t === 'application/pdf' ||
    u.indexOf('data:application/pdf') === 0 ||
    /\.pdf(\?|$)/i.test(n) ||
    /\.pdf(\?|$)/i.test(u)
  );
};

const readLinkedTravelFromSession = (user: IUserInfo): ILinkedTravelContext | null => {
  try {
    const id = sessionStorage.getItem('active_expense_travel_id') || '';
    if (!id) return null;
    return {
      id,
      ref: sessionStorage.getItem('active_expense_travel_ref') || id,
      origin: sessionStorage.getItem('active_expense_travel_origin') || '',
      destination: sessionStorage.getItem('active_expense_travel_destination') || '',
      purpose: sessionStorage.getItem('active_expense_travel_purpose') || '',
      currency: sessionStorage.getItem('active_expense_travel_currency') || 'INR',
      advance: parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0') || 0,
      anticipatedCost: parseFloat(sessionStorage.getItem('active_expense_travel_anticipated') || '0') || 0,
      status: sessionStorage.getItem('active_expense_travel_status') || '',
      departureDate: sessionStorage.getItem('active_expense_travel_departure') || '',
      returnDate: sessionStorage.getItem('active_expense_travel_return') || '',
      tripType: sessionStorage.getItem('active_expense_travel_trip_type') || '',
      travelType: sessionStorage.getItem('active_expense_travel_type') || '',
      modeOfTransport: sessionStorage.getItem('active_expense_travel_mode') || '',
      travelClass: sessionStorage.getItem('active_expense_travel_class') || '',
      employeeName: sessionStorage.getItem('active_expense_employee_name') || user.displayName || '',
      employeeEmail: sessionStorage.getItem('active_expense_employee_email') || user.email || '',
      department: sessionStorage.getItem('active_expense_employee_department') || user.department || ''
    };
  } catch {
    return null;
  }
};

export const EndUserExpenseModule: React.FC<IExpenseModuleProps> = ({ user, context, onNavigate }) => {
  const travelSPService = React.useMemo(() => new TravelSPService(context), [context]);
  const expenseSPService = React.useMemo(() => new ExpenseSPService(context), [context]);

  const [linkedTrip, setLinkedTrip] = React.useState<ILinkedTravelContext | null>(() =>
    readLinkedTravelFromSession(user)
  );
  const [approvedTrips, setApprovedTrips] = React.useState<ITravelRequest[]>([]);
  const [myClaims, setMyClaims] = React.useState<IExpensePayload[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  // Detail view state
  const [viewMode, setViewMode] = React.useState<'main' | 'detail'>('main');
  const [selectedClaim, setSelectedClaim] = React.useState<IExpensePayload | null>(null);
  const [selectedEntryId, setSelectedEntryId] = React.useState<string>('');
  const [expandedDetailGroup, setExpandedDetailGroup] = React.useState<string>('');
  const [selectedBillIndex, setSelectedBillIndex] = React.useState<number>(0);
  const [previewBillRequested, setPreviewBillRequested] = React.useState<boolean>(false);

  React.useEffect(() => {
    setPreviewBillRequested(false);
  }, [selectedClaim?.claimReference, selectedEntryId, selectedBillIndex]);
  const [resolvedBillUrls, setResolvedBillUrls] = React.useState<Record<string, string>>({});
  const [detailLinkedTravel, setDetailLinkedTravel] = React.useState<ITravelRequest | null>(null);
  const [detailKekaProfile, setDetailKekaProfile] = React.useState<IKekaEmployee | null>(null);
  const [isLoadingDetailKeka, setIsLoadingDetailKeka] = React.useState<boolean>(false);
  const [showDownloadFormModal, setShowDownloadFormModal] = React.useState<boolean>(false);

  // Claim form state
  const [categoryKey, setCategoryKey] = React.useState<ExpenseCategoryKey>('travel');
  const [expenseDate, setExpenseDate] = React.useState<string>('');
  const [amountInput, setAmountInput] = React.useState<string>('');
  const [invoiceNumber, setInvoiceNumber] = React.useState<string>('');
  const [merchantInput, setMerchantInput] = React.useState<string>('');
  const [detailsInput, setDetailsInput] = React.useState<string>('');
  // Travel / Local / Other fields (wireframe dynamic fields)
  const [travelMode, setTravelMode] = React.useState<string>('Flight');
  const [travelClass, setTravelClass] = React.useState<string>('Economy');
  const [localMode, setLocalMode] = React.useState<string>('Cab');
  const [fromLocationInput, setFromLocationInput] = React.useState<string>('');
  const [toLocationInput, setToLocationInput] = React.useState<string>('');
  const [otherExpenseType, setOtherExpenseType] = React.useState<string>('Customer Meeting');
  // Accommodation & Food sub-type fields
  const [accommodationType, setAccommodationType] = React.useState<AccommodationType | ''>('');
  const [checkInDate, setCheckInDate] = React.useState<string>('');
  const [checkOutDate, setCheckOutDate] = React.useState<string>('');
  const [locationInput, setLocationInput] = React.useState<string>('');
  const [hotelInput, setHotelInput] = React.useState<string>('');
  const [foodType, setFoodType] = React.useState<FoodType | ''>('');
  const [foodStartDate, setFoodStartDate] = React.useState<string>('');
  const [foodEndDate, setFoodEndDate] = React.useState<string>('');
  const [billDate, setBillDate] = React.useState<string>('');
  const [restaurantInput, setRestaurantInput] = React.useState<string>('');
  const [itemBillFiles, setItemBillFiles] = React.useState<File[]>([]);
  const [entryBillsByItemId, setEntryBillsByItemId] = React.useState<Record<string, File[]>>({});
  const [billInputKey, setBillInputKey] = React.useState<number>(0);
  const [items, setItems] = React.useState<IExpenseItem[]>([]);
  const [editingItemId, setEditingItemId] = React.useState<string | null>(null);
  const [formError, setFormError] = React.useState<string | null>(null);
  const [submitSuccess, setSubmitSuccess] = React.useState<IExpensePayload | null>(null);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);
  const [showSubmitConfirm, setShowSubmitConfirm] = React.useState<boolean>(false);
  const [claimSummaryInput, setClaimSummaryInput] = React.useState<string>('');

  const clearSubTypeFields = React.useCallback((preserveSubTypeSelection: boolean = false): void => {
    if (!preserveSubTypeSelection) {
      setAccommodationType('');
      setFoodType('');
    }
    setTravelMode('Flight');
    setTravelClass('Economy');
    setLocalMode('Cab');
    setFromLocationInput('');
    setToLocationInput('');
    setOtherExpenseType('Customer Meeting');
    setCheckInDate('');
    setCheckOutDate('');
    setLocationInput('');
    setHotelInput('');
    setFoodStartDate('');
    setFoodEndDate('');
    setBillDate('');
    setRestaurantInput('');
    setItemBillFiles([]);
    setBillInputKey(k => k + 1);
    setExpenseDate('');
    setAmountInput('');
    setInvoiceNumber('');
    setMerchantInput('');
    setDetailsInput('');
  }, []);

  const loadExpenseContext = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    try {
      const sessionTrip = readLinkedTravelFromSession(user);
      const userTrips = await travelSPService.getTravelRequests(user.email, false).catch(() => []);
      const approved = userTrips.filter(
        t =>
          isTravelApprovedForExpense(t.status) &&
          String(t.raisedMode || '').toLowerCase().trim() !== 'onbehalf'
      );
      setApprovedTrips(approved);

      if (sessionTrip) {
        // Re-verify against fetched trip if available so status cannot be spoofed
        let matched = userTrips.find(
          t => String(t.id) === String(sessionTrip.id) || t.travelNumber === sessionTrip.ref
        );
        if (!matched) {
          matched = (await travelSPService.getTravelRequestById(sessionTrip.id, sessionTrip.ref).catch(() => null)) || undefined;
        }
        if (matched) {
          setLinkedTrip({
            id: String(matched.id),
            ref: matched.travelNumber,
            origin: matched.origin || sessionTrip.origin || '',
            destination: matched.destination,
            purpose: matched.purpose,
            currency: matched.forexExchange || matched.currency || 'INR',
            advance: Number(matched.advanceAmount || 0),
            anticipatedCost: Number(matched.anticipatedCost ?? matched.estimatedCost ?? 0),
            status: matched.status,
            departureDate: matched.departureDate || sessionTrip.departureDate || '',
            returnDate: matched.returnDate || sessionTrip.returnDate || '',
            tripType: matched.tripType || sessionTrip.tripType || '',
            travelType: matched.travelType || matched.typeOfTravel || sessionTrip.travelType || '',
            modeOfTransport: matched.modeOfTransport || sessionTrip.modeOfTransport || '',
            travelClass: matched.travelClass || sessionTrip.travelClass || '',
            employeeName: matched.groupEmployees ? (user.displayName || matched.requestedBy || sessionTrip.employeeName) : (matched.requestedBy || matched.employeeName || sessionTrip.employeeName),
            employeeEmail: matched.groupEmployees ? (user.email || matched.authorEmail || sessionTrip.employeeEmail) : (matched.authorEmail || sessionTrip.employeeEmail),
            department: matched.groupEmployees ? (user.department || matched.department || sessionTrip.department) : (matched.department || sessionTrip.department)
          });
        } else {
          setLinkedTrip(sessionTrip);
        }
      }

      const localClaims = ExpenseService.getAllExpenseClaims();
      let spClaims: IExpensePayload[] = [];
      try {
        spClaims = await expenseSPService.getExpenseClaims();
      } catch {
        spClaims = [];
      }

      // Group multiple SharePoint rows sharing the same Claim Reference (Title) into one claim payload
      const groupedSpMap: { [ref: string]: IExpensePayload[] } = {};
      const groupedSpOrder: string[] = [];
      spClaims.forEach(row => {
        const key = String(row.claimReference || (row.id !== undefined ? row.id : '')).trim();
        if (!key) return;
        if (!groupedSpMap[key]) {
          groupedSpMap[key] = [];
          groupedSpOrder.push(key);
        }
        groupedSpMap[key].push(row);
      });

      const groupedSpClaims: IExpensePayload[] = groupedSpOrder.map(ref => {
        const rows = groupedSpMap[ref].slice().sort((a, b) => Number(a.id || 0) - Number(b.id || 0));
        if (rows.length === 1) return rows[0];
        const first = rows[0];
        const mergedExpenses: IExpenseItem[] = [];
        let mergedAttachments: any[] = [];
        let sumTotal = 0;
        const itemIds: number[] = [];
        rows.forEach(r => {
          const rid = Number(r.id || 0);
          if (rid > 0 && itemIds.indexOf(rid) === -1) itemIds.push(rid);
          if (Array.isArray(r.expenses)) {
            r.expenses.forEach(ex => mergedExpenses.push(ex));
          }
          sumTotal += Number(r.financials?.totalClaim ?? r.totalAmount ?? 0);
          mergedAttachments = ExpenseService.mergeAttachments(mergedAttachments, r.attachments);
        });
        const advance = Number(first.financials?.advanceDeducted ?? 0);
        return {
          ...first,
          id: first.id,
          itemIds,
          totalAmount: parseFloat(sumTotal.toFixed(2)),
          expenses: mergedExpenses,
          financials: {
            totalClaim: parseFloat(sumTotal.toFixed(2)),
            advanceDeducted: advance,
            netPayable: parseFloat((sumTotal - advance).toFixed(2)),
            currency: first.financials?.currency || first.linkedTravel?.currency || 'INR'
          },
          attachments: mergedAttachments
        };
      });

      const combined = [...localClaims];
      groupedSpClaims.forEach(sc => {
        const matchIdx = combined.findIndex(
          lc =>
            (sc.claimReference && lc.claimReference === sc.claimReference) ||
            (sc.id !== undefined && lc.id !== undefined && String(lc.id) === String(sc.id))
        );
        if (matchIdx === -1) {
          combined.push(sc);
        } else {
          // Keep rich local entry breakdown when it has at least as many entries; otherwise use grouped SharePoint rows
          const localItem = combined[matchIdx];
          const useSpExpenses =
            Array.isArray(sc.expenses) &&
            sc.expenses.length > (Array.isArray(localItem.expenses) ? localItem.expenses.length : 0);
          combined[matchIdx] = {
            ...localItem,
            id: sc.id ?? localItem.id,
            itemIds: sc.itemIds || localItem.itemIds,
            status: sc.status || localItem.status,
            expenses: useSpExpenses ? sc.expenses : localItem.expenses,
            totalAmount: useSpExpenses ? sc.totalAmount : localItem.totalAmount,
            financials: useSpExpenses ? sc.financials : localItem.financials,
            attachments: ExpenseService.mergeAttachments(sc.attachments, localItem.attachments)
          };
        }
      });

      const lowerEmail = (user.email || '').toLowerCase().trim();
      const userTravelRefMap: { [ref: string]: boolean } = {};
      userTrips.forEach(t => {
        const ref = String(t.travelNumber || '').toLowerCase().trim();
        if (ref) userTravelRefMap[ref] = true;
      });
      const filteredClaims = combined.filter(c => {
        if (!lowerEmail) return false;
        const ce = (c.claimant?.email || c.requesterEmail || '').toLowerCase().trim();
        if (ce) {
          return ce === lowerEmail;
        }
        const claimTravelRef = String(c.travelNumber || c.linkedTravel?.travelReference || '')
          .toLowerCase()
          .trim();
        return Boolean(claimTravelRef && userTravelRefMap[claimTravelRef]);
      });
      setMyClaims(filteredClaims);
    } finally {
      setIsLoading(false);
    }
  }, [travelSPService, expenseSPService, user]);

  React.useEffect(() => {
    loadExpenseContext().catch(console.error);
  }, [loadExpenseContext]);

  const handleSelectApprovedTrip = (trip: ITravelRequest): void => {
    if (!isTravelApprovedForExpense(trip.status)) {
      setFormError('Expense claims can only be created for Approved travel requests.');
      return;
    }
    if (String(trip.raisedMode || '').toLowerCase().trim() === 'onbehalf') {
      setFormError('On-Behalf travel expense claims must be submitted by the Travel Desk.');
      return;
    }
    const nextCtx: ILinkedTravelContext = {
      id: String(trip.id),
      ref: trip.travelNumber,
      origin: trip.origin || '',
      destination: trip.destination,
      purpose: trip.purpose,
      currency: trip.forexExchange || trip.currency || 'INR',
      advance: Number(trip.advanceAmount || 0),
      anticipatedCost: Number(trip.anticipatedCost ?? trip.estimatedCost ?? 0),
      status: trip.status,
      departureDate: trip.departureDate || '',
      returnDate: trip.returnDate || '',
      tripType: trip.tripType || '',
      travelType: trip.travelType || trip.typeOfTravel || '',
      modeOfTransport: trip.modeOfTransport || '',
      travelClass: trip.travelClass || '',
      employeeName: trip.groupEmployees ? (user.displayName || trip.requestedBy || '') : (trip.requestedBy || trip.employeeName || user.displayName || ''),
      employeeEmail: trip.groupEmployees ? (user.email || trip.authorEmail || '') : (trip.authorEmail || user.email || ''),
      department: trip.groupEmployees ? (user.department || trip.department || '') : (trip.department || user.department || '')
    };
    try {
      sessionStorage.setItem('active_expense_travel_id', nextCtx.id);
      sessionStorage.setItem('active_expense_travel_ref', nextCtx.ref);
      sessionStorage.setItem('active_expense_travel_origin', nextCtx.origin || '');
      sessionStorage.setItem('active_expense_travel_destination', nextCtx.destination);
      sessionStorage.setItem('active_expense_travel_purpose', nextCtx.purpose);
      sessionStorage.setItem('active_expense_travel_currency', nextCtx.currency);
      sessionStorage.setItem('active_expense_travel_advance', String(nextCtx.advance));
      sessionStorage.setItem('active_expense_travel_anticipated', String(nextCtx.anticipatedCost || 0));
      sessionStorage.setItem('active_expense_travel_status', nextCtx.status);
      sessionStorage.setItem('active_expense_travel_departure', nextCtx.departureDate || '');
      sessionStorage.setItem('active_expense_travel_return', nextCtx.returnDate || '');
      sessionStorage.setItem('active_expense_travel_trip_type', nextCtx.tripType || '');
      sessionStorage.setItem('active_expense_travel_type', nextCtx.travelType || '');
      sessionStorage.setItem('active_expense_travel_mode', nextCtx.modeOfTransport || '');
      sessionStorage.setItem('active_expense_travel_class', nextCtx.travelClass || '');
      sessionStorage.setItem('active_expense_employee_name', nextCtx.employeeName);
      sessionStorage.setItem('active_expense_employee_email', nextCtx.employeeEmail);
      sessionStorage.setItem('active_expense_employee_department', nextCtx.department);
    } catch {
      // ignore
    }
    setLinkedTrip(nextCtx);
    setSubmitSuccess(null);
    setFormError(null);
  };

  const tripStartIso = React.useMemo(() => toIsoDateOnly(linkedTrip?.departureDate), [linkedTrip?.departureDate]);
  const tripEndIso = React.useMemo(() => toIsoDateOnly(linkedTrip?.returnDate), [linkedTrip?.returnDate]);

  const perDiemDays = React.useMemo(
    () => computeInclusiveDays(foodStartDate, foodEndDate),
    [foodStartDate, foodEndDate]
  );
  const perDiemAmount = perDiemDays * PER_DIEM_RATE;

  const handleCategoryChange = (nextCategory: ExpenseCategoryKey): void => {
    setFormError(null);
    setEditingItemId(null);
    setCategoryKey(nextCategory);
    clearSubTypeFields(false);
  };

  const handleAddLineItem = (): void => {
    setFormError(null);
    const catObj = EXPENSE_CATEGORIES.find(c => c.key === categoryKey) || EXPENSE_CATEGORIES[0];
    const isEditing = Boolean(editingItemId);
    const itemId = editingItemId || `item-${Date.now()}-${Math.floor(Math.random() * 1000)}`;
    const attachedBillNames = itemBillFiles.map(f => f.name);

    const commitItem = (newItem: IExpenseItem, filesForEntry: File[]): void => {
      if (isEditing) {
        setItems(prev => prev.map(x => (x.id === itemId ? newItem : x)));
      } else {
        setItems(prev => [...prev, newItem]);
      }
      if (filesForEntry.length > 0) {
        setEntryBillsByItemId(prev => ({ ...prev, [newItem.id]: [...filesForEntry] }));
      } else if (isEditing) {
        setEntryBillsByItemId(prev => {
          if (!prev[newItem.id]) return prev;
          const copy = { ...prev };
          delete copy[newItem.id];
          return copy;
        });
      }
      setEditingItemId(null);
      clearSubTypeFields(false);
    };

    if (categoryKey === 'accommodation') {
      if (!accommodationType) {
        setFormError('Please select an Accommodation Type.');
        return;
      }
      if (!checkInDate || !checkOutDate) {
        setFormError('Please select both Check-in and Check-out dates.');
        return;
      }
      if (checkOutDate < checkInDate) {
        setFormError('Check-out date cannot be earlier than Check-in date.');
        return;
      }
      if (
        !isDateWithinTrip(checkInDate, tripStartIso, tripEndIso) ||
        !isDateWithinTrip(checkOutDate, tripStartIso, tripEndIso)
      ) {
        setFormError(
          `Accommodation dates must be within the approved trip dates${
            tripStartIso || tripEndIso ? ` (${tripStartIso || '...'} to ${tripEndIso || '...'})` : ''
          }.`
        );
        return;
      }

      if (accommodationType === 'Accommodation with Bill') {
        if (!hotelInput.trim()) {
          setFormError('Please enter the Hotel name.');
          return;
        }
        if (!invoiceNumber.trim()) {
          setFormError('Please enter the Invoice # for Accommodation with Bill.');
          return;
        }
        const amt = Number(amountInput);
        if (!amountInput || isNaN(amt) || amt <= 0) {
          setFormError('Please enter a valid positive Amount for Accommodation with Bill.');
          return;
        }
        if (itemBillFiles.length === 0) {
          setFormError('Please attach the supporting bill for Accommodation with Bill in the left panel.');
          return;
        }

        commitItem(
          {
            id: itemId,
            category: catObj.label,
            categoryKey,
            details: `${accommodationType} (${checkInDate} to ${checkOutDate})`,
            amount: amt,
            date: checkInDate,
            meta: {
              type: accommodationType,
              checkIn: checkInDate,
              checkOut: checkOutDate,
              hotel: hotelInput.trim(),
              merchant: hotelInput.trim(),
              invoice: invoiceNumber.trim(),
              billFiles: attachedBillNames,
              billFile: attachedBillNames.join(', ')
            }
          },
          itemBillFiles
        );
        return;
      }

      // Guest House or Own Accommodation
      if (!locationInput.trim()) {
        setFormError(`Please enter Location for ${accommodationType}.`);
        return;
      }
      const rawAmt = amountInput.trim() === '' ? 0 : Number(amountInput);
      if (isNaN(rawAmt) || rawAmt < 0) {
        setFormError('Amount cannot be negative.');
        return;
      }

      commitItem(
        {
          id: itemId,
          category: catObj.label,
          categoryKey,
          details: `${accommodationType} (${checkInDate} to ${checkOutDate})`,
          amount: rawAmt,
          date: checkInDate,
          meta: {
            type: accommodationType,
            checkIn: checkInDate,
            checkOut: checkOutDate,
            location: locationInput.trim(),
            merchant: locationInput.trim(),
            ...(attachedBillNames.length > 0
              ? { billFiles: attachedBillNames, billFile: attachedBillNames.join(', ') }
              : {})
          }
        },
        itemBillFiles
      );
      return;
    }

    if (categoryKey === 'perdiem') {
      if (!foodType) {
        setFormError('Please select a Food Type.');
        return;
      }

      if (foodType === 'Per Diem') {
        if (!foodStartDate || !foodEndDate) {
          setFormError('Please select both Start Date and End Date for Per Diem.');
          return;
        }
        if (foodEndDate < foodStartDate) {
          setFormError('End Date cannot be earlier than Start Date.');
          return;
        }
        if (
          !isDateWithinTrip(foodStartDate, tripStartIso, tripEndIso) ||
          !isDateWithinTrip(foodEndDate, tripStartIso, tripEndIso)
        ) {
          setFormError(
            `Per Diem dates must be within the approved trip dates${
              tripStartIso || tripEndIso ? ` (${tripStartIso || '...'} to ${tripEndIso || '...'})` : ''
            }.`
          );
          return;
        }

        const days = computeInclusiveDays(foodStartDate, foodEndDate);
        const computedAmt = days * PER_DIEM_RATE;
        commitItem(
          {
            id: itemId,
            category: catObj.label,
            categoryKey,
            details: `Per Diem: ${days} day${days === 1 ? '' : 's'} × ${PER_DIEM_RATE}`,
            amount: computedAmt,
            date: foodStartDate,
            meta: {
              type: foodType,
              startDate: foodStartDate,
              endDate: foodEndDate,
              days,
              rate: PER_DIEM_RATE,
              merchant: 'Per Diem Allowance'
            }
          },
          []
        );
        return;
      }

      // Food with Bill
      if (!billDate) {
        setFormError('Please select the Bill Date.');
        return;
      }
      if (!isDateWithinTrip(billDate, tripStartIso, tripEndIso)) {
        setFormError(
          `Bill Date must be within the approved trip dates${
            tripStartIso || tripEndIso ? ` (${tripStartIso || '...'} to ${tripEndIso || '...'})` : ''
          }.`
        );
        return;
      }
      if (!restaurantInput.trim()) {
        setFormError('Please enter the Restaurant name.');
        return;
      }
      if (!invoiceNumber.trim()) {
        setFormError('Please enter the Invoice # for Food with Bill.');
        return;
      }
      const amt = Number(amountInput);
      if (!amountInput || isNaN(amt) || amt <= 0) {
        setFormError('Please enter a valid positive Amount for Food with Bill.');
        return;
      }
      if (itemBillFiles.length === 0) {
        setFormError('Please attach the supporting bill for Food with Bill in the left panel.');
        return;
      }

      commitItem(
        {
          id: itemId,
          category: catObj.label,
          categoryKey,
          details: `Food with Bill (Inv: ${invoiceNumber.trim()})`,
          amount: amt,
          date: billDate,
          meta: {
            type: foodType,
            restaurant: restaurantInput.trim(),
            merchant: restaurantInput.trim(),
            invoice: invoiceNumber.trim(),
            billFiles: attachedBillNames,
            billFile: attachedBillNames.join(', ')
          }
        },
        itemBillFiles
      );
      return;
    }

    const amt = Number(amountInput);
    if (!amountInput || isNaN(amt) || amt <= 0) {
      setFormError('Please enter a valid positive Amount for the expense line item.');
      return;
    }

    if (categoryKey === 'travel') {
      if (!expenseDate) {
        setFormError('Please select the Travel Date.');
        return;
      }
      if (!travelMode) {
        setFormError('Please select a Mode of Travel.');
        return;
      }
      if (!travelClass) {
        setFormError('Please select a Travel Class.');
        return;
      }
      if (!fromLocationInput.trim() || !toLocationInput.trim()) {
        setFormError('Please enter both Origin and Destination.');
        return;
      }
      if (itemBillFiles.length > 0 && !invoiceNumber.trim()) {
        setFormError('Please enter the Invoice # because a supporting bill is attached.');
        return;
      }
      const travelMerchant = merchantInput.trim() || `${travelMode} (${travelClass})`;
      commitItem(
        {
          id: itemId,
          category: catObj.label,
          categoryKey,
          details: `${travelMode} (${travelClass}): ${fromLocationInput.trim()} → ${toLocationInput.trim()}`,
          amount: amt,
          date: expenseDate,
          meta: {
            travelDate: expenseDate,
            mode: travelMode,
            travelClass,
            class: travelClass,
            origin: fromLocationInput.trim(),
            destination: toLocationInput.trim(),
            merchant: travelMerchant,
            ...(invoiceNumber.trim() ? { invoice: invoiceNumber.trim() } : {}),
            ...(attachedBillNames.length > 0
              ? { billFiles: attachedBillNames, billFile: attachedBillNames.join(', ') }
              : {})
          }
        },
        itemBillFiles
      );
      return;
    }

    if (categoryKey === 'local') {
      if (!expenseDate) {
        setFormError('Please select the Date for Local Conveyance.');
        return;
      }
      if (!fromLocationInput.trim() || !toLocationInput.trim()) {
        setFormError('Please enter both From and To locations.');
        return;
      }
      if (itemBillFiles.length > 0 && !invoiceNumber.trim()) {
        setFormError('Please enter the Invoice # because a supporting bill is attached.');
        return;
      }
      const localMerchant = merchantInput.trim() || localMode;
      commitItem(
        {
          id: itemId,
          category: catObj.label,
          categoryKey,
          details: `${localMode}: ${fromLocationInput.trim()} → ${toLocationInput.trim()}`,
          amount: amt,
          date: expenseDate,
          meta: {
            localDate: expenseDate,
            mode: localMode,
            from: fromLocationInput.trim(),
            to: toLocationInput.trim(),
            merchant: localMerchant,
            ...(invoiceNumber.trim() ? { invoice: invoiceNumber.trim() } : {}),
            ...(attachedBillNames.length > 0
              ? { billFiles: attachedBillNames, billFile: attachedBillNames.join(', ') }
              : {})
          }
        },
        itemBillFiles
      );
      return;
    }

    // Other Expenses
    if (!expenseDate) {
      setFormError('Please select the Date for Other Expenses.');
      return;
    }
    if (!detailsInput.trim()) {
      setFormError('Please enter Description for Other Expenses.');
      return;
    }
    if (itemBillFiles.length > 0 && !invoiceNumber.trim()) {
      setFormError('Please enter the Invoice # because a supporting bill is attached.');
      return;
    }

    commitItem(
      {
        id: itemId,
        category: catObj.label,
        categoryKey,
        details: `${otherExpenseType}: ${detailsInput.trim()}`,
        amount: amt,
        date: expenseDate,
        meta: {
          date: expenseDate,
          type: otherExpenseType,
          description: detailsInput.trim(),
          merchant: merchantInput.trim() || otherExpenseType,
          ...(invoiceNumber.trim() ? { invoice: invoiceNumber.trim() } : {}),
          ...(attachedBillNames.length > 0
            ? { billFiles: attachedBillNames, billFile: attachedBillNames.join(', ') }
            : {})
        }
      },
      itemBillFiles
    );
  };

  const handleEditDraftItem = (item: IExpenseItem): void => {
    setFormError(null);
    const meta = item.meta || {};
    const nextCat = (item.categoryKey || 'travel') as ExpenseCategoryKey;
    setEditingItemId(item.id);
    setCategoryKey(nextCat);
    setExpenseDate(meta.travelDate || item.date || '');
    setAmountInput(String(item.amount || ''));
    setInvoiceNumber(meta.invoice || '');
    setMerchantInput(meta.merchant || meta.restaurant || '');
    setItemBillFiles(entryBillsByItemId[item.id] ? [...entryBillsByItemId[item.id]] : []);
    setBillInputKey(k => k + 1);

    if (nextCat === 'travel') {
      const modeVal = meta.mode || 'Flight';
      const classes = getClassesForTravelMode(modeVal);
      setTravelMode(modeVal);
      setTravelClass(meta.travelClass || meta.class || classes[0] || 'Economy');
      setFromLocationInput(meta.origin || '');
      setToLocationInput(meta.destination || '');
    } else if (nextCat === 'local') {
      setLocalMode(meta.mode || 'Cab');
      setFromLocationInput(meta.origin || meta.from || '');
      setToLocationInput(meta.destination || meta.to || '');
    } else if (nextCat === 'accommodation') {
      setAccommodationType((meta.type as AccommodationType) || '');
      setCheckInDate(meta.checkIn || '');
      setCheckOutDate(meta.checkOut || '');
      setLocationInput(meta.location || '');
      setHotelInput(meta.hotel || meta.merchant || '');
    } else if (nextCat === 'perdiem') {
      setFoodType((meta.type as FoodType) || '');
      setFoodStartDate(meta.startDate || '');
      setFoodEndDate(meta.endDate || '');
      setBillDate(meta.billDate || item.date || '');
      setRestaurantInput(meta.restaurant || meta.merchant || '');
    } else if (nextCat === 'other') {
      setOtherExpenseType(meta.type || 'Customer Meeting');
      setDetailsInput(meta.description || item.details || '');
    }
  };

  const handleCancelEdit = (): void => {
    setFormError(null);
    setEditingItemId(null);
    clearSubTypeFields(false);
  };

  const handleRemoveDraftItem = (itemId: string): void => {
    setItems(prev => prev.filter(x => x.id !== itemId));
    setEntryBillsByItemId(prev => {
      if (!prev[itemId]) return prev;
      const copy = { ...prev };
      delete copy[itemId];
      return copy;
    });
    if (editingItemId === itemId) {
      setEditingItemId(null);
      clearSubTypeFields(false);
    }
  };

  const totalClaimAmount = items.reduce((sum, x) => sum + x.amount, 0);
  const linkedAdvanceAmount = Number(linkedTrip?.advance || 0);
  const netPayableAmount = totalClaimAmount - linkedAdvanceAmount;

  const handleSubmitClaim = (e: React.FormEvent): void => {
    e.preventDefault();
    setFormError(null);

    if (!linkedTrip || !isTravelApprovedForExpense(linkedTrip.status)) {
      setFormError('Expense creation is only allowed for Approved travel requests.');
      return;
    }

    if (items.length === 0) {
      setFormError('Please add at least one expense line item before submitting.');
      return;
    }

    setShowSubmitConfirm(true);
  };

  const performSubmitClaim = async (): Promise<void> => {
    setFormError(null);

    if (!linkedTrip || !isTravelApprovedForExpense(linkedTrip.status)) {
      setShowSubmitConfirm(false);
      setFormError('Expense creation is only allowed for Approved travel requests.');
      return;
    }

    if (items.length === 0) {
      setShowSubmitConfirm(false);
      setFormError('Please add at least one expense line item before submitting.');
      return;
    }

    const trimmedSummary = claimSummaryInput.trim();

    const perEntryUploadQueue: Array<{ file: File; invoiceNumber: string }> = [];
    items.forEach(it => {
      const filesForIt = entryBillsByItemId[it.id] || [];
      const inv = (it.meta && it.meta.invoice) || '';
      filesForIt.forEach(f => {
        perEntryUploadQueue.push({ file: f, invoiceNumber: inv });
      });
    });

    setIsSubmitting(true);
    try {
      const year = new Date().getFullYear();
      const seq = String(Date.now()).slice(-4);
      let claimRef = `CLM-${year}-${seq}`;

      const attachmentsWithData = await Promise.all(
        perEntryUploadQueue.map(async ({ file }) => {
          const dataUrl = await fileToDataUrl(file);
          return {
            name: file.name,
            size: file.size,
            type: file.type,
            ...(dataUrl ? { dataUrl } : {})
          };
        })
      );

      const isManagerSubmitter =
        user.role === UserRole.ReportingManager || user.role === UserRole.ProjectManager;

      const initialAudit = appendAuditEntry(undefined, {
        actorName: linkedTrip.employeeName || user.displayName || 'Employee',
        actorEmail: linkedTrip.employeeEmail || user.email || '',
        actorRole: user.role,
        action: isManagerSubmitter
          ? `Submitted expense claim (${user.role} - Reporting Manager approval skipped)`
          : 'Submitted expense claim',
        fromStatus: 'Draft',
        toStatus: 'Pending Travel Desk',
        comment: trimmedSummary || undefined
      });

      const payload: IExpensePayload = {
        claimReference: claimRef,
        travelNumber: linkedTrip.ref,
        requesterEmail: linkedTrip.employeeEmail || user.email,
        requestedBy: linkedTrip.employeeName || user.displayName,
        totalAmount: parseFloat(totalClaimAmount.toFixed(2)),
        submissionDate: new Date().toISOString(),
        status: 'Pending Travel Desk',
        claimant: {
          name: linkedTrip.employeeName || user.displayName || 'Employee',
          email: linkedTrip.employeeEmail || user.email || '',
          department: linkedTrip.department || user.department || ''
        },
        linkedTravel: {
          travelId: linkedTrip.id,
          travelReference: linkedTrip.ref,
          destination: linkedTrip.destination,
          purpose: linkedTrip.purpose,
          currency: linkedTrip.currency || 'INR'
        },
        expenses: items,
        financials: {
          totalClaim: parseFloat(totalClaimAmount.toFixed(2)),
          advanceDeducted: parseFloat(linkedAdvanceAmount.toFixed(2)),
          netPayable: parseFloat(netPayableAmount.toFixed(2)),
          currency: linkedTrip.currency || 'INR'
        },
        attachments: attachmentsWithData,
        ...(trimmedSummary ? ({ claimSummary: trimmedSummary, remarks: trimmedSummary } as any) : {}),
        ...({
          submitterRole: user.role,
          skipReportingManagerApproval: isManagerSubmitter,
          auditTrail: initialAudit
        } as any)
      };

      // Persist to SharePoint if available, preserving real CLM reference if generated
      try {
        const spRes = await expenseSPService.createExpenseClaimInSP(payload);
        if (spRes && spRes.claimReference) {
          claimRef = spRes.claimReference;
          payload.claimReference = spRes.claimReference;
          payload.id = spRes.itemId;
        }
        if (perEntryUploadQueue.length > 0) {
          for (let ei = 0; ei < items.length; ei++) {
            const it = items[ei];
            const filesForIt = entryBillsByItemId[it.id] || [];
            if (filesForIt.length === 0) continue;
            const inv = (it.meta && it.meta.invoice) || '';
            const rowItemId =
              (spRes?.itemIdByEntryId && spRes.itemIdByEntryId[String(it.id)]) ||
              spRes?.itemId;
            await expenseSPService.uploadFilesToExpenseDocs(
              filesForIt.map(file => ({
                file,
                name: file.name,
                size: file.size,
                type: file.type,
                invoiceNumber: inv
              })),
              linkedTrip.id,
              linkedTrip.ref,
              claimRef,
              spRes?.resolvedTravelId,
              payload.claimant.email,
              inv,
              rowItemId
            );
          }
        }
      } catch (spErr) {
        console.warn('[ExpenseModule] SharePoint expense save skipped/fallback to local store:', spErr);
      }

      ExpenseService.saveExpenseClaim(payload);
      setSubmitSuccess(payload);
      setItems([]);
      setEntryBillsByItemId({});
      setClaimSummaryInput('');
      setShowSubmitConfirm(false);
      clearSubTypeFields(false);
      await loadExpenseContext();
      openClaimDetail(payload);
    } catch (err: any) {
      setShowSubmitConfirm(false);
      setFormError(err?.message || 'Failed to submit expense claim.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const openClaimDetail = React.useCallback(
    (claim: IExpensePayload): void => {
      const entries = Array.isArray(claim.expenses) ? claim.expenses : [];
      setSelectedClaim(claim);
      setSelectedEntryId(entries[0]?.id || '');
      setExpandedDetailGroup(entries[0]?.category || 'Other Expenses');
      setSelectedBillIndex(0);
      setDetailKekaProfile(null);
      setViewMode('detail');

      const matchedTrip = approvedTrips.find(
        t =>
          (claim.linkedTravel?.travelId && String(t.id) === String(claim.linkedTravel.travelId)) ||
          (claim.linkedTravel?.travelReference && t.travelNumber === claim.linkedTravel.travelReference) ||
          (claim.travelNumber && t.travelNumber === claim.travelNumber)
      );
      if (matchedTrip) {
        setDetailLinkedTravel(matchedTrip);
      } else if (claim.linkedTravel?.travelId || claim.linkedTravel?.travelReference || claim.travelNumber) {
        setDetailLinkedTravel(null);
        travelSPService
          .getTravelRequestById(
            claim.linkedTravel?.travelId || '',
            claim.linkedTravel?.travelReference || claim.travelNumber
          )
          .then(tr => {
            if (tr) setDetailLinkedTravel(tr);
          })
          .catch(() => { /* ignore */ });
      } else {
        setDetailLinkedTravel(null);
      }

      // Resolve any IndexedDB-cached bill dataUrls for this claim across page reloads
      const attList = Array.isArray(claim.attachments) ? claim.attachments : [];
      const namesToResolve = new Set<string>();
      attList.forEach(a => {
        if (a?.name && !a.dataUrl && !a.base64 && !a.url && !a.serverRelativeUrl) {
          namesToResolve.add(a.name);
        }
      });
      entries.forEach(e => {
        const meta = e.meta || {};
        if (Array.isArray(meta.billFiles)) {
          meta.billFiles.forEach((bn: string) => {
            if (bn) namesToResolve.add(bn);
          });
        } else if (meta.billFile && typeof meta.billFile === 'string') {
          meta.billFile.split(',').forEach((bn: string) => {
            const t = bn.trim();
            if (t) namesToResolve.add(t);
          });
        }
      });

      if (namesToResolve.size > 0) {
        const nextMap: Record<string, string> = {};
        Promise.all(
          Array.from(namesToResolve).map(async name => {
            const dataUrl = await ExpenseService.getAttachmentData(
              claim.claimReference,
              name,
              claim.linkedTravel?.travelReference
            );
            if (dataUrl) {
              nextMap[`${claim.claimReference}::${name}`] = dataUrl;
            }
          })
        )
          .then(() => {
            if (Object.keys(nextMap).length > 0) {
              setResolvedBillUrls(prev => ({ ...prev, ...nextMap }));
            }
          })
          .catch(() => { /* ignore */ });
      }
    },
    [approvedTrips, travelSPService]
  );

  // Fetch the claim owner's Keka profile (never substituting the viewer if another user downloads)
  React.useEffect(() => {
    if (viewMode !== 'detail' || !selectedClaim) {
      setDetailKekaProfile(null);
      setIsLoadingDetailKeka(false);
      return;
    }

    const ownerEmail = (
      selectedClaim.claimant?.email ||
      selectedClaim.requesterEmail ||
      detailLinkedTravel?.authorEmail ||
      ''
    ).trim();
    const rawOwnerName = (
      selectedClaim.claimant?.name ||
      selectedClaim.requestedBy ||
      detailLinkedTravel?.requestedBy ||
      detailLinkedTravel?.employeeName ||
      ''
    ).trim();
    const ownerName =
      rawOwnerName.toLowerCase() === 'employee' || rawOwnerName.toLowerCase() === 'current user'
        ? ''
        : rawOwnerName;

    if (!ownerEmail && !ownerName) {
      setDetailKekaProfile(null);
      setIsLoadingDetailKeka(false);
      return;
    }

    let cancelled = false;
    setIsLoadingDetailKeka(true);
    const activeDirectoryService = EmployeeDirectoryService.fromContext(context);

    const mapToKekaEmployee = (profile: IEmployeeProfile): IKekaEmployee => ({
      id: profile.employeeId,
      employeeNumber: profile.employeeId,
      displayName: profile.displayName,
      email: profile.email,
      jobTitle: profile.designation,
      department: profile.department,
      businessUnit: profile.businessUnit,
      location: profile.location,
      reportingManager: profile.reportingManager
        ? {
            id: profile.reportingManager.employeeId,
            name: profile.reportingManager.name,
            email: profile.reportingManager.email
          }
        : undefined
    });

    const lookupProfile = async (): Promise<IKekaEmployee | null> => {
      if (ownerEmail) {
        const profile = await activeDirectoryService.getEmployeeProfile(ownerEmail);
        return profile ? mapToKekaEmployee(profile) : null;
      }
      if (ownerName) {
        const matches = await activeDirectoryService.searchEmployees(ownerName);
        if (matches.length > 0) {
          const lowerOwner = ownerName.toLowerCase();
          const exactMatch = matches.find(m => (m.displayName || '').trim().toLowerCase() === lowerOwner);
          return mapToKekaEmployee(exactMatch || matches[0]);
        }
      }
      return null;
    };

    lookupProfile()
      .then(emp => {
        if (!cancelled) {
          setDetailKekaProfile(emp);
        }
      })
      .catch(err => {
        console.warn('[EndUserExpenseModule] Claim owner Keka lookup warning:', err);
        if (!cancelled) {
          setDetailKekaProfile(null);
        }
      })
      .finally(() => {
        if (!cancelled) {
          setIsLoadingDetailKeka(false);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [viewMode, selectedClaim, detailLinkedTravel, context]);

  const isLinkedTripValidAndApproved = Boolean(linkedTrip && isTravelApprovedForExpense(linkedTrip.status));

  if (viewMode === 'detail' && selectedClaim) {
    const detailEntries: IExpenseItem[] = Array.isArray(selectedClaim.expenses) ? selectedClaim.expenses : [];
    const detailCurrency = selectedClaim.financials?.currency || selectedClaim.linkedTravel?.currency || 'INR';
    const detailTotal =
      selectedClaim.financials?.totalClaim !== undefined
        ? Number(selectedClaim.financials.totalClaim)
        : detailEntries.reduce((sum, x) => sum + Number(x.amount || 0), 0);
    const detailAdvance = Number(selectedClaim.financials?.advanceDeducted || 0);
    const detailNet =
      selectedClaim.financials?.netPayable !== undefined
        ? Number(selectedClaim.financials.netPayable)
        : detailTotal - detailAdvance;

    // Group entries by Expense Type
    const groupedMap: Record<string, IExpenseItem[]> = {};
    const groupOrder: string[] = [];
    detailEntries.forEach(entry => {
      const grp = entry.category || 'Other Expenses';
      if (!groupedMap[grp]) {
        groupedMap[grp] = [];
        groupOrder.push(grp);
      }
      groupedMap[grp].push(entry);
    });

    const selectedEntry =
      detailEntries.find(e => e.id === selectedEntryId) || detailEntries[0] || null;

    const getEntryBillList = (
      entry: IExpenseItem | null
    ): Array<{ name: string; url?: string; type?: string }> => {
      if (!entry) return [];
      const meta = entry.meta || {};
      const explicitNames: string[] = Array.isArray(meta.billFiles)
        ? meta.billFiles.filter(Boolean)
        : typeof meta.billFile === 'string' && meta.billFile.trim()
        ? meta.billFile.split(',').map((s: string) => s.trim()).filter(Boolean)
        : [];

      const claimAtts = Array.isArray(selectedClaim.attachments) ? selectedClaim.attachments : [];
      const findMatchingAtt = (fname: string) => {
        const lower = fname.toLowerCase();
        return claimAtts.find(a => (a.name || '').toLowerCase() === lower);
      };

      if (explicitNames.length > 0) {
        return explicitNames.map(name => {
          const att = findMatchingAtt(name);
          const idbUrl = resolvedBillUrls[`${selectedClaim.claimReference}::${name}`];
          const url = idbUrl || att?.dataUrl || att?.base64 || att?.url || att?.serverRelativeUrl;
          return { name, url, type: att?.type };
        });
      }

      // Single legacy SharePoint row without per-entry bill metadata: show claim attachments if present
      if (detailEntries.length === 1 && entry.id.indexOf('exp-') === 0 && claimAtts.length > 0) {
        return claimAtts.map(att => {
          const idbUrl = resolvedBillUrls[`${selectedClaim.claimReference}::${att.name}`];
          return {
            name: att.name,
            url: idbUrl || att.dataUrl || att.base64 || att.url || att.serverRelativeUrl,
            type: att.type
          };
        });
      }

      return [];
    };

    const selectedEntryBills = getEntryBillList(selectedEntry);
    const safeBillIdx =
      selectedBillIndex >= 0 && selectedBillIndex < selectedEntryBills.length ? selectedBillIndex : 0;
    const activeBill = selectedEntryBills[safeBillIdx] || null;

    const selMeta = (selectedEntry && selectedEntry.meta) || {};
    const selMerchant =
      selMeta.merchant || selMeta.hotel || selMeta.restaurant || selMeta.location || selMeta.mode || '-';
    const selDates =
      selMeta.checkIn && selMeta.checkOut
        ? `${selMeta.checkIn} to ${selMeta.checkOut}`
        : selMeta.startDate && selMeta.endDate
        ? `${selMeta.startDate} to ${selMeta.endDate}`
        : (selectedEntry && selectedEntry.date) || '-';

    const timelineState = getExpenseTimelineState(selectedClaim.status);
    const statusBadgeStyle = getExpenseStatusBadgeStyle(selectedClaim.status);
    const visibleTimelineStages = timelineState.isRejected
      ? EXPENSE_TIMELINE_STAGES.slice(0, timelineState.rejectionStageIdx + 1)
      : EXPENSE_TIMELINE_STAGES;

    const getStageTime = (key: string): string => {
      if (key === 'submitted') return formatDisplayDateTime(selectedClaim.submissionDate);
      if (key === 'travelDesk' && selectedClaim.travelApproval?.approvedAt) {
        return formatDisplayDateTime(selectedClaim.travelApproval.approvedAt);
      }
      if (key === 'financeTeam' && selectedClaim.financeApproval?.approvedAt) {
        return formatDisplayDateTime(selectedClaim.financeApproval.approvedAt);
      }
      return '';
    };

    const readOnlyFieldStyle: React.CSSProperties = {
      width: '100%',
      boxSizing: 'border-box',
      padding: '8px 10px',
      borderRadius: '6px',
      border: '1px solid #cbd5e1',
      backgroundColor: '#ffffff',
      color: '#0f172a',
      fontSize: '13px',
      fontFamily: 'inherit'
    };

    return (
      <div className="hd-exp-container" style={{ maxWidth: '1240px', margin: '0 auto', padding: '4px', boxSizing: 'border-box' }}>
        <ExpenseResponsiveStyles />
        {/* Detail Header */}
        <div
          className={styles.pageHeader}
          style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}
        >
          <div>
            <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
              💳 Expense Claim: {selectedClaim.claimReference}
            </div>
            <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
              Linked Travel:{' '}
              {selectedClaim.linkedTravel?.travelReference || selectedClaim.travelNumber || '-'}{' '}
              {selectedClaim.linkedTravel?.destination ? `(${selectedClaim.linkedTravel.destination})` : ''}
              {' • '}
              Employee: {selectedClaim.claimant?.name || selectedClaim.requestedBy || user.displayName || '-'}
            </div>
          </div>
          <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
            <button
              type="button"
              onClick={() => {
                setViewMode('main');
                setSelectedClaim(null);
                setShowDownloadFormModal(false);
              }}
              style={{
                padding: '8px 14px',
                borderRadius: '6px',
                border: '1.5px solid #cbd5e1',
                backgroundColor: '#ffffff',
                color: '#0f172a',
                fontWeight: 600,
                fontSize: '13px',
                cursor: 'pointer'
              }}
            >
              ← Back to List
            </button>
          </div>
        </div>

        {/* Responsive Main Detail Layout (matches Travel Desk layout across all roles) */}
        <div className="hd-exp-detail-layout">
          {/* Left + Middle Panel: Grouped Entries & Bill Preview */}
          <div
            className="hd-exp-bill-card"
            style={{
              minWidth: 0,
              maxWidth: '100%',
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '1px solid #e2e8f0',
              boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
              padding: '20px',
              boxSizing: 'border-box'
            }}
          >
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: '10px',
                marginBottom: '14px',
                flexWrap: 'wrap'
              }}
            >
              <strong style={{ fontSize: '14.5px', color: '#0f172a' }}>
                Expense Entries &amp; Separate Bill Preview by Type
              </strong>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <span
                  style={{
                    display: 'inline-block',
                    padding: '4px 10px',
                    borderRadius: '12px',
                    fontSize: '11.5px',
                    fontWeight: 700,
                    backgroundColor: '#dcfce7',
                    color: '#15803d',
                    border: '1px solid #bbf7d0'
                  }}
                >
                  {detailEntries.length} {detailEntries.length === 1 ? 'Entry' : 'Entries'} • Total{' '}
                  {detailCurrency} {detailTotal.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                </span>
                {detailAdvance > 0 && (
                  <span style={{ fontSize: '11.5px', color: '#475569', fontWeight: 600 }}>
                    Advance: {detailCurrency} {detailAdvance.toFixed(2)} •{' '}
                    {detailNet < 0 ? (
                      <span style={{ color: '#b91c1c' }}>
                        Net: -{detailCurrency} {Math.abs(detailNet).toFixed(2)} (to be returned)
                      </span>
                    ) : (
                      <span style={{ color: '#2563eb' }}>
                        Net: {detailCurrency} {detailNet.toFixed(2)}
                      </span>
                    )}
                  </span>
                )}
              </div>
            </div>

            {/* Inner 2-column (Left Entries Group List + Middle Bill Preview & Selected Entry) */}
            <div className="hd-exp-bill-layout">
              {/* Left Column: Entries Grouped by Expense Type */}
              <div style={{ minWidth: 0, maxWidth: '100%' }}>
                {groupOrder.length === 0 ? (
                  <div
                    style={{
                      padding: '20px',
                      backgroundColor: '#f8fafc',
                      borderRadius: '8px',
                      border: '1px dashed #cbd5e1',
                      fontSize: '13px',
                      color: '#64748b',
                      textAlign: 'center'
                    }}
                  >
                    No entries recorded for this claim.
                  </div>
                ) : (
                  groupOrder.map(groupName => {
                    const grpItems = groupedMap[groupName];
                    const subtotal = grpItems.reduce((sum, x) => sum + Number(x.amount || 0), 0);
                    const isExpanded = (expandedDetailGroup || groupOrder[0] || '') === groupName;
                    return (
                      <div
                        key={groupName}
                        style={{
                          border: '1px solid #e2e8f0',
                          borderRadius: '8px',
                          marginBottom: '12px',
                          overflow: 'hidden',
                          backgroundColor: '#ffffff'
                        }}
                      >
                        <button
                          type="button"
                          onClick={() => {
                            if (isExpanded) {
                              setExpandedDetailGroup('__NONE__');
                            } else {
                              setExpandedDetailGroup(groupName);
                              if (grpItems[0]) {
                                setSelectedEntryId(grpItems[0].id);
                              }
                            }
                          }}
                          style={{
                            width: '100%',
                            border: 'none',
                            backgroundColor: '#f8fafc',
                            padding: '10px 14px',
                            fontSize: '12.5px',
                            fontWeight: 700,
                            color: '#0f172a',
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            borderBottom: isExpanded ? '1px solid #e2e8f0' : 'none',
                            gap: '8px',
                            cursor: 'pointer',
                            textAlign: 'left'
                          }}
                        >
                          <span>
                            {groupName} ({grpItems.length})
                          </span>
                          <span style={{ color: '#0f172a', fontWeight: 700 }}>
                            {detailCurrency} {subtotal.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </span>
                        </button>
                        {isExpanded && grpItems.map(entry => {
                          const isSelected = Boolean(selectedEntry && selectedEntry.id === entry.id);
                          const eBills = getEntryBillList(entry);
                          const eMeta = entry.meta || {};
                          const eMerchant =
                            eMeta.merchant || eMeta.hotel || eMeta.restaurant || eMeta.location || eMeta.mode || '';
                          const billSummary =
                            eBills.length > 0 ? eBills.map(b => b.name).join(', ') : 'No bill';

                          return (
                            <div
                              key={entry.id}
                              role="button"
                              tabIndex={0}
                              onClick={() => {
                                setSelectedEntryId(entry.id);
                                setSelectedBillIndex(0);
                              }}
                              onKeyDown={ev => {
                                if (ev.key === 'Enter' || ev.key === ' ') {
                                  ev.preventDefault();
                                  setSelectedEntryId(entry.id);
                                  setSelectedBillIndex(0);
                                }
                              }}
                              style={{
                                padding: '10px 12px',
                                borderBottom: '1px solid #f1f5f9',
                                borderLeft: isSelected ? '3px solid #2563eb' : '3px solid transparent',
                                backgroundColor: isSelected ? '#eff6ff' : '#ffffff',
                                cursor: 'pointer',
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'flex-start',
                                gap: '10px'
                              }}
                            >
                              <div style={{ minWidth: 0, flex: 1 }}>
                                <div style={{ fontSize: '12.5px', fontWeight: 700, color: '#0f172a', wordBreak: 'break-word' }}>
                                  {entry.details}
                                </div>
                                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px', wordBreak: 'break-word' }}>
                                  {eMerchant ? `${eMerchant} • ` : ''}
                                  {billSummary}
                                </div>
                              </div>
                              <strong style={{ fontSize: '12.5px', color: '#0f172a', whiteSpace: 'nowrap' }}>
                                {detailCurrency} {Number(entry.amount || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                              </strong>
                            </div>
                          );
                        })}
                      </div>
                    );
                  })
                )}
              </div>

              {/* Middle Column: Actual Uploaded Bill Preview + Selected Entry Read-Only */}
              <div style={{ flex: '1.35 1 280px', minWidth: 0, maxWidth: '100%' }}>
                {/* Dark Bill Preview Card */}
                <div
                  style={{
                    backgroundColor: '#0f172a',
                    color: '#f8fafc',
                    borderRadius: '10px',
                    padding: '14px',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: '10px'
                  }}
                >
                  <div
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      gap: '8px',
                      flexWrap: 'wrap',
                      fontSize: '12px'
                    }}
                  >
                    <span style={{ wordBreak: 'break-all' }}>
                      <strong>Bill:</strong> {activeBill ? activeBill.name : 'No bill'}
                    </span>
                    {selectedEntry && (
                      <span
                        style={{
                          padding: '3px 10px',
                          borderRadius: '12px',
                          fontSize: '11px',
                          fontWeight: 700,
                          backgroundColor: '#ede9fe',
                          color: '#5b21b6',
                          border: '1px solid #ddd6fe'
                        }}
                      >
                        {selectedEntry.category}
                      </span>
                    )}
                  </div>

                  {selectedEntryBills.length > 1 && (
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                      {selectedEntryBills.map((b, bIdx) => (
                        <button
                          key={`${b.name}-${bIdx}`}
                          type="button"
                          onClick={() => setSelectedBillIndex(bIdx)}
                          style={{
                            padding: '4px 8px',
                            borderRadius: '6px',
                            border: '1px solid #475569',
                            backgroundColor: bIdx === safeBillIdx ? '#2563eb' : '#1e293b',
                            color: '#ffffff',
                            fontSize: '11px',
                            fontWeight: 600,
                            cursor: 'pointer'
                          }}
                        >
                          {b.name}
                        </button>
                      ))}
                    </div>
                  )}

                  {!activeBill ? (
                    <div
                      style={{
                        backgroundColor: '#1e293b',
                        border: '1px dashed #475569',
                        borderRadius: '8px',
                        padding: '36px 16px',
                        textAlign: 'center',
                        color: '#cbd5e1',
                        fontSize: '13px',
                        fontWeight: 600
                      }}
                    >
                      No bill
                      <div style={{ fontSize: '11.5px', fontWeight: 400, color: '#94a3b8', marginTop: '4px' }}>
                        No supporting bill was attached for this entry.
                      </div>
                    </div>
                  ) : !activeBill.url ? (
                    <div
                      style={{
                        backgroundColor: '#1e293b',
                        border: '1px dashed #475569',
                        borderRadius: '8px',
                        padding: '28px 16px',
                        textAlign: 'center',
                        color: '#e2e8f0',
                        fontSize: '12.5px'
                      }}
                    >
                      Preview unavailable for <strong>{activeBill.name}</strong>.
                      <div style={{ fontSize: '11px', color: '#94a3b8', marginTop: '6px' }}>
                        The file URL or cached preview was not found on this reload.
                      </div>
                    </div>
                  ) : !previewBillRequested ? (
                    <div
                      style={{
                        backgroundColor: '#1e293b',
                        border: '1px dashed #475569',
                        borderRadius: '8px',
                        padding: '32px 16px',
                        textAlign: 'center',
                        color: '#cbd5e1',
                        fontSize: '12.5px',
                        display: 'flex',
                        flexDirection: 'column',
                        alignItems: 'center',
                        gap: '12px'
                      }}
                    >
                      <div>
                        Click <strong>Preview Bill</strong> to view <strong>{activeBill.name}</strong> in-app.
                      </div>
                      <button
                        type="button"
                        onClick={() => setPreviewBillRequested(true)}
                        style={{
                          backgroundColor: '#2563eb',
                          color: '#ffffff',
                          border: 'none',
                          padding: '8px 16px',
                          borderRadius: '6px',
                          fontSize: '12px',
                          fontWeight: 600,
                          cursor: 'pointer'
                        }}
                      >
                        👁 Preview Bill
                      </button>
                    </div>
                  ) : isImageAttachment(activeBill.name, activeBill.url, activeBill.type) ? (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', alignItems: 'center' }}>
                      <img
                        src={activeBill.url}
                        alt={activeBill.name}
                        style={{
                          width: '100%',
                          maxHeight: '320px',
                          objectFit: 'contain',
                          borderRadius: '6px',
                          backgroundColor: '#ffffff'
                        }}
                      />
                      <a
                        href={activeBill.url}
                        target="_blank"
                        rel="noopener noreferrer"
                        style={{ fontSize: '11.5px', color: '#93c5fd', textDecoration: 'underline' }}
                      >
                        Open image in new tab
                      </a>
                    </div>
                  ) : isPdfAttachment(activeBill.name, activeBill.url, activeBill.type) ? (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                      <iframe
                        title={`Bill preview: ${activeBill.name}`}
                        src={activeBill.url}
                        style={{
                          width: '100%',
                          height: '320px',
                          border: 'none',
                          borderRadius: '6px',
                          backgroundColor: '#ffffff'
                        }}
                      />
                      <div style={{ textAlign: 'center' }}>
                        <a
                          href={activeBill.url}
                          target="_blank"
                          rel="noopener noreferrer"
                          style={{ fontSize: '11.5px', color: '#93c5fd', textDecoration: 'underline' }}
                        >
                          Open PDF in new tab
                        </a>
                      </div>
                    </div>
                  ) : (
                    <div
                      style={{
                        backgroundColor: '#1e293b',
                        borderRadius: '8px',
                        padding: '24px 16px',
                        textAlign: 'center',
                        fontSize: '12.5px'
                      }}
                    >
                      <div style={{ marginBottom: '8px' }}>{activeBill.name}</div>
                      <a
                        href={activeBill.url}
                        target="_blank"
                        rel="noopener noreferrer"
                        style={{ fontSize: '12px', color: '#93c5fd', textDecoration: 'underline' }}
                      >
                        Open / Download File
                      </a>
                    </div>
                  )}
                </div>

                {/* Selected Entry Read-Only Details */}
                {selectedEntry && (
                  <div
                    style={{
                      backgroundColor: '#f8fafc',
                      padding: '14px',
                      borderRadius: '8px',
                      border: '1px solid #e2e8f0',
                      marginTop: '12px'
                    }}
                  >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '8px' }}>
                      Selected Entry (Written Separately to Claim Form)
                    </div>
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: '10px' }}>
                      <div>
                        <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Expense Type
                        </label>
                        <input
                          type="text"
                          readOnly
                          value={
                            selMeta.type && selectedEntry.categoryKey !== 'other'
                              ? `${selectedEntry.category} (${selMeta.type})`
                              : selectedEntry.category
                          }
                          style={readOnlyFieldStyle}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Details
                        </label>
                        <input
                          type="text"
                          readOnly
                          value={selectedEntry.details || '-'}
                          style={readOnlyFieldStyle}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Merchant
                        </label>
                        <input
                          type="text"
                          readOnly
                          value={selMerchant}
                          style={readOnlyFieldStyle}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Amount ({detailCurrency})
                        </label>
                        <input
                          type="text"
                          readOnly
                          value={Number(selectedEntry.amount || 0).toFixed(2)}
                          style={readOnlyFieldStyle}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Date(s)
                        </label>
                        <input
                          type="text"
                          readOnly
                          value={selDates}
                          style={readOnlyFieldStyle}
                        />
                      </div>
                      {selMeta.invoice && (
                        <div>
                          <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                            Invoice #
                          </label>
                          <input
                            type="text"
                            readOnly
                            value={String(selMeta.invoice)}
                            style={readOnlyFieldStyle}
                          />
                        </div>
                      )}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Right Panel: Vertical Expense Status Timeline (TravelStatusTimeline style) */}
          <div
            style={{
              flex: '1 1 300px',
              minWidth: 0,
              maxWidth: '100%',
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
              padding: '20px',
              boxSizing: 'border-box'
            }}
          >
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: '8px',
                marginBottom: '14px',
                paddingBottom: '10px',
                borderBottom: '1px solid #e2e8f0',
                flexWrap: 'wrap'
              }}
            >
              <strong style={{ fontSize: '14px', color: '#0f172a' }}>
                📦 Expense Status Timeline
              </strong>
              <span
                style={{
                  display: 'inline-block',
                  padding: '3px 10px',
                  borderRadius: '12px',
                  fontSize: '11px',
                  fontWeight: 700,
                  backgroundColor: statusBadgeStyle.bg,
                  color: statusBadgeStyle.color,
                  border: `1px solid ${statusBadgeStyle.border}`
                }}
              >
                {selectedClaim.status || 'Pending Travel Desk'}
              </span>
            </div>

            <div style={{ position: 'relative', paddingLeft: '28px', marginTop: '8px' }}>
              <div
                style={{
                  position: 'absolute',
                  left: '9px',
                  top: '10px',
                  bottom: '10px',
                  width: '2px',
                  backgroundColor: '#e2e8f0',
                  zIndex: 0
                }}
              />

              {visibleTimelineStages.map((st, idx) => {
                const isDone = timelineState.isRejected
                  ? idx < timelineState.rejectionStageIdx
                  : idx === 0 || idx < timelineState.curIdx || timelineState.isFinalApproved;
                const isCurrent = !timelineState.isRejected && !isDone && idx === timelineState.curIdx;
                const isLast = idx === visibleTimelineStages.length - 1 && !timelineState.isRejected;
                const stageDesc =
                  idx === 0
                    ? `${detailEntries.length} ${detailEntries.length === 1 ? 'entry' : 'entries'} with separate bills`
                    : st.desc;
                const stageTime = isDone || isCurrent ? getStageTime(st.key) : '';

                return (
                  <div
                    key={st.key}
                    style={{
                      position: 'relative',
                      paddingBottom: isLast ? 0 : '18px'
                    }}
                  >
                    {isDone && !isLast && (
                      <div
                        style={{
                          position: 'absolute',
                          left: '-19px',
                          top: '20px',
                          bottom: '-2px',
                          width: '2px',
                          backgroundColor: '#16a34a',
                          zIndex: 1
                        }}
                      />
                    )}

                    <div
                      style={{
                        position: 'absolute',
                        left: '-28px',
                        top: '2px',
                        width: '20px',
                        height: '20px',
                        borderRadius: '50%',
                        backgroundColor: isDone ? '#16a34a' : isCurrent ? '#2563eb' : '#e2e8f0',
                        border: '2px solid #ffffff',
                        boxShadow: isDone
                          ? '0 0 0 1.5px #16a34a'
                          : isCurrent
                            ? '0 0 0 3px #bfdbfe'
                            : '0 0 0 1.5px #cbd5e1',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        fontSize: '10px',
                        fontWeight: 800,
                        color: isDone || isCurrent ? '#ffffff' : '#64748b',
                        zIndex: 2
                      }}
                    >
                      {isDone ? '✓' : isCurrent ? '●' : ''}
                    </div>

                    <div
                      style={{
                        fontSize: '13px',
                        fontWeight: isDone || isCurrent ? 700 : 600,
                        color: isDone || isCurrent ? '#0f172a' : '#64748b'
                      }}
                    >
                      {st.title}
                    </div>
                    <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                      {stageDesc}
                    </div>
                    {stageTime && (
                      <div
                        style={{
                          fontSize: '10.5px',
                          color: isDone ? '#16a34a' : '#2563eb',
                          fontWeight: 600,
                          marginTop: '2px'
                        }}
                      >
                        {stageTime}
                      </div>
                    )}
                  </div>
                );
              })}

              {timelineState.isRejected && (
                <div style={{ position: 'relative', paddingBottom: 0 }}>
                  <div
                    style={{
                      position: 'absolute',
                      left: '-28px',
                      top: '2px',
                      width: '20px',
                      height: '20px',
                      borderRadius: '50%',
                      backgroundColor: '#dc2626',
                      border: '2px solid #ffffff',
                      boxShadow: '0 0 0 3px #fecaca',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      fontSize: '10px',
                      fontWeight: 800,
                      color: '#ffffff',
                      zIndex: 2
                    }}
                  >
                    ✕
                  </div>
                  <div style={{ fontSize: '13px', fontWeight: 700, color: '#991b1b' }}>
                    Rejected
                  </div>
                  <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                    {selectedClaim.rejection?.reason || selectedClaim.status}
                  </div>
                  {(selectedClaim.rejection?.rejectedBy || selectedClaim.rejection?.rejectedAt) && (
                    <div style={{ fontSize: '10.5px', color: '#dc2626', fontWeight: 600, marginTop: '2px' }}>
                      {selectedClaim.rejection?.rejectedBy ? `${selectedClaim.rejection.rejectedBy} • ` : ''}
                      {formatDisplayDateTime(selectedClaim.rejection?.rejectedAt)}
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>

        {showDownloadFormModal && (
          <DownloadClaimFormModal
            claim={selectedClaim}
            linkedTravel={detailLinkedTravel}
            kekaProfile={detailKekaProfile}
            isLoadingProfile={isLoadingDetailKeka}
            onClose={() => setShowDownloadFormModal(false)}
          />
        )}
      </div>
    );
  }

  return (
    <div style={{ maxWidth: '1180px', margin: '0 auto' }}>
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>💳 Submit Expense Claim</div>
          <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
            {linkedTrip
              ? `Linked Trip: ${linkedTrip.ref}${linkedTrip.destination ? ` • ${linkedTrip.destination}` : ''}`
              : 'Create expense claims linked to Approved travel requests'}
          </div>
        </div>
        {onNavigate && (
          <button
            type="button"
            onClick={() => onNavigate('Travel Requests')}
            style={{
              padding: '8px 14px',
              borderRadius: '6px',
              border: '1px solid #cbd5e1',
              backgroundColor: '#ffffff',
              color: '#334155',
              fontWeight: 600,
              fontSize: '13px',
              cursor: 'pointer'
            }}
          >
            ← Back to Travel Requests
          </button>
        )}
      </div>

      {isLoading ? (
        <div style={{ padding: '40px', textAlign: 'center', backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
          Loading expense context...
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
          {/* Non-approved gate */}
          {linkedTrip && !isLinkedTripValidAndApproved && (
            <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', borderRadius: '10px', padding: '20px', color: '#991b1b' }}>
              <h3 style={{ margin: '0 0 6px 0', fontSize: '16px' }}>Expense Creation Not Allowed</h3>
              <p style={{ margin: '0 0 12px 0', fontSize: '13px' }}>
                Travel Request <strong>{linkedTrip.ref}</strong> currently has status{' '}
                <strong>{linkedTrip.status || 'Unknown'}</strong>. Expense claims can only be created
                for requests with status <strong>Approved</strong>.
              </p>
              <button
                type="button"
                onClick={() => {
                  try {
                    sessionStorage.removeItem('active_expense_travel_id');
                  } catch {
                    // ignore
                  }
                  setLinkedTrip(null);
                  if (onNavigate) onNavigate('Travel Requests');
                }}
                style={{
                  padding: '8px 14px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: '#dc2626',
                  color: '#ffffff',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                Return to Travel Requests
              </button>
            </div>
          )}

          {/* No linked trip selected yet */}
          {!linkedTrip && (
            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '24px' }}>
              <h3 style={{ margin: '0 0 8px 0', fontSize: '16px', color: '#0f172a' }}>
                Select an Approved Travel Request
              </h3>
              <p style={{ margin: '0 0 16px 0', fontSize: '13px', color: '#64748b' }}>
                Expense claims must be linked to an Approved travel request. Choose one of your approved trips below or return to Travel Requests.
              </p>
              {approvedTrips.length === 0 ? (
                <div style={{ padding: '20px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px dashed #cbd5e1', textAlign: 'center', fontSize: '13px', color: '#64748b' }}>
                  No Approved travel requests found for {user.displayName || user.email}.
                </div>
              ) : (
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '12px' }}>
                  {approvedTrips.map(t => (
                    <div
                      key={t.id}
                      style={{
                        border: '1px solid #cbd5e1',
                        borderRadius: '8px',
                        padding: '14px',
                        backgroundColor: '#f8fafc',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '6px'
                      }}
                    >
                      <div style={{ fontWeight: 700, color: '#1e3a8a', fontSize: '14px' }}>{t.travelNumber}</div>
                      <div style={{ fontSize: '13px', color: '#0f172a', fontWeight: 600 }}>
                        {t.origin ? `${t.origin} → ${t.destination}` : t.destination}
                      </div>
                      <div style={{ fontSize: '12px', color: '#64748b' }}>Status: {t.status}</div>
                      <button
                        type="button"
                        onClick={() => handleSelectApprovedTrip(t)}
                        style={{
                          marginTop: '6px',
                          padding: '7px 12px',
                          borderRadius: '6px',
                          border: 'none',
                          backgroundColor: '#10b981',
                          color: '#ffffff',
                          fontWeight: 700,
                          fontSize: '12px',
                          cursor: 'pointer'
                        }}
                      >
                        + Add Expense for This Trip
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* Expense Claim Form for Valid Approved Linked Trip */}
          {isLinkedTripValidAndApproved && linkedTrip && (
            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '20px', boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)' }}>
              {/* Linked Travel & Employee Details Banner */}
              <div style={{ backgroundColor: '#eff6ff', border: '1px solid #bfdbfe', borderRadius: '8px', padding: '14px 16px', marginBottom: '16px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', marginBottom: '8px' }}>
                  <div style={{ fontSize: '14.5px', fontWeight: 800, color: '#1e3a8a' }}>
                    Linked Travel Request: {linkedTrip.ref}
                  </div>
                  <span style={{ padding: '3px 10px', borderRadius: '999px', backgroundColor: '#dcfce7', color: '#15803d', fontSize: '11px', fontWeight: 700 }}>
                    {linkedTrip.status}
                  </span>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(185px, 1fr))', gap: '8px 12px', fontSize: '12.5px', color: '#1e293b' }}>
                  <div><strong>Employee:</strong> {linkedTrip.employeeName}</div>
                  <div><strong>Email:</strong> {linkedTrip.employeeEmail}</div>
                  <div><strong>Department:</strong> {linkedTrip.department || 'N/A'}</div>
                  <div><strong>Start Destination:</strong> {linkedTrip.origin || 'N/A'}</div>
                  <div><strong>End Destination:</strong> {linkedTrip.destination || 'N/A'}</div>
                  <div><strong>Trip Type:</strong> {linkedTrip.tripType || 'N/A'}</div>
                  <div><strong>Travel Type:</strong> {linkedTrip.travelType || 'N/A'}</div>
                  {(linkedTrip.departureDate || linkedTrip.returnDate) && (
                    <div>
                      <strong>Trip Dates:</strong>{' '}
                      {[linkedTrip.departureDate, linkedTrip.returnDate].filter(Boolean).join(' to ')}
                    </div>
                  )}
                  <div><strong>Mode of Travel:</strong> {linkedTrip.modeOfTransport || 'N/A'}</div>
                  <div><strong>Class:</strong> {linkedTrip.travelClass || 'N/A'}</div>
                  <div><strong>Currency:</strong> {linkedTrip.currency}</div>
                  <div><strong>Anticipated Amount:</strong> {linkedTrip.currency} {Number(linkedTrip.anticipatedCost || 0).toFixed(2)}</div>
                  <div><strong>Advance Taken:</strong> {linkedTrip.currency} {linkedAdvanceAmount.toFixed(2)}</div>
                </div>
              </div>

              {submitSuccess && (
                <div style={{ backgroundColor: '#dcfce7', border: '1px solid #86efac', color: '#14532d', padding: '14px 18px', borderRadius: '8px', marginBottom: '16px', fontSize: '13px' }}>
                  <strong>Expense Claim Submitted:</strong> {submitSuccess.claimReference} linked to{' '}
                  <strong>{submitSuccess.linkedTravel.travelReference}</strong> ({submitSuccess.linkedTravel.currency}{' '}
                  {submitSuccess.financials.totalClaim.toFixed(2)}).
                </div>
              )}

              {formError && (
                <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', color: '#991b1b', padding: '12px 16px', borderRadius: '8px', marginBottom: '16px', fontSize: '13px', fontWeight: 600 }}>
                  {formError}
                </div>
              )}

              <form onSubmit={handleSubmitClaim}>
                {/* Two-panel Add Expense Entry Section matching wireframe */}
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '16px', marginBottom: '16px', alignItems: 'stretch', overflow: 'visible' }}>
                  {/* Left Panel: Attach bill(s) for this entry */}
                  <div
                    style={{
                      flex: '0.9 1 280px',
                      minWidth: 0,
                      backgroundColor: '#f8fafc',
                      padding: '14px',
                      borderRadius: '8px',
                      border: '1px solid #e2e8f0',
                      display: 'flex',
                      flexDirection: 'column'
                    }}
                  >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '8px' }}>
                      📎 Attach bill(s) for this entry
                    </div>
                    <div
                      onDragOver={e => {
                        e.preventDefault();
                      }}
                      onDrop={e => {
                        e.preventDefault();
                        if (categoryKey === 'perdiem' && foodType === 'Per Diem') return;
                        const dropped = e.dataTransfer?.files ? Array.prototype.slice.call(e.dataTransfer.files) : [];
                        if (dropped.length > 0) setItemBillFiles(prev => [...prev, ...dropped]);
                      }}
                      style={{
                        border: '2px dashed #cbd5e1',
                        borderRadius: '8px',
                        padding: '18px 14px',
                        textAlign: 'center',
                        backgroundColor: '#ffffff',
                        flex: '1 1 auto',
                        display: 'flex',
                        flexDirection: 'column',
                        justifyContent: 'center',
                        gap: '8px'
                      }}
                    >
                      <div style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>
                        {(categoryKey === 'accommodation' && accommodationType === 'Accommodation with Bill') ||
                        (categoryKey === 'perdiem' && foodType === 'Food with Bill') ? (
                          <span>
                            Attach supporting bill(s) <span style={{ color: '#dc2626' }}>*</span>
                          </span>
                        ) : categoryKey === 'perdiem' && foodType === 'Per Diem' ? (
                          'No bill required for Per Diem'
                        ) : (
                          'Drop receipt or choose file(s)'
                        )}
                      </div>
                      <div style={{ fontSize: '11px', color: '#64748b' }}>
                        {categoryKey === 'accommodation' && (accommodationType === 'Guest House' || accommodationType === 'Own Accommodation')
                          ? 'Optional for Guest House / Own Accommodation'
                          : 'Each entry keeps its own bill(s) (.pdf, .jpg, .png)'}
                      </div>
                      <input
                        key={`entry-bill-${billInputKey}`}
                        type="file"
                        multiple
                        accept=".pdf,.jpg,.jpeg,.png"
                        disabled={categoryKey === 'perdiem' && foodType === 'Per Diem'}
                        onChange={e => {
                          const files = e.target.files ? Array.prototype.slice.call(e.target.files) : [];
                          setItemBillFiles(files);
                        }}
                        style={{
                          width: '100%',
                          fontSize: '12px',
                          padding: '6px',
                          border: '1px solid #cbd5e1',
                          borderRadius: '6px',
                          backgroundColor: categoryKey === 'perdiem' && foodType === 'Per Diem' ? '#f1f5f9' : '#ffffff',
                          boxSizing: 'border-box'
                        }}
                      />
                      {itemBillFiles.length > 0 && (
                        <div style={{ textAlign: 'left', marginTop: '4px', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                          {itemBillFiles.map((f, idx) => (
                            <div
                              key={`${f.name}-${idx}`}
                              style={{
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                gap: '8px',
                                fontSize: '11.5px',
                                color: '#1e293b',
                                backgroundColor: '#f1f5f9',
                                padding: '4px 8px',
                                borderRadius: '4px'
                              }}
                            >
                              <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{f.name}</span>
                              <button
                                type="button"
                                onClick={() => setItemBillFiles(prev => prev.filter((_, i) => i !== idx))}
                                style={{ border: 'none', background: 'none', color: '#dc2626', fontWeight: 700, cursor: 'pointer', padding: 0 }}
                              >
                                ×
                              </button>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Right Panel: Category & Dynamic Fields */}
                  <div
                    style={{
                      flex: '1.35 1 400px',
                      minWidth: 0,
                      backgroundColor: '#f8fafc',
                      padding: '14px',
                      borderRadius: '8px',
                      border: '1px solid #e2e8f0',
                      overflow: 'visible'
                    }}
                  >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '8px' }}>
                      📝 Category &amp; Dynamic Fields
                    </div>

                    {/* Top Row: Category + Amount */}
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '10px', marginBottom: '10px' }}>
                      <div>
                        <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                          Expense Category *
                        </label>
                        <select
                          value={categoryKey}
                          onChange={e => handleCategoryChange(e.target.value as ExpenseCategoryKey)}
                          className={styles.input}
                          style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                        >
                          {EXPENSE_CATEGORIES.map(c => (
                            <option key={c.key} value={c.key}>
                              {c.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        {categoryKey === 'perdiem' && foodType === 'Per Diem' ? (
                          <>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                              Approved Amount ({linkedTrip.currency}) ({PER_DIEM_RATE}/day)
                            </label>
                            <input
                              type="text"
                              readOnly
                              value={perDiemDays > 0 ? perDiemAmount.toFixed(2) : PER_DIEM_RATE.toFixed(2)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px', backgroundColor: '#f1f5f9', color: '#0f172a', fontWeight: 700, cursor: 'not-allowed' }}
                            />
                          </>
                        ) : (
                          <>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                              {categoryKey === 'accommodation' &&
                              (accommodationType === 'Guest House' || accommodationType === 'Own Accommodation')
                                ? `Amount (${linkedTrip.currency}) (May be 0)`
                                : `Amount (${linkedTrip.currency}) *`}
                            </label>
                            <input
                              type="number"
                              min={
                                categoryKey === 'accommodation' &&
                                (accommodationType === 'Guest House' || accommodationType === 'Own Accommodation')
                                  ? '0'
                                  : '0.01'
                              }
                              step="0.01"
                              value={amountInput}
                              onChange={e => setAmountInput(e.target.value)}
                              placeholder="0.00"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </>
                        )}
                      </div>
                    </div>

                    {/* Dynamic Category-Specific Fields */}
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '10px', marginBottom: '12px' }}>
                      {categoryKey === 'travel' && (
                        <>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Travel Date *</label>
                            <input
                              type="date"
                              value={expenseDate}
                              onChange={e => setExpenseDate(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Mode of Travel *</label>
                            <select
                              value={travelMode}
                              onChange={e => {
                                const nextMode = e.target.value;
                                setTravelMode(nextMode);
                                const classes = getClassesForTravelMode(nextMode);
                                setTravelClass(classes[0] || '');
                              }}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              {TRAVEL_MODES.map(m => (
                                <option key={m} value={m}>
                                  {m}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Class *</label>
                            <select
                              value={travelClass}
                              onChange={e => setTravelClass(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              {getClassesForTravelMode(travelMode).map(cls => (
                                <option key={cls} value={cls}>
                                  {cls}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Origin *</label>
                            <LocationAutocomplete
                              value={fromLocationInput}
                              onChange={setFromLocationInput}
                              placeholder="e.g., Kochi"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Destination *</label>
                            <LocationAutocomplete
                              value={toLocationInput}
                              onChange={setToLocationInput}
                              placeholder="e.g., Bengaluru"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Merchant / Airline / Operator</label>
                            <input
                              type="text"
                              value={merchantInput}
                              onChange={e => setMerchantInput(e.target.value)}
                              placeholder="e.g., IndiGo Airlines, KSRTC"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                              Invoice # {itemBillFiles.length > 0 ? '*' : ''}
                            </label>
                            <input
                              type="text"
                              value={invoiceNumber}
                              onChange={e => setInvoiceNumber(e.target.value)}
                              placeholder={itemBillFiles.length > 0 ? 'Required when bill is uploaded' : 'Optional if no bill'}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                        </>
                      )}

                      {categoryKey === 'local' && (
                        <>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Date *</label>
                            <input
                              type="date"
                              value={expenseDate}
                              onChange={e => setExpenseDate(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Local Mode *</label>
                            <select
                              value={localMode}
                              onChange={e => setLocalMode(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              {LOCAL_MODES.map(m => (
                                <option key={m} value={m}>
                                  {m}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>From *</label>
                            <input
                              type="text"
                              value={fromLocationInput}
                              onChange={e => setFromLocationInput(e.target.value)}
                              placeholder="e.g., Airport"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>To *</label>
                            <input
                              type="text"
                              value={toLocationInput}
                              onChange={e => setToLocationInput(e.target.value)}
                              placeholder="e.g., Office"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Merchant / Provider</label>
                            <input
                              type="text"
                              value={merchantInput}
                              onChange={e => setMerchantInput(e.target.value)}
                              placeholder="e.g., Uber, Ola, Metro"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                              Invoice # {itemBillFiles.length > 0 ? '*' : ''}
                            </label>
                            <input
                              type="text"
                              value={invoiceNumber}
                              onChange={e => setInvoiceNumber(e.target.value)}
                              placeholder={itemBillFiles.length > 0 ? 'Required when bill is uploaded' : 'Optional if no bill'}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                        </>
                      )}

                      {categoryKey === 'accommodation' && (
                        <>
                          <div style={{ gridColumn: accommodationType ? undefined : '1 / -1' }}>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Accommodation Type *</label>
                            <select
                              value={accommodationType}
                              onChange={e => {
                                setFormError(null);
                                setAccommodationType(e.target.value as AccommodationType | '');
                                clearSubTypeFields(true);
                              }}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              <option value="">Select Type</option>
                              {ACCOMMODATION_TYPES.map(t => (
                                <option key={t} value={t}>
                                  {t}
                                </option>
                              ))}
                            </select>
                          </div>

                          {accommodationType && (
                            <>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Check-in *</label>
                                <input
                                  type="date"
                                  value={checkInDate}
                                  min={tripStartIso || undefined}
                                  max={tripEndIso || undefined}
                                  onChange={e => {
                                    const val = e.target.value;
                                    setCheckInDate(val);
                                    if (checkOutDate && val && checkOutDate < val) {
                                      setCheckOutDate('');
                                    }
                                  }}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Check-out *</label>
                                <input
                                  type="date"
                                  value={checkOutDate}
                                  min={checkInDate || tripStartIso || undefined}
                                  max={tripEndIso || undefined}
                                  onChange={e => setCheckOutDate(e.target.value)}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              {accommodationType === 'Accommodation with Bill' ? (
                                <>
                                  <div>
                                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Hotel *</label>
                                    <input
                                      type="text"
                                      value={hotelInput}
                                      onChange={e => setHotelInput(e.target.value)}
                                      placeholder="Enter hotel name"
                                      className={styles.input}
                                      style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                    />
                                  </div>
                                  <div>
                                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Invoice # *</label>
                                    <input
                                      type="text"
                                      value={invoiceNumber}
                                      onChange={e => setInvoiceNumber(e.target.value)}
                                      placeholder="Required"
                                      className={styles.input}
                                      style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                    />
                                  </div>
                                </>
                              ) : (
                                <div>
                                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Location *</label>
                                  <LocationAutocomplete
                                    value={locationInput}
                                    onChange={setLocationInput}
                                    placeholder="Enter location"
                                    className={styles.input}
                                    style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                  />
                                </div>
                              )}
                            </>
                          )}
                        </>
                      )}

                      {categoryKey === 'perdiem' && (
                        <>
                          <div style={{ gridColumn: foodType ? undefined : '1 / -1' }}>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Food Type *</label>
                            <select
                              value={foodType}
                              onChange={e => {
                                setFormError(null);
                                setFoodType(e.target.value as FoodType | '');
                                clearSubTypeFields(true);
                              }}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              <option value="">Select Type</option>
                              {FOOD_TYPES.map(t => (
                                <option key={t} value={t}>
                                  {t}
                                </option>
                              ))}
                            </select>
                          </div>

                          {foodType === 'Per Diem' && (
                            <>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Start Date *</label>
                                <input
                                  type="date"
                                  value={foodStartDate}
                                  min={tripStartIso || undefined}
                                  max={tripEndIso || undefined}
                                  onChange={e => {
                                    const val = e.target.value;
                                    setFoodStartDate(val);
                                    if (foodEndDate && val && foodEndDate < val) {
                                      setFoodEndDate('');
                                    }
                                  }}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>End Date *</label>
                                <input
                                  type="date"
                                  value={foodEndDate}
                                  min={foodStartDate || tripStartIso || undefined}
                                  max={tripEndIso || undefined}
                                  onChange={e => setFoodEndDate(e.target.value)}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  Days (Inclusive)
                                </label>
                                <input
                                  type="text"
                                  readOnly
                                  value={perDiemDays > 0 ? String(perDiemDays) : '0'}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px', backgroundColor: '#f1f5f9', color: '#0f172a', fontWeight: 600 }}
                                />
                              </div>
                            </>
                          )}

                          {foodType === 'Food with Bill' && (
                            <>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Bill Date *</label>
                                <input
                                  type="date"
                                  value={billDate}
                                  min={tripStartIso || undefined}
                                  max={tripEndIso || undefined}
                                  onChange={e => setBillDate(e.target.value)}
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Restaurant *</label>
                                <input
                                  type="text"
                                  value={restaurantInput}
                                  onChange={e => setRestaurantInput(e.target.value)}
                                  placeholder="Enter restaurant name"
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Invoice # *</label>
                                <input
                                  type="text"
                                  value={invoiceNumber}
                                  onChange={e => setInvoiceNumber(e.target.value)}
                                  placeholder="Required"
                                  className={styles.input}
                                  style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                                />
                              </div>
                            </>
                          )}
                        </>
                      )}

                      {categoryKey === 'other' && (
                        <>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Date *</label>
                            <input
                              type="date"
                              value={expenseDate}
                              onChange={e => setExpenseDate(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Type *</label>
                            <select
                              value={otherExpenseType}
                              onChange={e => setOtherExpenseType(e.target.value)}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            >
                              {OTHER_EXPENSE_TYPES.map(t => (
                                <option key={t} value={t}>
                                  {t}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Merchant / Vendor</label>
                            <input
                              type="text"
                              value={merchantInput}
                              onChange={e => setMerchantInput(e.target.value)}
                              placeholder="Enter merchant or vendor"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                              Invoice # {itemBillFiles.length > 0 ? '*' : ''}
                            </label>
                            <input
                              type="text"
                              value={invoiceNumber}
                              onChange={e => setInvoiceNumber(e.target.value)}
                              placeholder={itemBillFiles.length > 0 ? 'Required when bill is uploaded' : 'Optional if no bill'}
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                          <div style={{ gridColumn: '1 / -1' }}>
                            <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Description *</label>
                            <input
                              type="text"
                              value={detailsInput}
                              onChange={e => setDetailsInput(e.target.value)}
                              placeholder="Enter expense description"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '8px 10px', fontSize: '13px' }}
                            />
                          </div>
                        </>
                      )}
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                      <button
                        type="button"
                        onClick={handleAddLineItem}
                        style={{
                          padding: '8px 16px',
                          borderRadius: '6px',
                          border: 'none',
                          backgroundColor: editingItemId ? '#0f766e' : '#2563eb',
                          color: '#ffffff',
                          fontWeight: 600,
                          fontSize: '13px',
                          cursor: 'pointer'
                        }}
                      >
                        {editingItemId ? 'Update Expense Entry' : '+ Add Expense to Claim'}
                      </button>
                      {editingItemId && (
                        <button
                          type="button"
                          onClick={handleCancelEdit}
                          style={{
                            padding: '8px 14px',
                            borderRadius: '6px',
                            border: '1px solid #cbd5e1',
                            backgroundColor: '#ffffff',
                            color: '#334155',
                            fontWeight: 600,
                            fontSize: '13px',
                            cursor: 'pointer'
                          }}
                        >
                          Cancel Edit
                        </button>
                      )}
                    </div>
                  </div>
                </div>

                {/* Draft Table + Totals & Submit */}
                <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', overflow: 'hidden' }}>
                  <div
                    style={{
                      padding: '12px 16px',
                      backgroundColor: '#f8fafc',
                      borderBottom: '1px solid #e2e8f0',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      flexWrap: 'wrap',
                      gap: '10px'
                    }}
                  >
                    <strong style={{ fontSize: '13.5px', color: '#0f172a' }}>
                      Expense Items in Draft ({items.length})
                    </strong>
                    <div style={{ fontSize: '12.5px', display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap', color: '#334155' }}>
                      <span>
                        Total: <strong style={{ color: '#0f172a' }}>{linkedTrip.currency} {totalClaimAmount.toFixed(2)}</strong>
                      </span>
                      <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                        Advance: {linkedTrip.currency}
                        <input
                          type="text"
                          readOnly
                          aria-label="Advance from linked trip"
                          value={linkedAdvanceAmount.toFixed(2)}
                          style={{
                            width: '76px',
                            padding: '2px 6px',
                            border: '1px solid #cbd5e1',
                            borderRadius: '4px',
                            backgroundColor: '#f1f5f9',
                            color: '#0f172a',
                            fontWeight: 600,
                            fontSize: '12px'
                          }}
                        />
                      </span>
                      <span>
                        Net:{' '}
                        {netPayableAmount < 0 ? (
                          <strong style={{ color: '#b91c1c' }}>
                            -{linkedTrip.currency} {Math.abs(netPayableAmount).toFixed(2)} (to be returned)
                          </strong>
                        ) : (
                          <strong style={{ color: '#2563eb' }}>
                            {linkedTrip.currency} {netPayableAmount.toFixed(2)}
                          </strong>
                        )}
                      </span>
                      <button
                        type="submit"
                        disabled={isSubmitting}
                        style={{
                          backgroundColor: '#16a34a',
                          color: '#ffffff',
                          border: 'none',
                          padding: '7px 14px',
                          borderRadius: '6px',
                          cursor: isSubmitting ? 'not-allowed' : 'pointer',
                          fontWeight: 600,
                          fontSize: '12px',
                          opacity: isSubmitting ? 0.7 : 1
                        }}
                      >
                        {isSubmitting ? 'Submitting...' : 'Submit Expense Claim → Travel Desk'}
                      </button>
                    </div>
                  </div>

                  <div style={{ overflowX: 'auto' }}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th>Expense Type</th>
                          <th>Details</th>
                          <th>Merchant</th>
                          <th>Date</th>
                          <th>Bill</th>
                          <th>Amount</th>
                          <th>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {items.length === 0 ? (
                          <tr>
                            <td colSpan={7} style={{ textAlign: 'center', color: '#64748b', fontSize: '13px', padding: '20px' }}>
                              No expense items added yet. Use the form above to add entries to your claim.
                            </td>
                          </tr>
                        ) : (
                          items.map(it => {
                            const meta = it.meta || {};
                            const entryFiles = entryBillsByItemId[it.id] || [];
                            const billLabel =
                              entryFiles.length > 0
                                ? entryFiles.map(f => f.name).join(', ')
                                : meta.billFile || 'No bill';
                            const merchantLabel =
                              meta.merchant || meta.hotel || meta.restaurant || meta.location || meta.mode || '-';
                            const dateLabel =
                              meta.checkIn && meta.checkOut
                                ? `${meta.checkIn} to ${meta.checkOut}`
                                : meta.startDate && meta.endDate
                                ? `${meta.startDate} to ${meta.endDate}`
                                : it.date || '-';

                            return (
                              <tr key={it.id}>
                                <td>
                                  <strong>{it.category}</strong>
                                  {meta.type && it.categoryKey !== 'other' && (
                                    <div style={{ fontSize: '11px', color: '#475569', marginTop: '2px' }}>{meta.type}</div>
                                  )}
                                </td>
                                <td>{it.details}</td>
                                <td>{merchantLabel}</td>
                                <td>{dateLabel}</td>
                                <td style={{ fontSize: '12px', color: entryFiles.length > 0 ? '#0f172a' : '#64748b' }}>
                                  {billLabel}
                                </td>
                                <td>
                                  <strong>{linkedTrip.currency} {it.amount.toFixed(2)}</strong>
                                </td>
                                <td>
                                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                    <button
                                      type="button"
                                      onClick={() => handleEditDraftItem(it)}
                                      style={{
                                        backgroundColor: '#2563eb',
                                        color: '#ffffff',
                                        border: 'none',
                                        padding: '5px 10px',
                                        borderRadius: '6px',
                                        cursor: 'pointer',
                                        fontWeight: 600,
                                        fontSize: '12px'
                                      }}
                                    >
                                      Edit
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => handleRemoveDraftItem(it.id)}
                                      style={{
                                        backgroundColor: '#dc2626',
                                        color: '#ffffff',
                                        border: 'none',
                                        padding: '5px 10px',
                                        borderRadius: '6px',
                                        cursor: 'pointer',
                                        fontWeight: 600,
                                        fontSize: '12px'
                                      }}
                                    >
                                      Remove
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </form>
            </div>
          )}

          {/* End User's Existing Claims List */}
          <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '20px' }}>
            <h3 style={{ margin: '0 0 12px 0', fontSize: '16px', fontWeight: 700, color: '#0f172a' }}>
              My Expense Claims ({myClaims.length})
            </h3>
            {myClaims.length === 0 ? (
              <div style={{ fontSize: '13px', color: '#64748b' }}>No expense claims submitted yet.</div>
            ) : (
              <div style={{ overflowX: 'auto' }}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>Claim Reference</th>
                      <th>Travel #</th>
                      <th>Destination</th>
                      <th>Total Amount</th>
                      <th>Status</th>
                      <th style={{ textAlign: 'right' }}>Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {myClaims.map(c => {
                      const stStyle = getExpenseStatusBadgeStyle(c.status);
                      return (
                        <tr
                          key={c.claimReference || String(c.id)}
                          onClick={() => openClaimDetail(c)}
                          style={{ cursor: 'pointer' }}
                        >
                          <td style={{ fontWeight: 700, color: '#1e3a8a' }}>{c.claimReference}</td>
                          <td>{c.linkedTravel?.travelReference || c.travelNumber || '-'}</td>
                          <td>{c.linkedTravel?.destination || '-'}</td>
                          <td style={{ fontWeight: 700 }}>
                            {(c.financials?.currency || c.linkedTravel?.currency || 'INR')}{' '}
                            {Number(c.financials?.totalClaim || c.totalAmount || 0).toFixed(2)}
                          </td>
                          <td>
                            <span
                              style={{
                                display: 'inline-block',
                                padding: '3px 10px',
                                borderRadius: '12px',
                                fontSize: '11px',
                                fontWeight: 700,
                                backgroundColor: stStyle.bg,
                                color: stStyle.color,
                                border: `1px solid ${stStyle.border}`,
                                whiteSpace: 'nowrap'
                              }}
                            >
                              {c.status}
                            </span>
                          </td>
                          <td style={{ textAlign: 'right' }}>
                            <button
                              type="button"
                              onClick={ev => {
                                ev.stopPropagation();
                                openClaimDetail(c);
                              }}
                              style={{
                                padding: '5px 11px',
                                borderRadius: '6px',
                                border: '1px solid #cbd5e1',
                                backgroundColor: '#f1f5f9',
                                color: '#334155',
                                fontWeight: 600,
                                fontSize: '12px',
                                cursor: 'pointer'
                              }}
                            >
                              View Details
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}

      {showSubmitConfirm && linkedTrip && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.6)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000,
            padding: '16px'
          }}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-label="Confirm Expense Claim Submission"
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #cbd5e1',
              width: '100%',
              maxWidth: '480px',
              padding: '22px',
              boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.15)'
            }}
          >
            <h3 style={{ margin: '0 0 8px 0', fontSize: '17px', fontWeight: 700, color: '#0f172a' }}>
              Confirm Expense Claim Submission
            </h3>
            <p style={{ margin: '0 0 12px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
              Please review the claim summary below before submitting to Travel Desk.
            </p>
            <div
              style={{
                backgroundColor: '#f8fafc',
                border: '1px solid #e2e8f0',
                borderRadius: '8px',
                padding: '12px 14px',
                marginBottom: '14px',
                fontSize: '12.5px',
                color: '#1e293b',
                display: 'grid',
                gridTemplateColumns: '1fr 1fr',
                gap: '6px 12px'
              }}
            >
              <div><strong>Travel Request:</strong> {linkedTrip.ref}</div>
              <div><strong>Items:</strong> {items.length}</div>
              <div style={{ gridColumn: '1 / -1' }}>
                <strong>Route:</strong> {linkedTrip.origin || 'N/A'} → {linkedTrip.destination || 'N/A'}
              </div>
              <div><strong>Total Claim:</strong> {linkedTrip.currency} {totalClaimAmount.toFixed(2)}</div>
              <div><strong>Advance:</strong> {linkedTrip.currency} {linkedAdvanceAmount.toFixed(2)}</div>
              <div style={{ gridColumn: '1 / -1', borderTop: '1px solid #e2e8f0', paddingTop: '6px', marginTop: '2px' }}>
                <strong>{netPayableAmount < 0 ? 'To Be Returned:' : 'Net Payable:'}</strong>{' '}
                <span style={{ color: netPayableAmount < 0 ? '#b91c1c' : '#2563eb', fontWeight: 700 }}>
                  {netPayableAmount < 0 ? '-' : ''}
                  {linkedTrip.currency} {Math.abs(netPayableAmount).toFixed(2)}
                </span>
              </div>
            </div>
            <div style={{ marginBottom: '18px' }}>
              <label
                htmlFor="expense-claim-summary-input"
                style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '5px' }}
              >
                Short Claim Summary (Optional)
              </label>
              <textarea
                id="expense-claim-summary-input"
                rows={2}
                maxLength={200}
                value={claimSummaryInput}
                disabled={isSubmitting}
                onChange={e => setClaimSummaryInput(e.target.value)}
                placeholder="Enter a brief summary for this expense claim..."
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '8px 10px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '13px',
                  fontFamily: 'inherit',
                  resize: 'vertical'
                }}
              />
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              <button
                type="button"
                disabled={isSubmitting}
                onClick={() => setShowSubmitConfirm(false)}
                style={{
                  backgroundColor: '#ffffff',
                  color: '#0f172a',
                  border: '1px solid #cbd5e1',
                  padding: '8px 14px',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: isSubmitting ? 'not-allowed' : 'pointer'
                }}
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={isSubmitting}
                onClick={() => {
                  performSubmitClaim().catch(console.error);
                }}
                style={{
                  backgroundColor: '#16a34a',
                  color: '#ffffff',
                  border: 'none',
                  padding: '8px 16px',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: isSubmitting ? 'not-allowed' : 'pointer',
                  opacity: isSubmitting ? 0.7 : 1
                }}
              >
                {isSubmitting ? 'Submitting...' : 'Confirm & Submit'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
