import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { HRTravelModule } from './Travel/hr/HRTravelModule';
import { FinanceTravelModule } from './Travel/finance/FinanceTravelModule';
import { TravelSPService, ITravelRequest, IProjectData } from '../../services/TravelSPService';
import { KekaService, IKekaEmployee } from '../../services/KekaService';
import { ExpenseService, IExpensePayload } from '../../services/ExpenseService';
import { ExpenseSPService } from '../../services/ExpenseSPService';
import { LocationAutocomplete } from './LocationAutocomplete';
import styles from '../wireframe.module.scss';

export interface ITravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

type ViewState = 'list' | 'create' | 'detail';

interface IToastItem {
  id: number;
  message: string;
  type: 'success' | 'error' | 'info';
}

interface ITransactionEntry {
  id: string | number;
  status: string;
  comments?: string;
  author: string;
  created: string;
}

const TRAVEL_TYPES = ['Business', 'Deputation'] as const;
const TRIP_TYPES = ['Domestic', 'International'] as const;
const TRANSPORT_MODES = ['Flight', 'Train', 'Bus', 'Cab'] as const;
const FOREX_CURRENCIES = ['USD', 'EUR', 'GBP', 'AED', 'SGD', 'JPY', 'AUD'] as const;

const getTransportClasses = (mode: string): string[] => {
  switch (mode) {
    case 'Flight':
      return ['Economy', 'Business Class'];
    case 'Train':
      return ['AC Sleeper', 'Sleeper'];
    case 'Bus':
      return ['AC Sleeper', 'Sleeper', 'Semi-Sleeper'];
    case 'Cab':
      return ['Sedan', 'SUV', 'Hatchback'];
    default:
      return ['Economy'];
  }
};

/**
 * Returns local calendar date formatted as YYYY-MM-DD (IST-safe, avoids UTC shift).
 */
const getTodayLocalDateStr = (): string => {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1);
  const d = String(now.getDate());
  return `${y}-${m.length < 2 ? '0' + m : m}-${d.length < 2 ? '0' + d : d}`;
};

/**
 * Determines whether a travel request has reached final Approved status eligible for expense claims.
 * Intermediate approvals (Reporting Manager, Finance, Admin) do not unlock expense creation.
 */
export const isTravelApprovedForExpense = (status?: string): boolean => {
  const s = (status || '').toLowerCase().trim();
  return (
    s === 'approved' ||
    s === 'md approved' ||
    s === 'booked' ||
    s === 'tickets booked' ||
    s === 'completed' ||
    s === 'travel completed'
  );
};

const isTravelTerminalStatus = (status?: string): boolean => {
  const s = (status || '').toLowerCase().trim();
  return s.indexOf('cancel') !== -1 || s.indexOf('reject') !== -1;
};

const getStatusBadgeStyle = (status?: string): { bg: string; color: string; border: string } => {
  const s = (status || '').toLowerCase().trim();
  if (s.indexOf('cancel') !== -1 || s.indexOf('reject') !== -1) {
    return { bg: '#fee2e2', color: '#b91c1c', border: '#fca5a5' };
  }
  if (isTravelApprovedForExpense(status)) {
    return { bg: '#dcfce7', color: '#15803d', border: '#86efac' };
  }
  if (s.indexOf('approved') !== -1) {
    return { bg: '#dbeafe', color: '#1d4ed8', border: '#93c5fd' };
  }
  return { bg: '#fef3c7', color: '#92400e', border: '#fcd34d' };
};

const parseTransactionTimestamp = (dateStr?: string): number => {
  if (!dateStr) return 0;
  // Support "DD/MM/YYYY, HH:MM:SS" produced by toLocaleString('en-GB')
  const gbMatch = dateStr.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:,?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (gbMatch) {
    const day = parseInt(gbMatch[1], 10);
    const month = parseInt(gbMatch[2], 10) - 1;
    const year = parseInt(gbMatch[3], 10);
    const hour = gbMatch[4] ? parseInt(gbMatch[4], 10) : 0;
    const min = gbMatch[5] ? parseInt(gbMatch[5], 10) : 0;
    const sec = gbMatch[6] ? parseInt(gbMatch[6], 10) : 0;
    return new Date(year, month, day, hour, min, sec).getTime();
  }
  const parsed = Date.parse(dateStr);
  return isNaN(parsed) ? 0 : parsed;
};

const sortTransactionsChronologically = (txs: ITransactionEntry[]): ITransactionEntry[] => {
  // getTravelTransactions returns newest-first; reverse first so equal timestamps preserve chronological order
  const copy = [...txs].reverse();
  return copy.sort((a, b) => {
    const ta = parseTransactionTimestamp(a.created);
    const tb = parseTransactionTimestamp(b.created);
    if (ta && tb && ta !== tb) return ta - tb;
    return 0;
  });
};

const isUserAuthorizedForRequest = (req: ITravelRequest, user: IUserInfo): boolean => {
  if (!req) return false;
  const userEmail = (user.email || '').toLowerCase().trim();
  const userName = (user.displayName || '').toLowerCase().trim();
  if (!userEmail && !userName) return true;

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

const doesClaimMatchTravel = (claim: IExpensePayload, travel: ITravelRequest): boolean => {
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

export const EndUserTravelModule: React.FC<ITravelModuleProps> = ({ user, context, onNavigate }) => {
  const travelSPService = React.useMemo(() => new TravelSPService(context), [context]);
  const expenseSPService = React.useMemo(() => new ExpenseSPService(context), [context]);
  const kekaService = React.useMemo(() => new KekaService(context), [context]);

  const [viewState, setViewState] = React.useState<ViewState>('list');
  const [requests, setRequests] = React.useState<ITravelRequest[]>([]);
  const [expenseClaims, setExpenseClaims] = React.useState<IExpensePayload[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [loadError, setLoadError] = React.useState<string | null>(null);

  // List filters
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('ALL');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  // Employee & Project Master Data for Form
  const [kekaProfile, setKekaProfile] = React.useState<IKekaEmployee | null>(null);
  const [projects, setProjects] = React.useState<IProjectData[]>([]);

  // Form fields
  const [requestedBy, setRequestedBy] = React.useState<string>(user.displayName || '');
  const [employeeId, setEmployeeId] = React.useState<string>('');
  const [designation, setDesignation] = React.useState<string>('');
  const [department, setDepartment] = React.useState<string>(user.department || '');
  const [businessUnit, setBusinessUnit] = React.useState<string>('');
  const [reportingManager, setReportingManager] = React.useState<string>('');
  const [du, setDu] = React.useState<string>('');
  const [projectName, setProjectName] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('');
  const [subproject, setSubproject] = React.useState<string>('');

  const [travelType, setTravelType] = React.useState<string>('');
  const [tripType, setTripType] = React.useState<'Domestic' | 'International'>('Domestic');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  const [travelClass, setTravelClass] = React.useState<string>('Economy');
  const [origin, setOrigin] = React.useState<string>('');
  const [destination, setDestination] = React.useState<string>('');
  const [departureDate, setDepartureDate] = React.useState<string>('');
  const [returnDate, setReturnDate] = React.useState<string>('');
  const [purpose, setPurpose] = React.useState<string>('');
  const [travelArrangedByCompany, setTravelArrangedByCompany] = React.useState<boolean>(true);
  const [accommodationArrangedByCompany, setAccommodationArrangedByCompany] = React.useState<boolean>(false);
  const [travelAdvanceRequired, setTravelAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  const [attachedFiles, setAttachedFiles] = React.useState<File[]>([]);
  const [formErrors, setFormErrors] = React.useState<string[]>([]);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);

  // Detail view state
  const [selectedTravel, setSelectedTravel] = React.useState<ITravelRequest | null>(null);
  const [isLoadingDetail, setIsLoadingDetail] = React.useState<boolean>(false);
  const [detailError, setDetailError] = React.useState<string | null>(null);
  const [transactions, setTransactions] = React.useState<ITransactionEntry[]>([]);
  const [conversations, setConversations] = React.useState<Array<{ id: number; comment: string; author: string; created: string }>>([]);
  const [attachments, setAttachments] = React.useState<Array<{ FileName: string; ServerRelativeUrl: string }>>([]);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isPostingComment, setIsPostingComment] = React.useState<boolean>(false);

  // Cancel confirmation modal state
  const [cancelTarget, setCancelTarget] = React.useState<ITravelRequest | null>(null);
  const [cancelReason, setCancelReason] = React.useState<string>('');
  const [isCancelling, setIsCancelling] = React.useState<boolean>(false);
  const [expenseCheckError, setExpenseCheckError] = React.useState<string | null>(null);

  // Toasts
  const [toasts, setToasts] = React.useState<IToastItem[]>([]);
  const addToast = React.useCallback((message: string, type: 'success' | 'error' | 'info'): void => {
    const id = Date.now() + Math.floor(Math.random() * 1000);
    setToasts(prev => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4500);
  }, []);

  const refreshClaims = React.useCallback(async (throwOnError: boolean = false): Promise<IExpensePayload[]> => {
    const localClaims = ExpenseService.getAllExpenseClaims();
    try {
      const [spClaims] = await Promise.all([
        expenseSPService.getExpenseClaims(),
        travelSPService.verifySharePointExpenseList()
      ]);
      setExpenseCheckError(null);
      const merged = [...localClaims];
      spClaims.forEach((sc: IExpensePayload) => {
        const exists = merged.some(
          lc =>
            (sc.claimReference && lc.claimReference === sc.claimReference) ||
            (sc.id && lc.id && String(lc.id) === String(sc.id))
        );
        if (!exists) merged.push(sc);
      });
      setExpenseClaims(merged);
      return merged;
    } catch (err: any) {
      const msg =
        err?.message ||
        'Unable to verify SharePoint expense claims. Cancellation is blocked until expense status can be verified.';
      setExpenseCheckError(msg);
      setExpenseClaims(localClaims);
      if (throwOnError) {
        throw new Error(msg);
      }
      return localClaims;
    }
  }, [expenseSPService, travelSPService]);

  const loadRequests = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setLoadError(null);
    try {
      // End User task: strictly enforce own-request filtering via isElevated = false
      const [travelList] = await Promise.all([
        travelSPService.getTravelRequests(user.email, false),
        refreshClaims()
      ]);
      const authorized = travelList.filter(r => isUserAuthorizedForRequest(r, user));
      setRequests(authorized);
    } catch (err: any) {
      const msg = err?.message || 'Failed to load travel requests.';
      setLoadError(msg);
      addToast(msg, 'error');
    } finally {
      setIsLoading(false);
    }
  }, [travelSPService, refreshClaims, user, addToast]);

  React.useEffect(() => {
    loadRequests().catch(console.error);
  }, [loadRequests]);

  const loadMasterData = React.useCallback(async (): Promise<void> => {
    const isLocalDev = typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
    console.log('[PROFILE] loadMasterData running:', {
      userEmail: user.email,
      userDisplayName: user.displayName,
      userDepartment: user.department,
      userRole: user.role,
      isLocalDevDummyAuth: isLocalDev,
      hasContext: Boolean(context),
      hasMsGraphClientFactory: Boolean(context && context.msGraphClientFactory)
    });

    try {
      const [emp, projList] = await Promise.all([
        kekaService.getEmployeeProfile(user.email).catch((err) => {
          console.warn('[PROFILE] kekaService.getEmployeeProfile threw:', err);
          return null;
        }),
        travelSPService.getProjectDataList().catch(() => [])
      ]);
      console.log('[PROFILE] kekaService.getEmployeeProfile returned:', emp);
      if (emp) {
        setKekaProfile(emp);
        setRequestedBy(prev =>
          (emp.displayName && emp.displayName !== 'Current User' ? emp.displayName : '') ||
          prev ||
          user.displayName ||
          ''
        );
        setEmployeeId(prev => emp.employeeNumber || prev || '');
        setDesignation(prev => emp.jobTitle || prev || '');
        setDepartment(prev => emp.department || prev || user.department || '');
        setBusinessUnit(prev => emp.businessUnit || prev || '');
        setReportingManager(prev => {
          const empMgr =
            emp.reportingManager?.name && emp.reportingManager.name.trim().toLowerCase() !== 'reporting manager'
              ? emp.reportingManager.name.trim()
              : '';
          const prevMgr = prev && prev.trim().toLowerCase() !== 'reporting manager' ? prev.trim() : '';
          return empMgr || prevMgr || '';
        });
        console.log('[PROFILE] Applied master data to form state:', {
          employeeName: emp.displayName || user.displayName || '',
          employeeNumber: emp.employeeNumber || '',
          jobTitle: emp.jobTitle || '',
          department: emp.department || user.department || '',
          businessUnit: emp.businessUnit || '',
          reportingManager:
            emp.reportingManager?.name && emp.reportingManager.name.trim().toLowerCase() !== 'reporting manager'
              ? emp.reportingManager.name.trim()
              : ''
        });
      }
      if (Array.isArray(projList)) {
        setProjects(projList);
      }
    } catch (err) {
      console.warn('[TravelModule] Master data preload warning:', err);
    }
  }, [kekaService, travelSPService, context, user.email, user.displayName, user.department, user.role]);

  React.useEffect(() => {
    loadMasterData().catch(console.error);

    const onClaimUpdate = (): void => {
      refreshClaims().catch(() => { /* ignore */ });
    };
    window.addEventListener('nest_expense_claim_updated', onClaimUpdate);
    return () => {
      window.removeEventListener('nest_expense_claim_updated', onClaimUpdate);
    };
  }, [loadMasterData, refreshClaims]);

  const findExpenseForTravel = React.useCallback(
    (travel: ITravelRequest, claimsList: IExpensePayload[] = expenseClaims): IExpensePayload | null => {
      const directLocal = ExpenseService.getExpenseClaim(travel.id, travel.travelNumber);
      if (directLocal) return directLocal;
      for (let i = 0; i < claimsList.length; i++) {
        if (doesClaimMatchTravel(claimsList[i], travel)) {
          return claimsList[i];
        }
      }
      return null;
    },
    [expenseClaims]
  );

  // Distinct project options
  const projectGroups = React.useMemo(() => {
    const names: string[] = [];
    projects.forEach(p => {
      const label = p.account || p.projectName || '';
      if (label && names.indexOf(label) === -1) names.push(label);
    });
    return names;
  }, [projects]);

  const matchingProjectVariants = React.useMemo(() => {
    if (!projectName) return [];
    return projects.filter(p => (p.account || p.projectName) === projectName);
  }, [projects, projectName]);

  const handleProjectNameChange = (val: string): void => {
    setProjectName(val);
    const matches = projects.filter(p => (p.account || p.projectName) === val);
    if (matches.length > 0) {
      const first = matches[0];
      setProjectCode(first.projectCode || '');
      setSubproject(first.subproject || first.projectName || '');
      if (first.department) setDepartment(first.department);
      if (first.du) setDu(first.du);
      if (first.businessUnit) setBusinessUnit(first.businessUnit);
    } else {
      setProjectCode('');
      setSubproject('');
    }
  };

  const handleProjectCodeChange = (code: string): void => {
    setProjectCode(code);
    const match = matchingProjectVariants.find(p => p.projectCode === code);
    if (match) {
      setSubproject(match.subproject || match.projectName || '');
      if (match.department) setDepartment(match.department);
      if (match.du) setDu(match.du);
      if (match.businessUnit) setBusinessUnit(match.businessUnit);
    }
  };

  const handleTripTypeChange = (nextTripType: 'Domestic' | 'International'): void => {
    setTripType(nextTripType);
    if (nextTripType === 'Domestic') {
      // Hide and clear Total Cost for Domestic trips
      setTotalCost('');
    }
  };

  const handleModeChange = (nextMode: string): void => {
    setModeOfTransport(nextMode);
    const allowed = getTransportClasses(nextMode);
    if (allowed.length > 0) {
      setTravelClass(allowed[0]);
    }
  };

  const handleDepartureDateChange = (val: string): void => {
    setDepartureDate(val);
    if (returnDate && val && returnDate < val) {
      setReturnDate('');
    }
  };

  const resetCreateForm = (): void => {
    setTravelType('');
    setTripType('Domestic');
    setModeOfTransport('Flight');
    setTravelClass('Economy');
    setOrigin('');
    setDestination('');
    setDepartureDate('');
    setReturnDate('');
    setPurpose('');
    setTravelArrangedByCompany(true);
    setAccommodationArrangedByCompany(false);
    setTravelAdvanceRequired(false);
    setAdvanceAmount('');
    setTotalCost('');
    setForexExchange('USD');
    setAttachedFiles([]);
    setFormErrors([]);
  };

  const validateCreateForm = (): string[] => {
    const errors: string[] = [];
    const todayStr = getTodayLocalDateStr();

    if (!requestedBy.trim()) errors.push('Employee Name is required.');
    if (!travelType || (travelType !== 'Business' && travelType !== 'Deputation')) {
      errors.push('Type of Travel is mandatory (select Business or Deputation).');
    }
    if (!origin.trim()) errors.push('Origin is mandatory.');
    if (!destination.trim()) errors.push('Destination is mandatory.');
    if (!departureDate) {
      errors.push('Departure Date is mandatory.');
    } else if (departureDate < todayStr) {
      errors.push('Departure Date cannot be in the past.');
    }
    if (!returnDate) {
      errors.push('Return Date is mandatory.');
    } else if (departureDate && returnDate < departureDate) {
      errors.push('Return Date cannot be earlier than Departure Date.');
    }
    if (!purpose.trim()) errors.push('Purpose of Travel is mandatory.');

    if (travelAdvanceRequired) {
      const advNum = Number(advanceAmount);
      if (!advanceAmount || isNaN(advNum) || advNum <= 0) {
        errors.push('Enter a valid positive Advance Amount when Travel Advance is required.');
      }
    }

    if (tripType === 'International') {
      const costNum = Number(totalCost);
      if (!totalCost || isNaN(costNum) || costNum <= 0) {
        errors.push('Total Cost is mandatory and must be greater than 0 for International trips.');
      }
    }

    return errors;
  };

  const handleCreateSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    const errors = validateCreateForm();
    if (errors.length > 0) {
      setFormErrors(errors);
      addToast(errors[0], 'error');
      return;
    }

    setFormErrors([]);
    setIsSubmitting(true);

    const effectiveCost = tripType === 'International' ? Number(totalCost) || 0 : 0;
    const effectiveCurrency = tripType === 'International' ? forexExchange : 'INR';
    const effectiveAdvance = travelAdvanceRequired ? Number(advanceAmount) || 0 : 0;

    try {
      const created = await travelSPService.createTravelRequest(
        {
          requestedBy: requestedBy.trim(),
          employeeName: requestedBy.trim(),
          employeeId: employeeId.trim(),
          designation: designation.trim(),
          department: department.trim(),
          du: du.trim(),
          businessUnit: businessUnit.trim(),
          reportingManager: reportingManager.trim(),
          projectName: projectName.trim(),
          projectCode: projectCode.trim(),
          subproject: subproject.trim(),
          travelType: travelType,
          tripType: tripType,
          modeOfTransport: modeOfTransport,
          travelClass: travelClass,
          origin: origin.trim(),
          destination: destination.trim(),
          departureDate: departureDate,
          returnDate: returnDate,
          purpose: purpose.trim(),
          travelArrangedByCompany,
          accommodationArrangedByCompany,
          travelAdvanceRequired,
          advanceAmount: effectiveAdvance,
          anticipatedCost: effectiveCost,
          estimatedCost: effectiveCost,
          forexExchange: effectiveCurrency,
          currency: effectiveCurrency,
          status: 'Request submitted',
          authorEmail: user.email,
          authorName: user.displayName
        },
        attachedFiles
      );

      // Best-effort Power Automate trigger without blocking submission if offline
      try {
        const mgrEmail = await kekaService.resolveManagerEmail(user.email, reportingManager);
        if (mgrEmail && created) {
          const mappedNew = await travelSPService.getTravelRequestById(created.Id || created.ID, created.Title);
          if (mappedNew) {
            await travelSPService.triggerTravelApprovalFlow(mappedNew, mgrEmail);
          }
        }
      } catch (flowErr) {
        console.warn('[TravelModule] Approval flow trigger skipped or failed:', flowErr);
      }

      addToast('Travel request submitted successfully.', 'success');
      resetCreateForm();
      setViewState('list');
      await loadRequests();
    } catch (err: any) {
      const errMsg = err?.message || 'Failed to submit travel request.';
      setFormErrors([errMsg]);
      addToast(errMsg, 'error');
      // Refresh list in case local backup was written
      await loadRequests().catch(() => { /* ignore */ });
    } finally {
      setIsSubmitting(false);
    }
  };

  const handleOpenDetail = async (req: ITravelRequest): Promise<void> => {
    if (!isUserAuthorizedForRequest(req, user)) {
      addToast('Access denied: You can only view your own travel requests.', 'error');
      return;
    }

    setViewState('detail');
    setSelectedTravel(req);
    setDetailError(null);
    setIsLoadingDetail(true);

    try {
      const fresh = await travelSPService.getTravelRequestById(req.id, req.travelNumber);
      const activeReq = fresh || req;
      if (!isUserAuthorizedForRequest(activeReq, user)) {
        setDetailError('You do not have permission to view this travel request.');
        setSelectedTravel(null);
        return;
      }
      setSelectedTravel(activeReq);

      const numericId = Number(activeReq.id);
      const [txList, convList, attList] = await Promise.all([
        travelSPService.getTravelTransactions(activeReq.id, activeReq.travelNumber).catch(() => []),
        !isNaN(numericId) ? travelSPService.getTravelConversations(numericId).catch(() => []) : Promise.resolve([]),
        !isNaN(numericId) && numericId > 0 && numericId < 100000
          ? travelSPService.getTravelRequestAttachments(numericId).catch(() => [])
          : Promise.resolve([]),
        refreshClaims()
      ]);

      setTransactions(Array.isArray(txList) ? txList : []);
      setConversations(Array.isArray(convList) ? convList : []);
      setAttachments(Array.isArray(attList) ? attList : []);
    } catch (err: any) {
      setDetailError(err?.message || 'Failed to load travel request details.');
    } finally {
      setIsLoadingDetail(false);
    }
  };

  const handleOpenCancelModal = async (travel: ITravelRequest): Promise<void> => {
    try {
      const latestClaims = await refreshClaims(true);
      const existingClaim = findExpenseForTravel(travel, latestClaims);
      if (existingClaim) {
        addToast(
          `Cannot cancel request ${travel.travelNumber}: Expense claim ${existingClaim.claimReference || ''} has already been created.`,
          'error'
        );
        return;
      }
      setCancelReason('');
      setCancelTarget(travel);
    } catch (err: any) {
      const msg =
        err?.message ||
        'Unable to verify SharePoint expense claims. Cancellation is blocked.';
      setExpenseCheckError(msg);
      addToast(msg, 'error');
    }
  };

  const handleConfirmCancel = async (): Promise<void> => {
    if (!cancelTarget) return;
    setIsCancelling(true);
    try {
      // Re-verify right before cancelling so race conditions and verification errors are blocked
      const latestClaims = await refreshClaims(true);
      const existingClaim = findExpenseForTravel(cancelTarget, latestClaims);
      if (existingClaim) {
        addToast(
          `Cancellation blocked: Expense claim ${existingClaim.claimReference || ''} already exists for this request.`,
          'error'
        );
        setCancelTarget(null);
        return;
      }

      const commentText = cancelReason.trim()
        ? `Cancelled by requester: ${cancelReason.trim()}`
        : 'Cancelled by requester.';

      // updateTravelRequestStatus records the audit trail via addTravelTransaction once
      await travelSPService.updateTravelRequestStatus(
        Number(cancelTarget.id),
        'Cancelled',
        commentText,
        undefined,
        undefined,
        user.displayName || cancelTarget.requestedBy || 'Requester'
      );

      addToast(`Travel request ${cancelTarget.travelNumber} has been cancelled.`, 'success');
      const cancelledId = cancelTarget.id;
      setCancelTarget(null);
      setCancelReason('');

      await loadRequests();
      if (viewState === 'detail' && selectedTravel && selectedTravel.id === cancelledId) {
        const updatedReq: ITravelRequest = { ...selectedTravel, status: 'Cancelled' };
        await handleOpenDetail(updatedReq);
      }
    } catch (err: any) {
      addToast(err?.message || 'Failed to cancel travel request.', 'error');
      setCancelTarget(null);
    } finally {
      setIsCancelling(false);
    }
  };

  const handleAddExpense = (travel: ITravelRequest): void => {
    if (!isTravelApprovedForExpense(travel.status)) {
      addToast('Expense claims can only be added for Approved travel requests.', 'error');
      return;
    }

    try {
      sessionStorage.setItem('active_expense_travel_id', String(travel.id));
      sessionStorage.setItem('active_expense_travel_ref', travel.travelNumber || travel.title || '');
      sessionStorage.setItem('active_expense_travel_destination', travel.destination || '');
      sessionStorage.setItem('active_expense_travel_origin', travel.origin || '');
      sessionStorage.setItem('active_expense_travel_purpose', travel.purpose || '');
      sessionStorage.setItem('active_expense_travel_currency', travel.forexExchange || travel.currency || 'INR');
      sessionStorage.setItem('active_expense_travel_advance', String(travel.advanceAmount || 0));
      sessionStorage.setItem('active_expense_travel_status', travel.status || '');
      sessionStorage.setItem('active_expense_travel_type', travel.travelType || '');
      sessionStorage.setItem('active_expense_trip_type', travel.tripType || '');
      sessionStorage.setItem('active_expense_employee_name', travel.requestedBy || travel.employeeName || user.displayName || '');
      sessionStorage.setItem('active_expense_employee_email', travel.authorEmail || user.email || '');
      sessionStorage.setItem('active_expense_employee_department', travel.department || user.department || '');
    } catch (err) {
      console.warn('[TravelModule] sessionStorage error while linking expense:', err);
    }

    if (onNavigate) {
      onNavigate('Expenses');
    } else {
      addToast(`Linked travel request ${travel.travelNumber}. Open Expense Claims tab to continue.`, 'info');
    }
  };

  const handlePostComment = async (): Promise<void> => {
    if (!selectedTravel || !newComment.trim()) return;
    setIsPostingComment(true);
    try {
      await travelSPService.addTravelConversationComment(
        Number(selectedTravel.id),
        newComment.trim(),
        user.displayName || 'Requester'
      );
      const updated = await travelSPService.getTravelConversations(Number(selectedTravel.id));
      setConversations(updated);
      setNewComment('');
      addToast('Comment added.', 'success');
    } catch (err: any) {
      addToast(err?.message || 'Failed to post comment.', 'error');
    } finally {
      setIsPostingComment(false);
    }
  };

  // Filtered & sorted list
  const filteredRequests = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const list = requests.filter(r => {
      if (statusFilter !== 'ALL') {
        const s = (r.status || '').toLowerCase().trim();
        if (statusFilter === 'APPROVED') {
          if (!isTravelApprovedForExpense(r.status)) return false;
        } else if (statusFilter === 'CANCELLED') {
          if (s.indexOf('cancel') === -1) return false;
        } else if (s !== statusFilter.toLowerCase()) {
          return false;
        }
      }
      if (!q) return true;
      const haystack = [
        r.travelNumber,
        r.destination,
        r.origin,
        r.purpose,
        r.projectName,
        r.travelType,
        r.tripType,
        r.status
      ]
        .filter(Boolean)
        .join(' ')
        .toLowerCase();
      return haystack.indexOf(q) !== -1;
    });

    if (sortOrder === 'oldest') {
      return [...list].reverse();
    }
    return list;
  }, [requests, searchQuery, statusFilter, sortOrder]);

  // Stats
  const totalCount = requests.length;
  const approvedCount = requests.filter(r => isTravelApprovedForExpense(r.status)).length;
  const cancelledOrRejectedCount = requests.filter(r => isTravelTerminalStatus(r.status)).length;
  const pendingCount = totalCount - approvedCount - cancelledOrRejectedCount;

  // Timeline items for detail view
  const timelineItems = React.useMemo(() => {
    if (!selectedTravel) return [];
    const chronological = sortTransactionsChronologically(transactions);
    if (chronological.length > 0) {
      return chronological;
    }
    // Display fallback node from request metadata without writing duplicate audit entries
    return [
      {
        id: `fallback-${selectedTravel.id}`,
        status: selectedTravel.status || 'Request submitted',
        comments: 'Travel request recorded.',
        author: selectedTravel.requestedBy || selectedTravel.employeeName || user.displayName || 'Requester',
        created: selectedTravel.created || selectedTravel.updated || ''
      }
    ];
  }, [selectedTravel, transactions, user.displayName]);

  const linkedExpenseForDetail = selectedTravel ? findExpenseForTravel(selectedTravel) : null;

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto' }}>
      {/* Toast Notifications */}
      {toasts.length > 0 && (
        <div className={styles.toastContainer}>
          {toasts.map(t => (
            <div
              key={t.id}
              className={`${styles.toast} ${t.type === 'success'
                  ? styles.toastSuccess
                  : t.type === 'error'
                    ? styles.toastError
                    : ''
                }`}
            >
              <span>{t.type === 'success' ? '✅' : t.type === 'error' ? '❌' : 'ℹ️'}</span>
              <span>{t.message}</span>
            </div>
          ))}
        </div>
      )}

      {/* Cancel Request Confirmation Modal */}
      {cancelTarget && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.55)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000,
            padding: '16px'
          }}
          onClick={() => !isCancelling && setCancelTarget(null)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '2px solid #0f172a',
              boxShadow: '6px 6px 0px #0f172a',
              padding: '24px',
              maxWidth: '460px',
              width: '100%'
            }}
            onClick={e => e.stopPropagation()}
          >
            <h3 style={{ margin: '0 0 8px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
              Confirm Travel Request Cancellation
            </h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
              Are you sure you want to cancel travel request{' '}
              <strong>{cancelTarget.travelNumber}</strong> ({cancelTarget.destination})? Its status
              will be updated to <strong>Cancelled</strong> and recorded in the audit trail.
            </p>
            <div style={{ marginBottom: '16px' }}>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                Cancellation Reason (Optional)
              </label>
              <textarea
                value={cancelReason}
                onChange={e => setCancelReason(e.target.value)}
                rows={3}
                placeholder="Provide reason for cancelling this travel request..."
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '8px 10px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '13px',
                  resize: 'vertical'
                }}
              />
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              <button
                type="button"
                disabled={isCancelling}
                onClick={() => setCancelTarget(null)}
                style={{
                  padding: '8px 14px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  backgroundColor: '#f8fafc',
                  color: '#334155',
                  fontWeight: 600,
                  fontSize: '13px',
                  cursor: 'pointer'
                }}
              >
                Keep Request
              </button>
              <button
                type="button"
                disabled={isCancelling}
                onClick={handleConfirmCancel}
                style={{
                  padding: '8px 16px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: '#dc2626',
                  color: '#ffffff',
                  fontWeight: 700,
                  fontSize: '13px',
                  cursor: isCancelling ? 'not-allowed' : 'pointer'
                }}
              >
                {isCancelling ? 'Cancelling...' : 'Confirm Cancellation'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* LIST VIEW */}
      {viewState === 'list' && (
        <div>
          <div
            className={styles.pageHeader}
            style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}
          >
            <div>
              <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
                ✈️ My Travel Requests
              </div>
              <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
                Submit and track your Business & Deputation travel requests, approvals, and expenses
              </div>
            </div>
            <button
              type="button"
              onClick={() => {
                resetCreateForm();
                setViewState('create');
                if (!employeeId || !designation || !reportingManager || !businessUnit) {
                  loadMasterData().catch(console.error);
                }
              }}
              className={styles.button}
              style={{ fontSize: '13px', padding: '10px 18px' }}
            >
              + New Travel Request
            </button>
          </div>

          {/* Stat Cards */}
          <div className={styles.grid} style={{ marginBottom: '22px' }}>
            <div className={styles.card} style={{ padding: '18px' }}>
              <h3>Total Requests</h3>
              <div className={styles.value}>{totalCount}</div>
              <p>Raised by you</p>
            </div>
            <div className={styles.card} style={{ padding: '18px' }}>
              <h3>In Progress</h3>
              <div className={styles.value} style={{ color: '#d97706' }}>{pendingCount}</div>
              <p>Awaiting approvals</p>
            </div>
            <div className={styles.card} style={{ padding: '18px' }}>
              <h3>Approved</h3>
              <div className={styles.value} style={{ color: '#15803d' }}>{approvedCount}</div>
              <p>Ready for Expense</p>
            </div>
            <div className={styles.card} style={{ padding: '18px' }}>
              <h3>Cancelled / Rejected</h3>
              <div className={styles.value} style={{ color: '#b91c1c' }}>{cancelledOrRejectedCount}</div>
              <p>Closed without trip</p>
            </div>
          </div>

          {/* Search & Filters */}
          <div
            className={styles.toolbar}
            style={{
              flexWrap: 'wrap',
              alignItems: 'center',
              borderRadius: '10px',
              border: '1px solid #cbd5e1',
              marginBottom: '20px'
            }}
          >
            <input
              type="text"
              value={searchQuery}
              onChange={e => setSearchQuery(e.target.value)}
              placeholder="Search by Request #, Destination, Origin, Purpose, or Project..."
              style={{
                flex: '1 1 260px',
                padding: '9px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px'
              }}
            />
            <select
              value={statusFilter}
              onChange={e => setStatusFilter(e.target.value)}
              style={{
                padding: '9px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px',
                backgroundColor: '#ffffff'
              }}
            >
              <option value="ALL">All Statuses</option>
              <option value="Request submitted">Request submitted</option>
              <option value="Reporting manager Approved">Reporting manager Approved</option>
              <option value="Finance Approved">Finance Approved</option>
              <option value="Admin approved">Admin approved</option>
              <option value="APPROVED">Approved / MD approved</option>
              <option value="Booked">Booked</option>
              <option value="Completed">Completed</option>
              <option value="CANCELLED">Cancelled</option>
              <option value="Rejected">Rejected</option>
            </select>
            <select
              value={sortOrder}
              onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
              style={{
                padding: '9px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px',
                backgroundColor: '#ffffff'
              }}
            >
              <option value="newest">Newest First</option>
              <option value="oldest">Oldest First</option>
            </select>
            <button
              type="button"
              onClick={() => loadRequests()}
              style={{
                padding: '9px 14px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                backgroundColor: '#f8fafc',
                color: '#334155',
                fontSize: '13px',
                fontWeight: 600,
                cursor: 'pointer'
              }}
            >
              ↻ Refresh
            </button>
          </div>

          {/* Content States */}
          {expenseCheckError && (
            <div
              role="alert"
              style={{
                backgroundColor: '#fef2f2',
                border: '1px solid #fca5a5',
                borderRadius: '8px',
                padding: '12px 14px',
                marginBottom: '14px',
                fontSize: '12.5px',
                color: '#991b1b',
                fontWeight: 600
              }}
            >
              {expenseCheckError}
            </div>
          )}
          {isLoading ? (
            <div style={{ padding: '48px 20px', textAlign: 'center', backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
              <div style={{ fontSize: '14px', fontWeight: 600, color: '#475569' }}>Loading your travel requests...</div>
            </div>
          ) : loadError ? (
            <div style={{ padding: '24px', backgroundColor: '#fef2f2', border: '1px solid #fca5a5', borderRadius: '10px', color: '#991b1b' }}>
              <div style={{ fontWeight: 700, marginBottom: '6px' }}>Unable to load travel requests</div>
              <div style={{ fontSize: '13px', marginBottom: '12px' }}>{loadError}</div>
              <button
                type="button"
                onClick={() => loadRequests()}
                style={{
                  padding: '7px 14px',
                  backgroundColor: '#dc2626',
                  color: '#ffffff',
                  border: 'none',
                  borderRadius: '6px',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                Retry
              </button>
            </div>
          ) : filteredRequests.length === 0 ? (
            <div style={{ padding: '48px 24px', textAlign: 'center', backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
              <div style={{ fontSize: '40px', marginBottom: '12px' }}>✈️</div>
              <h3 style={{ margin: '0 0 6px 0', fontSize: '18px', color: '#0f172a' }}>No travel requests found</h3>
              <p style={{ margin: '0 0 18px 0', fontSize: '13px', color: '#64748b' }}>
                {requests.length === 0
                  ? 'Click below to create your first travel request.'
                  : 'Try adjusting your search query or status filter.'}
              </p>
              <button
                type="button"
                onClick={() => {
                  resetCreateForm();
                  setViewState('create');
                }}
                className={styles.primaryButton}
              >
                + Create Travel Request
              </button>
            </div>
          ) : (
            <div className={styles.tableContainer} style={{ overflowX: 'auto' }}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>Request #</th>
                    <th>Type & Trip</th>
                    <th>Route</th>
                    <th>Dates</th>
                    <th>Purpose</th>
                    <th>Status</th>
                    <th>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredRequests.map(req => {
                    const badge = getStatusBadgeStyle(req.status);
                    const isApproved = isTravelApprovedForExpense(req.status);
                    const isTerminal = isTravelTerminalStatus(req.status);
                    const existingClaim = findExpenseForTravel(req);

                    return (
                      <tr key={req.id}>
                        <td style={{ fontWeight: 700, color: '#1e3a8a', whiteSpace: 'nowrap' }}>
                          {req.travelNumber}
                        </td>
                        <td>
                          <div style={{ fontWeight: 600, color: '#0f172a', fontSize: '13px' }}>
                            {req.travelType || 'Business'}
                          </div>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>
                            {req.tripType} • {req.modeOfTransport}
                          </div>
                        </td>
                        <td>
                          <div style={{ fontSize: '13px', color: '#0f172a', fontWeight: 600 }}>
                            {req.origin ? `${req.origin} → ${req.destination}` : req.destination}
                          </div>
                          {req.projectName && (
                            <div style={{ fontSize: '11px', color: '#64748b' }}>{req.projectName}</div>
                          )}
                        </td>
                        <td style={{ fontSize: '12px', color: '#334155', whiteSpace: 'nowrap' }}>
                          <div>{req.departureDate || '-'}</div>
                          <div style={{ color: '#64748b' }}>to {req.returnDate || '-'}</div>
                        </td>
                        <td style={{ fontSize: '12px', color: '#334155', maxWidth: '240px' }}>
                          {req.purpose}
                        </td>
                        <td>
                          <span
                            style={{
                              display: 'inline-block',
                              padding: '4px 10px',
                              borderRadius: '999px',
                              fontSize: '11px',
                              fontWeight: 700,
                              backgroundColor: badge.bg,
                              color: badge.color,
                              border: `1px solid ${badge.border}`,
                              whiteSpace: 'nowrap'
                            }}
                          >
                            {req.status}
                          </span>
                        </td>
                        <td>
                          <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                            <button
                              type="button"
                              onClick={() => handleOpenDetail(req)}
                              style={{
                                padding: '5px 10px',
                                borderRadius: '5px',
                                border: '1px solid #cbd5e1',
                                backgroundColor: '#ffffff',
                                color: '#0f172a',
                                fontSize: '12px',
                                fontWeight: 600,
                                cursor: 'pointer'
                              }}
                            >
                              View Details
                            </button>

                            {isApproved && (
                              <button
                                type="button"
                                onClick={() => handleAddExpense(req)}
                                style={{
                                  padding: '5px 10px',
                                  borderRadius: '5px',
                                  border: 'none',
                                  backgroundColor: '#10b981',
                                  color: '#ffffff',
                                  fontSize: '12px',
                                  fontWeight: 700,
                                  cursor: 'pointer'
                                }}
                                title="Create an expense claim linked to this approved travel request"
                              >
                                + Add Expense
                              </button>
                            )}

                            {!isTerminal && (
                              <button
                                type="button"
                                onClick={() => handleOpenCancelModal(req)}
                                disabled={Boolean(existingClaim) || Boolean(expenseCheckError)}
                                title={
                                  existingClaim
                                    ? `Cannot cancel: Expense claim ${existingClaim.claimReference || ''} already exists`
                                    : expenseCheckError
                                      ? expenseCheckError
                                      : 'Cancel this travel request'
                                }
                                style={{
                                  padding: '5px 10px',
                                  borderRadius: '5px',
                                  border: `1px solid ${existingClaim || expenseCheckError ? '#e2e8f0' : '#fca5a5'}`,
                                  backgroundColor: existingClaim || expenseCheckError ? '#f8fafc' : '#fef2f2',
                                  color: existingClaim || expenseCheckError ? '#94a3b8' : '#b91c1c',
                                  fontSize: '12px',
                                  fontWeight: 600,
                                  cursor: existingClaim || expenseCheckError ? 'not-allowed' : 'pointer'
                                }}
                              >
                                Cancel Request
                              </button>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* CREATE VIEW */}
      {viewState === 'create' && (
        <div>
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '20px', flexWrap: 'wrap', gap: '12px' }}>
            <div>
              <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 800, color: '#0f172a' }}>
                New Travel Request
              </h2>
              <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
                Complete all mandatory fields (*) to submit your travel requisition.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setViewState('list')}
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
          </div>

          {formErrors.length > 0 && (
            <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', borderRadius: '8px', padding: '14px 18px', marginBottom: '18px', color: '#991b1b' }}>
              <div style={{ fontWeight: 700, fontSize: '13px', marginBottom: '6px' }}>
                Please resolve the following before submitting:
              </div>
              <ul style={{ margin: 0, paddingLeft: '18px', fontSize: '12.5px' }}>
                {formErrors.map((err, idx) => (
                  <li key={idx}>{err}</li>
                ))}
              </ul>
            </div>
          )}

          <form
            onSubmit={handleCreateSubmit}
            style={{
              backgroundColor: '#ffffff',
              border: '1.5px solid #0f172a',
              borderRadius: '12px',
              padding: '24px',
              boxShadow: '4px 4px 0px rgba(15, 23, 42, 0.08)',
              display: 'flex',
              flexDirection: 'column',
              gap: '24px'
            }}
          >
            {/* Section 1: Employee & Keka Info */}
            <div>
              <h3 style={{ margin: '0 0 14px 0', fontSize: '15px', fontWeight: 700, color: '#1e3a8a', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
                1. Employee & Organization Details
              </h3>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Employee Name *
                  </label>
                  <input
                    type="text"
                    value={requestedBy}
                    onChange={e => setRequestedBy(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Employee ID
                  </label>
                  <input
                    type="text"
                    value={employeeId}
                    onChange={e => setEmployeeId(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    placeholder={kekaProfile ? '' : 'Auto-filled if available'}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Designation
                  </label>
                  <input
                    type="text"
                    value={designation}
                    onChange={e => setDesignation(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Department
                  </label>
                  <input
                    type="text"
                    value={department}
                    onChange={e => setDepartment(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Business Unit
                  </label>
                  <input
                    type="text"
                    value={businessUnit}
                    onChange={e => setBusinessUnit(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Reporting Manager
                  </label>
                  <input
                    type="text"
                    value={reportingManager}
                    onChange={e => setReportingManager(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
            </div>

            {/* Section 2: Project Allocation */}
            <div>
              <h3 style={{ margin: '0 0 14px 0', fontSize: '15px', fontWeight: 700, color: '#1e3a8a', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
                2. Project Allocation
              </h3>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Project / Account
                  </label>
                  <select
                    value={projectName}
                    onChange={e => handleProjectNameChange(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  >
                    <option value="">-- Select Project / Account --</option>
                    {projectGroups.map(name => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Project Code
                  </label>
                  {matchingProjectVariants.length > 1 ? (
                    <select
                      value={projectCode}
                      onChange={e => handleProjectCodeChange(e.target.value)}
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    >
                      {matchingProjectVariants.map(v => (
                        <option key={v.id} value={v.projectCode}>
                          {v.projectCode} {v.subproject ? `- ${v.subproject}` : ''} {v.du ? `[${v.du}]` : ''}
                        </option>
                      ))}
                    </select>
                  ) : (
                    <input
                      type="text"
                      value={projectCode}
                      onChange={e => setProjectCode(e.target.value)}
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    />
                  )}
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Subproject
                  </label>
                  <input
                    type="text"
                    value={subproject}
                    onChange={e => setSubproject(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Delivery Unit (DU)
                  </label>
                  <input
                    type="text"
                    value={du}
                    onChange={e => setDu(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
            </div>

            {/* Section 3: Travel & Itinerary */}
            <div>
              <h3 style={{ margin: '0 0 14px 0', fontSize: '15px', fontWeight: 700, color: '#1e3a8a', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
                3. Travel & Itinerary Details
              </h3>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Type of Travel *
                  </label>
                  <select
                    aria-label="Type of Travel"
                    value={travelType}
                    onChange={e => setTravelType(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  >
                    <option value="">-- Select Type of Travel --</option>
                    {TRAVEL_TYPES.map(opt => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Trip Type *
                  </label>
                  <select
                    aria-label="Trip Type"
                    value={tripType}
                    onChange={e => handleTripTypeChange(e.target.value as 'Domestic' | 'International')}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  >
                    {TRIP_TYPES.map(opt => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Mode of Transport *
                  </label>
                  <select
                    aria-label="Mode of Transport"
                    value={modeOfTransport}
                    onChange={e => handleModeChange(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  >
                    {TRANSPORT_MODES.map(m => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Class / Category
                  </label>
                  <select
                    aria-label="Class / Category"
                    value={travelClass}
                    onChange={e => setTravelClass(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  >
                    {getTransportClasses(modeOfTransport).map(c => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Origin *
                  </label>
                  <LocationAutocomplete
                    value={origin}
                    onChange={setOrigin}
                    placeholder="e.g., Trivandrum, Kerala"
                    countrycodes={tripType === 'Domestic' ? 'in' : ''}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Destination *
                  </label>
                  <LocationAutocomplete
                    value={destination}
                    onChange={setDestination}
                    placeholder={tripType === 'Domestic' ? 'e.g., Bangalore, Karnataka' : 'e.g., Frankfurt, Germany'}
                    countrycodes={tripType === 'Domestic' ? 'in' : ''}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Departure Date *
                  </label>
                  <input
                    aria-label="Departure Date"
                    type="date"
                    value={departureDate}
                    min={getTodayLocalDateStr()}
                    onChange={e => handleDepartureDateChange(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Return Date *
                  </label>
                  <input
                    aria-label="Return Date"
                    type="date"
                    value={returnDate}
                    min={departureDate || getTodayLocalDateStr()}
                    onChange={e => setReturnDate(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                    required
                  />
                </div>
              </div>

              <div style={{ marginTop: '14px' }}>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Purpose of Travel *
                </label>
                <textarea
                  aria-label="Purpose of Travel"
                  value={purpose}
                  onChange={e => setPurpose(e.target.value)}
                  rows={3}
                  placeholder="Describe the business purpose and justification for this trip..."
                  className={styles.input}
                  style={{ marginBottom: 0, resize: 'vertical' }}
                  required
                />
              </div>
            </div>

            {/* Section 4: Arrangements, Conditional Total Cost & Attachments */}
            <div>
              <h3 style={{ margin: '0 0 14px 0', fontSize: '15px', fontWeight: 700, color: '#1e3a8a', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
                4. Arrangements, Cost & Supporting Documents
              </h3>

              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', marginBottom: '16px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={travelArrangedByCompany}
                    onChange={e => setTravelArrangedByCompany(e.target.checked)}
                  />
                  Travel Arranged by Company
                </label>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={accommodationArrangedByCompany}
                    onChange={e => setAccommodationArrangedByCompany(e.target.checked)}
                  />
                  Accommodation Arranged by Company
                </label>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={travelAdvanceRequired}
                    onChange={e => {
                      setTravelAdvanceRequired(e.target.checked);
                      if (!e.target.checked) setAdvanceAmount('');
                    }}
                  />
                  Travel Advance Required
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '14px' }}>
                {travelAdvanceRequired && (
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                      Advance Amount ({tripType === 'International' ? forexExchange : 'INR'}) *
                    </label>
                    <input
                      aria-label="Advance Amount"
                      type="number"
                      min="1"
                      step="0.01"
                      value={advanceAmount}
                      onChange={e => setAdvanceAmount(e.target.value)}
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                      placeholder="Enter advance amount"
                    />
                  </div>
                )}

                {/* Total Cost & Forex shown ONLY when Trip Type is International */}
                {tripType === 'International' && (
                  <>
                    <div>
                      <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                        Total Cost ({forexExchange}) *
                      </label>
                      <input
                        aria-label="Total Cost"
                        type="number"
                        min="1"
                        step="0.01"
                        value={totalCost}
                        onChange={e => setTotalCost(e.target.value)}
                        className={styles.input}
                        style={{ marginBottom: 0 }}
                        placeholder="Enter estimated total cost"
                        required
                      />
                    </div>
                    <div>
                      <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                        Forex Currency *
                      </label>
                      <select
                        aria-label="Forex Currency"
                        value={forexExchange}
                        onChange={e => setForexExchange(e.target.value)}
                        className={styles.input}
                        style={{ marginBottom: 0 }}
                      >
                        {FOREX_CURRENCIES.map(c => (
                          <option key={c} value={c}>
                            {c}
                          </option>
                        ))}
                      </select>
                    </div>
                  </>
                )}
              </div>

              <div style={{ marginTop: '14px' }}>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                  Supporting Documents (Optional)
                </label>
                <input
                  type="file"
                  multiple
                  accept=".pdf,.jpg,.jpeg,.png,.doc,.docx"
                  onChange={e => {
                    const files = e.target.files ? Array.prototype.slice.call(e.target.files) : [];
                    if (files.length > 0) {
                      setAttachedFiles(prev => [...prev, ...files]);
                    }
                  }}
                />
                {attachedFiles.length > 0 && (
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', marginTop: '8px' }}>
                    {attachedFiles.map((f, idx) => (
                      <span
                        key={`${f.name}-${idx}`}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '6px',
                          backgroundColor: '#f1f5f9',
                          border: '1px solid #cbd5e1',
                          borderRadius: '6px',
                          padding: '4px 10px',
                          fontSize: '12px'
                        }}
                      >
                        📎 {f.name}
                        <button
                          type="button"
                          onClick={() => setAttachedFiles(prev => prev.filter((_, i) => i !== idx))}
                          style={{ border: 'none', background: 'none', color: '#dc2626', cursor: 'pointer', fontWeight: 700 }}
                        >
                          ✕
                        </button>
                      </span>
                    ))}
                  </div>
                )}
              </div>
            </div>

            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px', borderTop: '1px solid #e2e8f0', paddingTop: '16px' }}>
              <button
                type="button"
                disabled={isSubmitting}
                onClick={() => setViewState('list')}
                style={{
                  padding: '10px 18px',
                  borderRadius: '8px',
                  border: '1px solid #cbd5e1',
                  backgroundColor: '#f8fafc',
                  color: '#334155',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={isSubmitting}
                className={styles.button}
              >
                {isSubmitting ? 'Submitting...' : 'Submit Travel Request'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* DETAIL VIEW */}
      {viewState === 'detail' && (
        <div>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', flexWrap: 'wrap', gap: '10px' }}>
            <button
              type="button"
              onClick={() => {
                setViewState('list');
                setSelectedTravel(null);
              }}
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

            {selectedTravel && (
              <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
                {isTravelApprovedForExpense(selectedTravel.status) && (
                  <button
                    type="button"
                    onClick={() => handleAddExpense(selectedTravel)}
                    style={{
                      padding: '9px 16px',
                      borderRadius: '6px',
                      border: 'none',
                      backgroundColor: '#10b981',
                      color: '#ffffff',
                      fontWeight: 700,
                      fontSize: '13px',
                      cursor: 'pointer',
                      boxShadow: '0 2px 4px rgba(16, 185, 129, 0.25)'
                    }}
                  >
                    + Add Expense
                  </button>
                )}

                {!isTravelTerminalStatus(selectedTravel.status) && (
                  <button
                    type="button"
                    onClick={() => handleOpenCancelModal(selectedTravel)}
                    disabled={Boolean(linkedExpenseForDetail) || Boolean(expenseCheckError)}
                    title={
                      linkedExpenseForDetail
                        ? `Cancellation is disabled because expense claim ${linkedExpenseForDetail.claimReference || ''} already exists`
                        : expenseCheckError
                          ? expenseCheckError
                          : 'Cancel this travel request'
                    }
                    style={{
                      padding: '9px 16px',
                      borderRadius: '6px',
                      border: `1.5px solid ${linkedExpenseForDetail || expenseCheckError ? '#cbd5e1' : '#dc2626'}`,
                      backgroundColor: linkedExpenseForDetail || expenseCheckError ? '#f1f5f9' : '#fef2f2',
                      color: linkedExpenseForDetail || expenseCheckError ? '#94a3b8' : '#b91c1c',
                      fontWeight: 700,
                      fontSize: '13px',
                      cursor: linkedExpenseForDetail || expenseCheckError ? 'not-allowed' : 'pointer'
                    }}
                  >
                    Cancel Request
                  </button>
                )}
              </div>
            )}
          </div>

          {isLoadingDetail ? (
            <div style={{ padding: '40px', textAlign: 'center', backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
              Loading travel request details...
            </div>
          ) : detailError || !selectedTravel ? (
            <div style={{ padding: '24px', backgroundColor: '#fef2f2', border: '1px solid #fca5a5', borderRadius: '10px', color: '#991b1b' }}>
              {detailError || 'Travel request could not be loaded.'}
            </div>
          ) : (
            <div style={{ display: 'grid', gridTemplateColumns: 'minmax(0, 1fr) 360px', gap: '20px', alignItems: 'start' }}>
              {/* LEFT: Travel Request Details */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '24px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', borderBottom: '1px solid #f1f5f9', paddingBottom: '16px', marginBottom: '18px', flexWrap: 'wrap', gap: '12px' }}>
                    <div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                        <h3 style={{ margin: 0, fontSize: '20px', fontWeight: 800, color: '#0f172a' }}>
                          {selectedTravel.travelNumber}
                        </h3>
                        <span
                          style={{
                            padding: '4px 12px',
                            borderRadius: '999px',
                            fontSize: '12px',
                            fontWeight: 700,
                            backgroundColor: getStatusBadgeStyle(selectedTravel.status).bg,
                            color: getStatusBadgeStyle(selectedTravel.status).color,
                            border: `1px solid ${getStatusBadgeStyle(selectedTravel.status).border}`
                          }}
                        >
                          {selectedTravel.status}
                        </span>
                      </div>
                      <div style={{ fontSize: '13px', color: '#64748b', marginTop: '4px' }}>
                        Requested by <strong>{selectedTravel.requestedBy || selectedTravel.employeeName}</strong> on {selectedTravel.created}
                      </div>
                    </div>

                    {!isTravelApprovedForExpense(selectedTravel.status) && !isTravelTerminalStatus(selectedTravel.status) && (
                      <div style={{ fontSize: '12px', color: '#64748b', backgroundColor: '#f8fafc', border: '1px dashed #cbd5e1', padding: '6px 12px', borderRadius: '6px' }}>
                        🔒 Expense creation unlocks once status reaches <strong>Approved</strong>
                      </div>
                    )}
                  </div>

                  {expenseCheckError && (
                    <div
                      role="alert"
                      style={{
                        backgroundColor: '#fef2f2',
                        border: '1px solid #fca5a5',
                        borderRadius: '8px',
                        padding: '12px 14px',
                        marginBottom: '16px',
                        fontSize: '12.5px',
                        color: '#991b1b',
                        fontWeight: 600
                      }}
                    >
                      {expenseCheckError}
                    </div>
                  )}

                  {linkedExpenseForDetail && (
                    <div style={{ backgroundColor: '#eff6ff', border: '1px solid #bfdbfe', borderRadius: '8px', padding: '12px 14px', marginBottom: '16px', fontSize: '12.5px', color: '#1e3a8a' }}>
                      <strong>Expense Claim Linked:</strong>{' '}
                      {linkedExpenseForDetail.claimReference || 'Claim Submitted'} (Status:{' '}
                      <strong>{linkedExpenseForDetail.status}</strong>). Cancellation of this travel request is disabled because an expense claim already exists.
                    </div>
                  )}

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: '16px' }}>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Type of Travel</div>
                      <div style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.travelType || 'Business'}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Trip Type & Mode</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.tripType} • {selectedTravel.modeOfTransport} ({selectedTravel.travelClass || 'Economy'})
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Route</div>
                      <div style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.origin ? `${selectedTravel.origin} → ${selectedTravel.destination}` : selectedTravel.destination}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Travel Dates</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.departureDate || '-'} to {selectedTravel.returnDate || '-'}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Department & Units</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.department || 'N/A'}
                      </div>
                      <div style={{ fontSize: '12px', color: '#64748b' }}>
                        DU: {selectedTravel.du || 'N/A'} • BU: {selectedTravel.businessUnit || 'N/A'}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Project</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.projectName || 'N/A'}
                      </div>
                      <div style={{ fontSize: '12px', color: '#64748b' }}>
                        Code: {selectedTravel.projectCode || 'N/A'}
                        {selectedTravel.subproject ? ` • ${selectedTravel.subproject}` : ''}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Reporting Manager</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.reportingManager || 'N/A'}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Arrangements</div>
                      <div style={{ fontSize: '13px', color: '#0f172a', marginTop: '2px' }}>
                        Travel by Co.: <strong>{selectedTravel.travelArrangedByCompany ? 'Yes' : 'No'}</strong>
                      </div>
                      <div style={{ fontSize: '13px', color: '#0f172a' }}>
                        Accommodation: <strong>{selectedTravel.accommodationArrangedByCompany ? 'Yes' : 'No'}</strong>
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Advance</div>
                      <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                        {selectedTravel.travelAdvanceRequired
                          ? `Yes (${selectedTravel.forexExchange || selectedTravel.currency || 'INR'} ${Number(selectedTravel.advanceAmount || 0).toLocaleString()})`
                          : 'No'}
                      </div>
                    </div>
                    {(selectedTravel.tripType === 'International' || Number(selectedTravel.anticipatedCost || 0) > 0) && (
                      <div>
                        <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Total Cost</div>
                        <div style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>
                          {selectedTravel.forexExchange || selectedTravel.currency || 'INR'}{' '}
                          {Number(selectedTravel.anticipatedCost || selectedTravel.estimatedCost || 0).toLocaleString()}
                        </div>
                      </div>
                    )}
                  </div>

                  <div style={{ marginTop: '18px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '4px' }}>
                      Purpose of Travel
                    </div>
                    <div style={{ fontSize: '13.5px', color: '#1e293b', lineHeight: 1.5 }}>
                      {selectedTravel.purpose || 'N/A'}
                    </div>
                  </div>

                  {(selectedTravel.vendor || selectedTravel.bookingDetails) && (
                    <div style={{ marginTop: '14px', padding: '12px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '4px' }}>
                        Booking Information
                      </div>
                      {selectedTravel.vendor && (
                        <div style={{ fontSize: '13px', color: '#0f172a' }}>
                          Vendor: <strong>{selectedTravel.vendor}</strong>
                        </div>
                      )}
                      {selectedTravel.bookingDetails && (
                        <div style={{ fontSize: '13px', color: '#334155', marginTop: '2px' }}>
                          {selectedTravel.bookingDetails}
                        </div>
                      )}
                    </div>
                  )}

                  {attachments.length > 0 && (
                    <div style={{ marginTop: '16px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '8px' }}>
                        Attachments
                      </div>
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                        {attachments.map(att => (
                          <a
                            key={att.FileName}
                            href={att.ServerRelativeUrl}
                            target="_blank"
                            rel="noopener noreferrer"
                            style={{
                              display: 'inline-flex',
                              alignItems: 'center',
                              gap: '6px',
                              padding: '6px 12px',
                              borderRadius: '6px',
                              backgroundColor: '#f1f5f9',
                              border: '1px solid #cbd5e1',
                              color: '#2563eb',
                              fontSize: '12px',
                              fontWeight: 600,
                              textDecoration: 'none'
                            }}
                          >
                            📄 {att.FileName}
                          </a>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              </div>

              {/* RIGHT SIDEBAR: Vertical Status Timeline & Coordination Comments */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '18px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
                  <h4 style={{ margin: '0 0 14px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
                    🕒 Status Timeline
                  </h4>
                  <div style={{ position: 'relative', paddingLeft: '22px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
                    <div
                      style={{
                        position: 'absolute',
                        left: '7px',
                        top: '8px',
                        bottom: '10px',
                        width: '2px',
                        backgroundColor: '#e2e8f0'
                      }}
                    />
                    {timelineItems.map((tx, idx) => {
                      const isLast = idx === timelineItems.length - 1;
                      const isCancelledOrRejected = isTravelTerminalStatus(tx.status);
                      const dotColor = isCancelledOrRejected ? '#dc2626' : isLast ? '#2563eb' : '#16a34a';

                      return (
                        <div key={String(tx.id) + '-' + idx} style={{ position: 'relative' }}>
                          <div
                            style={{
                              position: 'absolute',
                              left: '-22px',
                              top: '2px',
                              width: '16px',
                              height: '16px',
                              borderRadius: '50%',
                              backgroundColor: dotColor,
                              border: `2px solid ${dotColor}`,
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'center',
                              color: '#ffffff',
                              fontSize: '9px',
                              fontWeight: 800
                            }}
                          >
                            {isCancelledOrRejected ? '✕' : isLast ? '•' : '✓'}
                          </div>
                          <div>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                              <span style={{ fontSize: '12.5px', fontWeight: 700, color: isCancelledOrRejected ? '#b91c1c' : '#0f172a' }}>
                                {tx.status}
                              </span>
                              {isLast && (
                                <span
                                  style={{
                                    fontSize: '10px',
                                    backgroundColor: isCancelledOrRejected ? '#fee2e2' : '#dbeafe',
                                    color: isCancelledOrRejected ? '#b91c1c' : '#1d4ed8',
                                    padding: '1px 6px',
                                    borderRadius: '4px',
                                    fontWeight: 700
                                  }}
                                >
                                  Latest
                                </span>
                              )}
                            </div>
                            <div style={{ fontSize: '11.5px', color: '#475569', marginTop: '2px' }}>
                              By <strong>{tx.author || 'System'}</strong>
                              {tx.created ? ` • ${tx.created}` : ''}
                            </div>
                            {tx.comments && (
                              <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '3px', fontStyle: 'italic' }}>
                                {tx.comments}
                              </div>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '18px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
                  <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
                    💬 Coordination Comments
                  </h4>
                  <div style={{ maxHeight: '220px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '10px', marginBottom: '12px' }}>
                    {conversations.length === 0 ? (
                      <div style={{ fontSize: '12px', color: '#94a3b8' }}>No comments yet.</div>
                    ) : (
                      conversations.map(c => (
                        <div key={c.id} style={{ backgroundColor: '#f8fafc', padding: '8px 12px', borderRadius: '6px', fontSize: '12px' }}>
                          <div style={{ fontWeight: 600, color: '#1e293b' }}>{c.author}</div>
                          <div style={{ color: '#334155', marginTop: '2px' }}>{c.comment}</div>
                          <div style={{ color: '#94a3b8', fontSize: '10px', marginTop: '4px' }}>{c.created}</div>
                        </div>
                      ))
                    )}
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                    <textarea
                      value={newComment}
                      onChange={e => setNewComment(e.target.value)}
                      rows={2}
                      placeholder="Add a comment or query..."
                      style={{
                        width: '100%',
                        boxSizing: 'border-box',
                        padding: '8px 10px',
                        borderRadius: '6px',
                        border: '1px solid #cbd5e1',
                        fontSize: '12.5px',
                        resize: 'vertical'
                      }}
                    />
                    <button
                      type="button"
                      disabled={isPostingComment || !newComment.trim()}
                      onClick={handlePostComment}
                      style={{
                        alignSelf: 'flex-end',
                        padding: '7px 14px',
                        borderRadius: '6px',
                        border: 'none',
                        backgroundColor: '#0f172a',
                        color: '#ffffff',
                        fontSize: '12px',
                        fontWeight: 600,
                        cursor: isPostingComment || !newComment.trim() ? 'not-allowed' : 'pointer'
                      }}
                    >
                      {isPostingComment ? 'Posting...' : 'Post Comment'}
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

/**
 * Routes users to the appropriate Travel module.
 * HR and Finance retain their dedicated workflows; other authenticated users
 * use the end-user travel request experience.
 */
export const TravelModule: React.FC<ITravelModuleProps> = ({
  user,
  context,
  onNavigate
}) => {
  if (user.role === UserRole.HR) {
    return <HRTravelModule user={user} context={context} />;
  }

  if (user.role === UserRole.FinanceTeam) {
    return <FinanceTravelModule user={user} context={context} />;
  }

  return (
    <EndUserTravelModule
      user={user}
      context={context}
      onNavigate={onNavigate}
    />
  );
};
