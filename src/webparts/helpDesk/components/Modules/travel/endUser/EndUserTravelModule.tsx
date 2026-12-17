import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { RoleHelper } from '../../../../services/RoleHelper';
import { TravelSPService, ITravelRequest, IProjectData } from '../../../../services/TravelSPService';
import { ExpenseService, IExpensePayload } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { KekaService, IKekaEmployee } from '../../../../services/KekaService';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { Endpoints } from '../../../../constants/endpoints';
import {
  isManagerRaiserRole,
  TRAVEL_STATUS,
  TripType
} from '../../../../constants/travelStatuses';
import { LocationAutocomplete } from '../../LocationAutocomplete';
import { TravelAuditTrail } from '../components/TravelAuditTrail';
import styles from '../../../wireframe.module.scss';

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

const getTodayLocalDateStr = (): string => {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1);
  const d = String(now.getDate());
  return `${y}-${m.length < 2 ? '0' + m : m}-${d.length < 2 ? '0' + d : d}`;
};

interface IEndUserTimelineStep {
  key: string;
  title: string;
  caption: string;
  matchKeywords: string[];
}

const getEndUserStepperIndex = (status?: string): number => {
  const s = (status || '').trim().toLowerCase();
  if (!s || s === 'request submitted' || s.indexOf('pending reporting manager') !== -1) {
    return 1;
  }
  if (
    s.indexOf('pending hr') !== -1 ||
    s.indexOf('reporting manager approved') !== -1 ||
    s.indexOf('rep.manager approved') !== -1 ||
    s.indexOf('manager approved') !== -1 ||
    s.indexOf('pending project manager') !== -1 ||
    s.indexOf('pending business head') !== -1 ||
    s.indexOf('pending bh') !== -1 ||
    s.indexOf('pending finance') !== -1
  ) {
    return 2;
  }
  if (
    s.indexOf('finance approved') !== -1 ||
    s.indexOf('pending purchase admin') !== -1 ||
    s.indexOf('pending admin') !== -1
  ) {
    return 3;
  }
  if (
    s === 'admin approved' ||
    s === 'admin_approved' ||
    s.indexOf('pending md') !== -1 ||
    s.indexOf('pending travel desk') !== -1
  ) {
    return 4;
  }
  if (
    s === 'approved' ||
    s === 'md approved' ||
    s === 'md_approved' ||
    s.indexOf('booked') !== -1 ||
    s.indexOf('completed') !== -1
  ) {
    return 5;
  }
  return 1;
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

  // Employee & Project Master Data + Create Form state
  const [kekaProfile, setKekaProfile] = React.useState<IKekaEmployee | null>(null);
  const [projects, setProjects] = React.useState<IProjectData[]>([]);

  const [requestedBy, setRequestedBy] = React.useState<string>(user.displayName || '');
  const [employeeId, setEmployeeId] = React.useState<string>('');
  const [designation, setDesignation] = React.useState<string>('');
  const [department, setDepartment] = React.useState<string>(user.department || '');
  const [du, setDu] = React.useState<string>('');
  const [isDuFromProfile, setIsDuFromProfile] = React.useState<boolean>(false);
  const [isLoadingProfile, setIsLoadingProfile] = React.useState<boolean>(false);
  const [businessUnit, setBusinessUnit] = React.useState<string>('');
  const [reportingManager, setReportingManager] = React.useState<string>('');
  const [projectName, setProjectName] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('');
  const [subproject, setSubproject] = React.useState<string>('');

  const [travelType, setTravelType] = React.useState<string>('');
  const [tripType, setTripType] = React.useState<TripType>('Domestic');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  // Hidden in UI per wireframe, preserved in state & submit payload
  const [travelClass, setTravelClass] = React.useState<string>('Economy');
  const [origin, setOrigin] = React.useState<string>('');
  const [destination, setDestination] = React.useState<string>('');
  const [departureDate, setDepartureDate] = React.useState<string>('');
  const [returnDate, setReturnDate] = React.useState<string>('');
  const [purpose, setPurpose] = React.useState<string>('');
  const [travelArrangedByCompany, setTravelArrangedByCompany] = React.useState<boolean>(true);
  const [accommodationArrangedByCompany, setAccommodationArrangedByCompany] = React.useState<boolean>(true);
  const [travelAdvanceRequired, setTravelAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  // Hidden in UI per wireframe, preserved in state & submit payload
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
    setIsLoadingProfile(true);
    try {
      const isLocalDev =
        typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
      const kekaRequestUrl =
        Endpoints.Flows.KekaLookup || (isLocalDev ? 'http://localhost:3001/keka' : '(not configured)');
      const activeDirectoryService = EmployeeDirectoryService.fromContext(context);

      // Temporary verification log requested for Create Travel Request Keka debugging
      console.log('[KEKA MODAL CHECK] Request:', {
        url: kekaRequestUrl,
        action: 'employee',
        email: user.email
      });

      const [profile, projList] = await Promise.all([
        (user.email
          ? activeDirectoryService.getEmployeeProfile(user.email)
          : activeDirectoryService.getCurrentUserProfile()
        ).catch(err => {
          console.warn('[KEKA MODAL CHECK] Lookup error:', err);
          return null;
        }),
        travelSPService.getProjectDataList().catch(() => [])
      ]);

      const emp: IKekaEmployee | null = profile
        ? {
            id: profile.employeeId,
            employeeNumber: profile.employeeId,
            displayName: profile.displayName,
            email: profile.email,
            jobTitle: profile.designation,
            department: profile.department,
            businessUnit: profile.businessUnit,
            reportingManager: profile.reportingManager
              ? {
                  id: profile.reportingManager.employeeId,
                  name: profile.reportingManager.name,
                  email: profile.reportingManager.email
                }
              : undefined
          }
        : null;

      console.log('[KEKA MODAL CHECK] Response:', profile || emp);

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
      }

      const rawDu = (profile?.du || '').trim();
      const lowerDu = rawDu.toLowerCase();
      const cleanedDu =
        !rawDu ||
        rawDu === '\u2014' ||
        rawDu === '-' ||
        lowerDu === 'not available' ||
        lowerDu === 'n/a' ||
        lowerDu === 'none'
          ? ''
          : rawDu;
      if (cleanedDu) {
        setDu(cleanedDu);
        setIsDuFromProfile(true);
      } else {
        setIsDuFromProfile(false);
      }

      if (Array.isArray(projList)) {
        setProjects(projList);
      }
    } catch (err) {
      console.warn('[EndUserTravelModule] Master data preload warning:', err);
      setIsDuFromProfile(false);
    } finally {
      setIsLoadingProfile(false);
    }
  }, [context, travelSPService, user.email, user.displayName, user.department]);

  React.useEffect(() => {
    travelSPService.getProjectDataList()
      .then(projList => {
        if (Array.isArray(projList)) setProjects(projList);
      })
      .catch(() => { /* ignore */ });

    const onClaimUpdate = (): void => {
      refreshClaims().catch(() => { /* ignore */ });
    };
    window.addEventListener('nest_expense_claim_updated', onClaimUpdate);
    return () => {
      window.removeEventListener('nest_expense_claim_updated', onClaimUpdate);
    };
  }, [travelSPService, refreshClaims]);

  React.useEffect(() => {
    if (viewState === 'create') {
      loadMasterData().catch(console.error);
    }
  }, [viewState, loadMasterData]);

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

  const handleTripTypeChange = (nextTripType: TripType): void => {
    setTripType(nextTripType);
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
    setDu('');
    setIsDuFromProfile(false);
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
    setAccommodationArrangedByCompany(true);
    setTravelAdvanceRequired(false);
    setAdvanceAmount('');
    setTotalCost('');
    setForexExchange('USD');
    setAttachedFiles([]);
    setFormErrors([]);
  };

  const handleOpenCreateModal = (): void => {
    resetCreateForm();
    setIsLoadingProfile(true);
    setViewState('create');
  };

  const handleCreateSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    if (isSubmitting) return;

    const errors: string[] = [];
    const todayStr = getTodayLocalDateStr();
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
    if (!projectName.trim()) errors.push('Project Name (Account) is mandatory.');
    if (!projectCode.trim()) errors.push('Project Code is mandatory.');
    if (!purpose.trim()) errors.push('Purpose of Travel is mandatory.');

    const costNum = Number(totalCost);
    if (!totalCost || isNaN(costNum) || costNum <= 0) {
      errors.push('Anticipated Travel Cost is mandatory and must be greater than 0.');
    }

    if (travelAdvanceRequired) {
      const advNum = Number(advanceAmount);
      if (!advanceAmount || isNaN(advNum) || advNum <= 0) {
        errors.push('Enter a valid positive Advance Amount when Travel Advance is required.');
      }
    }

    if (errors.length > 0) {
      setFormErrors(errors);
      addToast(errors[0], 'error');
      return;
    }

    setFormErrors([]);
    setIsSubmitting(true);

    const effectiveCost = costNum || 0;
    const effectiveCurrency = tripType === 'International' ? forexExchange : 'INR';
    const effectiveAdvance = travelAdvanceRequired ? Number(advanceAmount) || 0 : 0;
    const isDomesticDeputation =
      (tripType || '').trim().toLowerCase() === 'domestic' &&
      (travelType || '').trim().toLowerCase() === 'deputation';
    const isRmOrPmUser =
      isManagerRaiserRole(user.role) ||
      (user.groups || []).some(group => isManagerRaiserRole(RoleHelper.determineRole([group])));
    const initialStatus = !isRmOrPmUser
      ? TRAVEL_STATUS.PendingReportingManager
      : isDomesticDeputation
      ? TRAVEL_STATUS.PendingHRReview
      : TRAVEL_STATUS.PendingFinanceReview;

    try {
      const created = await travelSPService.createTravelRequest(
        {
          requestedBy: requestedBy.trim() || user.displayName || '',
          employeeName: requestedBy.trim() || user.displayName || '',
          employeeId: employeeId.trim(),
          designation: designation.trim(),
          department: department.trim(),
          du: du.trim(),
          businessUnit: businessUnit.trim(),
          reportingManager: reportingManager.trim(),
          projectName: projectName.trim(),
          projectCode: projectCode.trim(),
          subproject: subproject.trim(),
          travelType,
          tripType,
          modeOfTransport,
          travelClass,
          origin: origin.trim(),
          destination: destination.trim(),
          departureDate,
          returnDate,
          purpose: purpose.trim(),
          travelArrangedByCompany,
          accommodationArrangedByCompany,
          travelAdvanceRequired,
          advanceAmount: effectiveAdvance,
          anticipatedCost: effectiveCost,
          estimatedCost: effectiveCost,
          forexExchange: effectiveCurrency,
          currency: effectiveCurrency,
          status: initialStatus,
          authorEmail: user.email,
          authorName: user.displayName
        },
        attachedFiles
      );

      try {
        const mgrEmail = await kekaService.resolveManagerEmail(user.email, reportingManager);
        if (mgrEmail && created) {
          const mappedNew = await travelSPService.getTravelRequestById(created.Id || created.ID, created.Title);
          if (mappedNew) {
            await travelSPService.triggerTravelApprovalFlow(mappedNew, mgrEmail);
          }
        }
      } catch (flowErr) {
        console.warn('[EndUserTravelModule] Approval flow trigger skipped or failed:', flowErr);
      }

      addToast('Travel request submitted successfully.', 'success');
      resetCreateForm();
      setViewState('list');
      await loadRequests();
    } catch (err: any) {
      const errMsg = err?.message || 'Failed to submit travel request.';
      setFormErrors([errMsg]);
      addToast(errMsg, 'error');
    } finally {
      setIsSubmitting(false);
    }
  };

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

  const endUserTimelineSteps: IEndUserTimelineStep[] = React.useMemo(() => {
    const tripLabel = selectedTravel?.tripType || 'Domestic';
    const typeLabel = selectedTravel?.typeOfTravel || selectedTravel?.travelType || 'Business';
    return [
      {
        key: 'created',
        title: 'Ticket Created (End User)',
        caption: `Trip: ${tripLabel} • Type: ${typeLabel}`,
        matchKeywords: ['request submitted', 'ticket created', 'submitted', 'created']
      },
      {
        key: 'rm',
        title: 'Reporting Manager',
        caption: 'Verify / Edit Cost & Advance, then Approve',
        matchKeywords: ['pending reporting manager', 'reporting manager approved', 'rep.manager approved', 'manager approved', 'pending hr']
      },
      {
        key: 'finance',
        title: 'Finance Team',
        caption: 'Reviewed HR Docs & Cost',
        matchKeywords: ['pending finance', 'finance approved']
      },
      {
        key: 'admin',
        title: 'Purchase Admin (Admin Approval)',
        caption: 'Admin Head Approval',
        matchKeywords: ['pending purchase admin', 'pending admin', 'admin approved', 'admin_approved']
      },
      {
        key: 'md',
        title: 'Travel Desk: MD Approval',
        caption: 'Travel Person sets status to MD Approval',
        matchKeywords: ['pending md', 'pending travel desk', 'md approved', 'md_approved']
      },
      {
        key: 'approved',
        title: 'Approved (Final)',
        caption: 'Ready for End User Expense Claim',
        matchKeywords: ['approved', 'booked', 'tickets booked', 'completed', 'travel completed']
      }
    ];
  }, [selectedTravel]);

  const modalLabelStyle: React.CSSProperties = {
    display: 'block',
    fontSize: '12px',
    fontWeight: 600,
    color: '#334155',
    marginBottom: '5px'
  };

  const modalInputStyle: React.CSSProperties = {
    width: '100%',
    boxSizing: 'border-box',
    padding: '8px 11px',
    borderRadius: '6px',
    border: '1px solid #cbd5e1',
    backgroundColor: '#ffffff',
    color: '#0f172a',
    fontSize: '13px',
    minHeight: '36px'
  };

  const getStepTimestamp = (stepIdx: number): string => {
    if (!selectedTravel) return '';
    if (stepIdx === 0) {
      return timelineItems[0]?.created || selectedTravel.created || '';
    }
    const step = endUserTimelineSteps[stepIdx];
    if (!step) return '';
    for (let i = timelineItems.length - 1; i >= 0; i--) {
      const txStatus = (timelineItems[i].status || '').toLowerCase();
      if (step.matchKeywords.some(kw => txStatus.indexOf(kw) !== -1)) {
        return timelineItems[i].created || '';
      }
    }
    return '';
  };

  const getDetailCurrencyLabel = (req: ITravelRequest): string => {
    if (req.tripType === 'International' && req.forexExchange) {
      return req.forexExchange;
    }
    return req.currency || 'INR';
  };

  const isDetailTerminal = selectedTravel ? isTravelTerminalStatus(selectedTravel.status) : false;
  const activeStepIndex = selectedTravel ? getEndUserStepperIndex(selectedTravel.status) : 1;
  const maxProgressedStepBeforeTerminal = React.useMemo(() => {
    if (!selectedTravel || !isDetailTerminal) return activeStepIndex;
    let highest = 0;
    timelineItems.forEach(tx => {
      const st = (tx.status || '').toLowerCase();
      if (st.indexOf('cancel') !== -1 || st.indexOf('reject') !== -1) return;
      const idxStep = getEndUserStepperIndex(tx.status);
      if (idxStep > highest) highest = idxStep;
    });
    return highest;
  }, [selectedTravel, isDetailTerminal, activeStepIndex, timelineItems]);

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto' }}>
      {/* Toast Notifications */}
      {toasts.length > 0 && (
        <div className={styles.toastContainer}>
          {toasts.map(t => (
            <div
              key={t.id}
              className={`${styles.toast} ${
                t.type === 'success'
                  ? styles.toastSuccess
                  : t.type === 'error'
                  ? styles.toastError
                  : ''
              }`}
            >
              <span>{t.type === 'success' ? '✓' : t.type === 'error' ? '✕' : 'ℹ'}</span>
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

      {/* LIST VIEW (remains visible behind Create Modal) */}
      {(viewState === 'list' || viewState === 'create') && (
        <div>
          <div
            className={styles.pageHeader}
            style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}
          >
            <div>
              <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
                ✈ My Travel Requests
              </div>
              <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
                Submit and track your Business &amp; Deputation travel requests, approvals, and expenses
              </div>
            </div>
            <button
              type="button"
              onClick={handleOpenCreateModal}
              style={{
                backgroundColor: '#2563eb',
                color: '#ffffff',
                border: 'none',
                borderRadius: '8px',
                padding: '10px 18px',
                fontWeight: 600,
                fontSize: '13.5px',
                cursor: 'pointer'
              }}
            >
              + Create Travel Request
            </button>
          </div>

          {expenseCheckError && (
            <div
              style={{
                backgroundColor: '#fffbeb',
                border: '1px solid #fde68a',
                color: '#92400e',
                borderRadius: '8px',
                padding: '10px 14px',
                fontSize: '12.5px',
                marginBottom: '16px'
              }}
            >
              <strong>Expense verification warning:</strong> {expenseCheckError}
            </div>
          )}

          {/* Filter Bar */}
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '14px 16px',
              marginBottom: '18px',
              display: 'flex',
              flexWrap: 'wrap',
              gap: '12px',
              alignItems: 'center'
            }}
          >
            <input
              type="text"
              value={searchQuery}
              onChange={e => setSearchQuery(e.target.value)}
              placeholder="Search by Request #, Destination, Project, or Type..."
              style={{
                flex: '1 1 260px',
                padding: '8px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px'
              }}
            />
            <select
              value={statusFilter}
              onChange={e => setStatusFilter(e.target.value)}
              aria-label="Filter by status"
              style={{
                padding: '8px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px',
                backgroundColor: '#ffffff'
              }}
            >
              <option value="ALL">All Statuses ({totalCount})</option>
              <option value="Pending Reporting Manager">Pending Reporting Manager</option>
              <option value="Pending HR Review">Pending HR Review</option>
              <option value="Pending Finance Review">Pending Finance Review</option>
              <option value="Pending Purchase Admin">Pending Purchase Admin</option>
              <option value="Admin Approved">Admin Approved</option>
              <option value="APPROVED">Approved (Expense Ready)</option>
              <option value="CANCELLED">Cancelled / Rejected</option>
            </select>
            <select
              value={sortOrder}
              onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
              aria-label="Sort requests"
              style={{
                padding: '8px 12px',
                borderRadius: '6px',
                border: '1px solid #cbd5e1',
                fontSize: '13px',
                backgroundColor: '#ffffff'
              }}
            >
              <option value="newest">Newest First</option>
              <option value="oldest">Oldest First</option>
            </select>
          </div>

          {/* Error State */}
          {loadError && (
            <div
              style={{
                backgroundColor: '#fef2f2',
                border: '1px solid #fecaca',
                color: '#991b1b',
                borderRadius: '8px',
                padding: '14px 16px',
                marginBottom: '16px',
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: '12px'
              }}
            >
              <span style={{ fontSize: '13px' }}>{loadError}</span>
              <button
                type="button"
                onClick={() => loadRequests()}
                style={{
                  padding: '6px 12px',
                  borderRadius: '6px',
                  border: '1px solid #dc2626',
                  backgroundColor: '#ffffff',
                  color: '#dc2626',
                  fontWeight: 600,
                  fontSize: '12px',
                  cursor: 'pointer'
                }}
              >
                Retry
              </button>
            </div>
          )}

          {/* Loading State */}
          {isLoading ? (
            <div
              style={{
                backgroundColor: '#ffffff',
                borderRadius: '10px',
                border: '1px solid #e2e8f0',
                padding: '48px 20px',
                textAlign: 'center',
                color: '#64748b',
                fontSize: '14px'
              }}
            >
              Loading your travel requests from SharePoint...
            </div>
          ) : filteredRequests.length === 0 ? (
            /* Empty State */
            <div
              style={{
                backgroundColor: '#ffffff',
                borderRadius: '10px',
                border: '1px solid #e2e8f0',
                padding: '48px 20px',
                textAlign: 'center'
              }}
            >
              <div style={{ fontSize: '32px', marginBottom: '10px' }}>{'✈'}</div>
              <div style={{ fontSize: '16px', fontWeight: 700, color: '#0f172a', marginBottom: '6px' }}>
                No travel requests found
              </div>
              <div style={{ fontSize: '13px', color: '#64748b', marginBottom: '18px' }}>
                {requests.length === 0
                  ? 'You have not submitted any travel requests yet.'
                  : 'No requests match your current search or filter criteria.'}
              </div>
              {requests.length === 0 && (
                <button
                  type="button"
                  onClick={handleOpenCreateModal}
                  style={{
                    backgroundColor: '#2563eb',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: '8px',
                    padding: '9px 18px',
                    fontWeight: 600,
                    fontSize: '13px',
                    cursor: 'pointer'
                  }}
                >
                  + Create Travel Request
                </button>
              )}
            </div>
          ) : (
            /* Wireframe 7-Column List Table */
            <div
              style={{
                backgroundColor: '#ffffff',
                borderRadius: '10px',
                border: '1px solid #e2e8f0',
                overflowX: 'auto',
                boxShadow: '0 1px 3px rgba(15, 23, 42, 0.04)'
              }}
            >
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', textAlign: 'left', minWidth: '860px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569', fontSize: '11.5px', textTransform: 'uppercase', letterSpacing: '0.03em' }}>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Request #</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Requested By</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Trip / Type of Travel / Transport</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Destination &amp; Dates</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Anticipated Cost</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700 }}>Status</th>
                    <th style={{ padding: '12px 14px', fontWeight: 700, textAlign: 'right' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredRequests.map(req => {
                    const badgeStyle = getStatusBadgeStyle(req.status);
                    const linkedExpense = findExpenseForTravel(req);
                    const canAddExp = isTravelApprovedForExpense(req.status);
                    const canCancel = !isTravelTerminalStatus(req.status) && !linkedExpense && !expenseCheckError;
                    const typeVal = req.typeOfTravel || req.travelType || 'Business';
                    const isDeputation = typeVal.toLowerCase() === 'deputation';
                    const costCurrency = getDetailCurrencyLabel(req);
                    const rawCost = Number(req.anticipatedCost || req.estimatedCost || 0);

                    return (
                      <tr
                        key={req.id}
                        style={{ borderBottom: '1px solid #f1f5f9', cursor: 'pointer' }}
                        onClick={() => handleOpenDetail(req)}
                      >
                        <td style={{ padding: '12px 14px', fontWeight: 700, color: '#1d4ed8', whiteSpace: 'nowrap' }}>
                          {req.travelNumber}
                        </td>
                        <td style={{ padding: '12px 14px' }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>
                            {req.requestedBy || req.employeeName || user.displayName || '—'}
                          </div>
                          <div style={{ fontSize: '11.5px', color: '#64748b' }}>
                            {req.department || '—'}
                          </div>
                        </td>
                        <td style={{ padding: '12px 14px' }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>
                            {req.tripType || 'Domestic'}
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginTop: '4px', flexWrap: 'wrap' }}>
                            <span
                              style={{
                                display: 'inline-block',
                                fontSize: '10.5px',
                                fontWeight: 700,
                                padding: '2px 7px',
                                borderRadius: '4px',
                                backgroundColor: isDeputation ? '#ffedd5' : '#e0e7ff',
                                color: isDeputation ? '#c2410c' : '#3730a3',
                                border: `1px solid ${isDeputation ? '#fed7aa' : '#c7d2fe'}`
                              }}
                            >
                              {typeVal}
                            </span>
                            <span style={{ fontSize: '11.5px', color: '#64748b' }}>
                              {'•'} {req.modeOfTransport || 'Flight'}
                            </span>
                          </div>
                        </td>
                        <td style={{ padding: '12px 14px' }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>
                            {req.origin ? `${req.origin} → ${req.destination}` : req.destination}
                          </div>
                          <div style={{ fontSize: '11.5px', color: '#64748b', marginTop: '2px' }}>
                            {req.departureDate} to {req.returnDate}
                          </div>
                        </td>
                        <td style={{ padding: '12px 14px', fontWeight: 700, color: '#0f172a', whiteSpace: 'nowrap' }}>
                          {costCurrency} {rawCost.toLocaleString('en-IN')}
                        </td>
                        <td style={{ padding: '12px 14px' }}>
                          <span
                            style={{
                              display: 'inline-block',
                              padding: '4px 10px',
                              borderRadius: '999px',
                              fontSize: '11px',
                              fontWeight: 700,
                              backgroundColor: badgeStyle.bg,
                              color: badgeStyle.color,
                              border: `1px solid ${badgeStyle.border}`,
                              whiteSpace: 'nowrap'
                            }}
                          >
                            {req.status}
                          </span>
                        </td>
                        <td
                          style={{ padding: '12px 14px', textAlign: 'right', whiteSpace: 'nowrap' }}
                          onClick={e => e.stopPropagation()}
                        >
                          <div style={{ display: 'inline-flex', gap: '6px', flexWrap: 'wrap', justifyContent: 'flex-end' }}>
                            <button
                              type="button"
                              onClick={() => handleOpenDetail(req)}
                              style={{
                                padding: '5px 10px',
                                borderRadius: '6px',
                                border: '1px solid #cbd5e1',
                                backgroundColor: '#ffffff',
                                color: '#334155',
                                fontSize: '12px',
                                fontWeight: 600,
                                cursor: 'pointer'
                              }}
                            >
                              View Details
                            </button>
                            {canAddExp && (
                              <button
                                type="button"
                                onClick={() => handleAddExpense(req)}
                                style={{
                                  padding: '5px 10px',
                                  borderRadius: '6px',
                                  border: 'none',
                                  backgroundColor: '#16a34a',
                                  color: '#ffffff',
                                  fontSize: '12px',
                                  fontWeight: 600,
                                  cursor: 'pointer'
                                }}
                              >
                                + Add Expense
                              </button>
                            )}
                            {canCancel && (
                              <button
                                type="button"
                                onClick={() => handleOpenCancelModal(req)}
                                style={{
                                  padding: '5px 10px',
                                  borderRadius: '6px',
                                  border: '1px solid #fca5a5',
                                  backgroundColor: '#fef2f2',
                                  color: '#dc2626',
                                  fontSize: '12px',
                                  fontWeight: 600,
                                  cursor: 'pointer'
                                }}
                              >
                                Cancel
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

      {/* CREATE TRAVEL REQUEST MODAL (Wireframe layout) */}
      {viewState === 'create' && (
        <div
          className={styles.travelModalBackdrop}
          onClick={() => !isSubmitting && setViewState('list')}
        >
          <div
            className={styles.travelModalDialog}
            role="dialog"
            aria-modal="true"
            aria-labelledby="create-travel-modal-title"
            onClick={e => e.stopPropagation()}
          >
            {/* Modal Header */}
            <div
              style={{
                display: 'flex',
                alignItems: 'flex-start',
                justifyContent: 'space-between',
                gap: '12px',
                padding: '20px 24px 16px 24px',
                borderBottom: '1px solid #e2e8f0'
              }}
            >
              <div>
                <h2
                  id="create-travel-modal-title"
                  style={{ margin: 0, fontSize: '19px', fontWeight: 800, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '8px' }}
                >
                  <span>{'✈'}</span>
                  <span>Create Travel Request</span>
                </h2>
                <p style={{ margin: '4px 0 0 0', fontSize: '12.5px', color: '#64748b' }}>
                  Official NeST travel requisition form. Employee details auto-populated from Keka HRMS.
                </p>
              </div>
              <button
                type="button"
                aria-label="Close modal"
                disabled={isSubmitting}
                onClick={() => setViewState('list')}
                style={{
                  border: 'none',
                  background: 'transparent',
                  color: '#64748b',
                  fontSize: '20px',
                  lineHeight: 1,
                  padding: '4px 6px',
                  cursor: isSubmitting ? 'not-allowed' : 'pointer',
                  borderRadius: '6px'
                }}
              >
                {'✕'}
              </button>
            </div>

            <form onSubmit={handleCreateSubmit} style={{ padding: '18px 24px 22px 24px' }}>
              {/* AUTO-POPULATED PROFILE & UNIT (KEKA HRMS) */}
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  borderRadius: '8px',
                  padding: '14px 16px',
                  marginBottom: '18px'
                }}
              >
                <div
                  style={{
                    fontSize: '11px',
                    fontWeight: 700,
                    letterSpacing: '0.04em',
                    color: '#1d4ed8',
                    textTransform: 'uppercase',
                    marginBottom: '10px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '5px'
                  }}
                >
                  <span>{'⚡'}</span>
                  <span>AUTO-POPULATED PROFILE &amp; UNIT (KEKA HRMS)</span>
                </div>
                <div className={styles.travelGrid3} style={{ fontSize: '12.5px', color: '#475569', alignItems: 'center' }}>
                  <div>
                    Requested By:{' '}
                    <strong style={{ color: '#0f172a' }}>{requestedBy || user.displayName || '—'}</strong>
                  </div>
                  <div>
                    Department:{' '}
                    <strong style={{ color: '#0f172a' }}>{department || user.department || '—'}</strong>
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    <span>DU (Delivery Unit):</span>
                    {!isLoadingProfile && !isDuFromProfile ? (
                      <select
                        aria-label="DU (Delivery Unit)"
                        value={du}
                        onChange={e => setDu(e.target.value)}
                        style={{
                          ...modalInputStyle,
                          width: 'auto',
                          minWidth: '115px',
                          minHeight: '28px',
                          padding: '2px 8px',
                          fontSize: '12px',
                          fontWeight: 600
                        }}
                      >
                        <option value="">Select DU</option>
                        <option value="DU-1">DU-1</option>
                        <option value="DU-2">DU-2</option>
                        <option value="DU-3">DU-3</option>
                      </select>
                    ) : (
                      <span
                        style={{
                          display: 'inline-block',
                          backgroundColor: '#ffffff',
                          border: '1px solid #cbd5e1',
                          borderRadius: '4px',
                          padding: '2px 8px',
                          fontWeight: 700,
                          color: '#0f172a',
                          fontSize: '12px'
                        }}
                      >
                        {du || '—'}
                      </span>
                    )}
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    <span>Business Unit:</span>
                    <span
                      style={{
                        display: 'inline-block',
                        backgroundColor: '#ffffff',
                        border: '1px solid #cbd5e1',
                        borderRadius: '4px',
                        padding: '2px 8px',
                        fontWeight: 700,
                        color: '#0f172a',
                        fontSize: '12px'
                      }}
                    >
                      {businessUnit || '—'}
                    </span>
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                    <span>Reporting Manager:</span>
                    <span
                      style={{
                        display: 'inline-block',
                        backgroundColor: '#ffffff',
                        border: '1px solid #cbd5e1',
                        borderRadius: '4px',
                        padding: '2px 8px',
                        fontWeight: 700,
                        color: '#0f172a',
                        fontSize: '12px'
                      }}
                    >
                      {reportingManager || '—'}
                    </span>
                  </div>
                  <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                    Email:{' '}
                    <strong style={{ color: '#0f172a' }}>{kekaProfile?.email || user.email || '—'}</strong>
                  </div>
                </div>
              </div>

              {/* Validation Errors */}
              {formErrors.length > 0 && (
                <div
                  style={{
                    backgroundColor: '#fef2f2',
                    border: '1px solid #fecaca',
                    color: '#b91c1c',
                    borderRadius: '8px',
                    padding: '10px 14px',
                    marginBottom: '16px',
                    fontSize: '12.5px'
                  }}
                >
                  <div style={{ fontWeight: 700, marginBottom: '4px' }}>Please fix the following before submitting:</div>
                  <ul style={{ margin: 0, paddingLeft: '18px' }}>
                    {formErrors.map((err, i) => (
                      <li key={i}>{err}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Row 1 (3 cols): Trip Type*, Type of Travel* (NEW badge), Mode of Transport* */}
              <div className={styles.travelGrid3} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Trip Type <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <select
                    value={tripType}
                    onChange={e => handleTripTypeChange(e.target.value as TripType)}
                    style={modalInputStyle}
                  >
                    {TRIP_TYPES.map(t => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={{ ...modalLabelStyle, display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <span>
                      Type of Travel <span style={{ color: '#dc2626' }}>*</span>
                    </span>
                    <span
                      style={{
                        backgroundColor: '#dcfce7',
                        color: '#15803d',
                        fontSize: '10px',
                        fontWeight: 700,
                        padding: '1px 6px',
                        borderRadius: '4px',
                        letterSpacing: '0.03em'
                      }}
                    >
                      NEW
                    </span>
                  </label>
                  <select
                    value={travelType}
                    onChange={e => setTravelType(e.target.value)}
                    style={modalInputStyle}
                  >
                    <option value="">Select Type of Travel</option>
                    {TRAVEL_TYPES.map(t => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label style={modalLabelStyle}>
                    Mode of Transport <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <select
                    value={modeOfTransport}
                    onChange={e => handleModeChange(e.target.value)}
                    style={modalInputStyle}
                  >
                    {TRANSPORT_MODES.map(m => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* Row 2 (2 cols): Origin*, Destination* */}
              <div className={styles.travelGrid2} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Origin <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <LocationAutocomplete
                    value={origin}
                    onChange={setOrigin}
                    placeholder="e.g. Kochi"
                    countrycodes={tripType === 'Domestic' ? 'in' : undefined}
                    style={modalInputStyle}
                    required
                  />
                </div>
                <div>
                  <label style={modalLabelStyle}>
                    Destination <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <LocationAutocomplete
                    value={destination}
                    onChange={setDestination}
                    placeholder={tripType === 'Domestic' ? 'e.g. Bengaluru' : 'e.g. Munich'}
                    countrycodes={tripType === 'Domestic' ? 'in' : undefined}
                    style={modalInputStyle}
                    required
                  />
                </div>
              </div>

              {/* Row 3 (2 cols): Departure Date*, Return Date* */}
              <div className={styles.travelGrid2} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Departure Date <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <input
                    type="date"
                    min={getTodayLocalDateStr()}
                    value={departureDate}
                    onChange={e => handleDepartureDateChange(e.target.value)}
                    style={modalInputStyle}
                  />
                </div>
                <div>
                  <label style={modalLabelStyle}>
                    Return Date <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <input
                    type="date"
                    min={departureDate || getTodayLocalDateStr()}
                    value={returnDate}
                    onChange={e => setReturnDate(e.target.value)}
                    style={modalInputStyle}
                  />
                </div>
              </div>

              {/* Row 4 (3 cols): Project Name (Account)*, Project Code*, Subproject */}
              <div className={styles.travelGrid3} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Project Name (Account) <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  {projectGroups.length > 0 ? (
                    <select
                      value={projectName}
                      onChange={e => handleProjectNameChange(e.target.value)}
                      style={modalInputStyle}
                    >
                      <option value="">Select Project / Account</option>
                      {projectGroups.map(name => (
                        <option key={name} value={name}>
                          {name}
                        </option>
                      ))}
                    </select>
                  ) : (
                    <input
                      type="text"
                      value={projectName}
                      onChange={e => setProjectName(e.target.value)}
                      placeholder="e.g. Automotive ADAS"
                      style={modalInputStyle}
                    />
                  )}
                </div>

                <div>
                  <label style={modalLabelStyle}>
                    Project Code <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  {matchingProjectVariants.length > 0 ? (
                    <select
                      value={projectCode}
                      onChange={e => handleProjectCodeChange(e.target.value)}
                      style={modalInputStyle}
                    >
                      <option value="">Select Project Code</option>
                      {matchingProjectVariants.map(v => (
                        <option key={v.projectCode} value={v.projectCode}>
                          {v.projectCode}
                        </option>
                      ))}
                    </select>
                  ) : (
                    <input
                      type="text"
                      value={projectCode}
                      onChange={e => setProjectCode(e.target.value)}
                      placeholder="e.g. PRJ-ADAS-01"
                      style={modalInputStyle}
                    />
                  )}
                </div>

                <div>
                  <label style={modalLabelStyle}>Subproject</label>
                  <input
                    type="text"
                    value={subproject}
                    onChange={e => setSubproject(e.target.value)}
                    placeholder="e.g. Sensor Fusion Q4"
                    style={modalInputStyle}
                  />
                </div>
              </div>

              {/* Row 5: Purpose of Travel* */}
              <div style={{ marginBottom: '14px' }}>
                <label style={modalLabelStyle}>
                  Purpose of Travel <span style={{ color: '#dc2626' }}>*</span>
                </label>
                <textarea
                  rows={2}
                  value={purpose}
                  onChange={e => setPurpose(e.target.value)}
                  placeholder="Client technical workshop & hardware integration"
                  style={{ ...modalInputStyle, minHeight: '64px', resize: 'vertical' }}
                />
              </div>

              {/* Row 6: Anticipated Travel Cost (half width, + Currency for International) */}
              <div className={styles.travelGrid2} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Anticipated Travel Cost ({tripType === 'International' ? forexExchange : 'INR ₹'}){' '}
                    <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="1"
                    value={totalCost}
                    onChange={e => setTotalCost(e.target.value)}
                    placeholder="e.g. 24000"
                    style={modalInputStyle}
                  />
                </div>
                {tripType === 'International' ? (
                  <div>
                    <label style={modalLabelStyle}>Currency (International)</label>
                    <select
                      value={forexExchange}
                      onChange={e => setForexExchange(e.target.value)}
                      style={modalInputStyle}
                    >
                      {FOREX_CURRENCIES.map(cur => (
                        <option key={cur} value={cur}>
                          {cur}
                        </option>
                      ))}
                    </select>
                  </div>
                ) : (
                  <div />
                )}
              </div>

              {/* Row 7: Light grey bar with 3 arrangement/advance checkboxes */}
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  borderRadius: '8px',
                  padding: '11px 14px',
                  marginBottom: travelAdvanceRequired ? '12px' : '20px',
                  display: 'flex',
                  flexWrap: 'wrap',
                  gap: '20px',
                  alignItems: 'center',
                  fontSize: '13px',
                  color: '#1e293b'
                }}
              >
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 500 }}>
                  <input
                    type="checkbox"
                    checked={travelArrangedByCompany}
                    onChange={e => setTravelArrangedByCompany(e.target.checked)}
                    style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
                  />
                  <span>Travel Arranged by Company</span>
                </label>

                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 500 }}>
                  <input
                    type="checkbox"
                    checked={accommodationArrangedByCompany}
                    onChange={e => setAccommodationArrangedByCompany(e.target.checked)}
                    style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
                  />
                  <span>Accommodation Arranged by Company</span>
                </label>

                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 500 }}>
                  <input
                    type="checkbox"
                    checked={travelAdvanceRequired}
                    onChange={e => {
                      setTravelAdvanceRequired(e.target.checked);
                      if (!e.target.checked) setAdvanceAmount('');
                    }}
                    style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
                  />
                  <span>Travel Advance Required</span>
                </label>
              </div>

              {travelAdvanceRequired && (
                <div className={styles.travelGrid2} style={{ marginBottom: '20px' }}>
                  <div>
                    <label style={modalLabelStyle}>
                      Advance Amount (INR) <span style={{ color: '#dc2626' }}>*</span>
                    </label>
                    <input
                      type="number"
                      min="1"
                      step="1"
                      value={advanceAmount}
                      onChange={e => setAdvanceAmount(e.target.value)}
                      placeholder="Enter required advance amount in INR"
                      style={modalInputStyle}
                    />
                  </div>
                  <div />
                </div>
              )}

              {/* Modal Footer */}
              <div
                style={{
                  display: 'flex',
                  justifyContent: 'flex-end',
                  alignItems: 'center',
                  gap: '10px',
                  paddingTop: '14px',
                  borderTop: '1px solid #f1f5f9'
                }}
              >
                <button
                  type="button"
                  disabled={isSubmitting}
                  onClick={() => setViewState('list')}
                  style={{
                    padding: '9px 18px',
                    borderRadius: '7px',
                    border: '1px solid #cbd5e1',
                    backgroundColor: '#ffffff',
                    color: '#0f172a',
                    fontSize: '13px',
                    fontWeight: 600,
                    cursor: isSubmitting ? 'not-allowed' : 'pointer'
                  }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={isSubmitting}
                  style={{
                    padding: '9px 20px',
                    borderRadius: '7px',
                    border: 'none',
                    backgroundColor: isSubmitting ? '#93c5fd' : '#2563eb',
                    color: '#ffffff',
                    fontSize: '13px',
                    fontWeight: 600,
                    cursor: isSubmitting ? 'not-allowed' : 'pointer'
                  }}
                >
                  {isSubmitting ? 'Submitting...' : 'Submit Request → Reporting Manager'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* DETAIL VIEW (Wireframe 2-column layout) */}
      {viewState === 'detail' && selectedTravel && (
        <div>
          {/* Top Header */}
          <div
            style={{
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px',
              marginBottom: '18px'
            }}
          >
            <div>
              <h2 style={{ margin: 0, fontSize: '21px', fontWeight: 800, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span>{'✈'}</span>
                <span>Travel Request: {selectedTravel.travelNumber}</span>
              </h2>
            </div>

            <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
              {isTravelApprovedForExpense(selectedTravel.status) && (
                <button
                  type="button"
                  onClick={() => handleAddExpense(selectedTravel)}
                  style={{
                    backgroundColor: '#16a34a',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: '7px',
                    padding: '8px 16px',
                    fontSize: '13px',
                    fontWeight: 700,
                    cursor: 'pointer'
                  }}
                >
                  + Add Expense
                </button>
              )}
              <button
                type="button"
                onClick={() => setViewState('list')}
                style={{
                  backgroundColor: '#ffffff',
                  color: '#0f172a',
                  border: '1px solid #cbd5e1',
                  borderRadius: '7px',
                  padding: '8px 14px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                {'←'} Back to List
              </button>
            </div>
          </div>

          {detailError ? (
            <div
              style={{
                backgroundColor: '#fef2f2',
                border: '1px solid #fecaca',
                color: '#b91c1c',
                borderRadius: '8px',
                padding: '16px',
                fontSize: '13px'
              }}
            >
              {detailError}
            </div>
          ) : (
            <div className={styles.travelDetailLayout}>
              {/* LEFT COLUMN (wide): Travel Requisition Details + Role Action (End User) */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '18px', minWidth: 0 }}>
                {/* Card A: Travel Requisition Details */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '10px',
                    border: '1px solid #e2e8f0',
                    padding: '20px',
                    boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)'
                  }}
                >
                  <h3 style={{ margin: '0 0 14px 0', fontSize: '15.5px', fontWeight: 700, color: '#0f172a' }}>
                    Travel Requisition Details
                  </h3>

                  <div
                    style={{
                      backgroundColor: '#f8fafc',
                      border: '1px solid #f1f5f9',
                      borderRadius: '8px',
                      padding: '16px'
                    }}
                  >
                    <div className={styles.travelReqDetailsGrid} style={{ fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Requested By:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {selectedTravel.requestedBy || selectedTravel.employeeName || '—'}
                        </strong>
                      </div>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Dept / DU / BU:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {[
                            selectedTravel.department || '—',
                            selectedTravel.du || '—',
                            selectedTravel.businessUnit || '—'
                          ].join(' / ')}
                        </strong>
                      </div>

                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Trip Type:{' '}
                        <strong style={{ color: '#0f172a' }}>{selectedTravel.tripType || 'Domestic'}</strong>
                      </div>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Type of Travel:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {selectedTravel.typeOfTravel || selectedTravel.travelType || 'Business'}
                        </strong>
                      </div>

                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Route:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {selectedTravel.origin
                            ? `${selectedTravel.origin} → ${selectedTravel.destination}`
                            : selectedTravel.destination || '—'}
                        </strong>
                      </div>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Mode:{' '}
                        <strong style={{ color: '#0f172a' }}>{selectedTravel.modeOfTransport || '—'}</strong>
                      </div>

                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Dates:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {selectedTravel.departureDate || '—'} to {selectedTravel.returnDate || '—'}
                        </strong>
                      </div>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Project:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {selectedTravel.projectName || '—'}
                          {selectedTravel.projectCode ? ` (${selectedTravel.projectCode})` : ''}
                        </strong>
                      </div>

                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Anticipated Cost:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {getDetailCurrencyLabel(selectedTravel)}{' '}
                          {Number(selectedTravel.anticipatedCost || selectedTravel.estimatedCost || 0).toLocaleString('en-IN')}
                        </strong>
                      </div>
                      <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
                        Travel Advance Cost:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          INR {Number(selectedTravel.advanceAmount || 0).toLocaleString('en-IN')}
                        </strong>
                      </div>

                      <div style={{ gridColumn: '1 / -1', minWidth: 0, overflowWrap: 'anywhere' }}>
                        Arrangements:{' '}
                        <strong style={{ color: '#0f172a' }}>
                          {[
                            selectedTravel.travelArrangedByCompany ? 'Co. Travel' : null,
                            selectedTravel.accommodationArrangedByCompany ? 'Co. Accom' : null
                          ]
                            .filter(Boolean)
                            .join(' / ') || 'Self Arranged'}
                        </strong>
                      </div>

                      <div style={{ gridColumn: '1 / -1', minWidth: 0, overflowWrap: 'anywhere' }}>
                        Purpose:{' '}
                        <span style={{ color: '#1e293b' }}>{selectedTravel.purpose || '—'}</span>
                      </div>
                    </div>
                  </div>

                  {attachments.length > 0 && (
                    <div style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px solid #e2e8f0' }}>
                      <div style={{ fontSize: '11.5px', fontWeight: 700, color: '#64748b', marginBottom: '6px' }}>
                        Supporting Documents
                      </div>
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                        {attachments.map(att => (
                          <a
                            key={att.ServerRelativeUrl}
                            href={att.ServerRelativeUrl}
                            target="_blank"
                            rel="noopener noreferrer"
                            style={{
                              padding: '4px 10px',
                              borderRadius: '6px',
                              border: '1px solid #cbd5e1',
                              backgroundColor: '#f8fafc',
                              color: '#1d4ed8',
                              fontSize: '12px',
                              textDecoration: 'none'
                            }}
                          >
                            {att.FileName}
                          </a>
                        ))}
                      </div>
                    </div>
                  )}
                </div>

                {/* Card B: Role Action (End User) + Dynamic UI Audit Trail */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '10px',
                    border: '1px solid #e2e8f0',
                    padding: '20px',
                    boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)'
                  }}
                >
                  <h3 style={{ margin: '0 0 14px 0', fontSize: '15.5px', fontWeight: 700, color: '#0f172a' }}>
                    Role Action (End User)
                  </h3>

                  <div
                    style={{
                      backgroundColor: '#eff6ff',
                      border: '1px solid #bfdbfe',
                      borderRadius: '8px',
                      padding: '12px 14px',
                      fontSize: '13px',
                      color: '#1e3a8a',
                      marginBottom: '16px',
                      lineHeight: 1.5
                    }}
                  >
                    Viewing as <strong>End User</strong>. Current stage:{' '}
                    <strong>{selectedTravel.status || 'Request submitted'}</strong>.
                    {linkedExpenseForDetail && (
                      <div style={{ marginTop: '4px', color: '#991b1b', fontWeight: 600 }}>
                        Linked expense claim ({linkedExpenseForDetail.claimReference || 'Claim'}) exists — cancellation is disabled.
                      </div>
                    )}
                    {expenseCheckError && !linkedExpenseForDetail && (
                      <div style={{ marginTop: '4px', color: '#92400e', fontWeight: 600 }}>
                        {expenseCheckError}
                      </div>
                    )}
                  </div>

                  <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap', marginBottom: '20px' }}>
                    <button
                      type="button"
                      disabled={!!linkedExpenseForDetail || !!expenseCheckError || isTravelTerminalStatus(selectedTravel.status)}
                      onClick={() => handleOpenCancelModal(selectedTravel)}
                      style={{
                        backgroundColor:
                          !!linkedExpenseForDetail || !!expenseCheckError || isTravelTerminalStatus(selectedTravel.status)
                            ? '#f1f5f9'
                            : '#dc2626',
                        color:
                          !!linkedExpenseForDetail || !!expenseCheckError || isTravelTerminalStatus(selectedTravel.status)
                            ? '#94a3b8'
                            : '#ffffff',
                        border: 'none',
                        borderRadius: '7px',
                        padding: '9px 16px',
                        fontSize: '13px',
                        fontWeight: 700,
                        cursor:
                          !!linkedExpenseForDetail || !!expenseCheckError || isTravelTerminalStatus(selectedTravel.status)
                            ? 'not-allowed'
                            : 'pointer'
                      }}
                    >
                      {'✕'} Cancel Request
                    </button>
                    <span style={{ fontSize: '12px', color: '#64748b' }}>
                      (Available throughout &amp; before expense creation)
                    </span>
                  </div>

                  <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: '14px' }}>
                    <div style={{ fontSize: '13px', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
                      Dynamic UI Audit Trail
                    </div>
                    <TravelAuditTrail
                      auditTrailRaw={selectedTravel.auditTrail}
                      transactions={timelineItems}
                    />
                  </div>
                </div>
              </div>

              {/* RIGHT COLUMN (narrower): Status Timeline + Coordination Comments */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '18px', minWidth: 0 }}>
                {/* Card: Status Timeline */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '10px',
                    border: '1px solid #e2e8f0',
                    padding: '20px',
                    boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)'
                  }}
                >
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: '10px',
                      marginBottom: '18px',
                      flexWrap: 'wrap'
                    }}
                  >
                    <h3 style={{ margin: 0, fontSize: '15.5px', fontWeight: 700, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '7px' }}>
                      <span>{'📦'}</span>
                      <span>Status Timeline</span>
                    </h3>
                    {(() => {
                      const badge = getStatusBadgeStyle(selectedTravel.status);
                      return (
                        <span
                          style={{
                            padding: '4px 10px',
                            borderRadius: '999px',
                            fontSize: '11.5px',
                            fontWeight: 700,
                            backgroundColor: badge.bg,
                            color: badge.color,
                            border: `1px solid ${badge.border}`
                          }}
                        >
                          {selectedTravel.status || 'Pending Reporting Manager'}
                        </span>
                      );
                    })()}
                  </div>

                  {isLoadingDetail ? (
                    <div style={{ fontSize: '12.5px', color: '#64748b' }}>Loading status history...</div>
                  ) : (
                    <div style={{ display: 'flex', flexDirection: 'column' }}>
                      {endUserTimelineSteps.map((step, idx) => {
                        const isTerminalStopped = isDetailTerminal;
                        const isCompleted = isTerminalStopped
                          ? idx <= maxProgressedStepBeforeTerminal
                          : idx < activeStepIndex || (idx === 5 && activeStepIndex === 5);
                        const isCurrent = !isTerminalStopped && idx === activeStepIndex && !isCompleted;
                        const ts = isCompleted || (isCurrent && idx === 0) ? getStepTimestamp(idx) : '';
                        const hasNextLine = idx < endUserTimelineSteps.length - 1 || isTerminalStopped;

                        return (
                          <div key={step.key} style={{ display: 'flex', alignItems: 'stretch', gap: '12px' }}>
                            {/* Left indicator + vertical connector */}
                            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', width: '24px', flexShrink: 0 }}>
                              {isCompleted ? (
                                <div
                                  style={{
                                    width: '22px',
                                    height: '22px',
                                    borderRadius: '50%',
                                    backgroundColor: '#16a34a',
                                    color: '#ffffff',
                                    display: 'flex',
                                    alignItems: 'center',
                                    justifyContent: 'center',
                                    fontSize: '12px',
                                    fontWeight: 800,
                                    flexShrink: 0
                                  }}
                                >
                                  {'✓'}
                                </div>
                              ) : isCurrent ? (
                                <div
                                  style={{
                                    width: '22px',
                                    height: '22px',
                                    borderRadius: '50%',
                                    border: '2px solid #2563eb',
                                    backgroundColor: '#eff6ff',
                                    display: 'flex',
                                    alignItems: 'center',
                                    justifyContent: 'center',
                                    flexShrink: 0
                                  }}
                                >
                                  <div
                                    style={{
                                      width: '9px',
                                      height: '9px',
                                      borderRadius: '50%',
                                      backgroundColor: '#2563eb'
                                    }}
                                  />
                                </div>
                              ) : (
                                <div
                                  style={{
                                    width: '22px',
                                    height: '22px',
                                    borderRadius: '50%',
                                    border: '2px solid #cbd5e1',
                                    backgroundColor: '#f8fafc',
                                    flexShrink: 0
                                  }}
                                />
                              )}

                              {hasNextLine && (
                                <div
                                  style={{
                                    width: '2px',
                                    flex: 1,
                                    minHeight: '22px',
                                    marginTop: '3px',
                                    marginBottom: '3px',
                                    backgroundColor: isCompleted ? '#16a34a' : '#e2e8f0'
                                  }}
                                />
                              )}
                            </div>

                            {/* Step text */}
                            <div style={{ paddingBottom: idx < endUserTimelineSteps.length - 1 || isTerminalStopped ? '16px' : '2px', minWidth: 0 }}>
                              <div
                                style={{
                                  fontSize: '13.5px',
                                  fontWeight: isCompleted || isCurrent ? 700 : 600,
                                  color: isCompleted || isCurrent ? '#0f172a' : '#94a3b8',
                                  lineHeight: 1.3
                                }}
                              >
                                {step.title}
                              </div>
                              <div
                                style={{
                                  fontSize: '12px',
                                  color: isCompleted || isCurrent ? '#64748b' : '#94a3b8',
                                  marginTop: '2px',
                                  lineHeight: 1.4
                                }}
                              >
                                {step.caption}
                              </div>
                              {ts && (
                                <div
                                  style={{
                                    fontSize: '11.5px',
                                    fontWeight: 600,
                                    color: '#16a34a',
                                    marginTop: '3px'
                                  }}
                                >
                                  {ts}
                                </div>
                              )}
                            </div>
                          </div>
                        );
                      })}

                      {isDetailTerminal && (
                        <div style={{ display: 'flex', alignItems: 'flex-start', gap: '12px' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', width: '24px', flexShrink: 0 }}>
                            <div
                              style={{
                                width: '22px',
                                height: '22px',
                                borderRadius: '50%',
                                backgroundColor: '#dc2626',
                                color: '#ffffff',
                                display: 'flex',
                                alignItems: 'center',
                                justifyContent: 'center',
                                fontSize: '12px',
                                fontWeight: 800
                              }}
                            >
                              {'✕'}
                            </div>
                          </div>
                          <div>
                            <div style={{ fontSize: '13.5px', fontWeight: 700, color: '#b91c1c' }}>
                              {selectedTravel.status || 'Cancelled'}
                            </div>
                            <div style={{ fontSize: '12px', color: '#64748b', marginTop: '2px' }}>
                              Request workflow stopped
                            </div>
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>

                {/* Preserved: Coordination Comments */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '10px',
                    border: '1px solid #e2e8f0',
                    padding: '18px'
                  }}
                >
                  <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
                    {'💬'} Coordination Comments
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
 * Dedicated End User Travel Request entry point usable by any authenticated role
 * for creating, viewing, cancelling, and claiming expenses on their own requests.
 */
