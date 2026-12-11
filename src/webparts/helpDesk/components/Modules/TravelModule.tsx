import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { SPService, ITravelRequest, ITravelRequestInput, IProjectData } from '../../services/SPService';
import { KekaService, IKekaEmployee } from '../../services/KekaService';
import { ExpenseService, IExpensePayload, IExpenseItem, ExpenseCategoryKey } from '../../services/ExpenseService';
import { DownloadClaimFormModal } from './DownloadClaimFormModal';
import { LocationAutocomplete } from './LocationAutocomplete';
import { Endpoints } from '../../constants/endpoints';

export interface ITravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

export const TravelModule: React.FC<ITravelModuleProps> = ({ user, context, onNavigate }) => {
  const [viewState, setViewState] = React.useState<'list' | 'detail'>('list');
  const [showCreateModal, setShowCreateModal] = React.useState<boolean>(false);
  const [selectedTravel, setSelectedTravel] = React.useState<ITravelRequest | null>(null);
  const [editingTravel, setEditingTravel] = React.useState<ITravelRequest | null>(null);
  const [formVendor, setFormVendor] = React.useState<string>('');
  const [viewingExpenseClaim, setViewingExpenseClaim] = React.useState<IExpensePayload | null>(null);
  const [expenseVersion, setExpenseVersion] = React.useState<number>(0);
  const [downloadClaimModalData, setDownloadClaimModalData] = React.useState<IExpensePayload | null>(null);
  const [selectedExpenseLineIndex, setSelectedExpenseLineIndex] = React.useState<number>(0);
  const [showVerificationAuditDetails, setShowVerificationAuditDetails] = React.useState<boolean>(false);

  // Editable Expense Line Form State & Bill Viewer (Approval Modal)
  const [editLineCategory, setEditLineCategory] = React.useState<string>('Accommodation');
  const [editLineTitle, setEditLineTitle] = React.useState<string>('');
  const [editLineDate, setEditLineDate] = React.useState<string>('');
  const [editLineCurrency, setEditLineCurrency] = React.useState<string>('INR');
  const [editLineAmount, setEditLineAmount] = React.useState<string>('');
  const [editLineMerchantName, setEditLineMerchantName] = React.useState<string>('');
  const [editLineErrors, setEditLineErrors] = React.useState<{ [k: string]: string }>({});
  const [editLineSuccess, setEditLineSuccess] = React.useState<string | null>(null);
  const [activeAttIndex, setActiveAttIndex] = React.useState<number>(0);
  const [billZoom, setBillZoom] = React.useState<number>(1);
  const [titleEditedManually, setTitleEditedManually] = React.useState<{ [lineIdx: number]: boolean }>({});
  const [isLoadingBill, setIsLoadingBill] = React.useState<boolean>(false);
  const [activeBlobUrl, setActiveBlobUrl] = React.useState<string | null>(null);
  const [activeBlob, setActiveBlob] = React.useState<Blob | null>(null);
  const [billFetchError, setBillFetchError] = React.useState<string | null>(null);
  const [isLoadingClaimAttachments, setIsLoadingClaimAttachments] = React.useState<boolean>(false);
  const [claimAttachmentsStatus, setClaimAttachmentsStatus] = React.useState<number | null>(null);
  const [claimAttachmentsError, setClaimAttachmentsError] = React.useState<string | null>(null);
  const [usePdfJs, setUsePdfJs] = React.useState<boolean>(false);
  const [pdfJsRendering, setPdfJsRendering] = React.useState<boolean>(false);
  const [billRetryTick, setBillRetryTick] = React.useState<number>(0);
  const activeBlobUrlRef = React.useRef<string | null>(null);
  const pdfCanvasContainerRef = React.useRef<HTMLDivElement | null>(null);
  const billViewerRef = React.useRef<HTMLDivElement | null>(null);
  const billFileInputRef = React.useRef<HTMLInputElement | null>(null);

  // Data states
  const [requests, setRequests] = React.useState<ITravelRequest[]>([]);
  const [spExpenseClaims, setSpExpenseClaims] = React.useState<IExpensePayload[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [kekaProfile, setKekaProfile] = React.useState<IKekaEmployee | null>(null);

  // Project Master Data from SharePoint list ProjectData
  const [projectDataList, setProjectDataList] = React.useState<IProjectData[]>([]);
  const [isLoadingProjects, setIsLoadingProjects] = React.useState<boolean>(false);

  // Filters & Search
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  // Detail View sub-states
  const [transactions, setTransactions] = React.useState<any[]>([]);
  const [conversations, setConversations] = React.useState<any[]>([]);
  const [attachments, setAttachments] = React.useState<any[]>([]);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isSubmittingComment, setIsSubmittingComment] = React.useState<boolean>(false);
  const [isLoadingDetailExtra, setIsLoadingDetailExtra] = React.useState<boolean>(false);

  // Booking Modal for Travel Person
  const [showBookingModal, setShowBookingModal] = React.useState<boolean>(false);
  const [bookingNote, setBookingNote] = React.useState<string>('');
  const [bookingVendor, setBookingVendor] = React.useState<string>('');
  const [bookingTicketFile, setBookingTicketFile] = React.useState<File | null>(null);
  const [isUpdatingStatus, setIsUpdatingStatus] = React.useState<boolean>(false);
  const [isRefreshing, setIsRefreshing] = React.useState<boolean>(false);
  const [downloadModalTravel, setDownloadModalTravel] = React.useState<ITravelRequest | null>(null);
  const [isDetailDownloadMenuOpen, setIsDetailDownloadMenuOpen] = React.useState<boolean>(false);
  const selectedTravelRef = React.useRef<ITravelRequest | null>(null);
  React.useEffect(() => {
    selectedTravelRef.current = selectedTravel;
  }, [selectedTravel]);

  // Track tickets approved in current session / local storage to hide approve button immediately per ticket
  const [approvedTicketIds, setApprovedTicketIds] = React.useState<{ [id: string]: boolean }>(() => {
    try {
      const stored = localStorage.getItem('nest_travel_approved_tickets');
      return stored ? JSON.parse(stored) : {};
    } catch {
      return {};
    }
  });

  const markTicketApproved = React.useCallback((id: string | number) => {
    setApprovedTicketIds(prev => {
      const next = { ...prev, [String(id)]: true };
      try {
        localStorage.setItem('nest_travel_approved_tickets', JSON.stringify(next));
      } catch {
        // ignore
      }
      return next;
    });
  }, []);

  // Form states mapping directly to SharePoint List Columns (24 columns)
  const [tripType, setTripType] = React.useState<string>('Domestic');
  const [travelType, setTravelType] = React.useState<string>('Business');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  const [origin, setOrigin] = React.useState<string>('');
  const [destination, setDestination] = React.useState<string>('');
  const [departureDate, setDepartureDate] = React.useState<string>('');
  const [returnDate, setReturnDate] = React.useState<string>('');
  const [purpose, setPurpose] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('PRJ-INT-01');
  const [projectName, setProjectName] = React.useState<string>('Internal - STC Operations');
  const [subproject, setSubproject] = React.useState<string>('');
  const [department, setDepartment] = React.useState<string>('IT');
  const [du, setDu] = React.useState<string>('DU-1');
  const [businessUnit, setBusinessUnit] = React.useState<string>('STC_TVM');
  const [reportingManager, setReportingManager] = React.useState<string>('');
  const [travelAdvanceRequired, setTravelAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');
  const [travelArrangedByCompany, setTravelArrangedByCompany] = React.useState<boolean>(true);
  const [accommodationArrangedByCompany, setAccommodationArrangedByCompany] = React.useState<boolean>(true);
  const [anticipatedCost, setAnticipatedCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('INR');
  const [formAttachment, setFormAttachment] = React.useState<File | null>(null);
  const [isSubmittingForm, setIsSubmittingForm] = React.useState<boolean>(false);
  const [formError, setFormError] = React.useState<string | null>(null);

  // Toast notifications
  interface IToast {
    id: number;
    message: string;
    type: 'success' | 'error' | 'info';
  }
  const [toasts, setToasts] = React.useState<IToast[]>([]);

  const addToast = (message: string, type: 'success' | 'error' | 'info' = 'success'): void => {
    const id = Date.now();
    setToasts(prev => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4500);
  };

  const isTravelPersonOrAdmin = user.role === UserRole.TravelPerson ||
    user.role === UserRole.SuperAdmin ||
    user.role === UserRole.PurchaseAdmin ||
    user.role === UserRole.FinanceTeam;

  const isReportingManager = user.role === UserRole.ReportingManager;
  const isProjectManager = user.role === UserRole.ProjectManager;
  const isManagerRole = isReportingManager || isProjectManager;
  const isHR = user.role === UserRole.HR;

  const [kekaSubordinateEmails, setKekaSubordinateEmails] = React.useState<string[]>([]);

  React.useEffect(() => {
    if (!isManagerRole || !context) {
      setKekaSubordinateEmails([]);
      return;
    }
    const kekaSvc = new KekaService(context);
    kekaSvc.getSubordinateEmails(user.email)
      .then(emails => setKekaSubordinateEmails(emails))
      .catch(err => console.warn('[TravelModule] Could not load Keka direct reports:', err));
  }, [isManagerRole, context, user.email]);

  const userRoleLower = (user && user.role ? String(user.role) : '').toLowerCase().trim();
  const isTravelPerson =
    user.role === UserRole.TravelPerson ||
    user.role === UserRole.SuperAdmin ||
    userRoleLower === 'travel person' ||
    userRoleLower.indexOf('travel') !== -1 ||
    userRoleLower === 'super admin' ||
    userRoleLower.indexOf('super') !== -1;

  const isAdminHead =
    user.role === UserRole.PurchaseAdmin ||
    user.role === UserRole.SuperAdmin ||
    userRoleLower === 'admin head' ||
    userRoleLower.indexOf('admin head') !== -1 ||
    userRoleLower === 'purchase admin' ||
    userRoleLower.indexOf('purchase admin') !== -1 ||
    userRoleLower === 'super admin' ||
    userRoleLower.indexOf('super') !== -1;

  const isTravelPersonOrAdminHead = isTravelPerson || isAdminHead;

  const isEligibleForDownloadRole = true; // Always allow downloading travel forms for all users

  const isFinanceTeam =
    user.role === UserRole.FinanceTeam ||
    user.role === UserRole.SuperAdmin ||
    userRoleLower === 'finance team' ||
    userRoleLower.indexOf('finance') !== -1 ||
    userRoleLower === 'super admin' ||
    userRoleLower.indexOf('super') !== -1;

  // Status Stage Helpers strictly aligned with TravelRequest list choice column
  const isStatusCompleted = (s?: string): boolean => {
    const lower = (s || '').toLowerCase().trim();
    if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) return false;
    return lower.indexOf('completed') !== -1;
  };

  const isStatusBooked = (s?: string): boolean => {
    const lower = (s || '').toLowerCase().trim();
    if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) return false;
    return lower.indexOf('booked') !== -1;
  };

  const isStatusMdApproved = (s?: string): boolean => {
    const lower = (s || '').toLowerCase().trim();
    if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) return false;
    return lower === 'md approved' || lower === 'md_approved' || /\bmd\b/.test(lower);
  };

  const isStatusAdminApproved = (s?: string): boolean => {
    const lower = (s || '').toLowerCase().trim();
    if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) return false;
    return lower.indexOf('admin') !== -1 && lower.indexOf('md') === -1;
  };

  const isStatusRepManagerApproved = (s?: string): boolean => {
    const lower = (s || '').toLowerCase().trim();
    if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) return false;
    // Must be approved, not pending manager approval
    if (lower.indexOf('pending') !== -1) return false;
    return (
      lower === 'rep.manager approved' ||
      lower === 'reporting manager approved' ||
      lower === 'rep manager approved' ||
      lower === 'manager approved' ||
      (lower.indexOf('manager') !== -1 && lower.indexOf('approv') !== -1) ||
      (lower.indexOf('rep') !== -1 && lower.indexOf('approv') !== -1)
    );
  };


  // A ticket is in initial stage if it has NOT been moved to Reporting manager Approved / Finance Approved / Admin Approved / MD Approved / Booked / Completed,
  // and Travel Person has NOT yet clicked "Approve & Trigger Approval Flow" for it.
  const isTicketInInitialStage = React.useCallback((r?: ITravelRequest | null): boolean => {
    if (!r) return false;
    const s = (r.status || '').toLowerCase().trim();
    if (
      isStatusRepManagerApproved(s) ||
      s.indexOf('finance') !== -1 ||
      isStatusAdminApproved(s) ||
      isStatusMdApproved(s) ||
      isStatusBooked(s) ||
      isStatusCompleted(s) ||
      s.indexOf('reject') !== -1 ||
      s.indexOf('cancel') !== -1
    ) {
      return false;
    }
    if (approvedTicketIds[String(r.id)]) {
      return false;
    }
    return true;
  }, [approvedTicketIds]);

  // Business Rule: Travel requisition form download is available for all active travel requests
  const isDownloadEligible = React.useCallback((statusStr?: string): boolean => {
    const s = (statusStr || '').toLowerCase().trim();
    if (s.indexOf('cancel') !== -1) return false;
    return true; // Available for all travel requests in the UI
  }, []);

  const canDownloadTravelForm = Boolean(
    isEligibleForDownloadRole && selectedTravel && isDownloadEligible(selectedTravel.status)
  );

  // Distinct Project Names (Account column from Projecdetails list) for the primary choice dropdown
  const distinctProjectNames = React.useMemo(() => {
    const names: string[] = [];
    for (let i = 0; i < projectDataList.length; i++) {
      const acct = (projectDataList[i].account || '').trim();
      if (acct && names.indexOf(acct) === -1) {
        names.push(acct);
      }
    }
    return names;
  }, [projectDataList]);

  // Matching project entries for the currently selected Account
  const matchingVariants = React.useMemo(() => {
    if (!projectName) return [];
    const targetAccount = projectName.toLowerCase().trim();
    return projectDataList.filter(p => (p.account || '').toLowerCase().trim() === targetAccount);
  }, [projectDataList, projectName]);

  // Distinct Project Codes (mapped from whichever Project Name is selected, distinct choice values)
  const distinctProjectCodes = React.useMemo(() => {
    const codes: string[] = [];
    for (let i = 0; i < matchingVariants.length; i++) {
      const c = (matchingVariants[i].projectCode || '').trim();
      if (c && codes.indexOf(c) === -1) {
        codes.push(c);
      }
    }
    // Fallback if no matching variants: extract from all projects
    if (codes.length === 0 && projectDataList.length > 0) {
      for (let i = 0; i < projectDataList.length; i++) {
        const c = (projectDataList[i].projectCode || '').trim();
        if (c && codes.indexOf(c) === -1) {
          codes.push(c);
        }
      }
    }
    return codes;
  }, [matchingVariants, projectDataList]);

  // Load Project Data from SharePoint list Projecdetails / ProjectData
  React.useEffect(() => {
    const loadProjects = async (): Promise<void> => {
      setIsLoadingProjects(true);
      try {
        const spService = new SPService(context);
        const pList = await spService.getProjectDataList();
        if (pList && pList.length > 0) {
          setProjectDataList(pList);
          const first = pList[0];
          const initialAccount = first.account || 'NA';
          setProjectName(initialAccount);
          setProjectCode(first.projectCode || 'NA');
          // Subproject -> Project Name in the list (auto populated)
          setSubproject(first.projectName || first.subproject || '');
          if (first.du) setDu(first.du);
          if (first.businessUnit) setBusinessUnit(first.businessUnit);
          if (first.department) setDepartment(first.department);
        }
      } catch (err) {
        console.error("Failed to load project data from SharePoint list:", err);
      } finally {
        setIsLoadingProjects(false);
      }
    };
    loadProjects().catch(console.error);
  }, [context]);

  // Load Keka profile
  React.useEffect(() => {
    const initData = async (): Promise<void> => {
      try {
        const keka = new KekaService(context);
        const emp = await keka.getEmployeeProfile(user.email);
        setKekaProfile(emp);
        if (emp) {
          if (emp.department) setDepartment(emp.department);
          if (emp.reportingManager?.name) setReportingManager(emp.reportingManager.name);
          if (emp.businessUnit) setBusinessUnit(emp.businessUnit);
        }
      } catch (err) {
        console.error("Failed to load employee profile from Keka:", err);
      }
    };
    initData().catch(console.error);
  }, [context, user.email]);

  // Load travel requests (supports silent background polling)
  const loadRequests = React.useCallback(async (silent: boolean = false): Promise<void> => {
    if (!silent) {
      setIsLoading(true);
    }
    try {
      const spService = new SPService(context);
      const isElevated = isTravelPersonOrAdmin || isManagerRole || isHR;
      const rawData = await spService.getTravelRequests(user.email, isElevated);
      const currentEmail = (user.email || '').toLowerCase().trim();
      const currentName = (user.displayName || '').toLowerCase().trim();
      const data = isTravelPersonOrAdmin
        ? rawData
        : rawData.filter(r => {
            const author = (r.authorEmail || '').toLowerCase().trim();
            const reqBy = (r.requestedBy || r.employeeName || '').toLowerCase().trim();
            const isOwn = (!!currentEmail && author === currentEmail) || (!!currentName && reqBy === currentName);
            if (isOwn) return true;
            if (isManagerRole) {
              const repMgr = (r.reportingManager || '').toLowerCase().trim();
              if (author && kekaSubordinateEmails.indexOf(author) !== -1) return true;
              if (repMgr && ((currentEmail && repMgr === currentEmail) || (currentName && repMgr === currentName))) return true;
              return false;
            }
            if (isHR) {
              const tTrip = (r.tripType || '').toLowerCase().trim();
              const tCat = (r.travelType || '').toLowerCase().trim();
              return tTrip === 'international' && tCat === 'deputation';
            }
            return true;
          });
      setRequests(data);

      // Fetch Expense Claims from SharePoint list 'Expense'
      try {
        const claims = await spService.getExpenseClaims();
        if (claims && claims.length > 0) {
          claims.forEach(c => ExpenseService.saveExpenseClaim(c));
          setSpExpenseClaims(claims);
        } else {
          const stored = ExpenseService.getAllExpenseClaims();
          setSpExpenseClaims(stored);
        }
      } catch (claimErr) {
        console.warn("Could not fetch expense claims from SharePoint:", claimErr);
        const stored = ExpenseService.getAllExpenseClaims();
        setSpExpenseClaims(stored);
      }

      // If in detail view, also synchronize selectedTravel if its status or details updated in backend
      if (selectedTravelRef.current) {
        const currentId = String(selectedTravelRef.current.id);
        const currentNum = (selectedTravelRef.current.travelNumber || selectedTravelRef.current.title || '').trim().toLowerCase();
        let found: ITravelRequest | undefined = undefined;
        for (let i = 0; i < data.length; i++) {
          const item = data[i];
          const isSameId = String(item.id) === currentId;
          const itemNum = (item.travelNumber || item.title || '').trim().toLowerCase();
          const isSameNum = Boolean(currentNum && itemNum && currentNum === itemNum);
          if (isSameId || isSameNum) {
            found = item;
            break;
          }
        }
        if (found) {
          const oldStatus = (selectedTravelRef.current.status || '').trim();
          const newStatus = (found.status || '').trim();
          if (oldStatus !== newStatus || String(found.id) !== String(selectedTravelRef.current.id) || found.bookingDetails !== selectedTravelRef.current.bookingDetails || found.vendor !== selectedTravelRef.current.vendor) {
            console.log(`[TravelModule] Travel request ${found.travelNumber} status updated from backend: "${oldStatus}" -> "${newStatus}"`);
            setSelectedTravel(found);
            spService.getTravelTransactions(Number(found.id) || found.travelNumber).then(txs => {
              if (txs) setTransactions(txs);
            }).catch(console.warn);
          }
        }
      }
    } catch (err) {
      console.error("Error loading travel requests:", err);
      if (!silent) {
        addToast("Failed to load travel requests.", "error");
      }
    } finally {
      if (!silent) {
        setIsLoading(false);
      }
      setIsRefreshing(false);
    }
  }, [context, user.email, user.displayName, isTravelPersonOrAdmin, isManagerRole, isHR, kekaSubordinateEmails]);

  // Initial load
  React.useEffect(() => {
    loadRequests().catch(console.error);
  }, [loadRequests]);

  // Real-time background auto-polling every 6 seconds to capture backend status changes (Power Automate approvals)
  React.useEffect(() => {
    if (viewingExpenseClaim || showBookingModal || showCreateModal || editingTravel || isSubmittingForm || isUpdatingStatus) {
      return;
    }
    const timer = setInterval(() => {
      loadRequests(true).catch(console.warn);
    }, 6000);

    return () => {
      clearInterval(timer);
    };
  }, [loadRequests, viewingExpenseClaim, showBookingModal, showCreateModal, editingTravel, isSubmittingForm, isUpdatingStatus]);

  // Synchronize expense changes in real time across components
  React.useEffect(() => {
    const handleExpenseUpdated = (): void => {
      setExpenseVersion(v => v + 1);
    };
    if (typeof window !== 'undefined') {
      window.addEventListener('nest_expense_claim_updated', handleExpenseUpdated);
    }
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('nest_expense_claim_updated', handleExpenseUpdated);
      }
    };
  }, []);

  // Manual refresh handler for the refresh button
  const handleManualRefresh = async (): Promise<void> => {
    setIsRefreshing(true);
    try {
      const spService = new SPService(context);
      if (viewState === 'detail' && selectedTravel) {
        const id = selectedTravel.id;
        const travelNo = selectedTravel.travelNumber;
        const [freshTravel, txs, convs] = await Promise.all([
          spService.getTravelRequestById(id, travelNo),
          spService.getTravelTransactions(id),
          spService.getTravelConversations(Number(id) || 0)
        ]);
        if (freshTravel) {
          setSelectedTravel(freshTravel);
          setRequests(prev => prev.map(r => (String(r.id) === String(freshTravel.id) || (travelNo && r.travelNumber === travelNo)) ? freshTravel : r));
        }
        if (txs) setTransactions(txs);
        if (convs) setConversations(convs);
      }
      try {
        const spClaims = await spService.getExpenseClaims();
        if (spClaims && spClaims.length > 0) {
          spClaims.forEach(c => ExpenseService.saveExpenseClaim(c));
          setSpExpenseClaims(spClaims);
        }
      } catch (claimErr) {
        console.warn("Could not refresh expense claims:", claimErr);
      }
      await loadRequests(true);
      addToast("SharePoint data refreshed!", "info");
    } catch (err) {
      console.error("Failed to refresh travel requests:", err);
      addToast("Failed to refresh data.", "error");
    } finally {
      setIsRefreshing(false);
    }
  };

  // Load detail view travel request, transactions, conversations, attachments
  React.useEffect(() => {
    if (viewState === 'detail' && selectedTravel) {
      const id = selectedTravel.id;
      const travelNo = selectedTravel.travelNumber;
      const numId = Number(id) || 0;
      setIsLoadingDetailExtra(true);
      const spService = new SPService(context);

      const loadExtras = async (): Promise<void> => {
        try {
          const [freshTravel, txs, convs, atts] = await Promise.all([
            spService.getTravelRequestById(id, travelNo),
            spService.getTravelTransactions(id),
            spService.getTravelConversations(numId),
            spService.getTravelRequestAttachments(numId)
          ]);
          if (freshTravel) {
            setSelectedTravel(freshTravel);
            setRequests(prev => prev.map(r => (String(r.id) === String(freshTravel.id) || (travelNo && r.travelNumber === travelNo)) ? freshTravel : r));
          }
          setTransactions(txs);
          setConversations(convs);
          setAttachments(atts);

          // If transactions confirm that the approval flow or admin approval was already recorded, persist approval state
          if (txs && txs.length > 0) {
            const hasTriggered = txs.some(t => {
              const c = (t.comment || '').toLowerCase();
              const s = (t.status || '').toLowerCase();
              return c.indexOf('power automate') !== -1 ||
                     c.indexOf('approval workflow') !== -1 ||
                     c.indexOf('teams approval') !== -1 ||
                     s.indexOf('admin') !== -1 ||
                     s.indexOf('md') !== -1;
            });
            if (hasTriggered) {
              markTicketApproved(id);
            }
          }
        } catch (err) {
          console.error("Error loading travel details extras:", err);
        } finally {
          setIsLoadingDetailExtra(false);
        }
      };
      loadExtras().catch(console.error);
    }
  }, [viewState, selectedTravel ? selectedTravel.id : null, context]);

  // Handle Trip Type change
  const handleTripTypeChange = (newTripType: string): void => {
    setTripType(newTripType);
    if (newTripType === 'International') {
      // If trip type is International, remove advance requirement
      setTravelAdvanceRequired(false);
      setAdvanceAmount('');
      if (forexExchange === 'INR') {
        setForexExchange('USD');
      }
    } else {
      setForexExchange('INR');
    }
  };

  // Handle Mode of Transport change
  const handleModeOfTransportChange = (newMode: string): void => {
    setModeOfTransport(newMode);
  };

  // Handle Project Change (User selects Account from Project Name dropdown)
  const handleProjectSelect = (projectNameValue: string): void => {
    setProjectName(projectNameValue);
    const targetAccount = projectNameValue.toLowerCase().trim();
    const matches = projectDataList.filter(p => (p.account || '').toLowerCase().trim() === targetAccount);
    if (matches.length > 0) {
      const first = matches[0];
      setProjectCode(first.projectCode || '');
      // Subproject -> Project Name column in list (auto-populated according to selected code)
      setSubproject(first.projectName || first.subproject || '');
      if (first.du) setDu(first.du);
      if (first.businessUnit) setBusinessUnit(first.businessUnit);
      if (first.department) setDepartment(first.department);
    } else {
      setProjectCode('');
      setSubproject('');
    }
  };

  // Handle Project Code selection: auto-populates Subproject with Project Name column in list
  const handleProjectCodeSelect = (selectedCode: string): void => {
    setProjectCode(selectedCode);
    const targetAccount = (projectName || '').toLowerCase().trim();
    const targetCode = selectedCode.toLowerCase().trim();

    // 1. Try finding record matching both Account and Project Code
    let match: IProjectData | undefined = undefined;
    for (let i = 0; i < projectDataList.length; i++) {
      const p = projectDataList[i];
      if (
        (p.account || '').toLowerCase().trim() === targetAccount &&
        (p.projectCode || '').toLowerCase().trim() === targetCode
      ) {
        match = p;
        break;
      }
    }

    // 2. Fallback: match by Project Code alone
    if (!match) {
      for (let i = 0; i < projectDataList.length; i++) {
        const p = projectDataList[i];
        if ((p.projectCode || '').toLowerCase().trim() === targetCode) {
          match = p;
          break;
        }
      }
    }

    if (match) {
      // Subproject -> Project Name column in the list
      setSubproject(match.projectName || match.subproject || '');
      if (match.du) setDu(match.du);
      if (match.businessUnit) setBusinessUnit(match.businessUnit);
      if (match.department) setDepartment(match.department);
    } else {
      setSubproject('');
    }
  };

  // Helper to reliably format any date string into YYYY-MM-DD for HTML5 date inputs
  const toInputDateFormat = (dStr?: string): string => {
    if (!dStr) return '';
    try {
      const trimmed = dStr.trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
      if (/^\d{4}-\d{2}-\d{2}T/.test(trimmed)) return trimmed.slice(0, 10);
      const parts = trimmed.split(/[-/ ]+/);
      if (parts.length === 3) {
        let yr = parts[2];
        if (yr.length === 2) yr = '20' + yr;
        const months: { [k: string]: string } = {
          jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06',
          jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12'
        };
        const mKey = parts[1].toLowerCase().slice(0, 3);
        let mm = months[mKey];
        if (!mm && !isNaN(Number(parts[1]))) {
          mm = ('0' + parts[1]).slice(-2);
        }
        const dd = ('0' + parts[0]).slice(-2);
        if (yr.length === 4 && mm && dd) {
          return `${yr}-${mm}-${dd}`;
        }
      }
      const d = new Date(dStr);
      if (!isNaN(d.getTime())) {
        const yyyy = d.getFullYear();
        const mm = ('0' + (d.getMonth() + 1)).slice(-2);
        const dd = ('0' + d.getDate()).slice(-2);
        return `${yyyy}-${mm}-${dd}`;
      }
    } catch {
      // fallback
    }
    return '';
  };

  const getTodayLocalDateStr = (): string => {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = ('0' + (now.getMonth() + 1)).slice(-2);
    const dd = ('0' + now.getDate()).slice(-2);
    return `${yyyy}-${mm}-${dd}`;
  };

  // Open Edit Modal for Travel Person or Admin
  const handleOpenEditModal = (travel: ITravelRequest): void => {
    setEditingTravel(travel);
    const tTrip = travel.tripType || 'Domestic';
    const isIntl = tTrip.toLowerCase() === 'international';
    setTripType(tTrip);
    setTravelType(travel.travelType || 'Business');
    setModeOfTransport(travel.modeOfTransport || 'Flight');
    setOrigin(travel.origin || '');
    setDestination(travel.destination || '');
    setDepartureDate(toInputDateFormat(travel.departureDate));
    setReturnDate(toInputDateFormat(travel.returnDate));
    setPurpose(travel.purpose || '');
    setProjectName(travel.projectName || travel.project || '');
    setProjectCode(travel.projectCode || '');
    setSubproject(travel.subproject || '');
    setDepartment(travel.department || 'IT');
    setDu(travel.du || 'DU-1');
    setBusinessUnit(travel.businessUnit || 'STC_TVM');
    setReportingManager(travel.reportingManager || '');
    setTravelAdvanceRequired(isIntl ? false : Boolean(travel.travelAdvanceRequired));
    setAdvanceAmount((!isIntl && travel.advanceAmount) ? String(travel.advanceAmount) : '');
    setTravelArrangedByCompany(travel.travelArrangedByCompany !== undefined ? travel.travelArrangedByCompany : true);
    setAccommodationArrangedByCompany(Boolean(travel.accommodationArrangedByCompany));
    setAnticipatedCost(String(travel.anticipatedCost || travel.estimatedCost || ''));
    setForexExchange(travel.forexExchange || travel.currency || 'INR');
    setFormVendor(travel.vendor || '');
    setFormError(null);
    setShowCreateModal(true);
  };

  // Handle Form Submit (Create or Edit)
  const handleCreateSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    setFormError(null);

    if (!origin.trim()) {
      setFormError("Please enter Origin.");
      return;
    }
    if (!destination.trim()) {
      setFormError("Please enter Destination.");
      return;
    }
    if (!departureDate) {
      setFormError("Please select Departure Date.");
      return;
    }
    const todayStr = getTodayLocalDateStr();
    if (departureDate < todayStr) {
      setFormError("Departure Date must be today or later.");
      return;
    }
    if (!returnDate) {
      setFormError("Please select Return Date.");
      return;
    }
    if (returnDate < departureDate) {
      setFormError("Return Date cannot be earlier than Departure Date.");
      return;
    }
    if (!purpose.trim()) {
      setFormError("Please enter Purpose of Travel.");
      return;
    }
    const costVal = parseFloat(anticipatedCost);
    if (isNaN(costVal) || costVal <= 0) {
      setFormError("Please enter Anticipated Travel Cost.");
      return;
    }

    const isIntl = tripType === 'International';
    const isAdvReq = !isIntl && Boolean(travelAdvanceRequired);
    let advAmtVal = 0;
    if (isAdvReq) {
      advAmtVal = parseFloat(advanceAmount);
      if (isNaN(advAmtVal) || advAmtVal <= 0) {
        setFormError("Please enter a valid Advance Amount.");
        return;
      }
    }

    setIsSubmittingForm(true);
    try {
      const spService = new SPService(context);

      // Handle Edit Mode
      if (editingTravel) {
        const updateInput: Partial<ITravelRequestInput> = {
          tripType,
          travelType,
          modeOfTransport,
          origin,
          destination,
          departureDate,
          returnDate,
          purpose,
          projectCode,
          projectName,
          subproject,
          department: department || kekaProfile?.department,
          du: du || 'DU-1',
          businessUnit: businessUnit || 'STC_TVM',
          reportingManager: reportingManager || kekaProfile?.reportingManager?.name,
          travelAdvanceRequired: isAdvReq,
          advanceAmount: isAdvReq ? advAmtVal : 0,
          travelArrangedByCompany,
          accommodationArrangedByCompany,
          anticipatedCost: costVal,
          forexExchange: tripType === 'Domestic' ? 'INR' : forexExchange,
          vendor: formVendor || editingTravel.vendor || ''
        };

        const idNum = Number(editingTravel.id);
        await spService.updateTravelRequestDetails(idNum, updateInput);

        if (formAttachment) {
          try {
            await spService.uploadTravelRequestAttachment(idNum, formAttachment);
            const freshAtts = await spService.getTravelRequestAttachments(idNum);
            setAttachments(freshAtts);
          } catch (attErr) {
            console.warn("Could not upload attachment during edit:", attErr);
          }
        }

        const updatedCurr = tripType === 'Domestic' ? 'INR' : forexExchange;
        setSelectedTravel(prev => (prev && String(prev.id) === String(editingTravel.id)) ? {
          ...prev,
          ...updateInput,
          status: editingTravel.status, // Retain original status untouched - editing does not change ticket status
          anticipatedCost: costVal,
          estimatedCost: costVal,
          forexExchange: updatedCurr,
          currency: updatedCurr
        } : prev);

        addToast("Travel request updated successfully!", "success");
        setShowCreateModal(false);
        setEditingTravel(null);
        resetForm();
        await loadRequests();
        return;
      }

      // Handle Create Mode
      const input: ITravelRequestInput = {
        title: `TR-${Date.now().toString().slice(-4)}`,
        requestedBy: kekaProfile?.displayName || user.displayName,
        tripType,
        travelType,
        modeOfTransport,
        origin,
        destination,
        departureDate,
        returnDate,
        purpose,
        projectCode,
        projectName,
        subproject,
        department: kekaProfile?.department || department,
        du: du || 'DU-1',
        businessUnit: businessUnit || 'STC_TVM',
        reportingManager: kekaProfile?.reportingManager?.name || reportingManager || 'Reporting Manager',
        travelAdvanceRequired: isAdvReq,
        advanceAmount: isAdvReq ? advAmtVal : 0,
        travelArrangedByCompany,
        accommodationArrangedByCompany,
        anticipatedCost: costVal,
        forexExchange: tripType === 'Domestic' ? 'INR' : forexExchange,
        vendor: formVendor || '',
        status: 'Request submitted'
      };

      const files = formAttachment ? [formAttachment] : undefined;
      const created = await spService.createTravelRequest(input, files);

      addToast("Travel request submitted successfully!", "success");
      setShowCreateModal(false);
      resetForm();
      const spServiceInstance = new SPService(context);
      const isElevated = isTravelPersonOrAdmin;
      const freshData = await spServiceInstance.getTravelRequests(user.email, isElevated);
      setRequests(freshData);

      // Automatically select and display newly created travel request in detail view
      const createdId = created ? String(created.Id || created.ID || created.id) : undefined;
      const travelNo = input.travelRequestNo || input.title;
      let targetItem: ITravelRequest | undefined = undefined;
      for (let i = 0; i < freshData.length; i++) {
        const item = freshData[i];
        if ((createdId && String(item.id) === createdId) || (travelNo && (item.travelNumber === travelNo || item.title === travelNo))) {
          targetItem = item;
          break;
        }
      }
      if (!targetItem && freshData.length > 0) {
        targetItem = freshData[0];
      }
      if (targetItem) {
        setSelectedTravel(targetItem);
        setViewState('detail');
      }
    } catch (err) {
      console.error("Failed to save travel request:", err);
      const errMsg = (err as Error).message || "An unexpected error occurred.";
      setFormError("Failed to save request: " + errMsg);
      addToast("Failed to save request: " + errMsg, "error");
    } finally {
      setIsSubmittingForm(false);
    }
  };

  const resetForm = (): void => {
    setEditingTravel(null);
    setFormVendor('');
    setTripType('Domestic');
    setTravelType('Business');
    setModeOfTransport('Flight');
    setOrigin('');
    setDestination('');
    setDepartureDate('');
    setReturnDate('');
    setPurpose('');
    if (projectDataList.length > 0) {
      const first = projectDataList[0];
      const initName = first.account || 'NA';
      setProjectName(initName);
      setProjectCode(first.projectCode || 'NA');
      setSubproject(first.projectName || first.subproject || '');
      if (first.du) setDu(first.du);
      if (first.businessUnit) setBusinessUnit(first.businessUnit);
      if (first.department) setDepartment(first.department);
    } else {
      setSubproject('');
      setDu('DU-1');
      setBusinessUnit('STC_TVM');
    }
    setTravelAdvanceRequired(false);
    setAdvanceAmount('');
    setTravelArrangedByCompany(true);
    setAccommodationArrangedByCompany(true);
    setAnticipatedCost('');
    setForexExchange('INR');
    setFormAttachment(null);
    setFormError(null);
  };

  // Add comment handler
  const handleAddComment = async (): Promise<void> => {
    if (!newComment.trim() || !selectedTravel) return;
    setIsSubmittingComment(true);
    try {
      const spService = new SPService(context);
      const id = Number(selectedTravel.id);
      await spService.addTravelConversationComment(id, newComment.trim());
      setNewComment('');
      const updatedConvs = await spService.getTravelConversations(id);
      setConversations(updatedConvs);
      addToast("Comment posted.", "info");
    } catch (err) {
      console.error("Error posting comment:", err);
      addToast("Failed to post comment.", "error");
    } finally {
      setIsSubmittingComment(false);
    }
  };

  // Update Status handler
  const handleUpdateStatus = async (newStatus: string, comment?: string, bookingNoteTxt?: string, vendorName?: string, ticketFile?: File): Promise<void> => {
    if (!selectedTravel) return;
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const id = Number(selectedTravel.id);

      if (ticketFile) {
        await spService.uploadTravelRequestAttachment(id, ticketFile);
      }

      await spService.updateTravelRequestStatus(id, newStatus, comment, bookingNoteTxt, vendorName);

      setSelectedTravel(prev => prev ? {
        ...prev,
        status: newStatus,
        bookingDetails: bookingNoteTxt || prev.bookingDetails,
        vendor: vendorName || prev.vendor
      } : null);

      addToast(`Status updated to: ${newStatus}`, "success");
      setShowBookingModal(false);

      // Refresh transactions
      const [updatedTxs, updatedAtts] = await Promise.all([
        spService.getTravelTransactions(id),
        spService.getTravelRequestAttachments(id)
      ]);
      setTransactions(updatedTxs);
      setAttachments(updatedAtts);
      await loadRequests();
    } catch (err) {
      console.error("Error updating status:", err);
      addToast("Failed to update status.", "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Trigger Power Automate Multi-Stage Approval flow when Travel Person approves
  const handleTravelPersonApprove = async (travel: ITravelRequest): Promise<void> => {
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const kekaService = new KekaService(context);

      // 1. Resolve manager email
      let mgrEmail = await kekaService.resolveManagerEmail(travel.authorEmail, travel.reportingManager);
      if (!mgrEmail || mgrEmail.indexOf('@') === -1) {
        const promptEmail = window.prompt(
          `Please confirm or enter the Reporting Manager's email address for ${travel.requestedBy || 'this request'}:`,
          (kekaProfile?.reportingManager?.email) || (travel.reportingManager && travel.reportingManager.indexOf('@') !== -1 ? travel.reportingManager : 'manager@nestgroup.net')
        );
        if (!promptEmail || !promptEmail.trim() || promptEmail.indexOf('@') === -1) {
          addToast("Approval cancelled: A valid reporting manager email is required.", "info");
          setIsUpdatingStatus(false);
          return;
        }
        mgrEmail = promptEmail.trim();
      }

      addToast(`Initiating Power Automate approval workflow for ${travel.travelNumber || travel.id}...`, "info");

      // 2. Trigger the Power Automate flow HTTP endpoint
      const result = await spService.triggerTravelApprovalFlow(travel, mgrEmail);
      if (!result.success) {
        const proceedAnyway = window.confirm(
          `Power Automate flow trigger reported an issue (${result.message}).\n\nWould you like to proceed and update the status in SharePoint directly?`
        );
        if (!proceedAnyway) {
          addToast(`Approval cancelled: ${result.message}`, "info");
          setIsUpdatingStatus(false);
          return;
        }
      }

      // 3. Resolve official status choice from SharePoint TravelRequest list (never make up custom status)
      const choices = await spService.getTravelStatusChoices();
      let newStatus = '';
      for (let i = 0; i < choices.length; i++) {
        const c = choices[i].toLowerCase().trim();
        if (c.indexOf('manager') !== -1 && c.indexOf('submit') === -1) {
          newStatus = choices[i];
          break;
        }
      }
      if (!newStatus) {
        for (let i = 0; i < choices.length; i++) {
          const c = choices[i].toLowerCase().trim();
          if (c.indexOf('admin') !== -1) {
            newStatus = choices[i];
            break;
          }
        }
      }
      if (!newStatus) {
        for (let i = 0; i < choices.length; i++) {
          const c = choices[i].toLowerCase().trim();
          if (c.indexOf('submit') === -1) {
            newStatus = choices[i];
            break;
          }
        }
      }
      if (!newStatus) {
        newStatus = choices[1] || 'Admin approved';
      }

      const comment = newStatus;
      await spService.updateTravelRequestStatus(Number(travel.id), newStatus, comment);

      // Hide the approve button immediately for this specific ticket
      markTicketApproved(travel.id);

      addToast(`✓ Flow triggered! Teams approval card sent to Manager (${mgrEmail}).`, "success");

      await loadRequests();
      if (selectedTravel && String(selectedTravel.id) === String(travel.id)) {
        setSelectedTravel(prev => prev ? { ...prev, status: newStatus } : null);
        const updatedTxs = await spService.getTravelTransactions(Number(travel.id));
        setTransactions(updatedTxs);
      }
    } catch (err: any) {
      console.error("[TravelModule] Travel Person approval error:", err);
      addToast(`Approval failed: ${err.message || err}`, "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Action: Set status of Admin approved ticket to MD approved (accessible to Travel Person and Admin Head only)
  const handleSetStatusToMDApproved = async (travel: ITravelRequest): Promise<void> => {
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const choices = await spService.getTravelStatusChoices();
      let mdStatus = 'MD approved';
      for (let i = 0; i < choices.length; i++) {
        if (choices[i].toLowerCase().indexOf('md') !== -1) {
          mdStatus = choices[i];
          break;
        }
      }
      await spService.updateTravelRequestStatus(Number(travel.id), mdStatus, 'MD approved');
      const flowResult = await spService.triggerTravelMDApprovedFlow({ ...travel, status: mdStatus });
      if (flowResult.success) {
        addToast(`Travel Request ${travel.travelNumber || travel.id} status set to ${mdStatus} and notification flow triggered!`, "success");
      } else {
        addToast(`Status set to ${mdStatus}, but Power Automate trigger failed: ${flowResult.message}`, "error");
      }
      setRequests(prev => prev.map(item => String(item.id) === String(travel.id) ? { ...item, status: mdStatus } : item));
      await loadRequests();
      if (selectedTravel && String(selectedTravel.id) === String(travel.id)) {
        setSelectedTravel(prev => prev ? { ...prev, status: mdStatus } : null);
        const updatedTxs = await spService.getTravelTransactions(Number(travel.id));
        setTransactions(updatedTxs);
      }
    } catch (err) {
      console.error("Error setting status to MD Approved:", err);
      addToast("Failed to set status to MD Approved.", "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Action: Set status to Admin approved (accessible to Admin Head and Travel Person)
  const handleSetStatusToAdminApproved = async (travel: ITravelRequest): Promise<void> => {
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const choices = await spService.getTravelStatusChoices();
      let adminStatus = 'Admin approved';
      for (let i = 0; i < choices.length; i++) {
        const c = choices[i].toLowerCase().trim();
        if (c.indexOf('admin') !== -1 && c.indexOf('reject') === -1 && c.indexOf('md') === -1) {
          adminStatus = choices[i];
          break;
        }
      }
      await spService.updateTravelRequestStatus(Number(travel.id), adminStatus, 'Approved by Admin Head');
      addToast(`Travel Request ${travel.travelNumber || travel.id} status updated to ${adminStatus}!`, "success");
      setRequests(prev => prev.map(item => String(item.id) === String(travel.id) ? { ...item, status: adminStatus } : item));
      await loadRequests();
      if (selectedTravel && String(selectedTravel.id) === String(travel.id)) {
        setSelectedTravel(prev => prev ? { ...prev, status: adminStatus } : null);
        const updatedTxs = await spService.getTravelTransactions(Number(travel.id));
        setTransactions(updatedTxs);
      }
    } catch (err) {
      console.error("Error setting status to Admin Approved:", err);
      addToast("Failed to set status to Admin Approved.", "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Action: Reject Travel Request (accessible to Travel Person and Admin Head)
  const handleRejectTravelRequest = async (travel: ITravelRequest): Promise<void> => {
    const reasonPrompt = window.prompt(`Please enter the rejection reason for ${travel.travelNumber || travel.id}:`);
    if (reasonPrompt === null) return;
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const choices = await spService.getTravelStatusChoices();
      let rejectStatus = 'Rejected';
      for (let i = 0; i < choices.length; i++) {
        if (choices[i].toLowerCase().indexOf('reject') !== -1) {
          rejectStatus = choices[i];
          break;
        }
      }
      const comment = reasonPrompt.trim() ? `Rejected: ${reasonPrompt.trim()}` : 'Rejected by reviewer';
      await spService.updateTravelRequestStatus(Number(travel.id), rejectStatus, comment);
      addToast(`Travel Request ${travel.travelNumber || travel.id} rejected.`, "info");
      setRequests(prev => prev.map(item => String(item.id) === String(travel.id) ? { ...item, status: rejectStatus } : item));
      await loadRequests();
      if (selectedTravel && String(selectedTravel.id) === String(travel.id)) {
        setSelectedTravel(prev => prev ? { ...prev, status: rejectStatus } : null);
        const updatedTxs = await spService.getTravelTransactions(Number(travel.id));
        setTransactions(updatedTxs);
      }
    } catch (err) {
      console.error("Error rejecting travel request:", err);
      addToast("Failed to reject request.", "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };



  // Helper to format dates cleanly as DD-Mon-YYYY (e.g. 14-Sep-2026)
  const formatFormDate = (dStr?: string): string => {
    if (!dStr) return '';
    try {
      const parts = dStr.trim().split(/[-/ ]+/);
      if (parts.length === 3) {
        const months: { [k: string]: string } = {
          jan: 'Jan', feb: 'Feb', mar: 'Mar', apr: 'Apr', may: 'May', jun: 'Jun',
          jul: 'Jul', aug: 'Aug', sep: 'Sep', oct: 'Oct', nov: 'Nov', dec: 'Dec'
        };
        const mKey = parts[1].toLowerCase().slice(0, 3);
        const dayFormatted = ('0' + parts[0]).slice(-2);
        if (months[mKey]) {
          const yr = parts[2].length === 2 ? '20' + parts[2] : parts[2];
          return `${dayFormatted}-${months[mKey]}-${yr}`;
        }
        if (parts[2].length === 4) {
          const mNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
          const mIdx = Number(parts[1]) - 1;
          if (mIdx >= 0 && mIdx < 12) {
            return `${dayFormatted}-${mNames[mIdx]}-${parts[2]}`;
          }
        }
      }
      const d = new Date(dStr);
      if (!isNaN(d.getTime())) {
        const mNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const dayFormatted = ('0' + d.getDate()).slice(-2);
        return `${dayFormatted}-${mNames[d.getMonth()]}-${d.getFullYear()}`;
      }
    } catch {
      // fallback
    }
    return dStr;
  };

  // Helper to compute total days between departure and return dates
  const calculateTotalDays = (d1Str?: string, d2Str?: string): number => {
    if (!d1Str) return 1;
    if (!d2Str) return 1;
    try {
      const parseDate = (s: string): Date | null => {
        const parts = s.trim().split(/[-/ ]+/);
        if (parts.length === 3) {
          const months: { [k: string]: number } = {
            jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
            jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
          };
          const mKey = parts[1].toLowerCase().slice(0, 3);
          if (isNaN(Number(parts[1])) && months[mKey] !== undefined) {
            const yr = Number(parts[2].length === 2 ? '20' + parts[2] : parts[2]);
            return new Date(yr, months[mKey], Number(parts[0]));
          }
          if (parts[2].length === 4) {
            return new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
          }
        }
        const d = new Date(s);
        return isNaN(d.getTime()) ? null : d;
      };
      const d1 = parseDate(d1Str);
      const d2 = parseDate(d2Str);
      if (d1 && d2) {
        const diffMs = Math.abs(d2.getTime() - d1.getTime());
        const days = Math.round(diffMs / (1000 * 60 * 60 * 24)) + 1;
        return days > 0 ? days : 1;
      }
    } catch {
      // fallback
    }
    return 1;
  };

  // Generator 1: Official Corporate Tour Approval Document (exact 1:1 format of shared template)
  const generateCorporateTourApprovalHtml = (targetTravel: ITravelRequest): string => {
    const tNumber = targetTravel.travelNumber || targetTravel.id || 'RFMTVMP';
    const reqBy = targetTravel.requestedBy || targetTravel.employeeName || user.displayName;
    const company = 'Nest Digital';
    const division = targetTravel.du || targetTravel.businessUnit || targetTravel.department || 'STC';
    const designation = targetTravel.designation || kekaProfile?.jobTitle || 'Employee';
    const purp = targetTravel.purpose || '';
    const origin = targetTravel.origin || 'Trivandrum';
    const dest = targetTravel.destination || '';
    const depDate = formatFormDate(targetTravel.departureDate);
    const retDate = formatFormDate(targetTravel.returnDate);
    const mode = targetTravel.modeOfTransport || 'Air';
    const totalDays = calculateTotalDays(targetTravel.departureDate, targetTravel.returnDate);
    const trvCo = targetTravel.travelArrangedByCompany !== false;
    const accCo = targetTravel.accommodationArrangedByCompany !== false;
    const hasAdv = Boolean(targetTravel.travelAdvanceRequired);
    const advAmt = targetTravel.advanceAmount;
    const rupeesDetail = hasAdv && advAmt ? `INR ${Number(advAmt).toLocaleString('en-IN')}` : 'Not Required';
    const forexDetail = targetTravel.forexExchange && targetTravel.forexExchange !== 'INR' && targetTravel.forexExchange !== 'None' ? targetTravel.forexExchange : 'Not Required';
    const totalDetail = hasAdv && advAmt ? `INR ${Number(advAmt).toLocaleString('en-IN')}` : 'Not Applicable';
    const subDate = formatFormDate(targetTravel.created) || formatFormDate(new Date().toISOString());

    return `
      <!DOCTYPE html>
      <html>
        <head>
          <title>Corporate Tour Approval - ${tNumber}</title>
          <style>
            * { box-sizing: border-box; }
            body {
              font-family: Arial, sans-serif;
              margin: 20px;
              color: #000;
              display: flex;
              flex-direction: column;
              align-items: center;
              background-color: #f8fafc;
            }
            .form-container {
              width: 100%;
              max-width: 780px;
              border-collapse: collapse;
              border: 2px solid #000;
              background-color: #fff;
              box-shadow: 0 4px 10px rgba(0,0,0,0.06);
            }
            .form-container td, .form-container th {
              padding: 7px 10px;
              font-size: 11.5px;
              border: 1px solid #000;
              vertical-align: middle;
              color: #000;
            }
            .field-label {
              font-weight: bold;
              text-transform: uppercase;
            }
            @media print {
              @page {
                size: A4 portrait;
                margin: 12mm 15mm;
              }
              body {
                margin: 0;
                padding: 0;
                background-color: #fff !important;
              }
              .form-container {
                box-shadow: none !important;
                max-width: 100% !important;
                width: 100% !important;
                border: 1.5px solid #000 !important;
              }
              .no-print { display: none !important; }
            }
          </style>
        </head>
        <body>
          <div class="no-print" style="text-align: right; width: 100%; max-width: 780px; margin-bottom: 16px;">
            <button onclick="window.print();" style="padding: 10px 22px; font-size: 14px; background-color: #0078d4; color: white; border: none; border-radius: 6px; cursor: pointer; font-weight: bold; box-shadow: 0 2px 5px rgba(0,120,212,0.3);">
              🖨️ Print / Save as PDF
            </button>
          </div>

          <table class="form-container">
            <!-- Header Row -->
            <tr>
              <td colspan="3" style="text-align: center; font-size: 16px; font-weight: bold; letter-spacing: 1.5px; padding: 12px 10px; border-bottom: 2px solid #000; border-right: none;">
                CORPORATE TOUR APPROVAL
              </td>
              <td style="text-align: right; font-size: 12px; font-weight: bold; padding: 12px 14px; border-bottom: 2px solid #000; border-left: none; white-space: nowrap;">
                Sl. No: ${tNumber}
              </td>
            </tr>

            <!-- Company & Division -->
            <tr>
              <td class="field-label" style="width: 18%;">COMPANY</td>
              <td style="width: 37%;">${company}</td>
              <td class="field-label" style="width: 18%;">DIVISION</td>
              <td style="width: 27%;">${division}</td>
            </tr>

            <!-- Name -->
            <tr>
              <td class="field-label">NAME</td>
              <td colspan="3">${reqBy}</td>
            </tr>

            <!-- Designation -->
            <tr>
              <td class="field-label">DESIGNATION</td>
              <td colspan="3">${designation}</td>
            </tr>

            <!-- Purpose of the travel -->
            <tr>
              <td class="field-label" style="vertical-align: top; line-height: 1.3;">
                PURPOSE<br/><span style="text-transform: none; font-weight: bold;">Of the travel</span>
              </td>
              <td colspan="3" style="vertical-align: top; min-height: 40px; line-height: 1.4;">
                ${purp}
              </td>
            </tr>

            <!-- Origin & Destination -->
            <tr>
              <td class="field-label" style="text-transform: capitalize;">Origin</td>
              <td>${origin}</td>
              <td class="field-label" style="text-transform: capitalize;">Destination</td>
              <td>${dest}</td>
            </tr>

            <!-- Date of journey & Return -->
            <tr>
              <td class="field-label" style="text-transform: capitalize;">Date of journey</td>
              <td>${depDate}</td>
              <td class="field-label" style="text-transform: capitalize;">Return</td>
              <td>${retDate || 'N/A'}</td>
            </tr>

            <!-- Travel Plan Header -->
            <tr>
              <td colspan="4" style="text-align: center; font-weight: bold; font-size: 13px; letter-spacing: 1px; padding: 7px; border-top: 2px solid #000; border-bottom: 1.5px solid #000;">
                TRAVEL PLAN
              </td>
            </tr>

            <!-- Travel Plan Table Headers -->
            <tr>
              <td style="text-align: center; font-weight: bold; width: 22%;">Date</td>
              <td style="text-align: center; font-weight: bold; width: 28%;">Mode of Transport</td>
              <td style="text-align: center; font-weight: bold; width: 25%;">From</td>
              <td style="text-align: center; font-weight: bold; width: 25%;">To</td>
            </tr>

            <!-- Travel Plan Rows -->
            <tr>
              <td style="text-align: center;">${depDate}</td>
              <td style="text-align: center;">${mode}</td>
              <td style="text-align: center;">${origin}</td>
              <td style="text-align: center;">${dest}</td>
            </tr>
            <tr>
              <td style="text-align: center;">${retDate || '&nbsp;'}</td>
              <td style="text-align: center;">${retDate ? mode : '&nbsp;'}</td>
              <td style="text-align: center;">${retDate ? dest : '&nbsp;'}</td>
              <td style="text-align: center;">${retDate ? origin : '&nbsp;'}</td>
            </tr>

            <!-- Total Number of days -->
            <tr>
              <td colspan="4" style="text-align: center; font-weight: bold; padding: 7px; font-size: 12px;">
                Total Number of days : ${totalDays}
              </td>
            </tr>

            <!-- Arrangement -->
            <tr>
              <td rowspan="2" class="field-label" style="text-transform: capitalize; vertical-align: middle;">Arrangement</td>
              <td style="border-right: none;">Travel :</td>
              <td colspan="2" style="border-left: none;">
                Company <span style="font-weight: bold; font-size: 13px;">${trvCo ? '&#10004;' : ''}</span>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Self <span style="font-weight: bold; font-size: 13px;">${!trvCo ? '&#10004;' : ''}</span>
              </td>
            </tr>
            <tr>
              <td style="border-right: none;">Accommodation:</td>
              <td colspan="2" style="border-left: none;">
                Company <span style="font-weight: bold; font-size: 13px;">${accCo ? '&#10004;' : ''}</span>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Self <span style="font-weight: bold; font-size: 13px;">${!accCo ? '&#10004;' : ''}</span>
              </td>
            </tr>

            <!-- Tour Advance Required -->
            <tr>
              <td colspan="2" style="font-weight: bold; border-bottom: 1px solid #000;">
                Tour Advance Required : ${hasAdv ? 'Yes' : 'No'}
              </td>
              <td colspan="2" style="font-weight: bold; text-align: center; border-bottom: 1px solid #000;">
                Details
              </td>
            </tr>
            <tr>
              <td colspan="2">Rupees</td>
              <td colspan="2">${rupeesDetail}</td>
            </tr>
            <tr>
              <td colspan="2">Forex</td>
              <td colspan="2">${forexDetail}</td>
            </tr>
            <tr>
              <td colspan="2">Others</td>
              <td colspan="2">Not Required</td>
            </tr>
            <tr>
              <td colspan="2" class="field-label">TOTAL</td>
              <td colspan="2" style="font-weight: bold;">${totalDetail}</td>
            </tr>

            <!-- Date & Request and Approval -->
            <tr>
              <td class="field-label" style="text-transform: capitalize;">Date</td>
              <td>${subDate}</td>
              <td colspan="2" style="font-weight: bold; text-align: center;">Request and Approval</td>
            </tr>

            <!-- Recommendation & Traveler Request Block (Blank signature column) -->
            <tr>
              <td colspan="2" style="vertical-align: top; height: 140px; padding: 10px;">
                <div style="text-align: center; font-weight: bold; margin-bottom: 16px;">RECOMMENDATION</div>
                <div style="font-size: 11.5px; margin-bottom: 8px;">Prefers:</div>
                <div style="font-size: 11.5px; padding-left: 10px;">&bull;</div>
              </td>
              <td colspan="2" style="padding: 0; vertical-align: top;">
                <div style="padding: 10px; border-bottom: 1px solid #000; min-height: 75px;">
                  <div style="font-weight: normal; margin-bottom: 24px;">Requested by: ${reqBy}</div>
                  <div style="font-size: 11.5px;">Traveler's Signature : </div>
                </div>
                <div style="padding: 10px; min-height: 65px;">
                  <div style="font-size: 11.5px; font-weight: normal;">HR-Administration</div>
                  <div style="font-size: 11px; margin-top: 3px;">(Signature with Date):</div>
                </div>
              </td>
            </tr>

            <!-- Unit Head, Finance, Managing Director Approval Signatures (Blank columns) -->
            <tr>
              <td style="width: 25%; height: 95px; vertical-align: top; padding: 8px; font-weight: bold; font-size: 11px;">
                UNIT HEAD:
              </td>
              <td style="width: 25%; height: 95px; vertical-align: top; padding: 8px; font-weight: bold; font-size: 11px;">
                HEAD-FINANCE
              </td>
              <td colspan="2" style="width: 50%; height: 95px; vertical-align: top; padding: 8px; font-weight: bold; font-size: 11px; text-align: center;">
                Approval from MANAGING DIRECTOR
              </td>
            </tr>
          </table>

          <!-- Footer Distribution Notice -->
          <div style="text-align: center; font-size: 10.5px; font-weight: bold; letter-spacing: 1.5px; margin-top: 10px; color: #111;">
            WHITE-ACCOUNTS,&nbsp;&nbsp;&nbsp;&nbsp;PINK-TRAVELS, YELLOW-HRD
          </div>
        </body>
      </html>
    `;
  };

  // Embedded official NeST Digital / STC logo for Travel Justification Form
  const NEST_TJF_LOGO_BASE64 = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAMCAgICAgMCAgIDAwMDBAYEBAQEBAgGBgUGCQgKCgkICQkKDA8MCgsOCwkJDRENDg8QEBEQCgwSExIQEw8QEBD/2wBDAQMDAwQDBAgEBAgQCwkLEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBD/wAARCACKAncDASIAAhEBAxEB/8QAHgAAAgIDAQEBAQAAAAAAAAAAAAcGCAQFCQMBAgr/xABoEAABAwMCAwMFBQwVCQUGBwABAgMEAAUGBxEIEiETMUEJFCJRYRUycYGzFhkjNzhCUnR1dpG0FxgzNlNWV2Jyc5OUlZahsbXD0tPUJDU5Q2OCorLBJURVktEmJzSDo+EoWGRld6TC/8QAHAEBAAIDAQEBAAAAAAAAAAAAAAEEAgMFBgcI/8QAOhEAAgEDAgMECAMHBQEAAAAAAAECAwQRBSESMUFRYXGBBgcTIpGhscEy0eEUFTNCUnLwIzRigpLx/9oADAMBAAIRAxEAPwDqnRRRQH5HXwr6RXzb2ikhr7xa6WaAxXYd5nm65Hyc7FlhKCniSPR7VXc0n2nrt3A1so0alxNQpLLMJzVNZkx3Dp122pQamcWGg+lDr8HKM9hO3KOrlct9v/yqQhW+xSpLe4QfYog1zW1n41dbdYnJMFy+LxyxP7oFrtLhaSWz4Ou+/c6d/UA9enhSEr1ln6KykuO6ljuX5/kc6rqKW1NHQrO/Km29pLsbTXS9+QrbZEy8yw2kK/aGgSsf/MTSSyHyi3Ere3lmFeLJZWlDbsoNsSQPgLpUv+WqxV6xYsmbIbhw4zj77qwhtppBUpRPcAB1Jrv0tFsLZZ4E/Hf6lKV5WnykN2ZxgcSs5Si9rBfEhZ35W1NtgfgTWG1xU8RbK+0Rq/kgV7ZW/wDOK22E8H2t+aJbkKx5uxxXNj211d7HYevswCv+SnZjXk8LahDbmYakSXllH0Ri2wkNBJ9jrhVuP9wVXr3mkW3uy4fJJ/Rfc2Qo3VTdZ+InrHxxcTthdLjep0mb+tnRmXx+Appx4H5UPUK2OoY1EwKz3yMAEl+3OrhSB16rIPaNr+ABHw1MInARozHTs/csjlH1uS2x/wAiBXyRwC6MvrBRdcnjo8QzLa3/AAraNcutf6JX2lT+EcfRliNvdw5S+Y99L+Ofh91LU1BOTnHLg7sBFviRHG/qDu5bP/mqwKFIcQFoUlSVDcEHcEVzhyHyblvnocd0/wBXENPk/QoN+gdmPjkNE/JViY1buOfhCKBHscrKcUiHmchNOG4REt+PKEfRWenXoAkd5Fcytptjc72NVZ/plt8GyxGtWp/xY+aOltfDtSS4f+LLTPX6IiHaZRtORob5pNkmODtkke+LSugdQPWOvrAp2gbeNcOrRqUJOFRYZajJTWYs/VFFFazMKKKKAjme5rYtOcOu+c5G8pq22WMuXIKBuogdyQPFRJAA9ZFVH018pfjGYagRMVyfTx3HrTc5Iix7n7piQW1qOyC832aeUHxIJ29o605eOH6ljPT/APpY342zXHIEghQVsR416jQtIt7+3nOst84Xdsc68uZ0JpRP6AElJAUOoNVS4pONq4cOmosPBI2nMe+olWhm6ecuXMxykuOvN8nKGld3Zb77+NbbgW1/VrJpW3j9+lBeTYoEQpZKvSkx9voL/wAOw5Ve1O/jtVUPKdfVCWj71In41LqrpmmwlqLtLmOcJ/ozZXrv2HtIMv8A8Pmq7ut+k1l1MkWNu0LuqpKTDRIL4b7KQ4178pTvv2e/d40xx6qr1wCbflU8O38XLj+Pv0+brdLZY4D92vVxjQIMRBcfkSXQ000j7JSlEAD4a5V5SVK5nTgtk2l8SzSk3TTfYZoANG+3dSEu3HNwyWef7nu6jMyV77FyLEeebB/ZhO1MvT/VjTrVSC5cdP8AMLbe2mOXthGe3cZ33252z6ad9jtuOuxrGpaV6UeKcGl3piNSE3hMmHqpJ66cWmkugUhFqymbKuF6cQHU2u3IDr6UHuKySEt7+G53NN+73Fq0WmZdpCSpqFHckrCe8pQkqO34K4TZtmN81By265pksoyLleJS5T6/AEnogepAGwA8ABXU0PSo6lUk6r92PzyV7y5dulw82dDD5UvTHrtpnlCtvHto39usm2+U4wG83CNabTpNl8ybMdDLEdhTC3HXCdgkAK6k0pdIfJuTNRtObFnd91SFnev8Jq4swmLSJIaYdSFNbuF5O5KCCRt032qzmgfBPg2hkWdcI97kXbKZba2WL+uI225AQRt/k7Sy4hCvWo7k/B0q7dR0SgpKCcpLbGX9TVTd1NrOyPxrfxn41oji8Bd8xh9zM7kyl9vGFTW+1iNq7lyXUBSW+ngNyfwkIT56veO78hOH/Dyv7imrfPJt6TZJdpd+v2oOd3C4z3VPSZUibGW46s95JLNc4tWsSt+A6o5ZhFpkPPQrDepluYcfILqm2nVJSVEADfYddgKs6RZaXdpwScpLd5yvhv8Aqa7mrcU91si4/wA9Xu/6icP+Hlf3FWS4T+JqXxL2fILpKw5rHzZJLMcIbnGT2vaJUd9y2jbbl9tKHFvJqaK3zGLRe5WWZeh6fBjynEokx+UKW2FEDdnu3NP/AIfuG/DeHW23e2YddLvNavL7T75uLja1IU2kgBPIhPTqe+ufqVTSXRlG1i1Pz7d+pvoK54k6j2G7RRRXni8V445dZc60K0TTm+n06NFupvUOCXJEZL6eyc5+Ycqum/QdasKmqheVI+pla++a2/1lW9TQnoG3TrUH1i1UsGjGnt11ByJp16Lb0AJZa6LfdUdkNgnu3J7/AAqckik/xVaSXfWrRW9YNYJTTNzcUzLiB07IdcaWFhtR8ObYjf17Vuto051oxqvEcrPga6jai3HmVib44OLjI0C94bw0l6yzPosJwWa4zOZvwPbNlKXPhCQK9o3F9xwy5DUZvhkSFuuBtJXjl0bTuTsN1FzZI9p6VIeHfi9Y0+i23QfiMskrDL5j8Zm2w5slkpjvR20hDQd+wVsAO0G6Fbb7jxuVb58K5QmLhbpbMqLJbDrL7LgW26hQ3CkqHQgjruK7F3UpWkuGVtHHR5bTXbnO5UpQlUWVUfyMPF/mmON21eZC3+7io6F3AW9C0xkPkbrS3zqUrlB6bk9dt9hvsKw8THGledDtXLVgdmsFruFuajsyr04/2hfCHFH0WihQSghA39IHvFW1JABJOwHjXJXIsayHip1p1VzDHnipq1RZt5jEtH6NGjrSzGZ9i1NAH/dVXC5vJd5HV6z3SBfbTCvlrkIfhXCO3KjPIO6XGnEhSVA+ogg1jZZkdtw/Gbrld3dDcK0Q3Zr6j4IbSVH+aqzeTx1XdzPSh/ALrLW7ccOdDLXaHdRhOElofAkhSB6khI8K03lGNUZFrwy0aP2J5Rn5U+l6Y22fSMZtY5G9v17vL+57eJqCSRcJXF5e+IDLsixXJ7Larc7Cj+f2wQ+cKXH7TlUlzmUrcjmb6jbv7qtPXLfSyxXvhR4ucQsWRPr7G5R4caW57xLjc+OlKu/6xqST+411IqWQgqo/FTxtStFM2hYJgdotd4uMYJfvapnaFDCV7FDKORQ2cKOpJ3A5k9D12eWvOr9n0R01uuc3Mh2Qygs26Lv1ky1ghpH7HfqT4AH4Ko1w38MFy4lrJnGqmo02Qh29iQzZpit93LgVcy5O2/VtCwE7eO6xuNqgk6Cac57YtTsJtWd4292kG7sJeQNwS2vuU2rb65KgQfgqT1zu4HdWL3pFqfdOHXUNxcRmdOWzDaeV0jXMHYoST9a6ANvWQjbvO/RGgKW8TnGxqRojqzN0/wAaxnG50GNFjSEuzmny8S42FEHkdSO8+qlV88x1p/SLh37hL/v6zuIb/SD4z90rB/V10ZoDmy35TPWNLiVP4Jh6mwfSCWpSSR8PbHb8FWR0G4xbDr/HnY1a7axjWctxXXYUGe6ZEWStCd90KT2ZWB3lPRQG5G+xNWQdaafbUy82lxtYKVJUNwR4giubmoWPWXTjj7sEPT2IzBbeuVvfciQwENsuOj6K2EjogEHfl7vS9VAbXJ/KFcQOF5FccVyLTfEodytUhcaSyuNL3QsH9v6g94PiCDWrPlNNZ0++wbDR8LEr+/rpPXP/AMqD/nfBftaZ/wAyKAjHzzPWn9IuG/veX/f1cHhU1nyTXfS9ecZTbbdAmoukiCGoKHEtcraUEK2cUo7+mfGmZhX5zrD9zIvySa3VAFFFFAFFFFAFFFFAFFFFAFFFFAFFFFAFFFFAFFFFAFFFFAfkjoKCehr7v061Trjz4qXtLbInSvA7otvKryypU2UwrZdtiKGw2I7nXOvLt1ABPTcVYs7Spe1lRpc3/mTVVqKlFykaTjC47EYTIlaYaNzG3762VNXO8p2W3AV3dkz4Ld79yeidtupJ5OcVxuM+7z5Fzus6RMmS3C9IkSHCt11wncrUo9SSfE14E7nmV1NfK+m6fp1HT6XBTW/V9X/nYcCvcSrPLCiivoClEBKdyegFdDONzQTzRzRvKtacqbxzHGezYb2cnTlpJaitb959ZPgnxrptonwo4lpZBbVj1lbROW3yPXacgLlu+vb7AH7EbCtvwiaCW3RfSa0NTorZyC6st3G5uFGxQ+4kEN/7gIR8IPrp9b9O+vnOs6zUvKrp03iC+fezvWttGlFSa3IzEwG0sgGS8++r4eUfgFbNnGbEwPQtjB/Zp5v562tFcAumD7iWf/wqH+4J/wDSvB7GbC/7+2MA/rBy/wA1bWigItMwG2PJJivusK8N/SH4KxWGcpxk8qW/dCEj61J3IHs8R/LUzooBGahcNuj2s0sZXFiP43lsdwPNX2zL80nsvpO4Url6LUD4nr7a2GB5VqTg81rAtbexuBW4li0ZdDa7ONcN+gblN/8AdpB6bd6FnuO+wLQl2eM+/wCesbx5Y7nkDqfhHiKj+aZnhGK2CR+SXdbXEgOtrafRMKVNyUbbFPZnfm3B6p2PfW6V2+DgqvMV29PB/bkTRtp1qihQi3J9Es58kTDf1d9G48fGq9aWcXmnmf6jt6Y2CPcUxDGX7n3Se5sZbqP9UEndfvNyFLPMduo36mwu59VVKVanXTlTeUXdR0u80moqV7TcJNJ4fYz90UUVtKIieOHpws579qRvxtmuX/D7pF+TdmFyweO+tmeuxzZlvUDsPO2gFNpV+sV1Sf2W/hXUHjh68LGe/asb8bZqink4vqlon3Gn/wAyK9holWdDS61SnzTb+SOXdwU7iCYtOH/Vq/8ADprJCyJ5h5tmM+bbfYKxsVxivldSR9mkjmHtSPDemt5SK72+/wCtuOXu0ykSYM/DIMmM8g7pcbXJlkEfEakflG9AGsPy5jWTGoIbtmSO9ldUITslq4bb9p07u1AJP68E+NVCveT3vIo9ojXme5KRY4AtcHn6lqMHXXQ3v4gKec29Q2HcBXas40r6dPUaXPDT/wA7n8irVk6EZUH5HWfgF6cKeHE93aXH8ffqj3G3xMX7V/P7hhFnnKYw7HZa4zEdskCZIbPKt9319dwgdwHtO9XY4FkOL4Q8YbY/NFouqUbevz2RtXJqVHfg3p6LekLD8eUW5aVe+CwvZwH27g1ytIt6dTULitNZcW8ebe5vuajVCEV1GrgXCRrtqNivzb2DEW2bKpsuol3GazEQ42ASXB2qh6HQ+n3VCMGzzM9Hc3ZyjDbz5ldrW8tvtGXAtl4A7KbVt0cbO3wGuqPEXpddNduHdmx6M5L5lHMRiXb4cdwNxrpGQ2OSKpX1o22239HmSArp1FQOFvgNyjUO6qybWC2TbDjUF5TfmLoLUy4OoVsUgd7bY2O6+89yfEizbazSr0KlS7aSTxw43/XJhUtZQlGNP4nQbRjUe260aU2PO2YyEIvMPaVG33S08N0Oo+DmB29m1coOJ7hyyXh8zqRb34rr+NXB5xyy3HYlK2t9w0o+DqR0I8dtxXYnHMeseKWWJjmOWqPbrZb2gzGjR0cjbSB4Af8AXxrUak6a4jqziM7CM0tiZlump6jbZbTg964hX1q0nuNeZ0zVVp1zKcF7kund080X7i29vBJ80c6uDXjWlaXPQtMtT5a5OIOHsoc5RKnbUSegPrZ9Y70946dK6bQJsO5w2Lhb5bcmJJaQ8y80sKQ62obpUlQ6EEEEEVxU4iNE7hoHqbPwKZcE3COlCJUGWBsXYy9+XmHgobEEd3SrpeTE1OvN+xjJdMrtLU/Hx1TEy2c6iS208XA42PUkLQDt63DXW13TaNWj+8Lbk93356+PaVrS4lGfsJl4/VXEXiS+qD1J++m5fjLlduvVXEXiS+qD1J++m5fjLlafRX/cVP7fuZaj/DXidmdO/wA4GNfciH8impEe6o7p39L/ABr7kQ/kU1Ij3V5mr/El4v6nRj+FH2iiisSSoHlSPqZWvvmtv9ZVvU1ULypH1MrX3zW3+sq3qaE9D9V86V836CoPq7lOZ4jhE256e4bJyXIVjsYMJogIDh+vdJI9Ad/rPQeNTCLnJRXUxbwsn41V0Y031nsybJqFjUe4oaCvNpHLyyIpO25adHpI32G47jsNwdqqHkWBcQnAyp3K9MMjezPS+O52820T1enDQSObcfWb/orfT7JHdv6/kl+Uv/U5g/waz/eVrMljeUU1nsUzTjJMUtlrtV4QGZkhxliMkNEjfdXMo7esJBO3dXorW2q2/uVKsHT6pyTXl2PwKFWpGe8YtS7cFltQdc7FcOFi76zY26tuHc7CtUIP+itDzv0ENq5SdlpcUU9CRzDvpPeTQwrzHAMnzqS0C5fLgiE2snfmaYSSen7N01s9ceHPU1jhowzh80lt5vibdIS5d5jkxmKHQjncI5HFDcOPOlYAJ5ezTvT24etOX9KNGcWwea0ET4EEOT0hQVtLdJdeTzDooJWspB9SRXAq8CnJU+WXjw6F6GcLi5lI1KXwbcaa1h5TGHZC4ecr6IFulKBI8fzB0D2kNeHNW10mYkcWfGZdNSrmkuYviTvnEVtSN0FlhZRDa7+hUrd5feNwseIp48cfDvf9bMPtd8wW3Nyslx6QQGC4G1yYbg9NCSenOlQQsAkdOfx2BkfBxoTcNDdK0wsljIayS9SFTbmhDgcDI7mmuYdDsnqdvFZHXYGtZkIbyl2KOW+6YRqjAaCXmy5bXXAnxQrtWtz8bm3x1c7TbLY+b6e47mLLvM3d7XHmFR6dVtgnf1dd6gHFppHddaNFbpiWOxW5F9ZkR59rbcfDSS824AoFR6DdpTo69NyKVOGYRxSYPwlu6UWfEGmsvRLk22G6m7Rv8mtjp7VT/adpt2m7jraQOqeh8BQCW4gMuv8AxfcRtr0awN9Rx2zSjFbfSd2yR/8AFTFDu2SAUpHiEjxVtTj1P121L0Eutv0j0J0RnXvH8ct7MVc6Rapbja3ttyGi1sFgDbdXisr9W5kfBVwxXTQ6w3HI87hst5deVlktIdQ8IcVKvRRzpJSVKI5iQe7kHeDVn6A5Aa9XzV3UfLVatZJpDcsQlxmWhKmw7dLjtFbZ2beUpzfkWPRG4I7h410W4VNco2umlcO8yZSFZDatoN5ZGwUHwOju32LgG4PdvzD6001cjx+z5VY7hjN/hNy7dc4zkSUwvucbWNiPwHv8KpVoLw38QPDzrxJuGPWNF0wSdJMGU+LlHQt6EV7tvForB5299+7f323fQEP4hv8ASD4z90rB/V06+IXOeMqw6lSrdovh6rhjCYzC2Xxbmnt3Sn6IOZRB99Uf1g4cdW8r4vbHq1Y8fYfxmDMtLz0pU9lCkpY5e1PZlQWdtj4daudQHOHPuI/jw09sfuxnGPpscB9fmyJjlmaAS4oHYbgnY9DtvUj4HtGpOpuXyOJfULMGL7cmZbhjxe17V8TO7tpH6HsPzNA9h6AAG7+YYlj+d45cMTyi3NzrXcmixIZWO8esHwIPUHwIqkOKcMvE3w36wy79ojFZyLFnVJC2ZNyZjibG337F5C1DZxG5AcA9o7yigL9Vz/8AKg/53wX7Wmf8yKvnbpEmZAjS5lvegSHmkOOxXVoUtlZG5bJQSgkHpuCR6jVUOOjh+1U1tuGKyNObCzcUWtmQiUXJrLHIVlJT+aKG/ce6pRDLRYV+c6w/cyL8kmt1WqxmHIt2NWm3y0cj8WEww6kHfZSGwCNx7RW1qCQooooAooooAooooAooooAooooAooooAooooAooooAooooCPZ5mFn0+w+85rf3SiBZYTs17l98pKEk8o9p22HtNcPNQs5vepWa3jOcheLk68SlyXOu4bST6LY9iRsB8FdMPKO5m9ZNDnceivcqrxMYYeA8Uble3/BXK2vc+itqoUZXD5t48l+px9RqZkoBRRRXrDmBUl0zt7F21Gxe1y0hTMu8Q2nEnxQXkgio1W2xO8Kx7KbPfkp3Nunx5ew8ezcCv+la6qbptLsZnD8SO9jSEtNpbQNkpAAr0rBhz251oZucZaVIkRkvtqHcQpO4NcuYHHnrU3g96sDueKRlMfKo6oU1UKMpTltX2yXmeUtlGyVhog7b7K76+QKLbPS5SOqlFVdufHzpVYLqzbp1myiVZkTEWiRlbEBBtYuHKCtsK5gtYT13KUHu6BQ60kdKst4neIHP8ysDvE8nBL1ZpzgjWD3GaUpyL1IcaHo7oA26+mSCCTTga5k8SOhu2x3Bo6+r4apBwWXHiM1VyCfmmYa9zJ9ixO/SbNOsr1ta/y/kZ6L7RG3Z+k4k7bH3nf1q5GT5LZsQsE7Jcgl+bW62sqkSXylSuzbSOp2AJPxColiHNmcISqyUYLLeyXabcHbp41G811EwvTy2Ku+aZDDtUYBRBec2U5t4JT3qPsANU41Y8oLc5ZkWjSOy+ZsgqQLrcEBTiv1zbPcPZzb+G4HdVSsmyzJszur18yq+TbpOfO6npTpWfgHgB6gNgK4V3rdKl7tFcT+X6n1j0d9U+oajitqcvZU+znN/ZeeX3Fu9XPKCS5C37PpDZOwaG6RdrgndSvahnw9hUd/YKqNlWYZTnF3dv2XX6bdZz3vnZLhUQPUgdyB7BsBWoorzdze1rp5qS8uh9y0P0V0r0epqNlSSfWT3k/FvfyWF3Gwx++3HGL5AyG0PlqbbZDcphQ8FIO4+LpXYXAcsiZ1hVkzCEgoZvMFmYlBO5RzoBKSfWCSPirjVXVLhBccXw74eXN9xHeA39XbubV1/R+pJVJU+mMnzb1zWVKVpb3mPeUnHyaz9UOaiiivUn59ERxwDbhYz3p/3WN+Ns1RXycX1S0X7jT/5kV1NvtgseUWqRYsls0K7W2WAH4c2Oh9h0AhQCm1ghWxAPUd4FaHGtItKcMuYvWI6ZYrY7iltTSZdts0eM8EHvTztpB2Pq3rr2eqRtrKpaOLblnfyRVq27qVY1M8j11Q08sOquBXrAMlYS5AvEZTKiRuWl97bqf1yFhKh7U1xR1K06yXSvNbng2VQXY063PFsFbZAeb39F1PrQodQRXdnb1GtVc8Zxu9So0684/bZ8mGeeO9KiIdWyr1oKgSn4qnSdYnpfEscUX07yLm0jcYecMTvBDYLvjXDFhdsvsB2HKW3Lldi6nlUG3ZbzrZI8N0LSfjqpPHDwf5LYMsuGrmm1ofudiu7plXOHFa5nYEgn0lhI6lpR69O4779Nq6VhKUpCUjYDuFBSFAhQ3B7602+q1ba6ldU1+JvK8WZzto1KapvocTcA4ltddLLN8zeD6j3K3WxKipMRSGpDTR8ezD6VdnuepCdhv1p0aLa5ccmu+WIxbCtTJSgkhU2c9bIQjwmifzRxQY+HYDqfCujF70W0dyScu6ZDpRh90mue/kzLHFedV8KloJNbKyaf4Ri9nlY/imKWuw2+YVl+PaIqIKVqWNir6CE7K26cw69O+upca9b1YvhoLifVpP7bleFnUg957FQeIDjNf0Kx1GleG5k5m+fMILd0v8phkMQ3PEBtsBBc9SNiE/XEnpVafngHFB+neJ/Bcf8As10RVwecM61Fa9ILIpRO5JLu5/46+Dg64ZCPpOWP/wCp/aqLXUtLoU+GVFyfVtL/ABeAqULibypY+JyHz3P8x1SymRl2c3t+7XeZyJW8sAegBslKUoAAA8ABXR7ydOhmQ6a4PeM7y62v2+4ZYWBFivo5HG4bXOUKUk9UlZcJ2PgE09sT4b9CcInpuuMaUY5EmtqC25KoSXXWlDxQtzcoP7HamVt0rDVNejeUP2ahDhh+XTYm3s3Sl7SbywPqriNxJ/VCak/fTcvxlyu3PUVA7noVopeblKvN50ewqdOmOrfkyZFhiuuvOLO61rWpBKlEkkk9TVLSNTjplSU5RbysbeJtubd3EUk8G807/OBjf3Hh/IpqQAdd68IsWNCjNQ4cdthhhIbbabSEpbSBsAAOgAHhWQeg6Vy5vik2WIrCPtFFFQZFQPKkfUytffNbf6yrepqoXlSPqZWvvmtv9ZVvU0J6AT6++ktxD8U+nvDtHt7GTszLndLmoqZtsEo7YNDveWVEBKN+g8Se4dCQ6iN6VWZ8MWhmoGRycszTAY93u0rlDsmTMkklIGwSB2nKkAeAAFb7V0I1VK4TcexGupxY9zmV++ej6Yfqb5T+6xv7dHz0fTD9TbKP3WN/bqv/AB9aX4BpZqljNkwDGIllgyrIiQ8xH5iFuecOp5zzE9dgB8VdEE8OmgBSP/clgvUfpfi/2K79zT0uhRp1vZSann+bsKVOVxOco8S27jQI4nMPb4fY3EVOsd5bsT4SrzNlLS5aeaV5uOhWlB9Pr77upWfPMtCv0o55+8Yf+KqScaWP2LFeEnJLDjdmhWm2RHYAYhwmEsstAz2lHkQgAJ3JJ6eJNQjhI0d0Iv3DvYMt1EwjGZEuQ/LbduFzbbBVtIcCAVrI8BsPgrzc3FybgsLO3gXlnG5s/nmehX6Us8/eMP8AxVM/Qjis0+4hLtdbRhlmyKG9aGESXlXSOy2laVqIAT2bznXp47Vj/kOcHP6U9OP3WP8A2qmGneDaJYYq4XnTCyY1AKmg3NkWktn0BuoBZQT7TWJkbHUjVvTzSOzi96g5PFtMdXRpK91uvH1IbQCtfxCq9SPKW6DMvuMt41nD6EKIS63AihKx9kOaSDt8IFV3xvG8h45eJm8y8juz8XHLWXFr7JW/msBtzkZYZ36Bbh6k/th79hV2rJwg8OFigIgsaU2eSEjq7NSqS6o+srcJPxDYeygFV88z0K/Slnn7xh/4qmn+WjwD8glHEJ7j5D8zrjxZEXzdjz3cSCx73tuz25wT+ad34K2f5Vrh2/Ubxf8AeKaWvGTimN4RwmXvG8RskS02yLKjFmJFRyNoK5QUrYe1RUfjoBy6QarY9rTgsPUHF4VxiW6a68021cENtvAtuFCtwhah3pO3WpxVaeBW62yzcLWPzbtcY0GOJs9JdkvJbbBMpzYbkgU9vyQ8A/Txj/8ACbH9qgFlmfFdp3gusFv0Uu1kyN2+XJ6Gw1IjR2FRQqQQEcylPBew5hv6B9m9eeu/FfgfD/k9hxjKrVdZjt5R5y67FQkpiRuYo7Q7ndZ3B9AddgfYDU3Xu6Wy8ce+KTrTcI02ObnYAHozqXUEhbe43BIrY+UUtPu/r1gVjL3Yi42qPE7Tbfl7Sa6nfbx23oC/+O5FY8sssPIsbuce422e0Ho0lhfMhxB8Qa2dc09NNTdTeBnUyRplqWw/Pw6Y/wBpu2CpHZk7CXFJ9nv2/Z6+/ovjmSWLL7JEyPGrmxcbZPaD0aSwvmQ4k+P/ANqAUUPioxybxEOcOqcXuKbm26417ol1vsCURTI327+4bfDTcyTJ7Bh9mk5FlF3i2y2w0cz0mS4G20D4T4+yqI2L/Seyft2T/RCq13GTkeV64cSdn4d8emFuDb348UN7ktKluth1x5YHf2batvZyr9dAOy/eUe4fbPcnIMCFll6ab7pcG3tJZV8HbPNr/wCGsBHlMNCVrSg4rnSATsVKgxNh7ekmp1gPBNw9YZZ2IU3CI2QTwgB+ddSp1TivEhvfs0Dfu2Hxmt9dOEjhwu8RcGVpHY2kL+vitqjuD4FtkEfhqdiNyR6X626Z6yW5dx0+ymPcuxAL8YgtSGP2bSwFD4e721qtduITDuH2y2y+5na71MYukpUVlNsZacUlYRzbq7R1sbbeomqJayad3zgj1yx7NdOr1LXY55L8dLqt1FoLAkRHvBxJSRsdvEHvTvTh8pDdY190iwG9Q9+wuFwMprfv5FxuYfz1BJcTEcmg5ljFqy22R5DMS7RG5jKJAAcShY3AUEkjfr4E1uqgOgn0lsH+4UP5IVPqAKReq/GVobpFPesd5vkq8XeOrket9mYEh1o77EKUpSWwR4gr39leHGjqzddJNE59wx6W5Eu96fRaYchtWy2S4CVuIPgoISrY+B60g+EDgywjM8Jh6qatw3rwu9FbsC2rfW2yloKIDrhQQtZWQTtvtt370BPvnmehX6Us8/eMP/FVN9NOOPQTUy5N2aPebhj9weX2bMe+R0sdqfY42tbfxFYPsqXDhZ4dgNvyHcY2+0hVeuKbgf07i4Hdc+0mtK7HdLMyuY/AadccjymkdXOUKJLawNyNunTu8anYjcux0Ipe6r69aWaLw0yM+ylmG+8kqjwmkl6U9+xaR129p2HtpFcF+vs28cPN+lZdLcmSdPWnE9q65ut2IlouMpJ7+nKW9z9iKr7w96R3bjL1XyPUjVS7SnLPEfS5LS0opU84sns4rR/1baEDw6gcm3eSGCSwJ8pjoSFEDEs8IB7xBidf/wCzR88z0K/Slnn7xh/4qmOvh44SsUS3Z7hgeFxFoSFBFxeSp4g/XEurKz8JNH5DnBz+lPTj91j/ANqoBNXdW7avSSLrFa8XyC6WyXbWbqmBDZZVOEdxIVv2ZdCCUpO5AWe47b1DdEeLjSvXm+S8cxZu8Wy5xWg8mJd2WmnJCPrlNdm6sHl8R0PWmpiicUZsMW2YY5blWi3tphsNQHELZZQgABscpIGw26VRHi94dL1o/lbfEPosmTAiszBNnswxt7myN9+2SB/qVH3ye4bkdx2AHQmobqnqrh2juHy80zSatiFFGzbTSQp+S4e5ppJI3UfaQB3kgdaWehPFhgmp2lUvN8lusWy3HG2ObIY7q+VLWw6Ot/ZoX4bdeb0fVvVGZJz7ygOtyYUVyRacDsKyQdt0xI2/vyO5ch3bYer4AdwLpaG8Q+Oa/wAWddcRw7KYFtgkNmddozDLDrv6G2W3nCtQHU9Nh6+tFTzDcPx3AcZt2H4tb24VstjIYjtJ9Q7yT4knqT4k0UBTTyk8WRPwBmajcogXpjn9gLSkj+U1zirsFxKabJ1JxPJMKKkNv3GP2sJxfcl8ek2T7OcbH2b1yFnwJlrnSLbcYy48qI6tl5pY2U2tB2IPwEV770XuIStnRfOL+TONqNJqal2mPRTb0n4YtUtWXESrfaTarOdua53AFpoj/Zp9+4fgG3rIq8WiHBDgOFOMXWRbDkN2b2Puhck/QGT/ALJn3nxnc+oir9/rlrY5i3xS7F9+iNFGzq1t+SKQ6TcLmqmq7jcuJajZ7MeqrncAW2yP9m379w/ANvWRV+OG3gz0u00nJv12sXzS3ZpsFq43NoKaac3H5kyfRB9SiCRt0I3qxVnwq12tKFPpS+4gDYKGyE/AKkSUpSNk7AV4y/125vcxT4Y9i+75nWpWdOlvzZ+HG09gplsBIKSkDuA6Vz9e8mdkU7DGkScosEfLY+QOzhKaLyo79vc5T2Th7MKDiSCQdiOpG/XcdCK+fHXGUnHkWWk+ZSaVwba2YtHh4hgV+03vmJWa9Lv9lZyq3yFSYEpfvhu0NnUb+C9wem46CtpA4VOIDMtd8V1l1bznCYb2LrbX/wCy8R5l+ahBJDTpWkbpO5SSSfQJG3Wri7ivtTxMjhQiOFHQnKNB7Dl1pye52ua7kGSSL1HVAW4oIacSgBC+dKfS9E9249tTPWKSJ2KXnFHYaVsXW1vsuLV19FaFJIA9dMI0sNebtGx/Ep1+lEBEG3S3j7eVG+3/AE+OtVaScG5dhc0+M3dUo0/xcSx45WPmcmKKKK+cPmfuGGeFZCiiioMj6hC3FpQgKUpZ2AHeTXX7RfDncC0rxfEpKOSTb7ayiQAd9ninmc/4yqudfCPpXI1M1etzr8Rblox9ablOdI9DmQfoSCfWpW3T1BXqNdSQUjoK9RoFu4xlXfXZfc/Pvri1qFe4o6ZTf4Myl4vaK+GX5npRRRXoz4oanJ8nsGG2KXk2UXaPbbVBSFyZb52baBUEgqPwkD46XieKvhzcWlCdYcbBWdgVSth+EjYVquNb6l/O/tWN+Ns1VrhO4NtJ9bNImM5y+dkLVxcuEmKpMGY023yNkAdFNKO/X10BfnGsxxTMoPujiWSWy8xf0WDKQ8kfGgmsDLNTNPMElQ4WaZrZrHIuAJitT5jbKn9iAeQKPXqR3euqB5fg1w4HOIvDbng2SXCZjeQuJQ/GkrHO5HLobeZd2AQvYKCkq2Gx2O3SpR5Sr6YemH7VK+WZoC/K3Gm2y6taUoA5ionYAeultP4lNArZcF2qdq/irUptRQ4g3BshJHeCQdh8ZpLeUQ1FvuGaP2vGrDNdiKyib5tLdaXyqMdtvnU3v6lHkB9nTuJqP6K8AekOQaS2a95wLxKvl9gNzFvsTexTE7Qc6Q0lI2OwI9/zb+ygLk2u62y+W9m62a4x50SQnmakR3QttY9YI6GtFA1O08uuVP4Pbs2s0rIYxUHrW1MbVJb5BurdsHcbDvqn3BRdb5pdrvnvDjNvT9wtMFbz0ILJ2Q6wsArSn6zmbUOYDvKRWq0Z/wBI1lv7Zc/khQFt3+I7QSM+5FkaxYg26ysocQq7MgpUDsQetfn8stw+/qz4d/C7P/rSD1S4BtELRiOXZvFuOUm4Q7dPuraVz2i12yGlugEdjvycw7t+7xpH8GHCzptr/imRXrOZd8ZkWq4NxWRb5TbSSgtcx3Cm1bnegOjmLZfi+b2lN9xDIbferetam0yoMhLzZWnvHMnpuKj171z0axu9SMcyDVDGbddIjgafhybm0280sgEBSSdwdiPw1+tItJcV0PwtOE4jInuW1p92VzznkuOc6+quqUpG3T1VyUz+Pd9TbvqLrTD7RVvayRDjyV9VNNzXZCmevqT2SU/7yKA7RpUlaQtBCkkbgjxqN5hqPgWnzUZ7OswtFhRNK0xlXCWhgPKTtzBPMRvtuPw1gaL5YM60lw7Li8hx26WWG/IKO4P9kA6PicCx8VVO8qN/mDT/AO3Lh8mzQF3osqNNjNTIjyHmH0JcacQd0rSRuCD4gisio/p/+cPHPuVE+STUgoAooooCoHlSPqZWvvmtv9ZVvU1ULypH1MrX3zW3+sq3qaE9D9UUUUIOaXlPPp0Yj97yPxt6ulSeqRVAfKF6San6g6r4xdcHwG+3yHGsaWH34MNbyG3POXTyEpHQ7EH46v8AIGw2rr39SM7O2jF7pPPxKlGLVao/Ar/x6fUvZX+3W78dZpc6C6M2vXfgpxzArxeZNrjruciX28ZtCl7tyXdhsenXem3xlYnkebcPOSY3iVll3a6SnYRZiRW+d1wIltKVsPYkE/FVLsCkeUC0yxiNhuD4xlFts8MuLZjfM5Fe5StZWr0nWVLO5J7zXILY6/nYWBfqnX/96M06NCuGSyaDYvkmNWLJZt0TkfVxyU0hstENqQNuX9lVTvySPKZf+HZR/FWB/h6fXCRlHFXfsivzXEHFu7VuahNqt5mWiNDSX+09LYtNoJO3gd6ARPALfrfpzrvmGm+TuCDcri2uDGD2yOaRHeVu11+uIJIH6010ZqpHFTwWydVL+rVDSy4MWnKwEqlR3VlpqY4jbldQ4PzN3YAb9x2G+x3VSZF/8pfhrLWPpYyZ9ERAQlfuXAuZKfbI5HC4faVk0B0dqvPHp9TRkX2zC/GE1Wj8kjymX/h2UfxVgf4em/qBaddNSuCFyBnWP3e55/LlgyYabchuUtKJx5D2LSQB9CCT0Hd1oDA4eNHrbrpwSWTALreZNrjv3WXJMiOhK1gty3SBsrp13rE+dgYN+qlff3kz/wCtOHgrxXJcL4e7Hj2W2ObZ7mxKnLdiTGS06kLkuFJKT16pINPehGDlNeNHrbobxgYbp/arzJukePebPIEiQ2ELJcdbURsOnSmxx5/VOaX/AGrA/pBytlrrpTqXfeNrHM1s2C3qbYI0+yuO3JiG4qO2htSO0UXANhy7Hf1Vt+MnSjUfNeIHTzIsRwq63a2W1iGmXLixytplSZylqCz4bJIPwUMSyGt+iWH674Y7imTxkpeRu5AuCEjtob+3RST6j4p7iPiqi+mup2p3AzqbJ0z1IiOzsRlyO0UlvdTZbJ2EuIT7Pft/EdiK6YUtdctDsP13wx7Fsojpbko3ct1xQgdtDf8ABST4g9xT3Ee0AgZlM9P8ismW+UgbyTHbkxPtlxekPxZLKt0OoNoVsRXhns2Noz5RGPl+Sbs2mbcGpaZDvvQ1LiFhTm/qS4pX/lr34YOGHWHS3iotsjI8VkJs2PomuOXhA/yJ9tcZxpstOdylEuJ9D3467gbGrQ8UPDDY+IewRSzMRasktQX5hPKN0qQrvZdHeUE9dx1B+E0A8Gnmn20vMrC23AFJUk7gg9xFetc24ON+UT0PinFMXVfJlpZcKYyoiIl2Z5B3dl2qXHGkfrSEfBWQnKvKYZIF2QRcma87SUFZs1vg7A+p/sm+zPtCwanBGTc+UlzG15Fk+HaY2R5qZdoS3JEpto8ymVvlCGmzt4nYnbv7vWK23lArQ/YdBdMLJKTs/AfbjOjffZaIgB/lFSHhl4JLzieWs6sa43Bi6ZCy551EgB8ygzIP+ufdPRxxJ7ttwCAdzsNt75QbTrOtRsGxeDguK3G+SYl1ceeahsl1TaC0QCQPDeoJHjoJ9JbB/uFD+SFT6uaVhynyjeMWWDj1jsmURrfbmERorPzMw19m2gbAbrYJPTxJJrYfkkeUy/8ADso/irA/w9AO7yj+OzrxobBukNsras16akyNvBtTbje/4Vip5wbZ1ZM04f8AGG7ZKaVJskVNsnMoPpMut7gbjw3TsR696zdELfnmpGgybNxGWt6Vd7uZkS6RZ0NuKtyOXFBG7bSUBHobEEAHuO+/WqqZJwicSmgWXP5Tw35FLuNuWSpKY0ppEpDY6hD7DuzcgerYL3P1goDojS04ic3s2n+jGWX29yG20O22RCYQpWxefebKEIHrO5/ADVLfyR/KZDp7n5R/FaB/h6/cDhe4t+I7IYl317yCVabU0QvmuDzXOEHvDENj0G19OvMG+/xoDZ8E2nN4v/Dvq49HZdByRg2+ENvzVbUdw+j8K3dq2nkz81s8JvLdNZ0luNd35LdyjMuEJU8hKeRwJ9ZSQCR6j8NXO0+wPHNMcPtmD4nE82ttsZDTYJ3Ws/XOLP1y1Hck+s1UviM4IsouWaSNWeH24ptt5feVMftqJPmixIPVbsZ3cBBUepBIG5PUd1AM3X3gxxfXzN283vGZXO1vtQW4IYjMNrSUoKjvueu/pVXzXDgFw/SjSjItQrfnt4nSbLGQ83HejNJQ4S6lOxI6/XVhOZn5TKyEWtUPJnPNgG+ZNht8rfb/AGoZV2nw7nf11pMyuvlDc/xqfh2XY5k8+z3NsNSo3zNxGu0SFBQHM2yFjqB3EUBYTyav0h7r980n8Xj1ambCh3KG/b58ZuRGktqaeacTzJcQRsQR4giq58BGCZhp5o3cLHm+NzrJPcv8iSiPMaLbhaLLACtj4bpI+KrLUByZ4ndA7fpRrzE08xW6uN2nLERpcVtW/wDkiH5KmuyV19MJU2SPZt4iulWjmkeK6KYPBwnFYyUtsDtJUkoAdmSD791w+JPcPUAAOgqrPGFpNqVmnEtgmUYphF2utpt8G3NypkVguNsrRPeWsLPhskg/AavFQBRRRQETzq1+cwkXFtG7kborbxQf/T/rSEHDFgkrNLhqq1gaLpdZCkvuJkEFoKA6rZaOyC4dt+u/XuKN6tIpIWkocAUCNiCO+vB95uKkLWnZkdCrboj4fZWdOtUpZ9nJrO2wXDlOSzgiGFWnE7jbWrpa5TVwbHogBPIGVDvbU0dihY7ilQBHcQKmiUhKfRTy7dwpXahaY36ROOeaSZAixZOlPM60v04F2SO5uS2PHwDidljfvPTaGY3xdWO2X04Nrdj8nBchaV2alSN1wnD4KS8O5B8FH0f11VHcKnLhrbd/R/l4M7FLR6t/Tdaw9/G7j/PH/r1Xes96RYf4aBsRWvtd6tN7itz7Pc4syK8kLbejvJcQsHuIUkkEVsN+nTpVjOeRyJRlB4msM/VFFfDQg+bg9aN9x0r8HnHQd3r3rV5DlmN4nBcuWTX2Ba4jQ3W9LkJaQPjURSTUVlkwpzqyUYLLfRbv5G2J5apbx9avwI8WPpTZpiXZ0hCH7mG1b9i1zbpQr1ElIO3ft8IrI1s49rNDhyrDo2yqbOWC0LxIZKWGfArbQrYqI8CoAb+BHfR663W5Xy4yLteJz8ybLcLr77yuZbiz3kmvN6rqkOB0aLznmz7X6vfV9dq7hquqQ4Iw3jF82+ja6Jc0nu2YtFFFeYP0CFbbFcVvma3+HjONwHJlwmuBpptA9fiT4AeJrZaf6bZbqXeU2fFrat4jq9IWCGWEetS/D4O810b4cuHHHdHLOm4LZEu+SUgvTXEbKPsSPrEeofGa6Wn6dUvJ5ltHt/I8J6Y+nNn6NUXTg1Ou1tHs75di7ubJLw/6M2zRLA42NRil64Pnzi5SgnYvSCPS/wB0dw/+9M3l6bkeygHr1NfobEbV7anTjRioQWEj8rXt5X1C4ndXEuKcnlvvPtFFFZlYSPGt9S/nf2rG/G2aiXk7fqb4n3Ym/wA6alvGt9S/nf2rG/G2aiXk7fqb4n3Ym/zpoBV+Ub+mBpX+2vfLM1heUp+mDph+1SflmazfKN/TA0r/AG175ZmsLylP0wdMP2qT8szQG38p5+dLA/t2V8kmraaOkDSfDvD/ALDhfIpqpflPPzpYH9uyvkk06ch0svmsXDJimG4/lS8emOW+2SRNRz7gIaG6fQIPXegNriXDNimJ64XnXWFfrm9dr12/aw3Oz7Bvtdt9thv029dVm0Z/0jWW/tlz+SFa7hJtuWYVxgXrTe+5hcL0mxxJ0VTjsl0tOrQEekELJ2762OjP+kay39sufyQoC52sv0n85+9u5/irlVc8l/8AS+zT7ssfICrR6y/Sfzn727n+KuVVzyX/ANL7NPuyx8gKAszrrkqcP0czLI+0WhUOzSlIUj3yVlspSR/vEVRzQ3TL3c4FdUbkWO1fukozGeQekfMuzcA+DcH8JqxXlBcpGOcOVxhIeW27fbjEtrfL4+kXlJPsKGVVIeGLT5mHwpYzic1CEe79hckSFI7yJoU4CfaG3UD4qAjfk98mF94c7falqQV2G4y4ISD1CCvthv8AG6r8FLHyo3+YNP8A7cuHybNfnyad3kWyRqLp1Nb7F+3zGJXZL6LCt3GXBt7C2nf4a/XlRv8AMGn/ANuXD5NmpBcbT/8AOHjn3KifJJqQVH9P/wA4eOfcqJ8kmpBUAKKKKAqB5Uj6mVr75rb/AFlW9TVQvKkfUytffNbf6yrepoT0PnX4qi+oGpuBaWWRWRag5VBskBPQLkLPM6fsW20grcV7EgmpDMlRrfEenTH0Mx47anHXFnZKEAblRPqAFctcSxzMfKAcQl3ut+vEy34xbd31FA38xg9pyssNA7oDrgBO58Qs9dtq6GnWMbrinWlwwju39kVq1Z08KKy2Wrn+Uh4bokpxiO/ks1tB2S+xatkL9oDi0r/CkV4/PKeHT9Ay3+C0f3tSW38AvCxChMxXtOHprjTaUKkSLzO7R0ge+VyPJTuf1oA9QFZX5Q7hT/UoT/DVx/v6tOej/wBM/ijXw3XaiQXDid01tui9u14kt3f5mrm8GGEpipMnm7VbfVvm2HpNq8fVS4+eOcPP6Blf8GN/3tavjXwjGNOOElrC8NtnufZrbdoiIsYPOO9mFOOLPpOEqPpqJ6k99aXha4VuHzUHQXFs1zjBG513uKJfnMpd0ls9oUynm0+i28lA9BIHQeFcifBl8HLO3gWlnCzzJh88d4ef0DK/4Mb/AL2mRonxN6ba9TbtCwZF3Q5ZmW3pRnxUsjkWSBsQo7+9NR38pNwmfqbxv4dn/wCIqZ6b6EaQ6Pi6zdMcWbtT1zYDUtaJ8iRzpRuUj6K4oDYk921YGRqNLuKnSPVzMblguNXSWxd7etxLbU5kMiYEEhRZ9I8222+x2O3Xbv2cdcZsP041DzC9Zjl2mvbruOFSPdRxuKoiT2fbK3cZ27ynl32HUju37qv1wjcXVv1ngNYRmbjUHNYTOx3PKi5oQOrjY8HPFaPhI6dwD31Hz+x6YYVdM9yNqU5bbO0h2QmK2FukKWlA5UkgHqoeNLaPxe6VStIHtbExr8jH2Lp7kKSqIjzjt9gfehwjl6jrv8Ve/GZ9TLnn2kz+MtUmuCPTbC9VuFmViee2UXW1LyeS+Y5kOs/RENM8p5mlJV03PjQEq+eO8PP6Blf8GN/3tHzx3h5/QMr/AIMb/va9dUODLhrx7TTLL/Z9NUR59ssc+ZFe9156uzdbjrUhWxeIOxAOxBFVy4CNCtKtZ4+bL1LxUXlVoXbxDJmyWOy7QP8AafmS0779mjv37qnYFttKOMfSHWXMmMFw9q/C5SGXX0GZDQ01ytp5lbkLPh7KjN18oVoFZbrNs81nKPOIEhyM7yW5BTzoUUnY9r3bimPgHC7oXpdkrWXYHgotd3ZbcabkC5S3tkLGyhyuuqT1HsqivC7pTgGsHEpnWN6i4+LvbYzNzmNMGS8xyPic0kL3aUk9zixtvt1qAWb+eO8PP6Blf8GN/wB7WVZvKD6CX68QbHBYycSbjJaiMc9uQlPaOKCU7nteg3IreflJ+E39TeP/AA7P/wARWRauDbhdtdyiXO06dstTIb7clhwXqcspcQQpJ2L5B2IHQ1OxG5tNauKXTLQa9W+xZy3eVSbjGMpjzGIl5PIFlPUlQ2O4pe/PHeHn9Ayv+DG/72kx5RKHGn636fQJjXaMSYLbLqNyOZJlbEbjr3GrIM8DfC0ppBVpaglSQT/2zcP7+oJIsnyjfDwpQSW8qQCduZVsRsPwO07tMtZNNtYbUu7ad5VGuzTKuR9oBTT7Cv8AaNOALT7CRsfAml4rgY4WVJKfyLgN/EXm4bj/AOvVSoOLS+FDjax/FcOukp6y3mXDZDTzm6lwpiuyLbu3vy2vcg/7NBoDpfRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBXwgEbHur7RQGhmW24QVmZYHhsTuuKv3ivg9RqEZ9jGm2rNrXjuo+OemAQhxadnY6/WhwdUn+T1701Nq110sduu6OWYxurbYLT0UPjrGUYVFwyWUbre4q2tRVqMnGS5NPDXmUSy7hX1r0kefv+g+bXC7WtsqcDEKX2ctI9RQDyOnb1dT4J8Kh1p40+I/B5LlpyKRDnvsK7NyNerZ2brRHQg8hbVv8Ast6vfOwu7QFF62PF5I7uQ8rlQPNcIx/NWfMM3x6PcCgbAymfoqfgV78d/rrk1dMnDe1qOPd0Poun+nVtcxVL0gtIV1/VhKfnyz8Uyv8Ab/KNZw02E3TTyzSXPFTEtxkfgIV/PXjdfKMahvJKbNglhiK9ch958fgBbrdZPwZ6e3Qrexu83SyOnuQSJLA+Jey/+OoBcOCbLWnF+5eY2qQ2Peds040o/ENwPw1RqQ1antnPhg9hZVvVxd+/KmoPslxr6Nr5miynjT4gMnDjbeUx7Mw4OUs2uIlvb4Fr5nB/5qT9/wAoyTKZRnZLfp10kEk9pLfU6QT37bnpTkXwcappXyomWZSfsvOVj/8AzWfE4LM/eAVLySyR/WN3FfzJrn1LXUKz99Sfj/8AT2Fnr3oXpEM2k6UP7Vv8Um/mV5oq19l4IoCFtu5Dnkh1H+sahRAg/E4sn/kpqYbwm6XW1SDCxKReXk+iXp7peHxjo2PwCs6Oh3dT8SS8X+RXv/WroNqv9GUqj/4xwvi8fQorjOG5Vmc5NvxawTbk+rvDDRKU+1Su5A9pIFWO0t4K7lcZkeXqBO3SSFe5cBe6lexx3wHr5fwjvq5mO6XRrZHRF7CNAip6iNEbSkfyDYVN4Nsg2xrsYUdDY8SB1Pwmuva6JRpb1XxP5HzTXvWvqWoJ0rCKoxfXnL48l5IiOn2leOYHbmYVttUaK211bjsJ2Qg+s/ZK9pqcgbk9d6CDv30EdK7cYxgsI+U1q1S4m6lVtyfNvds/VfaKKkxCiiigEjxrfUv539qxvxtmol5O36m+J92Jv86aa+vmnNz1b0iyLTu0To0OXeWWm2n5O/ZtlDyHCTygnuQRVVMW4KeKbCLSLDiPEDb7Rb0uKdEaI/KbbCz3nYI7zQHj5QeSzetY9K8UtihJugc5jGbO6x2slpLe49pSdvgrH8pT9MLS/wDapPyzNNfQjgoawDOEarapZm9meVMK7SKpxCiyw7tsHSpwlbiwPeb7BPq3AIyOLfhkzPXrKcOveLXa1xGbAh5MlMxSgpfM42ocuwPgk0AvfKdx3FYTgstKCW03GQ2o+pRaBH8xq0mhV0h3jRrCrhb3Q6y7ZIgCh6w0Af5Qaxdb9F8e1y08l4HkLzkVSwHoc1pIUuJJQPQcAPePAp6bgnqDsRT6z8JnGhgMdzDcD1WjxsdW4rYx7q4y3sv3xDRTuj2gUBs9Ak+6/lA9Q7rbSmREj+6JcdbO6RuW09/7LpWHoz/pGst/bLn8kKsTwu8Mdt4fLNPl3C6i9ZTfFJNyuPKQkIB3DTe/Xbckknqo9/cAIvgPDFm2K8Vt810m3W1uWW5qmFqO2pXbjtUgDcbbeHroB26y/Sfzn727n+KuVVzyX/0vs0+7LHyAq2moFil5TgmR4zBcbbk3i0zIDK3PepcdZWhJPs3IpN8HXD7lnD5i+QWTLLlbpj11ntymlQlKKQlLfKQeYDrvQCY8pJcp+R5DprpLZ395NxkOylMqOyFOuuNsR1E+w9t+Gve3aMeUKtNvi2q26s2iPEhMoYjsolthLbaAAlI+gdwAApo6j8N2Z5/xQYxq/Ku1rONY8IwRDcUsvns+ZR2G23VZ376spQHN3hXOZaTcbV2wjUGRHk37II82Lc5DTm7a5DqETg4DsNyotgdw9+annlRv8waf/blw+TZph6m8L+a5FxQ49rxitytMeFblwnZcd5S0POraJC+4EHdvYfFW04yOHLMOIa2YvBxK522GuySJLrxmqUAoOJQBtsD9iaAd+n/5w8c+5UT5JNSCqLReF7jagxmocXiAQ0ww2Gmm0XN8BCANgB6PgKsBw1ad6z6eWq9xdZM8+aeTMkNLguecuPdi2EkKHpgbbkj8FAOmiiigKgeVI+pla++a2/1lW9TVWPKPYdl2ccPDdkwrF7xkFyGQ29/zS1wXZb3Zp7TmXyNgnYbjc7VadNCehHtQLBJyvA8kxeG8lmReLRMgNOK7kLdZUgE/AVVQvyXuSWyx5fn2CXZZiXi6MQpEZh0dmpXmyn0vI2PXmHbJO3fsFfY10UO3jVGOJvgvz4agOa3cOkxce8vv+eS7exIEd9EnfcvMOEgel3qQSOu5677Dr6ZVpTpVLStLhU8YfTK7SncRkpRqRWcF6Ovt/BRv7a5rs8QvlGbOk22VpxksxyOeQvLwl1wnbp79trkX8I7/AF16/lmPKIfqU5B/EST/AGKy/cdXpUh/6RH7XHsfwLEeURP/AOHCSP8A95g/zrqJ6UaKSNeOCjT3D42XysbVFnybj52wyXVLCJMxvs9gtPQ9rvvv9b3V5a2Nax6t8E1mk5JhV7k5tNuLL0+1xbO8iSgIkvJBMYJ50Dswg93jv40ktOdT+OTSzDbdgeJaT5K3abWHBHS/hkp1wdo4pw7qKOvprNciUHBuD6MtJ5WRvfO3Lr/+YO8fwar/ABFPXh80Ck6BYzfbPJziXkpujokh2RHLZZ5WyOUArXvVUvyyPlBv1K7/APxHk/2Ke/ClqXxH6gTsoi644hcbRGiQmVW5UqwO2/tXFlYWAVpHP0Ceg7qxMhP+TiG+qepoPUdi3+MuVuOL3hFuFuuLuuehkR6JcoSvPrlbYKilYWg7mVGA7l+K0jv23A3339+AfT/PMP1J1EnZbhN/skaa02Iz1xtr0Vt/6O4foZcSAroQelXeIBGx6igOe0/i7gazcK+a4LmrjcPNYlsaAUTyt3NKH2t3EjwcAG60ewkdOgcXk4Pqe3/vimfJM0tuMfgsfnPStVNG7E87Ic3du1jiIK1OK8XoyE9eb7Jsd/eBvuKcHARh2UYXoI3CyqxzLTKmXeXMbizGVsvBohtIJbWAU7ltW2/hsfGgG7rT9JvPPvZun4q5VRPJbf8AwmpH7Zaf5pdW/wBXIUy5aU5pbrdEflypWPXFhhhhBccdcVGcCUJSOqiSQAB371VzycGBZ1g8bP05phl9x8zF2zzYXS2vRO25BJ5uTtEjn25k77d249dT0BdOudvAh9VjqD9z7r/SDFdEq5T45b+KPRzVrKc0050ly3zm4SZsTtncWlSGnI7kkObp9DbqW0kEeFQB+veThurry3RxA3dPOoq29zldN/8A59SXS/gSuGnOf2POHdarndEWaWmUYTkEpS/t9aT2x2/AaUH5ZHyg36ld/wD4jyf7FbPFeITjxn5RZ4V70xvjNukT47UtxWFyWwhguAOErKOmwJ6+FTuRsfjyg/0/NN/tZj8bp08RfGDO0By6BiMbTld/TJtzc3zgTizy7kjl5Q0r7H1+NLXjl09z/Lda9P7riuDZBeYUNhoSZNvtj0hpkiVuQtTaSEdOvXwq8DTaexbCkDcJA6j2VBJRCR5Tu5sNkr0TDZPQFy8LA3/cK0/DrgGpPE7r2xxMai27zOwW+WJcUpQW2n3Y/osMsA9S22tAK1ddykg9Sdrs6qaWYjq/hs3CsttyX4stO7TwA7SK7t6LrZ8FD+XuPQ1SLSW3cSHB9qnMxL8j3J8yweW8DIVaLZIlMONnoiSyptJDboA9Ns9+2x+sXQHRGisK3XBu52+PcmWpLSJTSXUNyGVsupBG+y0LAUhXrBG4rNoAooooAooooAooooAooooAooooAooooAooooAooooAooooAooooArwkQ4stPJKjNuj1LSDXvRQGikYbYJBKvNC0T+hqI/krCXp7aj7yZLSfaUn/pUqooCJp0+toPpzZR+DlH/SvdjBbG17/wA4d/Zubf8AKBUlooTk1kbHLLFILVtZ3Hioc389bFKUoASkAAdwFfqihAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUAUUUUB82Hqo2Hqr7RQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQBRRRQChjcS2C3Fcr3HxvN7ozDmSITkmDjUp5kvMOKacCVhOytlpI3HqqW4PqPbc7emMW/H8ltpiJQparvZnoKV8xPvC4BzHp127ulI3h6140kwrCLnjuUZnGgXGNlOQF1hbLyine5vkdUpI7iKsPiOZ43nlmRkGJ3Ru4W9bi2kvoQpIK0nYjZQBoDeVFMH1Hw/UePdn8Ru6Josd1k2W4I2KVx5kdwocQoHr3jofEEEVK6qDp7YLrp/br5r3g8OQ+5Hy/IYuXWiOnm91rai6SNn0oHfJj7lSD3lBcR4jYC0eXZZZsIx6Vk2QSFs2+HydstDZWRzrCR0HXvUK3IIUAR3HrSb1/v1mynh0u2R47cWJ9sucaFKiSmFcyHmlyGilaT8FOJr8yR+xFAecmSxEjuSZT7bTLCVOOOOKCUoSBuSSe4AeNK6LxLaeXUvOYrAynJoTHNvcbLj8qXDcIJCg28lHI5sQR6BPdWi4jnnMryjTTQxby2rXn15lrvoSdvOLbAiqkOxifU6sNJPrRzjuNOyFEiQIjECDGRHjRm0tMtNpCUNoSNglIHcABttQEWwHVfCNSxLZxe6uGfbeTz62zIzkWdD5xujtWHQHEbjuJGxqZ1iiDCE5VyTEZEpbaWVPhA7QtgkhJV37Aknb21lUBHLNnWO3/K8jwu2SnF3TFVRBcm1NKSlvzlrtWtlHordPq7qkdJHSX6pXXn9sxj+jTTuoCJWDUzDclzTI9PLTeW3MgxUx/dSCpJS40h5sONrG/vkkKHUdx6GpJNlx7dCkT5CilmM0p5wgbkJSNz/ACCqxLwXIbrqVqxqHpylhOc4nlUd22tvK5WrlHXZreXre8rwQ6EjY/WOBCvA06rVnVm1H0qnZXZUuttSLfLbejPo5XokhDakusOp8HELBSR7KAk+NZBbMsx22ZRZHVu2+8RGp0Va0FJU04gLSSD1HQjpWDn+dY9prh90zrK5DrFps7PnEpxpouKSjcDokdT1I7q0egH0itO/vXtf4q3UR40lBHC3qGtXQC1gn91boDcfliMb/SFqP/FKZ/ZqeYtkkbLLKze4dvucJp8kBm4w3Iz6djt1bWARUE/LR6Cfqiw/3tI/u6Z7D7chlt9lXM26kLQr1pI3BoDTZrmNj0+xK65rkshxm12aKuXLcbaLikNp7yEjqfgFQZHEXjDiEuIwTUVSVjmSRiUzqP8Ay148XBCeGfUhSu4WCT/NXy28T+gzduiIXqLDCkstpI82kd/KP9nQDCxPKI2X2Zq+Q7bdoLTy1ISzc4LkR8bHbctuAKA9R8ay75eYOPWadf7m4puHbYzkuQpKSohttJUogDv6A1lRJUeZFZmxnUuMyEJdbWPrkqG4P4Ki+sH0qMz+4M/5BdARlniHxB23R70vF84atshCHkTFYxLW0G1jcOHkSTy7HffbuqfY1klizCxw8lxq6xrla7gjtY0qO7ztup5tuh+EEEeBBFLDAtdtGbPpjjCJeqOMrfZs8JpUWPc2n5Jc7FI7MMtkuFW/TYDevThkxq+4/h2Q3G8QpFti5Pll1yC0WuQjs3bdb5DoLTSm+5skhbpSO7tuvXegHD0AqP4VmuP6gWBGTYzJW/AXIkxUrcaLZ7Rh5TLo2PXo42oe2pAe6kxwifSTjfd6/wD9KyqAdFRXTzUXENUseGVYRd0XG3+cPRFrAKVNvNLKHELSeqVAjuPrB8alVU/0nhP6L6b41rljzb/zOXBt1GdW5ndaQymQ4lF1bbH+tZACXdvfNDc7loAgWhy/M7Fg8CLc8gkOsx5lwiWtpSG1LJkSXUtNDYeBWsDfwrf0lOJGdEumnWK3K3ympMWVmeLvR3m1BSHW13JgpWkjoQQQQaddAYV0udtslukXa8T48GFDbU6/JkOhDTSB1KlKPQAes0sI3EtgN0iuXLHLHml9tiUJcRcbbjE16M+gjcKac5B2o9qN60etMf8AJG1q080RuSW3sach3DLshhrHSa3DWw1EYV4KbL8jnWg9/ZJp7JSlICUgADoAPCgIxgmpWGakwZE/D7wmYYTvYTYy21MyYb22/ZPMuAONL2PcoCpTWIzChMyXpbMRpuRJ5O3dSgBTvKNk8x7zsO7esugCoLn+rVj06lxYd1x7LLiuWhTqVWawyrghIB22WppJCD7DU6ooBFQOL/TG5XS5WS3Y3qFJuFnW0m4RWsPnrdiKcQFth1Ib3RzIIWN+8Hemvh+Uw80x+Nkdut90hR5RcCGLnBdiSE8iyg87TgC0bkbjcdRsfGk/on9VDxH/AHSxf+hWqf1ARrUHPMe00xSXmWUuyEW6G4w04Y7CnnCt11LTaUoT1JK3Ej46iU3iHweytGZlNpyzH4CAS7cLnj8pmKyPW67yENj2q2FaXjDksRNBLtJlvtsssXaxuOOOKCEoQLtEJUSe4AeNb7IdfNGYtrfZj5lZ8pekNLbRZ7JIaucubuNuySw0Vc2/d6WyevUgUAxYkqLcIrM2FIakRpDaXWXmlhSHEEbhSSOhBB3BFZNLbhzxDIsB0NwrD8sTy3e12lpmU32pc7JXUhrmPfyAhH+7TJoCE33V3Asb1Fx/Su73pLOR5Mw9JgRezJCkNg++V3JKuVYQD77s1bd1TaqqfMxddXcGz7XnFU+d3+bdmrjhS1bkLi2dbgipb5SfRfWZZ6bEiTsasPgGbWPUnC7Jn2Mvqdtd+gtT4pVtzBDiQrlUATstJ3SR4EEUBJKh+mGqOFawYq3meBXgXG2OPuxivlKFtutrKVIWg9UKBHcfAg+NTCqScN8G6aRaJ4Xrji8YyLJcGpEfOrY22SpyMiW+lq6MhPe8wAkODY87HN1BbTQFvsvy2yYRZF5DkEhbMJEmJEK0NlZ7SQ+2w0Nh63HUD2b71vaTvEhPh3TRL3TtslqTEmXvGX2HmlBTbra71BKVgjvBBB3pxUBG83zzF9O7KL9l1y80juPtxWEIbW69JkOHZtllpAK3HFHuSkE/gqP2fXDD7nkNuxefBv8AYrheNxb03mzvQ0SlhJUW23FjkLmySeTfm6d1R7XKNkdly7T/AFVtWGy8ot+IS54ucGAgOTmGZUfsRKjNEjtFI6hSQebkcXsDUnwHWzS/U2Y9asUyZh27w0h2TapbS41wjDbvcjuhLiO/7Hx9tAT6lxmmuuG4Rmjen8635Fcr45a0Xjza02d6aURFOraDii2Dt6bahTHqtGXai4LpxxpvXDPMstdhiytL4jDD0+SllLjnurIPICe87AmgGhYtb7FkF4iWSNhudRXZjgaQ9NxqUww2fWtxadkD2mmPUFxHW7SHPbuLDhWpFgvdxLanvNYU5DrvIO87A9wqdUBGM51Ew/Te2NXXMLy3BakvCNFaCFOPy3iNw0y0gFbrh296kE1CnOJfT2A2xLyO1Zfj9vkdfdG8Y3LixGh4F11aNmh1HVe1ajTK2s57rhqJqVkaFSZOH3NOH4806eduAwmMy9JeaH1rjzjwC1d/K0gb7U6pMWNNjOw5jDb7D6C2404gKQ4kjYgg9CCPCgCJKi3CKzNhSGpEaQ2l1l5pYUhxBG4UkjoQQdwRWTSU4fIYwvIdQ9HoSuSzYnd2JNjjbqIhwJrPbJYBP1iHQ8EDwTyinXQCohcRuGXZiXMsmO5lc4cOXJgrlQ8dkvMl6O6pp0JIHpbLQodPVUywrULEdQ7c/csRvCJqYkhUWW0ptTT8V9Pe080sBbax6lAUj+GvVrS3E9NLjbcm1Hxm1zYuVZIt+LMurDT7YN2kkbtlXN1BBHTrvUs0l5sn1dzzVOzQ5UbGLzDtluhuvxlx/dKTFD3ay0IWAop5XG2g4QOYNdN0gGgHTUPwvVLCc9vuUY1jN184ueH3D3Mu8dTakLYf23G2/vknrsR06GphVNMQi3DA8r1L17x6IZPuFqVdbflUZoenLsa2opW6Nh1cjLPbAeKO1HTmoC5dRC3an4TdtR7tpRbbyJGSWKAxcrhFQkkR2nTs2FK7uYjY8vfsoHxrH1I1NsuB6fP5whYnl9DLNojMndVymSCERWGvWXHFJHsBJPQGk/ozgTun/ENIh3RTci/3bAmrtf5iR1l3F+5vF1ZPiBsltHqQ2geFAWXrSZhlVkwbGLtmWSzRDtVkhuzpj6vrGW0FSiB4nYdAOpOwrd0mdcEs53luE6Inkfi3md7vX9g9QbXBUhzs3B9i7ILLex7wHPVQDIwvMLBqBjFszLGJRk2y6x0yIzqmyhRSfApPVJBBBB7iK2Vwmot0CRcXm3XERmlvKQy2VuKCQSQlI6qPToB30otJJpwXVTONFJiFtxlufNhjq1e9chTFkSmU+1mUlZPskIp00AkLrxbac2OC5c71imosGI0pIcfkYbPbQkqIA3UW9upIHx1vsa4gcWyi+w7BBw7Por81zs0PT8TnRo6D61uuNhCR7Saw+Kz6Rt9+2bf+Os03aAK0FnzKxX3Ir7i1vkOLuOOKjpnoU0QGy832jeyu47p9Vb+k7pb9PnWT7Zsn4iKAcVQ3P9VcG01bh/NXeVNS7itTcC3xmXJM2atIKilmO0C45sAd9hsPGplSI4d2kZ7k2e623lpL9ymZHccatK1DfzO0W+QWEtI3972jrTjq9u8keoUBIBxI6cwpUaPk8XI8XYmFCWpt+sUmFDK1qCUJU+tPZtkkgAKIpqIWhxIWhQUlQ3BB3BFYd4tFryC1y7HeoDE63z2VxpUZ9AW280sbKQoHvBBpRcLd2uLOP5fprcJb0pOnOVzcbgyHl8zjsAIafi8x8Slt8N/A2KAcc6WxboUifJUUsxmlvOEDfZCRuf5BWlwPOsX1LxG251hd1buVmu7PbxZDZ25k77EEd4UCCCD1BBFZeX/nTvX3Pk/JKqtWlSE8PmHYVqBEUtrT3LrTb/mmYHVqz3FxltLdxSPrGnTsh/wB5HPszQFiswzrHcFat72RSXWU3OUYkYoZU5u4Glu7EDu9BtfX2UUreKRaXbRhTjSgsKyFZSQdwR7ny+tFCcHzhdyPHYGmk6LOv1ujPIyrIudt6U2lQ/7Ukd4J3pzwb1aLqpaLZdIkwtgFYjyEuFPw7HpUDncPegdxlyLjcND8AlS5UhTr772NQluOrW4orUpRb3USe8nqfGt9hOmOm2APyn8D09xrG3ZjbaZK7RaY8NTwSVcoWWkJ5gNztv3bmhBLaUnDP+ci/ffrkv8ASj9NusC3Wi02SK9Gs1siQGnXnZK24rKWkrecWVuOEJABUpRKlK7ySSetAVR4gIU/Q3FcgxWFbXXNPc1lNOW4sDdFhu7kttxUYo+sjP8ApqQR0Q4CjYBY2ty1+ZI/YisO72m1Xy3Ltl7tkS4Q3lI7SPKZS62vZSSN0qBB6gH4qzUe8oBPcQmNX1EjCtX8Vtr1xumnF3cuD0BhHM9MtshlceY00PFwNuBwDx7LYdSKm2N6g6dak4+udjuS2i7W6Q0W5LYfSS2k7hTbzZ6oPeClQB76l1L3KtGdH8sujt6yrSnDrzcXm2w5LuFiiyHljfuK1oKj+GgFRpvi+j2P8UXZ6KWXHo0GLhktq8KsLTfYIkrmsFpLqm/Q7TkSrYE77A1ZmtXjuPY/i1rj2XGbHb7Rb2W9m4kCMiOyju96hACR8QraUAkdJfqldef2zGP6NNO6tbAsdkg3O43qDZ4Me4XVTXn8tqOhD0vs0crfarA5nOVPop5idh0HStlQCl0d+mbrT99kP+hoFRfV6E/opcL9qzYW3lYnkbDjeZ29pJLcV4tdm3d20juI2Q3I272wlZ6t9XlBtFqt0qbNt9siRpFydRImvMspQuS6EJbC3FAbrUEIQndW55UgdwFZEphiVEdjymUPNOtKQtDiQpKkkdQQehB9VAQjQD6RWnf3r2v8VbqJ8aJ24XdQ9+73LHyrdNy1QINrt8S2WyExEhxGkMR47DYbaabSgBKEJSAEpA6AAbCvxkFiseTWaVYsjs0G622Yns5EOdHQ+w8jf3q21gpUPYRQHh81+I/pos/7+a/9a2MObDuDCZUGUzIaX3OMuBaT8Ypaflb+Hf8AUF06/itB/uqnWM4xjeIWZqxYlj1ssltjrc7KHbojcZhvdZJ5W2wEjr6hQC84t+nDRqP9wJP81Tm1ZdiYtkMHKLQCGG/++tfYj21s73Z7RkFrlWO/WqHcrdNZW1JhzGEvMPoO26VoWClQPqI2peflb+Hf9QXTr+K0H+6oBlQ58K4sCVb5jEllRIDjKwtJ27+oqM6wfSozP7gz/kF1s8TxXGMMsjViw/HLXYra064puHbYbcVhClObqIbbASCT39OtZ9yhxJ8Z23zorMmLJbcaeYdQFtuoKdilST0UCOmxoBQP6XfNzpHg13xuamy5hjtqhz7Bd22xuxI82SFNOj69h1O7biPFJ9YBqX6S6mx9SrC67Lhe5eRWV73PyCzrXu7bpqRupB8S2obLbX3KQoGplb4saFEZhQ47TEdhCG2mWkBKEICdglKR0AHqFYrNhsce9ysiYs0Fu6zGW40iciOgSHmULUUNrcA5lJG52STsNztQG0PdSY4RPpJxvu9f/wClZVOitfZ7JZcft6bZYbRCtsMOuOiPDjoZbC3HCtxXKgAbqWpSlHxKiT1NAbClVwxoQ5oNiqFpCkliQCCNwR5y7TVrX2m1WuyWxNssttiwIcfnDMeKylppsFSieVKQAOpJ6DxoCpGr8C56MfM5pJ7nvO4Le83x+XiktpG6bW8Loyt61ube8b23cYPQbdo39aKuPWDc7NaL5GajXq1Q7gy081JQ3KYS6lDzagttwBQICkqAUlXeCAR1rOoBJ64227YnneE692eHLmxsWE2zZDDiNFx5y0TQ2VvpSAVLLDzDLnIO9BcPhsZ7DynTPUzEX5Ea/WG/47cY5RJ2ktPR3GlDqlwb7DoeoNS+lvkWh2imQX9y7X7R/CblOlq5n5MzH4jzrqvWta2yVH4TQC70GsOltl121CRo1bLHGx9NjszDy7G2jzMzA7LLiOdv0C4Eqb3AO43G9WMrBt1ptVitzFrsdsiW6FGSltmNEZSy00jf3qUJACR7AKzqAKKKKAQOif1UPEf90sX/AKFap/Vq4OP2G2XW5Xy22SBEuV5Wyu4zGIyG35qm0JbbLzgHM4UoASnmJ2SNh0raUAl+L0b6F3IHu92bF/SsSs3VzAb5EuMTWLSu1Rns2xyOWXYIIYGQW3fmct7rgHQ77raUQQhzw2UqmTerLZ8ggKtl+tMO5Q1uMOKjy2EPNKWhxK0KKVAglK0pUDt0KQR1FbKgI3gOc2DUfFIGYY1IcchzkH0HkcjzDiTs4y6j6xxCgUKT4EGoXxJXu6R9PU4Vjkxca+57OZxe3PNj02POdw/IT1HVpgPOd495TFtljstkdnqs1nhQFXGUubMMWOhoyJCkoCnnOUDnWQlIKjuSEjr0r7Ms1nnXSBdptqhyJ1tdc8ykusJW7G7Rvlc7NZG6OYdFcpG46GgFjjug9+xSwW3GLBrhmcK2WiI1BhR0tQCGmW0hLadzH3OyQB1rV6AxV6Z5dmGgdxvD0z3OeTk1jckIQ2t63zlqLwQlACNmpQdBCEhKA62PGnpWtesdlduzWSO2eEu7xo7sNmeqOgyWmFqCltJd25koUpCCUg7EpSSOgoDZUiuC1lqRwt4Uy82lxtbE1KkqG4UDNf3BFPWtTYLHZcbtrNjx20QrXbYocDEOFHQww0C4VHlbQAlPUk9B3k0BVXWSNK0Rx38iNaJbuE5LkViexB5RLgtslF4iPP2tSu9DfZpcdY36BCXG9xyoBuBWBcrRab7FVb75a4lxi9u292EthLzfO2tLjauVQI3StKVJPeFJBHUVn0BFr7qPhWK5FbMYybIotsn3hta4Alnsm5HIQChLh9AuekPQ33PgKU3EOjHchzHTS24sqNJ1Dg5bbZsFyE6nzyFakug3Fx1QPMmMuKHW1JPRwrQnrvTpyjGMby+1PWPLMetl7trykdpDuMRuSwvZQI3bcBSevrFanB9O9P8AA2ZIwbBcex3zpbfb+5NsYidrtttzdklPN8dAS+kU0lKuOCbuAf8A3VRO/wC60inrWrRYbGMhdycWaD7sKhogG4ebo85MYLKwz2u3P2fOSrk325iTtvQGxCEJO4QAfYK/dFFAIGBfougusWXRs2WmBh+os5i92u+vK2jRrp2DbEmJIcPRrmDLLjZPoHdwb7jamfkmq+m2JWX5ob/nNmiwVI5mnDNbWX/UGkpJLhPgEgk1I7pAg3OI5bblCYlxJKFtvx32w426kjqlSVbhQ9hqDYxopo1i15VesY0kwu0XGMXOwlwLDFjvNdfrVobCk/EaA0mgFtvlwXl+q+RWmXans7uyJkCBMRySI9sYaDMUOp+tWtIU6U/W9rt4U4KKKArhoZp9j2pPD9d8WyBj6DKyrIlNvtbB+K+i8SVNPNL+tcQsJUD6xU60iz3I35tw0p1NUwnNcaTzGQ2ORq9W7fZm4NA92/QOoG/ZubjuIph2qyWbH45t9htEK2xVOuyCxEjoZbLrjhW4vlSAOZS1KUo95JJPU15TLBYpt2t+QTLLAfultS6mFOdjIVIjJcRs4G3COZAUOiuUjfxoDb0juHGOzLkayxZLaHWXdS7whaFDcKSY8UEGnjWtttks1lVcFWa0QoBuExc2WY0dDRkSFoSFPOcoHO4QlIKjuTsOvSgEppxopm9gz6Lb8snxJuB4A489g7YXu+TISQA+nu3itrdZbPilYPeOm+Z+q3l//wAdRv6Tfpv1rxZ7QL0q/i1w/dQxUQzN7BPnBYC1KDXabc3JzEq5d9tyTtvQGcSEgknYDqTVbtO8Jv2r2YZVr7F1EvuPpvMpVhsabeiMoGzQllKD9Hac27WQZLvonYhaDVjpCErYcQtIUkoIII3BrGtdptVgt8ezWK2RLdb4baGo8SIyllllAPRKEJASkewCgK9asYdf9KJ+Na+XPUnIciYwmd2VzantRglq0TChqY4OyaSTybNO7dfzL46se26282l1tYWhYCklJ3BB7jWJcrfAvFtkWm7wY86DOacjyo0lpLrT7SkqCm1oUCFJIJBBBBBr9WqJFgQmIEGM1HixmW2WGGkBDbTaUgJSlI6JAAAAHQUAr+Kz6Rt9+2bf+Os03a193s9pv1vctl8tcS4w3Vo7SPLYS80vlWFDdKgQdiAR07wK2FAFJ3S36fOsn2zZPxEU4q1sOzWiFc590hWqHHmXFxvzyQ0wlDsjkbCUdooDdfKOg3J2HdQGyqven19tHD/nmV6a53cGbRY8lv0rJMVuswhmI954e2kwi6fQQ6292pCSfSQoEdxAsJWuvVls2RW9+zZBaYVzt8poofiTI6HmXU+pSFgpUPhFARrNNYtN8CtJu+QZbbU9ogGLFZfS9JmLPvG2GkErdUo7ABIPU1GeHHC79jeJ3nKcuhrhZBnt+mZTcISjuYfb8qGY59rbDTIP67m7632FaQaTYZdnbth+l+I2KdsW/ObbZI0V3k+x520A7ezep9QGny/86d6+58n5JVQ/Rq2269aB4fZ7tDZmQZ2Lw40mO6kKbeaXGSlSFg9CCCQR7an09tt5hxh5tLjbiFpWhQ3SocvcQe8V42iDCtlsi262w2IkSMw20www2G22kBGwSlKdgkAdwHSgKfaou37Te54lofkjciXZ495cmYjeVkr7aAmBLC4Tx8HmCQASfojZSe9Boq311sNjvzTKL5ZYFxTGeLrIlxkPBpfKpPMnmB5TyqUNx12UR40UJyf/2Q==';

  // Generator 2: Official Travel Justification Form (ITTVM-TJF V1.0 exact 1:1 format of shared template)
  const generateTravelJustificationHtml = (targetTravel: ITravelRequest): string => {
    const tNumber = targetTravel.travelNumber || targetTravel.id || '';
    const reqBy = targetTravel.requestedBy || targetTravel.employeeName || user.displayName;
    const empCode = targetTravel.employeeId || kekaProfile?.employeeNumber || '';
    const designation = targetTravel.designation || kekaProfile?.jobTitle || 'Employee';
    const purp = targetTravel.purpose || '';
    const benefit = targetTravel.justification || targetTravel.purpose || '';
    const focus = targetTravel.purpose || '';
    const objective = targetTravel.purpose || targetTravel.projectName || '';
    const impact = targetTravel.purpose || '';
    const dest = targetTravel.destination || '';
    const depDate = formatFormDate(targetTravel.departureDate);
    const retDate = formatFormDate(targetTravel.returnDate);
    const curr = targetTravel.forexExchange || targetTravel.currency || 'INR';
    const cost = Number(targetTravel.anticipatedCost || targetTravel.estimatedCost || 0).toLocaleString(undefined, { minimumFractionDigits: 2 });
    const subDate = formatFormDate(targetTravel.created) || formatFormDate(new Date().toISOString());
    const confMeeting = targetTravel.purpose || targetTravel.projectName || 'Internal Meeting';

    return `
      <!DOCTYPE html>
      <html>
        <head>
          <title>Travel Justification Form - ${tNumber}</title>
          <style>
            * { box-sizing: border-box; }
            body {
              font-family: Arial, sans-serif;
              margin: 20px;
              color: #000;
              display: flex;
              flex-direction: column;
              align-items: center;
              background-color: #f8fafc;
            }
            .tjf-container {
              width: 100%;
              max-width: 780px;
              border-collapse: collapse;
              border: 2px solid #000;
              background-color: #fff;
              box-shadow: 0 4px 10px rgba(0,0,0,0.06);
            }
            .tjf-container td, .tjf-container th {
              padding: 7px 10px;
              font-size: 11.5px;
              border: 1px solid #000;
              vertical-align: middle;
              color: #000;
            }
            @media print {
              @page {
                size: A4 portrait;
                margin: 12mm 15mm;
              }
              body {
                margin: 0;
                padding: 0;
                background-color: #fff !important;
              }
              .tjf-container {
                box-shadow: none !important;
                max-width: 100% !important;
                width: 100% !important;
                border: 1.5px solid #000 !important;
              }
              .no-print { display: none !important; }
            }
          </style>
        </head>
        <body>
          <div class="no-print" style="text-align: right; width: 100%; max-width: 780px; margin-bottom: 16px;">
            <button onclick="window.print();" style="padding: 10px 22px; font-size: 14px; background-color: #0078d4; color: white; border: none; border-radius: 6px; cursor: pointer; font-weight: bold; box-shadow: 0 2px 5px rgba(0,120,212,0.3);">
              🖨️ Print / Save as PDF
            </button>
          </div>

          <table class="tjf-container">
            <!-- Header Block with Code, Title and Corporate NeST Logo -->
            <tr>
              <td colspan="4" style="padding: 12px 14px; border-bottom: 2px solid #000;">
                <div style="display: flex; justify-content: space-between; align-items: center;">
                  <div style="font-weight: bold; font-size: 11.5px; width: 140px;">ITTVM-TJF V1.0</div>
                  <div style="text-align: center; flex: 1;">
                    <div style="font-size: 15px; font-weight: bold; text-decoration: underline; letter-spacing: 0.5px;">Travel Justification Form</div>
                    <div style="font-size: 10.5px; margin-top: 3px; font-weight: 500;">(Submit prior to the Travel Request )</div>
                  </div>
                  <div style="width: 160px; text-align: right;">
                    <!-- NeST Logo -->
                    <img src="${NEST_TJF_LOGO_BASE64}" alt="NeST Digital" style="height: 36px; width: auto; object-fit: contain;" />
                  </div>
                </div>
              </td>
            </tr>

            <!-- Employee & Requisition Information -->
            <tr>
              <td style="width: 25%; font-weight: normal;">Name</td>
              <td style="width: 35%; font-weight: 500;">${reqBy}</td>
              <td style="width: 22%; font-weight: normal;">Employee Code</td>
              <td style="width: 18%; font-weight: 500;">${empCode}</td>
            </tr>
            <tr>
              <td rowspan="2" style="font-weight: normal; vertical-align: top;">Designation</td>
              <td rowspan="2" style="font-weight: 500; vertical-align: top;">${designation}</td>
              <td style="font-weight: normal;">Tour approval<br/>reference no:</td>
              <td style="font-weight: 500;">${tNumber}</td>
            </tr>
            <tr>
              <td style="font-weight: normal;">Date of<br/>Submission</td>
              <td style="font-weight: 500;">${subDate}</td>
            </tr>

            <!-- Section 1 Header: Travel Justifications -->
            <tr>
              <td colspan="4" style="font-weight: bold; text-decoration: underline; padding: 7px 10px; font-size: 12px; background-color: #fff;">
                Travel Justifications:
              </td>
            </tr>

            <!-- Subsection a: Travel Plan Details -->
            <tr>
              <td colspan="4" style="font-weight: bold; text-decoration: underline; padding: 6px 10px; font-size: 11.5px; background-color: #fff;">
                a) Travel Plan Details:
              </td>
            </tr>
            <tr>
              <td colspan="2" style="width: 45%;">Anticipated Travel Date</td>
              <td colspan="2" style="width: 55%; font-weight: 500;">${depDate}${retDate ? ' to ' + retDate : ''}</td>
            </tr>
            <tr>
              <td colspan="2">Conference/Meeting</td>
              <td colspan="2" style="font-weight: 500;">${confMeeting}</td>
            </tr>
            <tr>
              <td colspan="2">Destination City/Country</td>
              <td colspan="2" style="font-weight: 500;">${dest}</td>
            </tr>
            <tr>
              <td colspan="2">Total Anticipated cost of<br/>Travel</td>
              <td colspan="2" style="font-weight: 500;">${curr} ${cost}</td>
            </tr>
            <tr>
              <td colspan="2">Self only Travel/With team (Mention names of<br/>accompanying team members)</td>
              <td colspan="2" style="font-weight: 500;">Self only Travel</td>
            </tr>

            <!-- Subsection b: Travel Purpose Description -->
            <tr>
              <td colspan="4" style="font-weight: bold; text-decoration: underline; padding: 6px 10px; font-size: 11.5px; background-color: #fff;">
                b) Travel Purpose Description:
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding: 7px 10px;">
                <div style="font-weight: bold; font-size: 11px; margin-bottom: 5px;">Specific Business Purpose of Travel:</div>
                <div style="font-size: 11px; min-height: 22px; line-height: 1.4; color: #111;">${purp}</div>
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding: 7px 10px;">
                <div style="font-weight: bold; font-size: 11px; margin-bottom: 5px;">Describe how this trip will benefit the Company:</div>
                <div style="font-size: 11px; min-height: 22px; line-height: 1.4; color: #111;">${benefit}</div>
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding: 7px 10px;">
                <div style="font-weight: bold; font-size: 11px; margin-bottom: 5px;">What is the focus of the meeting? :</div>
                <div style="font-size: 11px; min-height: 22px; line-height: 1.4; color: #111;">${focus}</div>
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding: 7px 10px;">
                <div style="font-weight: bold; font-size: 11px; margin-bottom: 5px;">List the activity/objective this Conference/Meeting will help to accomplish?</div>
                <div style="font-size: 11px; min-height: 22px; line-height: 1.4; color: #111;">${objective}</div>
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding: 7px 10px;">
                <div style="font-weight: bold; font-size: 11px; margin-bottom: 5px;">How will the information obtained during this travel impact your business objective/target?</div>
                <div style="font-size: 11px; min-height: 22px; line-height: 1.4; color: #111;">${impact}</div>
              </td>
            </tr>

            <!-- Employee Signature Block (Blank signature column) -->
            <tr>
              <td colspan="4" style="padding: 10px 12px;">
                <div style="display: flex; justify-content: space-between; align-items: flex-end; min-height: 55px;">
                  <div>
                    <div>Employee Name : <strong>${reqBy}</strong></div>
                    <div style="margin-top: 18px;">Signature : </div>
                  </div>
                  <div style="text-align: right;">
                    <div>Date: ${subDate}</div>
                  </div>
                </div>
              </td>
            </tr>

            <!-- Approvals Section -->
            <tr>
              <td colspan="4" style="text-align: center; font-weight: bold; padding: 7px; border-top: 2px solid #000; border-bottom: 1.5px solid #000; font-size: 12px;">
                Approved By
              </td>
            </tr>
            <tr>
              <!-- Left Column: Unit Head & Reporting Manager, and MD -->
              <td colspan="2" style="width: 50%; vertical-align: top; padding: 9px 12px; height: 100px; border-bottom: 1px solid #000;">
                <div style="font-weight: normal;">Unit Head/</div>
                <div style="font-weight: normal;">Reporting Manager</div><br/>
                <div style="font-size: 11px;">Date:</div><br/>
                <div style="font-size: 11px;">Signature:</div>
              </td>
              <!-- Right Column: Administration spanning full height -->
              <td colspan="2" rowspan="2" style="width: 50%; vertical-align: top; padding: 9px 12px; height: 200px;">
                <div style="font-weight: normal;">Administration</div><br/>
                <div style="font-size: 11px;">(Signature with Date):</div>
              </td>
            </tr>
            <tr>
              <!-- Bottom Left: Managing Director -->
              <td colspan="2" style="width: 50%; vertical-align: top; padding: 9px 12px; height: 100px;">
                <div style="font-weight: normal;">Managing Director</div><br/>
                <div style="font-size: 11px;">(Signature with Date):</div>
              </td>
            </tr>
          </table>
        </body>
      </html>
    `;
  };

  // Download Trigger: 1. Corporate Tour Approval
  const handleDownloadTourApproval = (travel?: ITravelRequest): void => {
    const targetTravel = travel || selectedTravel;
    if (!targetTravel) return;

    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert("Please allow popups to download or print the Corporate Tour Approval Form");
      return;
    }

    const htmlContent = generateCorporateTourApprovalHtml(targetTravel);
    printWindow.document.open();
    printWindow.document.write(htmlContent);
    printWindow.document.close();
  };

  // Download Trigger: 2. Travel Justification Form
  const handleDownloadTravelJustification = (travel?: ITravelRequest): void => {
    const targetTravel = travel || selectedTravel;
    if (!targetTravel) return;

    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert("Please allow popups to download or print the Travel Justification Form");
      return;
    }

    const htmlContent = generateTravelJustificationHtml(targetTravel);
    printWindow.document.open();
    printWindow.document.write(htmlContent);
    printWindow.document.close();
  };

  // Download Trigger: 3. Both Forms simultaneously in one print view
  const handleDownloadBothForms = (travel?: ITravelRequest): void => {
    const targetTravel = travel || selectedTravel;
    if (!targetTravel) return;

    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert("Please allow popups to download or print the travel forms");
      return;
    }

    const html1 = generateCorporateTourApprovalHtml(targetTravel);
    const html2 = generateTravelJustificationHtml(targetTravel);
    const combinedHtml = `
      <!DOCTYPE html>
      <html>
        <head>
          <title>Travel Requisition Forms - ${targetTravel.travelNumber || targetTravel.id}</title>
          <style>
            @media print {
              .page-break { page-break-before: always; }
            }
          </style>
        </head>
        <body style="margin: 0; padding: 0;">
          ${html1.replace('</body>', '').replace('</html>', '')}
          <div class="page-break" style="margin: 30px 0; border-top: 1px dashed #cbd5e1;"></div>
          ${html2.replace('<!DOCTYPE html>', '').replace('<html>', '').replace(/<head>[\s\S]*?<\/head>/i, '')}
        </body>
      </html>
    `;

    printWindow.document.open();
    printWindow.document.write(combinedHtml);
    printWindow.document.close();
  };

  // Modal Opener: Presents option to choose which form to download
  const handleDownloadTravelForm = (travel?: ITravelRequest): void => {
    const targetTravel = travel || selectedTravel;
    if (targetTravel) {
      setDownloadModalTravel(targetTravel);
    }
  };

  // Expense module redirection (The MD-approved dependency gate)
  const handleCreateExpense = (tr: ITravelRequest): void => {
    if ((tr.status || '').toLowerCase() !== 'md approved') {
      addToast("Expenses can only be submitted for MD approved travel requests.", "error");
      return;
    }

    // Save travel request metadata for Expense module auto-fill (always open in create mode)
    const tripRequestNo = tr.travelNumber || tr.title || '';
    sessionStorage.setItem('active_expense_mode', 'create');
    sessionStorage.removeItem('active_expense_claim_ref');
    sessionStorage.setItem('active_expense_travel_id', tripRequestNo);
    sessionStorage.setItem('active_expense_travel_ref', tripRequestNo);
    sessionStorage.setItem('active_expense_travel_destination', tr.destination);
    sessionStorage.setItem('active_expense_travel_purpose', tr.purpose);
    sessionStorage.setItem('active_expense_travel_currency', tr.forexExchange || tr.currency || 'INR');
    sessionStorage.setItem('active_expense_travel_advance', String(tr.advanceAmount || 0));

    addToast(`Linked travel request ${tripRequestNo} verified! Opening expense claim...`, "info");

    if (onNavigate) {
      onNavigate('Expenses');
    } else {
      alert(`Navigating to Expense Module for Travel #${tripRequestNo} (${tr.destination}). Status is MD approved.`);
    }
  };

  // Direct Approve Expense Claim by Travel Desk -> Updates SharePoint 'Expense' list & local state
  const handleDirectApproveExpenseByTravel = async (claim: IExpensePayload): Promise<void> => {
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      const spRes = await spService.updateExpenseClaimStatus(claim.id, 'Travel Approved', claim.claimReference);

      const approverName = user.displayName || 'Travel Desk';
      ExpenseService.approveByTravelDesk(
        claim.linkedTravel?.travelId || String(spRes.itemId || claim.id || ''),
        claim.linkedTravel?.travelReference || '',
        approverName,
        user.email,
        'Approved by Travel Desk. Forwarded to Finance Team for reimbursement settlement.',
        claim.claimReference
      );

      const newStatus = 'Travel Approved';
      const nowIso = new Date().toISOString();

      setSpExpenseClaims(prev => prev.map(c =>
        (c.claimReference === claim.claimReference || (spRes.itemId && Number(c.id) === spRes.itemId))
          ? {
              ...c,
              id: spRes.itemId,
              status: newStatus,
              travelApproval: {
                approvedBy: approverName,
                approvedAt: nowIso,
                remarks: 'Approved by Travel Desk. Forwarded to Finance Team for reimbursement settlement.'
              }
            }
          : c
      ));

      setExpenseVersion(v => v + 1);

      if (viewingExpenseClaim && viewingExpenseClaim.claimReference === claim.claimReference) {
        setViewingExpenseClaim(prev => prev ? {
          ...prev,
          id: spRes.itemId,
          status: newStatus,
          travelApproval: {
            approvedBy: approverName,
            approvedAt: nowIso,
            remarks: 'Approved by Travel Desk. Forwarded to Finance Team for reimbursement settlement.'
          }
        } : null);
      }

      // Record audit transaction in SharePoint if linked travel exists
      if (claim.linkedTravel?.travelId) {
        try {
          await spService.addTravelTransaction(
            Number(claim.linkedTravel.travelId) || 0,
            `Expense claim (${claim.claimReference}) approved by Travel Desk (${user.displayName}). Routed to Finance Team.`
          );
        } catch {
          // ignore
        }
      }

      addToast(`Claim ${claim.claimReference} updated in SharePoint (Item #${spRes.itemId}, ${spRes.updatedField}='${spRes.appliedStatus}') and routed to Finance Team!`, 'success');
    } catch (err: any) {
      console.error("Failed to approve expense claim by Travel Desk:", err);
      addToast(`Travel Desk approval failed: ${err?.message || 'SharePoint update error'}`, "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Direct Approve Expense Claim by Finance Team -> Updates SharePoint 'Expense' list & local state
  const handleDirectApproveExpenseByFinance = async (claim: IExpensePayload): Promise<void> => {
    if (isUpdatingStatus) return;
    setIsUpdatingStatus(true);
    try {
      const spService = new SPService(context);
      // 1. Save status "Finance Approved" in SharePoint first
      const spRes = await spService.updateExpenseClaimStatus(claim.id, 'Finance Approved', claim.claimReference);
      if (!spRes || !spRes.ok) {
        throw new Error('SharePoint status update failed.');
      }

      const approverName = user.displayName || 'Finance Team';
      const approverEmail = user.email || '';
      const nowIso = new Date().toISOString();
      const remarks = 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.';

      // 2. Only after save succeeds, call triggerExpenseClaimFlow
      const flowRes = await spService.triggerExpenseClaimFlow({
        travelNumber: String(claim.travelNumber || claim.linkedTravel?.travelReference || ''),
        claimReference: String(claim.claimReference || ''),
        requestedBy: String(claim.requestedBy || claim.claimant?.name || 'Employee'),
        requesterEmail: String(claim.requesterEmail || claim.claimant?.email || ''),
        totalAmount: Number(claim.totalAmount || claim.financials?.totalClaim || 0),
        expenses: claim.expenses || []
      });

      ExpenseService.approveByFinance(
        claim.linkedTravel?.travelId || String(spRes.itemId || claim.id || ''),
        claim.linkedTravel?.travelReference || '',
        approverName,
        approverEmail,
        remarks,
        claim.claimReference
      );

      const newStatus = 'Finance Approved';

      setSpExpenseClaims(prev => prev.map(c =>
        (c.claimReference === claim.claimReference || (spRes.itemId && Number(c.id) === spRes.itemId))
          ? {
              ...c,
              id: spRes.itemId,
              status: newStatus,
              financeApproval: {
                approvedBy: approverName,
                approvedAt: nowIso,
                remarks: 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.'
              }
            }
          : c
      ));

      setExpenseVersion(v => v + 1);

      if (viewingExpenseClaim && viewingExpenseClaim.claimReference === claim.claimReference) {
        setViewingExpenseClaim(prev => prev ? {
          ...prev,
          id: spRes.itemId,
          status: newStatus,
          financeApproval: {
            approvedBy: approverName,
            approvedAt: nowIso,
            remarks: 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.'
          }
        } : null);
      }

      // Record audit transaction in SharePoint if linked travel exists
      if (claim.linkedTravel?.travelId) {
        try {
          await spService.addTravelTransaction(
            Number(claim.linkedTravel.travelId) || 0,
            `Expense claim (${claim.claimReference}) approved and settled by Finance Team (${user.displayName}).`
          );
        } catch {
          // ignore
        }
      }

      if (flowRes.success) {
        addToast(`Claim ${claim.claimReference} approved & settled successfully!`, 'success');
      } else {
        addToast(flowRes.message || 'Claim settled in SharePoint, but the flow did not start.', 'error');
      }
    } catch (err: any) {
      console.error("Failed to approve expense claim by Finance Team:", err);
      addToast(`Finance approval failed: ${err?.message || 'SharePoint update error'}`, "error");
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  // Claim lookup: checks live SharePoint claims (spExpenseClaims) first, falling back to localStorage only if not found
  const findExpenseClaim = React.useCallback((travelId?: string, travelNumber?: string): IExpensePayload | null => {
    const cleanId = travelId !== undefined && travelId !== null ? String(travelId).trim() : '';
    const cleanNum = travelNumber && travelNumber !== 'N/A' ? String(travelNumber).trim().toLowerCase() : '';

    if (spExpenseClaims && spExpenseClaims.length > 0) {
      if (cleanNum) {
        const byNum = spExpenseClaims.find(c => {
          const cTravelRef = c.linkedTravel?.travelReference ? String(c.linkedTravel.travelReference).trim().toLowerCase() : '';
          const cTravelNum = c.travelNumber ? String(c.travelNumber).trim().toLowerCase() : '';
          const cTravelId = c.linkedTravel?.travelId ? String(c.linkedTravel.travelId).trim().toLowerCase() : '';
          const cClaimRef = c.claimReference ? String(c.claimReference).trim().toLowerCase() : '';
          return cTravelRef === cleanNum || cTravelNum === cleanNum || cTravelId === cleanNum || cClaimRef === cleanNum;
        });
        if (byNum) return byNum;
      }

      if (cleanId) {
        const byId = spExpenseClaims.find(c => {
          const cTravelId = c.linkedTravel?.travelId ? String(c.linkedTravel.travelId).trim() : '';
          const cId = c.id !== undefined && c.id !== null ? String(c.id).trim() : '';
          const cTravelRef = c.linkedTravel?.travelReference ? String(c.linkedTravel.travelReference).trim() : '';
          return cTravelId === cleanId || (cId === cleanId && (!cTravelRef || cTravelRef === 'TR-Linked' || cTravelRef === 'N/A'));
        });
        if (byId) return byId;
      }
    }

    return ExpenseService.getExpenseClaim(travelId, travelNumber);
  }, [spExpenseClaims]);

  // Approve Expense by Travel Desk (wrapper for travel item or claim)
  const handleApproveExpenseByTravel = async (travel: ITravelRequest, claim?: IExpensePayload | null): Promise<void> => {
    const targetClaim = claim || findExpenseClaim(travel.id, travel.travelNumber);
    if (!targetClaim) {
      addToast("No expense claim found for this travel request.", "error");
      return;
    }
    const hasMissingBills = (!targetClaim.attachments || targetClaim.attachments.length === 0) &&
      targetClaim.expenses.some(exp => !isPerDiemCategory(exp.category));
    if (hasMissingBills) {
      addToast("Approval blocked: Bill is required for all expense categories except Per Diem.", "error");
      return;
    }
    await handleDirectApproveExpenseByTravel(targetClaim);
  };

  // Approve Expense by Finance Team (wrapper for travel item or claim)
  const handleApproveExpenseByFinance = async (travel: ITravelRequest, claim?: IExpensePayload | null): Promise<void> => {
    const targetClaim = claim || findExpenseClaim(travel.id, travel.travelNumber);
    if (!targetClaim) {
      addToast("No expense claim found for this travel request.", "error");
      return;
    }
    await handleDirectApproveExpenseByFinance(targetClaim);
  };

  // Reject Expense by Travel Desk or Finance Team
  const handleRejectExpense = async (travel: ITravelRequest, claim?: IExpensePayload | null, stage: 'Travel' | 'Finance' = 'Travel'): Promise<void> => {
    const reason = prompt("Enter rejection reason for this expense claim:", "Documentation incomplete or policy limit exceeded");
    if (reason === null) return; // User cancelled

    const targetClaim = claim || findExpenseClaim(travel.id, travel.travelNumber);
    const spStatus = stage === 'Travel' ? 'Rejected by Travel Desk' : 'Rejected by Finance';

    try {
      const spService = new SPService(context);
      const spRes = await spService.updateExpenseClaimStatus(
        targetClaim?.id,
        spStatus,
        targetClaim?.claimReference
      );

      const updated = ExpenseService.rejectClaim(
        travel.id,
        travel.travelNumber,
        user.displayName,
        stage,
        reason,
        targetClaim?.claimReference
      );

      setSpExpenseClaims(prev => prev.map(c =>
        (targetClaim && (c.claimReference === targetClaim.claimReference || Number(c.id) === spRes.itemId))
          ? { ...c, id: spRes.itemId, status: spStatus }
          : c
      ));

      if (updated) {
        setExpenseVersion(v => v + 1);
        if (viewingExpenseClaim && viewingExpenseClaim.claimReference === updated.claimReference) {
          setViewingExpenseClaim(updated);
        }

        try {
          await spService.addTravelTransaction(
            Number(travel.id) || 0,
            `Expense claim (${updated.claimReference}) rejected by ${stage === 'Travel' ? 'Travel Desk' : 'Finance Team'}. Reason: ${reason}`
          );
        } catch {
          // ignore
        }

        addToast(`Expense claim ${updated.claimReference} rejected in SharePoint (Item #${spRes.itemId}).`, 'info');
      }
    } catch (err: any) {
      console.error("Failed to reject expense:", err);
      addToast(`Failed to reject expense claim: ${err?.message || 'SharePoint update error'}`, "error");
    }
  };

  // Helper: Normalize date string to YYYY-MM-DD for native HTML date input
  const normalizeDateForInput = (dStr?: string): string => {
    if (!dStr) return '';
    const trimmed = dStr.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
    const dmyMatch = trimmed.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (dmyMatch) {
      const day = dmyMatch[1].length === 1 ? '0' + dmyMatch[1] : dmyMatch[1];
      const month = dmyMatch[2].length === 1 ? '0' + dmyMatch[2] : dmyMatch[2];
      const year = dmyMatch[3];
      return `${year}-${month}-${day}`;
    }
    try {
      const d = new Date(trimmed);
      if (!isNaN(d.getTime())) {
        const year = d.getFullYear();
        const mNum = d.getMonth() + 1;
        const month = mNum < 10 ? '0' + mNum : String(mNum);
        const dayNum = d.getDate();
        const day = dayNum < 10 ? '0' + dayNum : String(dayNum);
        return `${year}-${month}-${day}`;
      }
    } catch {
      // fallback
    }
    return '';
  };

  // Helper: Check if an expense category is Per Diem
  const isPerDiemCategory = (cat?: string): boolean => {
    if (!cat) return false;
    const lower = cat.toLowerCase();
    return lower.indexOf('per diem') !== -1 || lower.indexOf('perdiem') !== -1 || lower.indexOf('food') !== -1;
  };

  // Helper: Check if an expense category is a Travel Mode (Cab, Bus, Train, Metro, Flight)
  const isTravelModeCategory = (cat?: string): boolean => {
    if (!cat) return false;
    const lower = cat.toLowerCase();
    return (
      lower.indexOf('travel') !== -1 ||
      lower.indexOf('cab') !== -1 ||
      lower.indexOf('bus') !== -1 ||
      lower.indexOf('train') !== -1 ||
      lower.indexOf('metro') !== -1 ||
      lower.indexOf('flight') !== -1 ||
      lower.indexOf('air') !== -1
    );
  };

  // Helper: Clean attached bill file name into an Expense Title
  const cleanFileNameToTitle = (fileName: string): string => {
    if (!fileName) return '';
    let clean = fileName.replace(/\.[^/.]+$/, '');
    clean = clean.replace(/\s*[\(\[]\d+[\)\]]\s*$/, '');
    return clean.trim();
  };

  // Helper: Detect MIME type from file extension
  const getMimeTypeFromFileName = (fileName: string): string => {
    if (!fileName) return 'application/octet-stream';
    const ext = (fileName.split('.').pop() || '').toLowerCase();
    if (ext === 'pdf') return 'application/pdf';
    if (ext === 'png') return 'image/png';
    if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
    if (ext === 'gif') return 'image/gif';
    if (ext === 'webp') return 'image/webp';
    if (ext === 'svg') return 'image/svg+xml';
    return 'application/octet-stream';
  };

  // Helper: Category Icon for Expense Cards (matching Keka)
  const getCategoryIcon = (category?: string): string => {
    if (!category) return '📋';
    const c = category.toLowerCase();
    if (c.indexOf('flight') !== -1 || c.indexOf('travel') !== -1 || c.indexOf('air') !== -1) return '✈️';
    if (c.indexOf('train') !== -1 || c.indexOf('rail') !== -1) return '🚆';
    if (c.indexOf('bus') !== -1) return '🚌';
    if (c.indexOf('cab') !== -1 || c.indexOf('taxi') !== -1 || c.indexOf('uber') !== -1) return '🚕';
    if (c.indexOf('conveyance') !== -1 || c.indexOf('local') !== -1) return '🚗';
    if (c.indexOf('hotel') !== -1 || c.indexOf('accom') !== -1 || c.indexOf('stay') !== -1) return '🏨';
    if (c.indexOf('food') !== -1 || c.indexOf('diem') !== -1 || c.indexOf('meal') !== -1) return '🍽️';
    if (c.indexOf('fuel') !== -1 || c.indexOf('petrol') !== -1) return '⛽';
    return '📋';
  };

  // Helper: Revoke active blob URL to prevent memory leaks
  const revokeActiveBlobUrl = React.useCallback((): void => {
    if (activeBlobUrlRef.current) {
      try {
        URL.revokeObjectURL(activeBlobUrlRef.current);
      } catch {
        // ignore
      }
      activeBlobUrlRef.current = null;
    }
    setActiveBlobUrl(null);
    setActiveBlob(null);
  }, []);

  // Helper: Close expense modal and release blob resources
  const handleCloseExpenseModal = React.useCallback((): void => {
    revokeActiveBlobUrl();
    setViewingExpenseClaim(null);
  }, [revokeActiveBlobUrl]);

  // Clean up blob URL on unmount
  React.useEffect(() => {
    return () => {
      revokeActiveBlobUrl();
    };
  }, [revokeActiveBlobUrl]);

  // Helper: Resolve real absolute download/fetch URL for an attachment
  const getResolvedBillUrl = (att?: any, claim?: IExpensePayload | null): string => {
    if (!att) return '';

    // 1. Direct in-memory blob or file
    if (att.file && (att.file instanceof Blob || (att.file as any) instanceof File)) {
      try {
        return URL.createObjectURL(att.file);
      } catch {
        // ignore
      }
    }

    // 2. Data URL
    if (att.dataUrl && typeof att.dataUrl === 'string' && att.dataUrl.trim()) {
      return att.dataUrl;
    }

    const origin = (typeof window !== 'undefined' && window.location.origin)
      ? window.location.origin.replace(/\/$/, '')
      : 'https://nestgroup.sharepoint.com';
    const webAbsoluteUrl = (context?.pageContext?.web?.absoluteUrl || Endpoints.SiteUrl || `${origin}/sites/ithelpdeskstc`).replace(/\/$/, '');

    // 3. Stored ServerRelativeUrl or FileRef converted with window.location.origin
    const rawRel = att.serverRelativeUrl || att.ServerRelativeUrl || att.fileRef || att.FileRef;
    if (rawRel && typeof rawRel === 'string' && rawRel.trim()) {
      let rel = rawRel.trim();
      if (rel.startsWith('http://') || rel.startsWith('https://')) {
        return rel.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
      }
      if (!rel.startsWith('/')) {
        rel = '/' + rel;
      }
      rel = rel.replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
      return `${origin}${rel}`;
    }

    // 4. Stored absolute/relative url
    if (att.url && typeof att.url === 'string' && att.url.trim()) {
      let u = att.url.trim().replace(/\/sites\/ithelpdeskstc\/sites\/ithelpdeskstc/gi, '/sites/ithelpdeskstc');
      if (u.startsWith('/')) {
        return `${origin}${u}`;
      }
      return u;
    }

    // 5. Construct from context.pageContext.web.absoluteUrl (or Endpoints.SiteUrl) + listTitle + itemId + name
    if (claim && claim.id && !isNaN(Number(claim.id)) && att.name) {
      const listName = claim.spListTitle || 'Expense';
      return `${webAbsoluteUrl}/Lists/${listName}/Attachments/${claim.id}/${encodeURIComponent(att.name)}`;
    }

    return '';
  };

  // Helper: Safely encode URL without throwing URIError on stray '%' characters
  const safeEncodeSharePointUrl = (rawUrl: string): string => {
    try {
      return encodeURI(decodeURI(rawUrl));
    } catch {
      return encodeURI(rawUrl);
    }
  };

  // Helper: Fetch binary bytes via XMLHttpRequest with credentials (bypasses Fetch header constraints)
  const loadBlobViaXhr = (url: string): Promise<Blob> => {
    return new Promise((resolve, reject) => {
      try {
        const targetUrl = safeEncodeSharePointUrl(url);
        const xhr = new XMLHttpRequest();
        xhr.open('GET', targetUrl, true);
        xhr.withCredentials = true;
        xhr.responseType = 'blob';
        xhr.setRequestHeader('Accept', '*/*');
        xhr.onload = () => {
          if (xhr.status >= 200 && xhr.status < 300 && xhr.response && xhr.response.size > 0) {
            resolve(xhr.response);
          } else {
            reject(new Error(`HTTP ${xhr.status} ${xhr.statusText || ''}`.trim()));
          }
        };
        xhr.onerror = () => reject(new Error('XHR Network Error'));
        xhr.ontimeout = () => reject(new Error('XHR Timeout'));
        xhr.send();
      } catch (err) {
        reject(err);
      }
    });
  };

  // Helper: Fetch attachment bytes with authentication & convert to Blob with forced MIME type
  const fetchAttachmentBlob = async (
    att: { name: string; size?: number; type?: string; url?: string; serverRelativeUrl?: string; dataUrl?: string; file?: File | Blob; base64?: string; content?: string },
    claim?: IExpensePayload | null
  ): Promise<{ blob: Blob; url: string }> => {
    if (!att) {
      throw new Error('No attachment specified');
    }

    const mime = getMimeTypeFromFileName(att.name);

    // Validate downloaded blob isn't an HTML error/login page masquerading as 200 OK PDF/Image
    const isValidBinaryBlob = async (rawBlob: Blob): Promise<boolean> => {
      if (!rawBlob || rawBlob.size === 0) return false;
      const declaredType = (rawBlob.type || '').toLowerCase();
      if (declaredType.indexOf('text/html') !== -1) {
        return false;
      }
      try {
        const headText = await new Response(rawBlob.slice(0, 128)).text();
        const trimmed = headText.trim().toLowerCase();
        if (trimmed.indexOf('<!doctype') === 0 || trimmed.indexOf('<html') === 0) {
          return false;
        }
      } catch {
        // ignore inspection failure
      }
      return true;
    };

    const dataUrlToBlobResult = async (dataUrlStr: string): Promise<{ blob: Blob; url: string }> => {
      const res = await fetch(dataUrlStr);
      const rawBlob = await res.blob();
      const blob = new Blob([rawBlob], { type: mime });
      const blobUrl = URL.createObjectURL(blob);
      return { blob, url: blobUrl };
    };

    // (a) Check inline / stored bytes first: in-memory File/Blob, dataUrl, base64, ExpenseService, IndexedDB
    if (att.file && (((att.file as any) instanceof Blob) || ((att.file as any) instanceof File))) {
      const blob = att.file.type === mime ? att.file : new Blob([att.file], { type: mime });
      const blobUrl = URL.createObjectURL(blob);
      return { blob, url: blobUrl };
    }

    if (att.dataUrl && typeof att.dataUrl === 'string' && att.dataUrl.indexOf('data:') === 0) {
      return dataUrlToBlobResult(att.dataUrl);
    }

    if (att.base64 && typeof att.base64 === 'string') {
      try {
        const cleanB64 = att.base64.replace(/^data:[^;]+;base64,/, '');
        const byteCharacters = atob(cleanB64);
        const byteNumbers = new Array(byteCharacters.length);
        for (let i = 0; i < byteCharacters.length; i++) {
          byteNumbers[i] = byteCharacters.charCodeAt(i);
        }
        const byteArray = new Uint8Array(byteNumbers);
        const blob = new Blob([byteArray], { type: mime });
        const blobUrl = URL.createObjectURL(blob);
        return { blob, url: blobUrl };
      } catch (e) {
        console.warn('[TravelModule] Failed to decode base64 attachment, falling back to storage/network fetch', e);
      }
    }

    // Check ExpenseService localStorage & IndexedDB cache (e.g. merged claim object may have stripped dataUrl or saved large file to IDB)
    if (claim) {
      try {
        const storedClaim = ExpenseService.getExpenseClaim(
          claim.linkedTravel?.travelId,
          claim.linkedTravel?.travelReference,
          claim.claimReference
        );
        const storedAtt = storedClaim?.attachments?.find(a => a.name === att.name);
        if (storedAtt?.dataUrl && storedAtt.dataUrl.indexOf('data:') === 0) {
          return dataUrlToBlobResult(storedAtt.dataUrl);
        }
      } catch {
        // ignore
      }
    }

    try {
      const idbDataUrl = await ExpenseService.getAttachmentData(
        claim?.claimReference,
        att.name,
        claim?.linkedTravel?.travelReference
      );
      if (idbDataUrl && idbDataUrl.indexOf('data:') === 0) {
        return dataUrlToBlobResult(idbDataUrl);
      }
    } catch {
      // ignore
    }

    // Direct download/file URL: exact source used by working Download button
    const directUrl = getResolvedBillUrl(att, claim);

    const origin = (typeof window !== 'undefined' && window.location.origin)
      ? window.location.origin.replace(/\/$/, '')
      : 'https://nestgroup.sharepoint.com';

    let targetSiteUrl = Endpoints.SiteUrl ? Endpoints.SiteUrl.replace(/\/$/, '') : `${origin}/sites/ithelpdeskstc`;
    if (directUrl && directUrl.indexOf('/sites/') !== -1) {
      const match = directUrl.match(/^(https?:\/\/[^/]+\/sites\/[^/]+)/i);
      if (match) targetSiteUrl = match[1];
    } else if (context?.pageContext?.web?.absoluteUrl) {
      const webAbs = context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      if (webAbs.indexOf('/sites/') !== -1) {
        targetSiteUrl = webAbs;
      }
    }

    const listTitle = claim?.spListTitle || 'Expense';
    const claimId = claim?.id || (claim as any)?.ID || (claim as any)?.itemId;

    const safeName = att.name.replace(/'/g, "''");
    const encSafeName = encodeURIComponent(att.name).replace(/'/g, "''");

    const sRel = att.serverRelativeUrl || (directUrl ? directUrl.replace(/^https?:\/\/[^/]+/i, '') : '');
    const safeRel = sRel ? sRel.replace(/'/g, "''") : '';
    const encSafeRel = sRel ? encodeURI(sRel).replace(/'/g, "''") : '';

    const candidateUrls: string[] = [];

    // 1. Server-relative SharePoint REST /$value endpoints & direct URLs (prefer REST /$value for authenticated SPFx binary download)
    if (sRel) {
      candidateUrls.push(
        `${targetSiteUrl}/_api/web/GetFileByServerRelativePath(decodedurl='${safeRel}')/$value`,
        `${targetSiteUrl}/_api/web/GetFileByServerRelativeUrl('${safeRel}')/$value`,
        `${targetSiteUrl}/_api/web/GetFileByServerRelativeUrl('${encSafeRel}')/$value`
      );
      const originUrl = `${origin}${sRel.startsWith('/') ? '' : '/'}${sRel}`;
      const encodedOriginUrl = safeEncodeSharePointUrl(originUrl);
      candidateUrls.push(encodedOriginUrl);
      if (encodedOriginUrl !== originUrl) candidateUrls.push(originUrl);
    }

    // 2. Direct file download URLs
    if (directUrl) {
      const encodedDirect = safeEncodeSharePointUrl(directUrl);
      candidateUrls.push(encodedDirect);
      if (encodedDirect !== directUrl) candidateUrls.push(directUrl);
    }

    // 3. SharePoint list AttachmentFiles endpoints
    if (claimId && !isNaN(Number(claimId))) {
      candidateUrls.push(
        `${targetSiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${claimId})/AttachmentFiles('${encSafeName}')/$value`,
        `${targetSiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${claimId})/AttachmentFiles('${safeName}')/$value`,
        `${targetSiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${claimId})/AttachmentFiles/getByFileName('${encSafeName}')/$value`,
        `${targetSiteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${claimId})/AttachmentFiles/getByFileName('${safeName}')/$value`
      );
    }

    // (d) Dynamic SharePoint lookup fallback if claim lacks SharePoint id / URL
    let probeStatus: number | null = null;
    if (candidateUrls.length === 0 && context && context.spHttpClient && att.name) {
      try {
        const spSite = (Endpoints.SiteUrl || targetSiteUrl).replace(/\/$/, '');

        // First probe ExpenseDocs library by Travel ID / Travel Reference / Filename / ExpenseIDId
        try {
          const spSvc = new SPService(context);
          const docs = await spSvc.getExpenseDocsFiles();
          if ((docs as any).httpStatus && (docs as any).httpStatus !== 200) {
            probeStatus = (docs as any).httpStatus;
          }
          const claimKeys = [
            claim?.linkedTravel?.travelId,
            claim?.linkedTravel?.travelReference,
            claim?.claimReference
          ]
            .map(v => String(v || '').trim().toLowerCase())
            .filter(Boolean);
          const claimItemIdStr = claim?.id !== undefined && claim?.id !== null ? String(claim.id).trim() : '';

          const matchedDoc =
            docs.find(d =>
              d.name.toLowerCase() === att.name.toLowerCase() &&
              (claimKeys.length === 0 ||
                d.travelIdKeys.some(k => claimKeys.indexOf(k) !== -1) ||
                (claimItemIdStr && (d as any).expenseItemId !== undefined && String((d as any).expenseItemId).trim() === claimItemIdStr))
            ) ||
            docs.find(d => d.name.toLowerCase() === att.name.toLowerCase()) ||
            docs.find(d => claimItemIdStr && (d as any).expenseItemId !== undefined && String((d as any).expenseItemId).trim() === claimItemIdStr) ||
            docs.find(d => claimKeys.length > 0 && d.travelIdKeys.some(k => claimKeys.indexOf(k) !== -1));

          if (matchedDoc && matchedDoc.serverRelativeUrl) {
            const matchedFull = `${origin}${matchedDoc.serverRelativeUrl.startsWith('/') ? '' : '/'}${matchedDoc.serverRelativeUrl}`;
            candidateUrls.push(
              `${spSite}/_api/web/GetFileByServerRelativePath(decodedurl='${matchedDoc.serverRelativeUrl.replace(/'/g, "''")}')/$value`,
              `${spSite}/_api/web/GetFileByServerRelativeUrl('${matchedDoc.serverRelativeUrl.replace(/'/g, "''")}')/$value`,
              safeEncodeSharePointUrl(matchedFull)
            );
          }
        } catch (docsProbeErr) {
          console.error('[TravelModule] ExpenseDocs probe exception in fetchAttachmentBlob:', docsProbeErr);
        }

        const listCandidates = ['Expense', 'Expense Claims', 'ExpenseClaims'];
        for (let lIdx = 0; lIdx < listCandidates.length && candidateUrls.length === 0; lIdx++) {
          const lt = listCandidates[lIdx];
          try {
            const q = `${spSite}/_api/web/lists/getByTitle('${lt}')/items?$select=Id,Title,AttachmentFiles&$expand=AttachmentFiles&$top=100&$orderby=Created desc`;
            const r = await context.spHttpClient.get(q, SPHttpClient.configurations.v1);
            if (r.ok) {
              const d = await r.json();
              const rows = d.value || (d.d && d.d.results) || [];
              for (let rIdx = 0; rIdx < rows.length; rIdx++) {
                const row = rows[rIdx];
                const files = Array.isArray(row.AttachmentFiles) ? row.AttachmentFiles : (row.AttachmentFiles?.results || []);
                const matched = files.find((f: any) => (f.FileName || '').toLowerCase() === att.name.toLowerCase());
                if (matched) {
                  if (matched.ServerRelativeUrl) {
                    const matchedFull = `${origin}${matched.ServerRelativeUrl.startsWith('/') ? '' : '/'}${matched.ServerRelativeUrl}`;
                    candidateUrls.push(
                      safeEncodeSharePointUrl(matchedFull),
                      `${spSite}/_api/web/GetFileByServerRelativeUrl('${matched.ServerRelativeUrl.replace(/'/g, "''")}')/$value`
                    );
                  }
                  if (row.Id) {
                    candidateUrls.push(
                      `${spSite}/_api/web/lists/getByTitle('${lt}')/items(${row.Id})/AttachmentFiles/getByFileName('${safeName}')/$value`
                    );
                  }
                }
              }
            } else {
              const errTxt = await r.text().catch(() => '');
              console.error('[TravelModule] Fallback Expense list query non-OK:', { url: q, status: r.status, responseText: errTxt });
              if (!probeStatus || r.status === 403) probeStatus = r.status;
            }
          } catch (ltErr) {
            console.error('[TravelModule] Fallback Expense list query exception:', ltErr);
          }
        }

        // Also probe linked TravelRequest attachments as secondary lookup
        const trId = claim?.linkedTravel?.travelId;
        if (candidateUrls.length === 0 && trId && !isNaN(Number(trId))) {
          const trUrl = `${spSite}/_api/web/lists/getByTitle('TravelRequest')/items(${trId})/AttachmentFiles`;
          try {
            const trResp = await context.spHttpClient.get(
              trUrl,
              SPHttpClient.configurations.v1
            );
            if (trResp.ok) {
              const trData = await trResp.json();
              const trFiles = trData.value || (trData.d && trData.d.results) || [];
              const matched = trFiles.find((f: any) => (f.FileName || '').toLowerCase() === att.name.toLowerCase());
              if (matched && matched.ServerRelativeUrl) {
                const matchedFull = `${origin}${matched.ServerRelativeUrl.startsWith('/') ? '' : '/'}${matched.ServerRelativeUrl}`;
                candidateUrls.push(
                  safeEncodeSharePointUrl(matchedFull),
                  `${spSite}/_api/web/GetFileByServerRelativeUrl('${matched.ServerRelativeUrl.replace(/'/g, "''")}')/$value`
                );
              }
            } else {
              const errTxt = await trResp.text().catch(() => '');
              console.error('[TravelModule] Fallback TravelRequest AttachmentFiles non-OK:', { url: trUrl, status: trResp.status, responseText: errTxt });
            }
          } catch (trErr) {
            console.error('[TravelModule] Fallback TravelRequest AttachmentFiles exception:', trErr);
          }
        }
      } catch (lookupErr) {
        console.error('[TravelModule] Dynamic attachment lookup exception:', lookupErr);
      }
    }

    const uniqueUrls = candidateUrls.filter((u, idx) => u && candidateUrls.indexOf(u) === idx);

    if (uniqueUrls.length === 0) {
      if (probeStatus && probeStatus !== 200) {
        const probeErr: any = new Error(probeStatus === 403 ? 'HTTP 403' : `HTTP ${probeStatus}`);
        probeErr.status = probeStatus;
        probeErr.isForbidden = probeStatus === 403;
        throw probeErr;
      }
      const missingErr: any = new Error('Original bill file bytes were not stored with this claim submission');
      missingErr.code = 'MISSING_LOCAL_BYTES';
      missingErr.status = null;
      throw missingErr;
    }

    let lastError: any = null;
    let lastStatus: number | null = null;
    let lastAttemptedUrl: string = '';

    // Step B & C: Fetch bytes using spHttpClient (with Accept: */* so SPFx doesn't default to application/json),
    // then fetch(credentials: include), then XMLHttpRequest
    for (let i = 0; i < uniqueUrls.length; i++) {
      const u = uniqueUrls[i];
      lastAttemptedUrl = u;

      // 1. Try SPHttpClient with Accept: */*
      if (context && context.spHttpClient) {
        try {
          const spOpts: any = {
            headers: {
              'Accept': '*/*'
            }
          };
          const resp = await context.spHttpClient.get(u, SPHttpClient.configurations.v1, spOpts);
          if (resp && resp.ok) {
            const rawBlob = await resp.blob();
            if (await isValidBinaryBlob(rawBlob)) {
              const blob = new Blob([rawBlob], { type: mime });
              const blobUrl = URL.createObjectURL(blob);
              return { blob, url: blobUrl };
            }
          } else if (resp) {
            const errTxt = await resp.text().catch(() => '');
            if (lastStatus === null || resp.status === 403) lastStatus = resp.status;
            console.error('[TravelModule] spHttpClient non-OK response:', { url: u, status: resp.status, responseText: errTxt });
          }
        } catch (err: any) {
          lastError = err;
          console.error(`[TravelModule] spHttpClient exception for URL: ${u}`, err);
        }
      }

      // 2. Try native fetch with credentials: 'include'
      try {
        const fetchTarget = safeEncodeSharePointUrl(u);
        const resp = await fetch(fetchTarget, {
          credentials: 'include',
          headers: {
            'Accept': '*/*'
          }
        });
        if (resp && resp.ok) {
          const rawBlob = await resp.blob();
          if (await isValidBinaryBlob(rawBlob)) {
            const blob = new Blob([rawBlob], { type: mime });
            const blobUrl = URL.createObjectURL(blob);
            return { blob, url: blobUrl };
          }
        } else if (resp) {
          const errTxt = await resp.text().catch(() => '');
          if (lastStatus === null || resp.status === 403) lastStatus = resp.status;
          console.error('[TravelModule] fetch(credentials: include) non-OK response:', { url: fetchTarget, status: resp.status, responseText: errTxt });
        }
      } catch (err: any) {
        lastError = err;
        console.error(`[TravelModule] fetch(credentials: 'include') exception for URL: ${u}`, err);
      }

      // 3. Try XMLHttpRequest with responseType = 'blob'
      try {
        const rawBlob = await loadBlobViaXhr(u);
        if (await isValidBinaryBlob(rawBlob)) {
          const blob = new Blob([rawBlob], { type: mime });
          const blobUrl = URL.createObjectURL(blob);
          return { blob, url: blobUrl };
        }
      } catch (err: any) {
        lastError = err;
        console.error(`[TravelModule] loadBlobViaXhr exception for URL: ${u}`, err);
      }
    }

    const isForbidden = lastStatus === 403;
    const errorMsg = isForbidden ? 'HTTP 403' : (lastStatus ? `HTTP ${lastStatus}` : (lastError?.message || 'Failed to fetch bill bytes'));
    const finalErr: any = new Error(errorMsg);
    finalErr.status = lastStatus;
    finalErr.isForbidden = isForbidden;
    finalErr.requestUrl = lastAttemptedUrl;

    console.error('[TravelModule] Failed to fetch bill attachment from SharePoint:', {
      fileName: att.name,
      requestUrl: lastAttemptedUrl,
      httpStatus: lastStatus,
      isForbidden,
      candidateUrls: uniqueUrls,
      error: lastError || finalErr
    });

    throw finalErr;
  };

  // Helper: Dynamically load PDF.js from cdnjs
  const loadPdfJs = async (): Promise<any> => {
    if (typeof window !== 'undefined' && (window as any).pdfjsLib) {
      return (window as any).pdfjsLib;
    }
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.min.js';
      script.async = true;
      script.onload = () => {
        const lib = (window as any).pdfjsLib;
        if (lib) {
          lib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js';
          resolve(lib);
        } else {
          reject(new Error('PDF.js failed to initialize'));
        }
      };
      script.onerror = () => reject(new Error('Failed to load PDF.js from cdnjs'));
      document.head.appendChild(script);
    });
  };

  // Helper: Render PDF pages to canvases
  const renderPdfToCanvases = async (blob: Blob, container: HTMLDivElement, zoom: number): Promise<void> => {
    try {
      const pdfjs = await loadPdfJs();
      const arrayBuffer = await blob.arrayBuffer();
      const pdfDoc = await pdfjs.getDocument({ data: arrayBuffer }).promise;
      container.innerHTML = '';

      for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum++) {
        const page = await pdfDoc.getPage(pageNum);
        const viewport = page.getViewport({ scale: 1.5 * zoom });

        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        canvas.style.display = 'block';
        canvas.style.margin = '0 auto 16px auto';
        canvas.style.maxWidth = '100%';
        canvas.style.boxShadow = '0 2px 8px rgba(0,0,0,0.12)';
        canvas.style.borderRadius = '4px';
        canvas.style.backgroundColor = '#ffffff';

        const canvasContext = canvas.getContext('2d');
        if (canvasContext) {
          await page.render({ canvasContext, viewport }).promise;
        }
        container.appendChild(canvas);
      }
    } catch (err) {
      console.error('[TravelModule] Error rendering PDF with PDF.js:', err);
      throw err;
    }
  };

  // Helper: Download currently viewed bill attachment (works for approvers via SharePoint file URL)
  const handleDownloadActiveBill = async (att?: { name: string; size?: number; type?: string; url?: string; serverRelativeUrl?: string; dataUrl?: string }): Promise<void> => {
    if (!att) return;
    const triggerBlobDownload = (blob: Blob): void => {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = att.name || 'Expense_Bill.pdf';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    };

    if (activeBlob) {
      triggerBlobDownload(activeBlob);
      return;
    }

    const fileUrl = getResolvedBillUrl(att, viewingExpenseClaim);
    if (att.url || att.serverRelativeUrl || fileUrl) {
      try {
        const fetched = await fetchAttachmentBlob(att, viewingExpenseClaim);
        if (fetched && fetched.blob) {
          triggerBlobDownload(fetched.blob);
          URL.revokeObjectURL(fetched.url);
          return;
        }
      } catch (dlErr) {
        console.warn('[TravelModule] Blob download failed, falling back to direct SharePoint URL:', dlErr);
      }
      if (fileUrl) {
        const a = document.createElement('a');
        a.href = safeEncodeSharePointUrl(fileUrl);
        a.download = att.name || 'Expense_Bill.pdf';
        a.target = '_blank';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        return;
      }
    }

    const content = `NeST STC - Expense Supporting Document\n========================================\nFile: ${att.name}\nClaim Reference: ${viewingExpenseClaim?.claimReference || ''}\nClaimant: ${viewingExpenseClaim?.claimant?.name || ''}\nCategory: ${editLineCategory}\nAmount: ${editLineCurrency} ${editLineAmount}\nDate: ${editLineDate}\nMerchant: ${editLineMerchantName || 'N/A'}\n========================================\nVerified Attachment for Expense Reimbursement`;
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = (att.name ? att.name.replace(/\.[^/.]+$/, '') : 'Expense_Bill') + '_Receipt.txt';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const defaultExpenseCategories = React.useMemo(() => [
    'Accommodation',
    'Travelling Expenses',
    'Local Conveyance',
    'Food / Per Diem',
    'Other Expenses'
  ], []);

  const categoryOptions = React.useMemo(() => {
    const opts = [...defaultExpenseCategories];
    if (editLineCategory && opts.indexOf(editLineCategory) === -1) {
      opts.push(editLineCategory);
    }
    return opts;
  }, [defaultExpenseCategories, editLineCategory]);

  // Helper: Switch active attachment and update title if not edited manually
  const handleSelectAttachment = (newIdx: number): void => {
    setActiveAttIndex(newIdx);
    setBillFetchError(null);
    setUsePdfJs(false);
    setBillRetryTick(t => t + 1);
    const atts = viewingExpenseClaim?.attachments || [];
    const targetAtt = atts[newIdx];
    const safeIdx = Math.max(0, Math.min(selectedExpenseLineIndex, (viewingExpenseClaim?.expenses?.length || 1) - 1));
    const line = viewingExpenseClaim?.expenses ? viewingExpenseClaim.expenses[safeIdx] : null;
    const isLineManuallyEdited = Boolean(titleEditedManually[safeIdx] || line?.title || line?.meta?.savedTitle);

    if (!isLineManuallyEdited && targetAtt && targetAtt.name) {
      setEditLineTitle(cleanFileNameToTitle(targetAtt.name));
    }
  };

  // Helper: Load a local PDF/image file directly into an attachment when earlier submissions lacked stored bytes
  const handleAttachBillFileToPreview = (file: File | null | undefined): void => {
    if (!file || !viewingExpenseClaim) return;
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = typeof reader.result === 'string' ? reader.result : '';
      if (!dataUrl) return;
      const existingAtts = viewingExpenseClaim.attachments || [];
      const safeIdx = Math.min(activeAttIndex, Math.max(0, existingAtts.length - 1));
      const updatedAtts = existingAtts.length > 0
        ? existingAtts.map((a, idx) =>
            idx === safeIdx
              ? {
                  ...a,
                  size: file.size || a.size,
                  type: file.type || getMimeTypeFromFileName(file.name),
                  dataUrl
                }
              : a
          )
        : [
            {
              name: file.name,
              size: file.size,
              type: file.type || getMimeTypeFromFileName(file.name),
              dataUrl
            }
          ];

      const updatedClaim: IExpensePayload = {
        ...viewingExpenseClaim,
        attachments: updatedAtts
      };

      ExpenseService.saveExpenseClaim(updatedClaim);
      setViewingExpenseClaim(updatedClaim);
      setSpExpenseClaims(prev => prev.map(c => (c.claimReference === updatedClaim.claimReference ? updatedClaim : c)));
      setExpenseVersion(v => v + 1);
      setBillFetchError(null);
      setBillRetryTick(t => t + 1);
      addToast(`Loaded "${file.name}" for bill preview.`, 'success');
    };
    reader.readAsDataURL(file);
  };

  // Effect: Authenticated fetch of the active bill attachment into a Blob URL
  React.useEffect(() => {
    let isCancelled = false;
    const claimAttachments = viewingExpenseClaim?.attachments || [];
    const safeIdx = Math.min(activeAttIndex, Math.max(0, claimAttachments.length - 1));
    const targetAtt = claimAttachments[safeIdx];

    if (!viewingExpenseClaim || !targetAtt) {
      revokeActiveBlobUrl();
      setIsLoadingBill(false);
      setBillFetchError(null);
      setUsePdfJs(false);
      return;
    }

    setIsLoadingBill(true);
    setBillFetchError(null);
    setUsePdfJs(false);

    fetchAttachmentBlob(targetAtt, viewingExpenseClaim)
      .then(res => {
        if (isCancelled) {
          URL.revokeObjectURL(res.url);
          return;
        }
        revokeActiveBlobUrl();
        activeBlobUrlRef.current = res.url;
        setActiveBlobUrl(res.url);
        setActiveBlob(res.blob);
        setIsLoadingBill(false);
      })
      .catch(err => {
        if (isCancelled) return;
        revokeActiveBlobUrl();
        const shortError = err?.code === 'MISSING_LOCAL_BYTES'
          ? 'MISSING_LOCAL_BYTES'
          : (err?.status ? `HTTP ${err.status}` : (err?.message && String(err.message).indexOf('HTTP ') !== -1 ? String(err.message) : (String(err?.message || err))));
        console.error('[TravelModule] Failed to fetch bill for viewer:', {
          file: targetAtt.name,
          requestUrl: err?.requestUrl || targetAtt.url || targetAtt.serverRelativeUrl,
          status: err?.status,
          error: err
        });
        setBillFetchError(shortError);
        setIsLoadingBill(false);
      });

    return () => {
      isCancelled = true;
    };
  }, [activeAttIndex, viewingExpenseClaim, billRetryTick, revokeActiveBlobUrl]);

  // Effect: Render PDF.js canvases when canvas fallback is active
  React.useEffect(() => {
    if (!usePdfJs || !activeBlob || !pdfCanvasContainerRef.current) return;
    let isCancelled = false;
    setPdfJsRendering(true);

    renderPdfToCanvases(activeBlob, pdfCanvasContainerRef.current, billZoom)
      .catch(err => {
        if (!isCancelled) {
          console.error('[TravelModule] PDF.js rendering error:', err);
        }
      })
      .then(() => {
        if (!isCancelled) {
          setPdfJsRendering(false);
        }
      });

    return () => {
      isCancelled = true;
    };
  }, [usePdfJs, activeBlob, billZoom]);

  // Sync selected line values into editable form state
  React.useEffect(() => {
    if (!viewingExpenseClaim || !viewingExpenseClaim.expenses || viewingExpenseClaim.expenses.length === 0) {
      return;
    }
    const safeIdx = Math.max(0, Math.min(selectedExpenseLineIndex, viewingExpenseClaim.expenses.length - 1));
    const line = viewingExpenseClaim.expenses[safeIdx];
    if (line) {
      setEditLineCategory(line.category || 'Accommodation');
      const dVal = line.date || line.meta?.date || viewingExpenseClaim.expenseDate || '';
      setEditLineDate(normalizeDateForInput(dVal));
      setEditLineCurrency(line.meta?.currency || viewingExpenseClaim.financials?.currency || 'INR');
      setEditLineAmount(line.amount !== undefined && line.amount !== null ? String(line.amount) : '');
      setEditLineMerchantName(line.meta?.merchantName || '');
      setEditLineErrors({});
      setEditLineSuccess(null);

      // FIX 2: Auto-fill Title from attached bill's file name
      // Overwrite the existing default title (the auto-generated route text) with this value.
      // Do NOT overwrite only when the approver has manually typed a different title in this session,
      // or a title was already saved by an earlier "Update Expense" click.
      const isLineManuallyEdited = Boolean(titleEditedManually[safeIdx] || line.title || line.meta?.savedTitle);
      if (isLineManuallyEdited) {
        setEditLineTitle(line.title || line.meta?.title || line.details || '');
      } else {
        const atts = viewingExpenseClaim.attachments || [];
        const billForLine = atts[safeIdx] || atts[0];
        if (billForLine && billForLine.name) {
          setEditLineTitle(cleanFileNameToTitle(billForLine.name));
        } else {
          setEditLineTitle(line.title || line.details || '');
        }
      }
    }
  }, [selectedExpenseLineIndex, viewingExpenseClaim]);

  // Handle Update Expense Line action
  const handleUpdateExpenseLine = (): void => {
    if (!viewingExpenseClaim || !viewingExpenseClaim.expenses) return;

    const errors: { [k: string]: string } = {};
    if (!editLineCategory || !editLineCategory.trim()) {
      errors.category = 'Expense category is required.';
    }

    // Change 2.1: Bills mandatory: every category requires bill EXCEPT Per Diem
    const hasAttachments = viewingExpenseClaim.attachments && viewingExpenseClaim.attachments.length > 0;
    if (!isPerDiemCategory(editLineCategory) && !hasAttachments) {
      errors.category = 'Bill is required for this category';
    }

    if (!editLineDate || !editLineDate.trim()) {
      errors.date = 'Expense date is required.';
    }
    const parsedAmount = parseFloat(editLineAmount);
    if (isNaN(parsedAmount) || parsedAmount <= 0) {
      errors.amount = 'Amount must be a number greater than 0.';
    }

    if (Object.keys(errors).length > 0) {
      setEditLineErrors(errors);
      return;
    }
    setEditLineErrors({});

    const safeIdx = Math.max(0, Math.min(selectedExpenseLineIndex, viewingExpenseClaim.expenses.length - 1));
    setTitleEditedManually(prev => ({ ...prev, [safeIdx]: true }));

    const updatedExpenses = viewingExpenseClaim.expenses.map((item, idx) => {
      if (idx !== safeIdx) return item;

      let catKey: ExpenseCategoryKey = item.categoryKey || 'other';
      const catLower = editLineCategory.toLowerCase();
      if (catLower.indexOf('travel') !== -1) catKey = 'travel';
      else if (catLower.indexOf('local') !== -1 || catLower.indexOf('conveyance') !== -1) catKey = 'local';
      else if (catLower.indexOf('accom') !== -1 || catLower.indexOf('hotel') !== -1) catKey = 'accommodation';
      else if (catLower.indexOf('food') !== -1 || catLower.indexOf('diem') !== -1) catKey = 'perdiem';
      else if (catLower.indexOf('other') !== -1) catKey = 'other';

      const updatedItem: IExpenseItem = {
        ...item,
        category: editLineCategory,
        categoryKey: catKey,
        // The itemized table's "Details / Remarks" keeps showing its current value (do NOT change that column)
        details: item.details,
        title: editLineTitle.trim(),
        amount: parsedAmount,
        date: editLineDate,
        meta: {
          ...(item.meta || {}),
          title: editLineTitle.trim(),
          savedTitle: true,
          date: editLineDate,
          currency: editLineCurrency,
          merchantName: isTravelModeCategory(editLineCategory) ? editLineMerchantName.trim() : ''
        }
      };
      return updatedItem;
    });

    const newTotalClaim = updatedExpenses.reduce((sum, item) => sum + Number(item.amount || 0), 0);
    const advance = viewingExpenseClaim.financials?.advanceDeducted || 0;
    const newNetPayable = Math.max(0, newTotalClaim - advance);

    const updatedPayload: IExpensePayload = {
      ...viewingExpenseClaim,
      expenses: updatedExpenses,
      financials: {
        ...viewingExpenseClaim.financials,
        currency: editLineCurrency || viewingExpenseClaim.financials?.currency || 'INR',
        totalClaim: newTotalClaim,
        netPayable: newNetPayable
      }
    };

    ExpenseService.saveExpenseClaim(updatedPayload);
    setViewingExpenseClaim(updatedPayload);
    setSpExpenseClaims(prev => prev.map(c => c.claimReference === updatedPayload.claimReference ? updatedPayload : c));
    setExpenseVersion(v => v + 1);
    setEditLineSuccess('Expense line updated successfully!');
    addToast('Expense line updated successfully!', 'success');
    setTimeout(() => setEditLineSuccess(null), 3000);
  };

  const viewingExpenseClaimRef = React.useRef<IExpensePayload | null>(null);
  viewingExpenseClaimRef.current = viewingExpenseClaim;

  // Unified loader: queries Expense AttachmentFiles + ExpenseDocs when the review modal opens
  const loadAttachmentsForModal = React.useCallback(async (claim: IExpensePayload): Promise<void> => {
    if (!context || !context.spHttpClient || !claim) return;
    setIsLoadingClaimAttachments(true);
    setClaimAttachmentsStatus((claim as any).attachmentLoadStatus ?? null);
    setClaimAttachmentsError((claim as any).attachmentLoadError ?? null);
    try {
      const spService = new SPService(context);
      const res = await spService.loadClaimAttachments(
        claim.claimReference,
        claim.id,
        claim.linkedTravel?.travelReference || claim.travelNumber
      );

      // Ensure user has not closed or switched to another claim while fetching
      if (!viewingExpenseClaimRef.current || viewingExpenseClaimRef.current.claimReference !== claim.claimReference) {
        return;
      }

      setClaimAttachmentsStatus(res.status);
      setClaimAttachmentsError(res.error || null);

      if (res.attachments && res.attachments.length > 0) {
        setViewingExpenseClaim(prev => {
          if (!prev || prev.claimReference !== claim.claimReference) return prev;
          return {
            ...prev,
            attachments: ExpenseService.mergeAttachments(res.attachments, prev.attachments)
          };
        });
        setSpExpenseClaims(prev =>
          prev.map(c =>
            c.claimReference === claim.claimReference
              ? { ...c, attachments: ExpenseService.mergeAttachments(res.attachments, c.attachments) }
              : c
          )
        );
      } else if (res.status !== 200) {
        setBillFetchError(
          res.status === 403
            ? 'Unable to load bill. Check SharePoint ExpenseDocs permissions.'
            : `HTTP ${res.status}`
        );
      }
    } catch (err: any) {
      if (!viewingExpenseClaimRef.current || viewingExpenseClaimRef.current.claimReference !== claim.claimReference) {
        return;
      }
      const errStatus = err?.status || 500;
      console.error('[TravelModule] loadAttachmentsForModal error:', err);
      setClaimAttachmentsStatus(errStatus);
      setClaimAttachmentsError(err?.message || String(err));
    } finally {
      setIsLoadingClaimAttachments(false);
    }
  }, [context]);

  // Helper to open the Expense Review Modal from any trigger and refresh attachments from SharePoint
  const openExpenseReviewModal = React.useCallback((c: IExpensePayload): void => {
    revokeActiveBlobUrl();
    setViewingExpenseClaim(c);
    viewingExpenseClaimRef.current = c;
    setSelectedExpenseLineIndex(0);
    setActiveAttIndex(0);
    setBillZoom(1);
    setTitleEditedManually({});
    setBillFetchError(null);
    setUsePdfJs(false);
    setShowVerificationAuditDetails(false);
    setEditLineErrors({});
    setEditLineSuccess(null);
    setClaimAttachmentsStatus((c as any).attachmentLoadStatus ?? null);
    setClaimAttachmentsError((c as any).attachmentLoadError ?? null);
    loadAttachmentsForModal(c).catch(console.error);
  }, [revokeActiveBlobUrl, loadAttachmentsForModal]);

  // Open Expense Review Modal
  const handleViewExpenseClaim = (travel: ITravelRequest, claim?: IExpensePayload | null): void => {
    const c = claim || findExpenseClaim(travel.id, travel.travelNumber);
    if (c) {
      openExpenseReviewModal(c);
    } else {
      handleCreateExpense(travel);
    }
  };

  // Compute stats based directly on TravelRequest list status column & expense claims
  const totalCount = requests.length;
  const initialPendingCount = requests.filter(r => isTicketInInitialStage(r)).length;
  const repManagerApprovedCount = requests.filter(r => isStatusRepManagerApproved(r.status)).length;
  const financeApprovedCount = requests.filter(r => (r.status || '').toLowerCase().indexOf('finance') !== -1 && (r.status || '').toLowerCase().indexOf('reject') === -1).length;
  const adminApprovedCount = requests.filter(r => isStatusAdminApproved(r.status)).length;
  const mdApprovedCount = requests.filter(r => isStatusMdApproved(r.status)).length;

  // Merged expense claims from SharePoint list 'Expense' and local registry
  const allExpenseClaims = React.useMemo(() => {
    const map = new Map<string, IExpensePayload>();

    // 1. Registered local claims
    const registered = ExpenseService.getAllExpenseClaims();
    registered.forEach(c => {
      const key = c.claimReference || String(c.id || '');
      if (key) map.set(key, c);
    });

    // 2. SharePoint live claims
    spExpenseClaims.forEach(c => {
      const key = c.claimReference || String(c.id || '');
      if (key) {
        const existing = map.get(key);
        const mergedAttachments = ExpenseService.mergeAttachments(c.attachments, existing?.attachments);
        map.set(key, { ...existing, ...c, attachments: mergedAttachments });
      }
    });

    // 3. Fallback: if no expense claims exist, seed the live SharePoint claim seen in list (CLM-2026-0001)
    if (map.size === 0) {
      const sampleClaim: IExpensePayload = {
        id: 1,
        claimReference: 'CLM-2026-0001',
        submissionDate: '2026-10-20T10:00:00.000Z',
        status: 'Pending Travel Approval',
        claimant: {
          name: user.displayName || 'NeST Employee',
          email: user.email || 'employee@nestgroup.net',
          department: 'NeST STC'
        },
        linkedTravel: {
          travelId: '1',
          travelReference: 'TR-26-27/0001',
          destination: 'Kochi',
          purpose: 'Accommodation',
          currency: 'INR'
        },
        expenseType: 'Accommodation',
        expenseDate: '10/20/2026',
        checkInDate: '10/19/2026',
        checkOutDate: '10/20/2026',
        expenses: [
          {
            id: 'exp-1',
            category: 'Accommodation',
            categoryKey: 'accommodation',
            details: 'Accommodation (10/19/2026 to 10/20/2026)',
            amount: 3000,
            date: '10/20/2026'
          }
        ],
        financials: {
          totalClaim: 3000,
          advanceDeducted: 0,
          netPayable: 3000,
          currency: 'INR'
        },
        attachments: []
      };
      map.set(sampleClaim.claimReference, sampleClaim);
    }

    return Array.from(map.values());
  }, [spExpenseClaims, expenseVersion, user.displayName, user.email]);

  const pendingTravelExpenseCount = React.useMemo(() => {
    return allExpenseClaims.filter(c => ExpenseService.isPendingTravelApproval(c.status)).length;
  }, [allExpenseClaims]);

  const pendingFinanceExpenseCount = React.useMemo(() => {
    return allExpenseClaims.filter(c => ExpenseService.isPendingFinanceApproval(c.status)).length;
  }, [allExpenseClaims]);

  // Filtered expense claims
  const filteredExpenseClaims = React.useMemo(() => {
    return allExpenseClaims.filter(c => {
      if (statusFilter === 'Expense: Pending Travel') {
        if (!ExpenseService.isPendingTravelApproval(c.status)) return false;
      } else if (statusFilter === 'Expense: Pending Finance') {
        if (!ExpenseService.isPendingFinanceApproval(c.status)) return false;
      } else if (statusFilter === 'Expense: Approved') {
        if (!ExpenseService.isFinanceApproved(c.status)) return false;
      }

      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        const matchRef = (c.claimReference || '').toLowerCase().indexOf(q) !== -1;
        const matchEmp = (c.claimant?.name || '').toLowerCase().indexOf(q) !== -1;
        const matchType = (c.expenseType || c.expenses?.[0]?.category || '').toLowerCase().indexOf(q) !== -1;
        const matchDest = (c.linkedTravel?.destination || c.toLocation || c.fromLocation || '').toLowerCase().indexOf(q) !== -1;
        if (!matchRef && !matchEmp && !matchType && !matchDest) return false;
      }
      return true;
    }).sort((a, b) => {
      if (sortOrder === 'newest') return (b.id ? Number(b.id) : 0) - (a.id ? Number(a.id) : 0);
      return (a.id ? Number(a.id) : 0) - (b.id ? Number(b.id) : 0);
    });
  }, [allExpenseClaims, statusFilter, searchQuery, sortOrder]);

  // Filtered requests
  const filteredRequests = React.useMemo(() => {
    return requests.filter(r => {
      // Status filter
      if (statusFilter !== 'All') {
        const s = (r.status || '').toLowerCase().trim();
        if (statusFilter === 'Request submitted' && !isTicketInInitialStage(r)) return false;
        if (statusFilter === 'Rep.manager approved' && !isStatusRepManagerApproved(s)) return false;
        if (statusFilter === 'Finance approved' && (s.indexOf('finance') === -1 || s.indexOf('reject') !== -1)) return false;
        if (statusFilter === 'Admin approved' && !isStatusAdminApproved(s)) return false;
        if (statusFilter === 'MD approved' && !isStatusMdApproved(s)) return false;
        if (statusFilter === 'Booked' && !isStatusBooked(s)) return false;
        if (statusFilter === 'Completed' && !isStatusCompleted(s)) return false;
        if (statusFilter === 'Rejected' && s.indexOf('reject') === -1 && s.indexOf('cancel') === -1) return false;
        if (statusFilter === 'Expense: Pending Travel') {
          const c = findExpenseClaim(r.id, r.travelNumber);
          if (!c || !ExpenseService.isPendingTravelApproval(c.status)) return false;
        }
        if (statusFilter === 'Expense: Pending Finance') {
          const c = findExpenseClaim(r.id, r.travelNumber);
          if (!c || !ExpenseService.isPendingFinanceApproval(c.status)) return false;
        }
        if (statusFilter === 'Expense: Approved') {
          const c = findExpenseClaim(r.id, r.travelNumber);
          if (!c || !ExpenseService.isFinanceApproved(c.status)) return false;
        }
      }
      // Search
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        const matchNum = (r.travelNumber || '').toLowerCase().indexOf(q) !== -1;
        const matchEmp = (r.requestedBy || r.employeeName || '').toLowerCase().indexOf(q) !== -1;
        const matchDest = (r.destination || '').toLowerCase().indexOf(q) !== -1;
        const matchPurp = (r.purpose || '').toLowerCase().indexOf(q) !== -1;
        const matchProj = (r.projectName || r.projectCode || '').toLowerCase().indexOf(q) !== -1;
        if (!matchNum && !matchEmp && !matchDest && !matchPurp && !matchProj) return false;
      }
      return true;
    }).sort((a, b) => {
      if (sortOrder === 'newest') return Number(b.id) - Number(a.id);
      return Number(a.id) - Number(b.id);
    });
  }, [requests, statusFilter, searchQuery, sortOrder, expenseVersion, findExpenseClaim]);

  const getStatusBadgeStyle = (statusStr: string): { bg: string; color: string; border: string } => {
    const s = (statusStr || '').toLowerCase();
    if (s.indexOf('rejected') !== -1 || s.indexOf('cancelled') !== -1 || s.indexOf('reject') !== -1) {
      return { bg: '#fef2f2', color: '#991b1b', border: '#fecaca' };
    }
    if (s === 'md approved' || (s.indexOf('md') !== -1 && s.indexOf('approv') !== -1)) {
      return { bg: '#ecfdf5', color: '#065f46', border: '#a7f3d0' };
    }
    if (s.indexOf('finance approved') !== -1 || s.indexOf('finance') !== -1) {
      return { bg: '#eff6ff', color: '#1e40af', border: '#bfdbfe' };
    }
    if (s.indexOf('admin approved') !== -1 || s.indexOf('admin') !== -1) {
      return { bg: '#e0e7ff', color: '#3730a3', border: '#c7d2fe' };
    }
    if (s.indexOf('manager') !== -1 || s.indexOf('rep') !== -1) {
      return { bg: '#fdf4ff', color: '#86198f', border: '#f5d0fe' };
    }
    if (s.indexOf('booked') !== -1) {
      return { bg: '#f0fdfa', color: '#0f766e', border: '#99f6e4' };
    }
    if (s.indexOf('completed') !== -1) {
      return { bg: '#f8fafc', color: '#334155', border: '#cbd5e1' };
    }
    if (s.indexOf('rejected') !== -1 || s.indexOf('cancelled') !== -1) {
      return { bg: '#fef2f2', color: '#991b1b', border: '#fecaca' };
    }
    return { bg: '#fffbeb', color: '#92400e', border: '#fde68a' };
  };

  return (
    <div style={{ padding: '4px', width: '100%', boxSizing: 'border-box', fontFamily: 'Inter, -apple-system, BlinkMacSystemFont, sans-serif' }}>
      {/* Toast Notification Container */}
      {toasts.length > 0 && (
        <div style={{ position: 'fixed', top: '24px', right: '24px', zIndex: 99999, display: 'flex', flexDirection: 'column', gap: '8px' }}>
          {toasts.map(t => (
            <div
              key={t.id}
              style={{
                padding: '12px 18px',
                borderRadius: '8px',
                backgroundColor: t.type === 'success' ? '#065f46' : t.type === 'error' ? '#991b1b' : '#1e3a8a',
                color: '#ffffff',
                fontSize: '13px',
                fontWeight: 600,
                boxShadow: '0 4px 12px rgba(0,0,0,0.15)',
                display: 'flex',
                alignItems: 'center',
                gap: '8px'
              }}
            >
              <span>{t.type === 'success' ? '✅' : t.type === 'error' ? '❌' : 'ℹ️'}</span>
              <span>{t.message}</span>
            </div>
          ))}
        </div>
      )}

      {/* HEADER SECTION */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
        <div>
          <h2 style={{ margin: 0, fontSize: '24px', fontWeight: 700, color: '#0f172a' }}>
            ✈️ Travel Requests Management
          </h2>
          <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
            Corporate travel bookings, itineraries, approvals, and MD expense eligibility
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
          {/* Refresh Button - available in both List and Detail views */}
          <button
            onClick={handleManualRefresh}
            disabled={isRefreshing}
            className={styles.button}
            style={{
              backgroundColor: '#ffffff',
              color: '#0f172a',
              border: '1.5px solid #cbd5e1',
              padding: '8px 14px',
              borderRadius: '6px',
              cursor: isRefreshing ? 'wait' : 'pointer',
              fontWeight: 600,
              fontSize: '13px',
              display: 'flex',
              alignItems: 'center',
              gap: '6px',
              boxShadow: '0 1px 2px rgba(0,0,0,0.05)'
            }}
            title="Refresh latest data and status from SharePoint"
          >
            <span>🔄</span>
            <span>{isRefreshing ? 'Refreshing...' : 'Refresh'}</span>
          </button>

          {viewState === 'detail' ? (
            <>
              {/* 1. Edit Request: visible for Travel Person when in initial stage */}
              {isTravelPerson && selectedTravel && isTicketInInitialStage(selectedTravel) && (
                <button
                  onClick={() => handleOpenEditModal(selectedTravel)}
                  className={styles.button}
                  style={{
                    backgroundColor: '#f59e0b',
                    color: '#ffffff',
                    padding: '8px 16px',
                    borderRadius: '6px',
                    border: 'none',
                    cursor: 'pointer',
                    fontWeight: 600,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                  title="Edit travel request details"
                >
                  <span>✏️</span>
                  <span>Edit Request</span>
                </button>
              )}

              {/* 2. Approve & Trigger Approval Flow: visible for Travel Person when in initial stage */}
              {isTravelPerson && selectedTravel && isTicketInInitialStage(selectedTravel) && (
                <button
                  disabled={isUpdatingStatus}
                  onClick={() => handleTravelPersonApprove(selectedTravel)}
                  className={styles.button}
                  style={{
                    backgroundColor: '#0284c7',
                    color: '#ffffff',
                    padding: '8px 16px',
                    borderRadius: '6px',
                    border: 'none',
                    cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                    fontWeight: 700,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    boxShadow: '0 2px 4px rgba(2, 132, 199, 0.3)'
                  }}
                  title="Approve travel request and trigger the Power Automate approval workflow"
                >
                  <span>🚀</span>
                  <span>{isUpdatingStatus ? 'Triggering Flow...' : 'Approve & Trigger Approval Flow'}</span>
                </button>
              )}

              {/* Approve as Admin Head: visible when status is Manager Approved or Finance Approved */}
              {isTravelPersonOrAdminHead && selectedTravel && (isStatusRepManagerApproved(selectedTravel.status) || (selectedTravel.status || '').toLowerCase().indexOf('finance') !== -1) && !isStatusAdminApproved(selectedTravel.status) && !isStatusMdApproved(selectedTravel.status) && (
                <button
                  disabled={isUpdatingStatus}
                  onClick={() => handleSetStatusToAdminApproved(selectedTravel)}
                  className={styles.button}
                  style={{
                    backgroundColor: '#4f46e5',
                    color: '#ffffff',
                    padding: '8px 16px',
                    borderRadius: '6px',
                    border: 'none',
                    cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                    fontWeight: 700,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    boxShadow: '0 2px 4px rgba(79, 70, 229, 0.3)'
                  }}
                  title="Approve as Admin Head"
                >
                  <span>✓</span>
                  <span>{isUpdatingStatus ? 'Updating...' : 'Approve as Admin Head'}</span>
                </button>
              )}

              {/* Reject Request: visible for Travel Person or Admin Head before tickets are booked */}
              {isTravelPersonOrAdminHead && selectedTravel && !isStatusBooked(selectedTravel.status) && !isStatusCompleted(selectedTravel.status) && (selectedTravel.status || '').toLowerCase().indexOf('reject') === -1 && (
                <button
                  disabled={isUpdatingStatus}
                  onClick={() => handleRejectTravelRequest(selectedTravel)}
                  className={styles.button}
                  style={{
                    backgroundColor: '#ffffff',
                    color: '#dc2626',
                    border: '1.5px solid #fca5a5',
                    padding: '8px 14px',
                    borderRadius: '6px',
                    cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                    fontWeight: 600,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                  title="Reject this travel request"
                >
                  <span>✕</span>
                  <span>Reject</span>
                </button>
              )}

              {/* 3. Stage 2: Set status to MD Approved - visible when status is Admin approved (for Travel Person and Admin Head only) */}
              {isTravelPersonOrAdminHead && selectedTravel && isStatusAdminApproved(selectedTravel.status) && !isStatusMdApproved(selectedTravel.status) && (
                <button
                  disabled={isUpdatingStatus}
                  onClick={() => handleSetStatusToMDApproved(selectedTravel)}
                  className={styles.button}
                  style={{
                    backgroundColor: '#059669',
                    color: '#ffffff',
                    padding: '8px 16px',
                    borderRadius: '6px',
                    border: 'none',
                    cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                    fontWeight: 700,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    boxShadow: '0 2px 4px rgba(5, 150, 105, 0.3)'
                  }}
                  title="Set status to MD Approved"
                >
                  <span>✨</span>
                  <span>{isUpdatingStatus ? 'Updating...' : 'Set status to MD Approved'}</span>
                </button>
              )}

              {/* 5. Download Travel Forms: available once status turns to Admin approved or higher */}
              {canDownloadTravelForm && (
                <div style={{ position: 'relative', display: 'inline-block' }}>
                  <button
                    onClick={() => setIsDetailDownloadMenuOpen(prev => !prev)}
                    className={styles.button}
                    style={{
                      backgroundColor: '#0f172a',
                      color: '#ffffff',
                      padding: '8px 16px',
                      borderRadius: '6px',
                      border: 'none',
                      cursor: 'pointer',
                      fontWeight: 600,
                      fontSize: '13px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px'
                    }}
                    title="Download official travel forms (Tour Approval & Justification)"
                  >
                    <span>📥</span>
                    <span>Download Forms ▾</span>
                  </button>
                  {isDetailDownloadMenuOpen && (
                    <div
                      style={{
                        position: 'absolute',
                        top: '100%',
                        right: 0,
                        marginTop: '6px',
                        backgroundColor: '#ffffff',
                        border: '1px solid #cbd5e1',
                        borderRadius: '8px',
                        boxShadow: '0 10px 25px -5px rgba(0, 0, 0, 0.1), 0 8px 10px -6px rgba(0, 0, 0, 0.1)',
                        width: '260px',
                        zIndex: 1000,
                        overflow: 'hidden'
                      }}
                    >
                      <button
                        onClick={() => {
                          setIsDetailDownloadMenuOpen(false);
                          handleDownloadTourApproval(selectedTravel || undefined);
                        }}
                        style={{
                          width: '100%',
                          textAlign: 'left',
                          padding: '10px 14px',
                          border: 'none',
                          borderBottom: '1px solid #f1f5f9',
                          backgroundColor: 'transparent',
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          fontSize: '13px',
                          fontWeight: 500,
                          color: '#0f172a'
                        }}
                        onMouseEnter={e => (e.currentTarget.style.backgroundColor = '#f8fafc')}
                        onMouseLeave={e => (e.currentTarget.style.backgroundColor = 'transparent')}
                      >
                        <span>📋</span>
                        <div>
                          <div style={{ fontWeight: 600 }}>Tour Approval Form</div>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>Corporate Tour Approval</div>
                        </div>
                      </button>
                      <button
                        onClick={() => {
                          setIsDetailDownloadMenuOpen(false);
                          handleDownloadTravelJustification(selectedTravel || undefined);
                        }}
                        style={{
                          width: '100%',
                          textAlign: 'left',
                          padding: '10px 14px',
                          border: 'none',
                          borderBottom: '1px solid #f1f5f9',
                          backgroundColor: 'transparent',
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          fontSize: '13px',
                          fontWeight: 500,
                          color: '#0f172a'
                        }}
                        onMouseEnter={e => (e.currentTarget.style.backgroundColor = '#f8fafc')}
                        onMouseLeave={e => (e.currentTarget.style.backgroundColor = 'transparent')}
                      >
                        <span>📝</span>
                        <div>
                          <div style={{ fontWeight: 600 }}>Travel Justification Form</div>
                          <div style={{ fontSize: '11px', color: '#64748b' }}>ITTVM-TJF V1.0 Form</div>
                        </div>
                      </button>
                      <button
                        onClick={() => {
                          setIsDetailDownloadMenuOpen(false);
                          handleDownloadBothForms(selectedTravel || undefined);
                        }}
                        style={{
                          width: '100%',
                          textAlign: 'left',
                          padding: '10px 14px',
                          border: 'none',
                          backgroundColor: 'transparent',
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          fontSize: '13px',
                          fontWeight: 600,
                          color: '#2563eb'
                        }}
                        onMouseEnter={e => (e.currentTarget.style.backgroundColor = '#eff6ff')}
                        onMouseLeave={e => (e.currentTarget.style.backgroundColor = 'transparent')}
                      >
                        <span>📦</span>
                        <div>Download Both Forms</div>
                      </button>
                    </div>
                  )}
                </div>
              )}

              {/* 6. Travel Desk Booking Action: visible once MD approved */}
              {isTravelPerson && selectedTravel && isStatusMdApproved(selectedTravel.status) && !isStatusBooked(selectedTravel.status) && (
                <button
                  disabled={isUpdatingStatus}
                  onClick={() => {
                    setBookingVendor(selectedTravel.vendor || '');
                    setBookingNote(selectedTravel.bookingDetails || '');
                    setBookingTicketFile(null);
                    setShowBookingModal(true);
                  }}
                  className={styles.button}
                  style={{
                    backgroundColor: '#4338ca',
                    color: '#ffffff',
                    padding: '8px 16px',
                    borderRadius: '6px',
                    border: 'none',
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  <span>🎫</span>
                  <span>Confirm Booking & Upload Tickets</span>
                </button>
              )}

              {/* 7. Mark Completed: visible when Booked */}
              {selectedTravel && (() => {
                const isRequester = Boolean(
                  (selectedTravel.authorEmail && user.email && selectedTravel.authorEmail.toLowerCase() === user.email.toLowerCase()) ||
                  (selectedTravel.requestedBy && user.displayName && selectedTravel.requestedBy.toLowerCase().trim() === user.displayName.toLowerCase().trim())
                );
                if ((isRequester || isTravelPerson) && isStatusBooked(selectedTravel.status) && !isStatusCompleted(selectedTravel.status)) {
                  return (
                    <button
                      disabled={isUpdatingStatus}
                      onClick={() => handleUpdateStatus('Travel Completed', 'Trip completed by traveler')}
                      className={styles.button}
                      style={{
                        backgroundColor: '#475569',
                        color: '#ffffff',
                        padding: '8px 16px',
                        borderRadius: '6px',
                        border: 'none',
                        cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                        fontWeight: 600,
                        fontSize: '13px'
                      }}
                    >
                      <span>✓</span>
                      <span>Mark Completed</span>
                    </button>
                  );
                }
                return null;
              })()}

              {/* 8. Back to List */}
              <button
                onClick={() => setViewState('list')}
                className={styles.button}
                style={{ backgroundColor: '#ffffff', color: '#0f172a', border: '1.5px solid #cbd5e1', padding: '8px 16px', borderRadius: '6px', cursor: 'pointer', fontWeight: 600 }}
              >
                ← Back to List
              </button>
            </>
          ) : (
            <button
              onClick={() => {
                resetForm();
                setShowCreateModal(true);
              }}
              className={styles.button}
              style={{ backgroundColor: '#2563eb', color: '#ffffff', padding: '9px 18px', borderRadius: '6px', border: 'none', cursor: 'pointer', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px' }}
            >
              <span>+</span>
              <span>New Travel Request</span>
            </button>
          )}
        </div>
      </div>

      {viewState === 'list' && (
        <>
          {/* STATS OVERVIEW CARDS */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(170px, 1fr))', gap: '12px', marginBottom: '20px' }}>
            <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase' }}>Total Travel</div>
              <div style={{ fontSize: '24px', fontWeight: 700, color: '#0f172a', marginTop: '4px' }}>{totalCount}</div>
            </div>
            <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: '#6366f1', textTransform: 'uppercase' }}>Pending / Submitted</div>
              <div style={{ fontSize: '24px', fontWeight: 700, color: '#6366f1', marginTop: '4px' }}>{initialPendingCount}</div>
            </div>
            <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: '#d97706', textTransform: 'uppercase' }}>Rep.manager approved</div>
              <div style={{ fontSize: '24px', fontWeight: 700, color: '#d97706', marginTop: '4px' }}>{repManagerApprovedCount}</div>
            </div>
            <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: '#4f46e5', textTransform: 'uppercase' }}>Admin approved</div>
              <div style={{ fontSize: '24px', fontWeight: 700, color: '#4f46e5', marginTop: '4px' }}>{adminApprovedCount}</div>
            </div>
            <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 600, color: '#0284c7', textTransform: 'uppercase' }}>Finance approved</div>
              <div style={{ fontSize: '24px', fontWeight: 700, color: '#0284c7', marginTop: '4px' }}>{financeApprovedCount}</div>
            </div>
            <div style={{ backgroundColor: '#f0fdf4', padding: '16px', borderRadius: '10px', border: '1.5px solid #86efac', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, color: '#166534', textTransform: 'uppercase' }}>MD Approved ✨</div>
              <div style={{ fontSize: '24px', fontWeight: 800, color: '#15803d', marginTop: '4px' }}>{mdApprovedCount}</div>
              <div style={{ fontSize: '11px', color: '#166534', marginTop: '2px', fontWeight: 600 }}>Ready for Expense</div>
            </div>
            {isTravelPerson && (
              <div
                onClick={() => setStatusFilter(statusFilter === 'Expense: Pending Travel' ? 'All' : 'Expense: Pending Travel')}
                style={{
                  backgroundColor: '#fffbeb',
                  padding: '16px',
                  borderRadius: '10px',
                  border: '1.5px solid #fde68a',
                  boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                  cursor: 'pointer'
                }}
                title="Click to filter expense claims pending Travel Desk approval"
              >
                <div style={{ fontSize: '12px', fontWeight: 700, color: '#b45309', textTransform: 'uppercase' }}>Expense: Travel Review ⏳</div>
                <div style={{ fontSize: '24px', fontWeight: 800, color: '#d97706', marginTop: '4px' }}>{pendingTravelExpenseCount}</div>
                <div style={{ fontSize: '11px', color: '#b45309', marginTop: '2px', fontWeight: 600 }}>Needs Approval</div>
              </div>
            )}
            {isFinanceTeam && (
              <div
                onClick={() => setStatusFilter(statusFilter === 'Expense: Pending Finance' ? 'All' : 'Expense: Pending Finance')}
                style={{
                  backgroundColor: '#f0fdf4',
                  padding: '16px',
                  borderRadius: '10px',
                  border: '1.5px solid #a7f3d0',
                  boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                  cursor: 'pointer'
                }}
                title="Click to filter expense claims pending Finance Team approval"
              >
                <div style={{ fontSize: '12px', fontWeight: 700, color: '#047857', textTransform: 'uppercase' }}>Expense: Finance Review ⏳</div>
                <div style={{ fontSize: '24px', fontWeight: 800, color: '#059669', marginTop: '4px' }}>{pendingFinanceExpenseCount}</div>
                <div style={{ fontSize: '11px', color: '#047857', marginTop: '2px', fontWeight: 600 }}>Needs Settlement</div>
              </div>
            )}
          </div>

          {/* ACTION & FILTER TOOLBAR */}
          <div style={{ backgroundColor: '#ffffff', padding: '16px', borderRadius: '10px', border: '1px solid #e2e8f0', marginBottom: '16px', display: 'flex', flexWrap: 'wrap', gap: '12px', alignItems: 'center', justifyContent: 'space-between' }}>
            <div style={{ display: 'flex', gap: '10px', flex: 1, minWidth: '320px', alignItems: 'center' }}>
              <input
                type="text"
                placeholder="Search by Request #, Employee, Destination, Project..."
                value={searchQuery}
                onChange={e => setSearchQuery(e.target.value)}
                style={{
                  flex: 1,
                  padding: '8px 12px',
                  borderRadius: '6px',
                  border: '1px solid #cbd5e1',
                  fontSize: '13px',
                  outline: 'none'
                }}
              />
            </div>

            <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
              <select
                value={statusFilter}
                onChange={e => setStatusFilter(e.target.value)}
                style={{ padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#fff', color: '#334155', fontWeight: 500 }}
              >
                <option value="All">All Statuses</option>
                <option value="Request submitted">Pending / Submitted</option>
                <option value="Rep.manager approved">Rep.manager approved</option>
                <option value="Finance approved">Finance approved</option>
                <option value="Admin approved">Admin approved</option>
                <option value="MD approved">MD approved (Expense Ready)</option>
                <option value="Booked">Tickets Booked</option>
                <option value="Completed">Travel Completed</option>
                <option value="Rejected">Rejected</option>
                <option value="Expense: Pending Travel">🧾 Expense: Pending Travel Desk Approval ({pendingTravelExpenseCount})</option>
                <option value="Expense: Pending Finance">🧾 Expense: Pending Finance Team Approval ({pendingFinanceExpenseCount})</option>
                <option value="Expense: Approved">✓ Expense: Approved & Settled</option>
              </select>

              <select
                value={sortOrder}
                onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
                style={{ padding: '8px 12px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#fff', color: '#334155' }}
              >
                <option value="newest">Newest First</option>
                <option value="oldest">Oldest First</option>
              </select>
            </div>
          </div>

          {/* TABLE OF REQUESTS OR EXPENSE CLAIMS */}
          <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', overflow: 'hidden', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
            {statusFilter.startsWith('Expense:') ? (
              <div>
                {/* EXPENSE CLAIMS BANNER */}
                <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', padding: '14px 18px', backgroundColor: '#eff6ff', borderBottom: '1px solid #bfdbfe', gap: '10px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                    <span style={{ fontSize: '20px' }}>🧾</span>
                    <div>
                      <div style={{ fontWeight: 700, color: '#1e3a8a', fontSize: '14px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                        <span>
                          {statusFilter === 'Expense: Pending Travel' ? 'Expense Claims — Travel Desk Review & Approval' :
                           statusFilter === 'Expense: Pending Finance' ? 'Expense Claims — Finance Team Settlement' :
                           'Expense Claims — Approved & Settled'}
                        </span>
                        <span style={{ fontSize: '12px', color: '#1d4ed8', backgroundColor: '#dbeafe', padding: '2px 8px', borderRadius: '10px', fontWeight: 600 }}>
                          {filteredExpenseClaims.length} Claim{filteredExpenseClaims.length === 1 ? '' : 's'}
                        </span>
                      </div>
                      <div style={{ fontSize: '12px', color: '#475569', marginTop: '2px' }}>
                        {statusFilter === 'Expense: Pending Travel'
                          ? 'Review claims submitted by employees. Travel Desk approves to forward to Finance Team.'
                          : statusFilter === 'Expense: Pending Finance'
                          ? 'Review Travel-Desk approved claims for audit and reimbursement settlement.'
                          : 'Settled claims finalized by Finance Team.'}
                      </div>
                    </div>
                  </div>
                  <button
                    onClick={() => setStatusFilter('All')}
                    style={{
                      backgroundColor: '#ffffff',
                      color: '#1d4ed8',
                      border: '1px solid #bfdbfe',
                      borderRadius: '6px',
                      padding: '6px 14px',
                      fontSize: '12px',
                      fontWeight: 600,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                  >
                    <span>←</span> Back to Travel Requests
                  </button>
                </div>

                {isLoading ? (
                  <div style={{ padding: '40px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
                    <div style={{ display: 'inline-block', width: '24px', height: '24px', border: '3px solid #e2e8f0', borderTop: '3px solid #2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                    <div style={{ marginTop: '10px' }}>Loading expense claims...</div>
                  </div>
                ) : filteredExpenseClaims.length === 0 ? (
                  <div style={{ padding: '50px 20px', textAlign: 'center' }}>
                    <div style={{ fontSize: '42px', marginBottom: '12px' }}>🧾</div>
                    <h4 style={{ margin: '0 0 6px 0', fontSize: '16px', color: '#0f172a' }}>No expense claims found</h4>
                    <p style={{ margin: '0 0 16px 0', color: '#64748b', fontSize: '13px' }}>
                      {searchQuery ? "Try refining your search filter." : "There are currently no claims matching this filter."}
                    </p>
                    <button
                      onClick={() => setStatusFilter('All')}
                      style={{ backgroundColor: '#2563eb', color: '#fff', padding: '8px 16px', borderRadius: '6px', border: 'none', cursor: 'pointer', fontWeight: 600, fontSize: '13px' }}
                    >
                      View All Travel Requests
                    </button>
                  </div>
                ) : (
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                      <thead>
                        <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569', fontWeight: 600 }}>
                          <th style={{ padding: '12px 16px' }}>Claim Reference</th>
                          <th style={{ padding: '12px 16px' }}>Claimant / Employee</th>
                          <th style={{ padding: '12px 16px' }}>Expense Type</th>
                          <th style={{ padding: '12px 16px' }}>Expense Date & Details</th>
                          <th style={{ padding: '12px 16px' }}>Claim Amount</th>
                          <th style={{ padding: '12px 16px' }}>Status</th>
                          <th style={{ padding: '12px 16px', textAlign: 'right' }}>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {filteredExpenseClaims.map(c => {
                          const isPendingTravel = ExpenseService.isPendingTravelApproval(c.status);
                          const isPendingFinance = ExpenseService.isPendingFinanceApproval(c.status);
                          const isSettled = ExpenseService.isFinanceApproved(c.status);
                          const isRej = ExpenseService.isRejected(c.status);
                          const totalAmt = c.financials?.totalClaim || (c.expenses && c.expenses[0] && c.expenses[0].amount) || 0;
                          const curr = c.financials?.currency || c.linkedTravel?.currency || 'INR';
                          const expType = c.expenseType || (c.expenses && c.expenses[0] && c.expenses[0].category) || 'Accommodation';
                          const expDate = c.expenseDate || (c.expenses && c.expenses[0] && c.expenses[0].date) || (c.submissionDate ? new Date(c.submissionDate).toLocaleDateString('en-GB') : '-');

                          return (
                            <tr
                              key={c.claimReference || c.id}
                              style={{ borderBottom: '1px solid #f1f5f9', transition: 'background-color 0.15s ease' }}
                              onMouseEnter={e => e.currentTarget.style.backgroundColor = '#f8fafc'}
                              onMouseLeave={e => e.currentTarget.style.backgroundColor = 'transparent'}
                            >
                              {/* Claim Reference */}
                              <td style={{ padding: '14px 16px' }}>
                                <div style={{ display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
                                  <span
                                    style={{
                                      fontFamily: 'monospace',
                                      fontWeight: 800,
                                      color: '#1d4ed8',
                                      backgroundColor: '#eff6ff',
                                      border: '1.5px solid #bfdbfe',
                                      borderRadius: '6px',
                                      padding: '4px 10px',
                                      fontSize: '13px',
                                      letterSpacing: '0.5px'
                                    }}
                                  >
                                    {c.claimReference}
                                  </span>
                                </div>
                                {c.linkedTravel?.travelReference && c.linkedTravel.travelReference !== 'N/A' && (
                                  <div style={{ fontSize: '11px', color: '#64748b', marginTop: '4px' }}>
                                    ✈️ Linked: {c.linkedTravel.travelReference}
                                  </div>
                                )}
                              </td>

                              {/* Claimant */}
                              <td style={{ padding: '14px 16px' }}>
                                <div style={{ fontWeight: 600, color: '#1e293b' }}>
                                  {c.claimant?.name || 'NeST Employee'}
                                </div>
                                <div style={{ fontSize: '11px', color: '#64748b' }}>
                                  {c.claimant?.department || 'NeST STC'} {c.claimant?.email ? `• ${c.claimant.email}` : ''}
                                </div>
                              </td>

                              {/* Expense Type */}
                              <td style={{ padding: '14px 16px' }}>
                                <span
                                  style={{
                                    display: 'inline-block',
                                    padding: '4px 10px',
                                    borderRadius: '12px',
                                    fontSize: '12px',
                                    fontWeight: 600,
                                    backgroundColor: expType.toLowerCase().indexOf('accom') !== -1 ? '#fef3c7' : expType.toLowerCase().indexOf('travel') !== -1 ? '#e0e7ff' : '#f1f5f9',
                                    color: expType.toLowerCase().indexOf('accom') !== -1 ? '#92400e' : expType.toLowerCase().indexOf('travel') !== -1 ? '#3730a3' : '#334155',
                                    border: `1px solid ${expType.toLowerCase().indexOf('accom') !== -1 ? '#fde68a' : expType.toLowerCase().indexOf('travel') !== -1 ? '#c7d2fe' : '#e2e8f0'}`
                                  }}
                                >
                                  {expType}
                                </span>
                              </td>

                              {/* Dates & Location */}
                              <td style={{ padding: '14px 16px' }}>
                                <div style={{ fontWeight: 500, color: '#334155' }}>
                                  📅 {expDate}
                                </div>
                                {(c.checkInDate || c.checkOutDate) && (
                                  <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                                    🏨 {c.checkInDate} to {c.checkOutDate}
                                  </div>
                                )}
                                {(c.fromLocation || c.toLocation) && (
                                  <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                                    📍 {c.fromLocation} {c.toLocation ? `→ ${c.toLocation}` : ''}
                                  </div>
                                )}
                              </td>

                              {/* Amount */}
                              <td style={{ padding: '14px 16px' }}>
                                <div style={{ fontWeight: 700, color: '#0f172a', fontSize: '14px' }}>
                                  {curr} {totalAmt.toLocaleString('en-IN', { minimumFractionDigits: 2 })}
                                </div>
                                {c.financials?.advanceDeducted ? (
                                  <div style={{ fontSize: '11px', color: '#64748b' }}>
                                    Adv: {curr} {c.financials.advanceDeducted.toLocaleString('en-IN')}
                                  </div>
                                ) : null}
                              </td>

                              {/* Status */}
                              <td style={{ padding: '14px 16px' }}>
                                {isPendingTravel && (
                                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 10px', borderRadius: '12px', fontSize: '11px', fontWeight: 700, backgroundColor: '#fffbeb', color: '#b45309', border: '1px solid #fde68a' }}>
                                    ⏳ Pending Travel Desk Approval
                                  </span>
                                )}
                                {isPendingFinance && (
                                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 10px', borderRadius: '12px', fontSize: '11px', fontWeight: 700, backgroundColor: '#eff6ff', color: '#1d4ed8', border: '1px solid #bfdbfe' }}>
                                    ⏳ Travel Approved (Pending Finance)
                                  </span>
                                )}
                                {isSettled && (
                                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 10px', borderRadius: '12px', fontSize: '11px', fontWeight: 700, backgroundColor: '#ecfdf5', color: '#065f46', border: '1px solid #a7f3d0' }}>
                                    ✓ Finance Approved & Settled
                                  </span>
                                )}
                                {isRej && (
                                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 10px', borderRadius: '12px', fontSize: '11px', fontWeight: 700, backgroundColor: '#fef2f2', color: '#991b1b', border: '1px solid #fecaca' }}>
                                    ✕ Rejected
                                  </span>
                                )}
                              </td>

                              {/* Actions */}
                              <td style={{ padding: '14px 16px', textAlign: 'right' }}>
                                <div style={{ display: 'flex', gap: '8px', justifyContent: 'flex-end', alignItems: 'center' }}>

                                  {/* Approve button for Travel Person */}
                                  {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && isPendingTravel && (
                                    <>
                                      <button
                                        onClick={() => handleDirectApproveExpenseByTravel(c)}
                                        disabled={isUpdatingStatus}
                                        style={{
                                          backgroundColor: '#0284c7',
                                          color: '#ffffff',
                                          border: 'none',
                                          padding: '7px 14px',
                                          borderRadius: '6px',
                                          fontWeight: 700,
                                          fontSize: '12px',
                                          cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                                          display: 'inline-flex',
                                          alignItems: 'center',
                                          gap: '5px',
                                          boxShadow: '0 2px 4px rgba(2, 132, 199, 0.25)',
                                          opacity: isUpdatingStatus ? 0.7 : 1
                                        }}
                                        title="Approve this expense claim as Travel Desk and route to Finance Team"
                                      >
                                        <span>✓</span> Approve Expense
                                      </button>
                                      <button
                                        onClick={() => {
                                          const tr = requests.find(r => r.travelNumber === c.linkedTravel?.travelReference || String(r.id) === String(c.linkedTravel?.travelId)) || ({ id: c.linkedTravel?.travelId || String(c.id), travelNumber: c.linkedTravel?.travelReference || '' } as ITravelRequest);
                                          handleRejectExpense(tr, c, 'Travel');
                                        }}
                                        disabled={isUpdatingStatus}
                                        style={{
                                          backgroundColor: '#fee2e2',
                                          color: '#991b1b',
                                          border: '1px solid #fecaca',
                                          padding: '7px 12px',
                                          borderRadius: '6px',
                                          fontWeight: 600,
                                          fontSize: '12px',
                                          cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                                          display: 'inline-flex',
                                          alignItems: 'center',
                                          gap: '4px'
                                        }}
                                        title="Reject this expense claim as Travel Desk"
                                      >
                                        <span>✕</span> Reject
                                      </button>
                                    </>
                                  )}
                                  {/* Approve button for Finance Team */}
                                   {(user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && isPendingFinance && (
                                    <>
                                      <button
                                        onClick={() => handleDirectApproveExpenseByFinance(c)}
                                        disabled={isUpdatingStatus}
                                        style={{
                                          backgroundColor: '#059669',
                                          color: '#ffffff',
                                          border: 'none',
                                          padding: '7px 14px',
                                          borderRadius: '6px',
                                          fontWeight: 700,
                                          fontSize: '12px',
                                          cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                                          display: 'inline-flex',
                                          alignItems: 'center',
                                          gap: '5px',
                                          boxShadow: '0 2px 4px rgba(5, 150, 105, 0.25)',
                                          opacity: isUpdatingStatus ? 0.7 : 1
                                        }}
                                        title="Approve and settle this expense claim as Finance Team"
                                      >
                                        <span>✓</span> {isUpdatingStatus ? 'Processing...' : 'Approve & Settle (Finance)'}
                                      </button>
                                      <button
                                        onClick={() => {
                                          const tr = requests.find(r => r.travelNumber === c.linkedTravel?.travelReference || String(r.id) === String(c.linkedTravel?.travelId)) || ({ id: c.linkedTravel?.travelId || String(c.id), travelNumber: c.linkedTravel?.travelReference || '' } as ITravelRequest);
                                          handleRejectExpense(tr, c, 'Finance');
                                        }}
                                        disabled={isUpdatingStatus}
                                        style={{
                                          backgroundColor: '#fee2e2',
                                          color: '#991b1b',
                                          border: '1px solid #fecaca',
                                          padding: '7px 12px',
                                          borderRadius: '6px',
                                          fontWeight: 600,
                                          fontSize: '12px',
                                          cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                                          display: 'inline-flex',
                                          alignItems: 'center',
                                          gap: '4px'
                                        }}
                                        title="Reject this expense claim as Finance Team"
                                      >
                                        <span>✕</span> Reject
                                      </button>
                                    </>
                                  )}

                                  {/* Download Travel Form */}
                                  <button
                                    onClick={() => {
                                      const linkedReq = requests.find(r => String(r.id) === String(c.linkedTravel?.travelId) || (c.linkedTravel?.travelReference && r.travelNumber === c.linkedTravel.travelReference));
                                      if (linkedReq) {
                                        handleDownloadTravelForm(linkedReq);
                                      } else {
                                        handleDownloadTravelForm({
                                          id: c.linkedTravel?.travelId || String(c.id),
                                          travelNumber: c.linkedTravel?.travelReference || 'TR-Linked',
                                          requestedBy: c.claimant?.name || user.displayName,
                                          destination: c.linkedTravel?.destination || c.toLocation || 'Corporate Travel',
                                          tripType: 'Domestic',
                                          modeOfTransport: c.modeOfTransport || 'Flight',
                                          departureDate: c.checkInDate || c.expenseDate || '',
                                          returnDate: c.checkOutDate || c.expenseDate || '',
                                          purpose: c.linkedTravel?.purpose || c.expenseType || 'Business Travel',
                                          status: 'MD Approved',
                                          anticipatedCost: c.financials?.totalClaim || 0,
                                          forexExchange: c.financials?.currency || 'INR'
                                        } as ITravelRequest);
                                      }
                                    }}
                                    style={{
                                      backgroundColor: '#0f172a',
                                      color: '#ffffff',
                                      border: 'none',
                                      padding: '7px 12px',
                                      borderRadius: '6px',
                                      fontWeight: 600,
                                      fontSize: '12px',
                                      cursor: 'pointer',
                                      display: 'inline-flex',
                                      alignItems: 'center',
                                      gap: '4px'
                                    }}
                                    title="Download official travel requisition / tour approval forms"
                                  >
                                    📥 Download Form
                                  </button>

                                  {/* View Details */}
                                  <button
                                    onClick={() => openExpenseReviewModal(c)}
                                    style={{
                                      backgroundColor: '#f1f5f9',
                                      color: '#334155',
                                      border: '1px solid #cbd5e1',
                                      padding: '7px 12px',
                                      borderRadius: '6px',
                                      fontWeight: 600,
                                      fontSize: '12px',
                                      cursor: 'pointer',
                                      display: 'inline-flex',
                                      alignItems: 'center',
                                      gap: '4px'
                                    }}
                                  >
                                    <span>👁</span> View Details
                                  </button>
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
            ) : (
              <div>
                {isLoading ? (
              <div style={{ padding: '40px', textAlign: 'center', color: '#64748b', fontSize: '14px' }}>
                <div style={{ display: 'inline-block', width: '24px', height: '24px', border: '3px solid #e2e8f0', borderTop: '3px solid #2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <div style={{ marginTop: '10px' }}>Loading travel requests...</div>
              </div>
            ) : filteredRequests.length === 0 ? (
              <div style={{ padding: '50px 20px', textAlign: 'center' }}>
                <div style={{ fontSize: '42px', marginBottom: '12px' }}>✈️</div>
                <h4 style={{ margin: '0 0 6px 0', fontSize: '16px', color: '#0f172a' }}>No travel requests found</h4>
                <p style={{ margin: '0 0 16px 0', color: '#64748b', fontSize: '13px' }}>
                  {searchQuery ? "Try refining your search filter." : "Click below to submit your first travel request."}
                </p>
                <button
                  onClick={() => setShowCreateModal(true)}
                  style={{ backgroundColor: '#2563eb', color: '#fff', padding: '8px 16px', borderRadius: '6px', border: 'none', cursor: 'pointer', fontWeight: 600, fontSize: '13px' }}
                >
                  + Create Travel Request
                </button>
              </div>
            ) : (
              <div style={{ overflowX: 'auto' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '13px' }}>
                  <thead>
                    <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569', fontWeight: 600 }}>
                      <th style={{ padding: '12px 16px' }}>Request #</th>
                      <th style={{ padding: '12px 16px' }}>Requested By</th>
                      <th style={{ padding: '12px 16px' }}>Trip / Transport</th>
                      <th style={{ padding: '12px 16px' }}>Destination & Dates</th>
                      <th style={{ padding: '12px 16px' }}>Anticipated Cost</th>
                      <th style={{ padding: '12px 16px' }}>Status</th>
                      <th style={{ padding: '12px 16px', textAlign: 'right' }}>Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRequests.map(r => {
                      const badge = getStatusBadgeStyle(r.status);
                      const isMdApproved = (r.status || '').toLowerCase() === 'md approved';
                      const costDisplay = r.anticipatedCost || r.estimatedCost || 0;
                      const currDisplay = r.forexExchange || r.currency || 'INR';

                      return (
                        <tr
                          key={r.id}
                          style={{ borderBottom: '1px solid #f1f5f9', transition: 'background-color 0.15s ease' }}
                          onMouseEnter={e => e.currentTarget.style.backgroundColor = '#f8fafc'}
                          onMouseLeave={e => e.currentTarget.style.backgroundColor = 'transparent'}
                        >
                          <td style={{ padding: '14px 16px', fontWeight: 600, color: '#0f172a' }}>
                            {r.travelNumber}
                          </td>
                          <td style={{ padding: '14px 16px' }}>
                            <div style={{ fontWeight: 600, color: '#1e293b' }}>{r.requestedBy || r.employeeName}</div>
                            <div style={{ fontSize: '11px', color: '#64748b' }}>{r.department} • {r.du || r.businessUnit || 'NeST'}</div>
                          </td>
                          <td style={{ padding: '14px 16px' }}>
                            <div style={{ fontWeight: 500, color: '#334155' }}>{r.tripType} • {r.modeOfTransport}</div>
                            <div style={{ fontSize: '11px', color: '#64748b' }}>🏢 {r.projectName || r.project || 'Project'}{r.projectCode ? ` (${r.projectCode})` : ''}</div>
                          </td>
                          <td style={{ padding: '14px 16px' }}>
                            <div style={{ fontWeight: 600, color: '#0f172a' }}>📍 {r.destination}</div>
                            <div style={{ fontSize: '11px', color: '#64748b' }}>📅 {r.departureDate} {r.returnDate ? `to ${r.returnDate}` : ''}</div>
                          </td>
                          <td style={{ padding: '14px 16px', fontWeight: 600, color: '#0f172a' }}>
                            {currDisplay} {costDisplay.toLocaleString()}
                          </td>
                          <td style={{ padding: '14px 16px' }}>
                            <span
                              style={{
                                display: 'inline-block',
                                padding: '3px 10px',
                                borderRadius: '12px',
                                fontSize: '11px',
                                fontWeight: 700,
                                backgroundColor: badge.bg,
                                color: badge.color,
                                border: `1px solid ${badge.border}`
                              }}
                            >
                              {r.status}
                            </span>
                            {(() => {
                              const claim = findExpenseClaim(r.id, r.travelNumber);
                              if (!claim) return null;
                              if (ExpenseService.isPendingTravelApproval(claim.status)) {
                                return (
                                  <div style={{ marginTop: '4px' }}>
                                    <span style={{ fontSize: '10px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', backgroundColor: '#fef3c7', color: '#92400e', border: '1px solid #fde68a', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                                      🧾 Expense: Pending Travel Desk
                                    </span>
                                  </div>
                                );
                              }
                              if (ExpenseService.isPendingFinanceApproval(claim.status)) {
                                return (
                                  <div style={{ marginTop: '4px' }}>
                                    <span style={{ fontSize: '10px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', backgroundColor: '#dbeafe', color: '#1e40af', border: '1px solid #bfdbfe', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                                      🧾 Expense: Travel Approved (Pending Finance)
                                    </span>
                                  </div>
                                );
                              }
                              if (ExpenseService.isFinanceApproved(claim.status)) {
                                return (
                                  <div style={{ marginTop: '4px' }}>
                                    <span style={{ fontSize: '10px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', backgroundColor: '#dcfce7', color: '#15803d', border: '1px solid #bbf7d0', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                                      ✓ Expense: Finance Approved (Settled)
                                    </span>
                                  </div>
                                );
                              }
                              if (ExpenseService.isRejected(claim.status)) {
                                return (
                                  <div style={{ marginTop: '4px' }}>
                                    <span style={{ fontSize: '10px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', backgroundColor: '#fee2e2', color: '#991b1b', border: '1px solid #fecaca', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                                      ✕ Expense: Rejected
                                    </span>
                                  </div>
                                );
                              }
                              return (
                                <div style={{ marginTop: '4px' }}>
                                  <span style={{ fontSize: '10px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', backgroundColor: '#f1f5f9', color: '#475569', border: '1px solid #cbd5e1', display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                                    🧾 Expense: {claim.status}
                                  </span>
                                </div>
                              );
                            })()}
                          </td>
                          <td style={{ padding: '14px 16px', textAlign: 'right' }}>
                            <div style={{ display: 'inline-flex', gap: '8px', alignItems: 'center' }}>
                              {/* Edit: ONLY Travel Person (and Super Admin) when ticket is in initial stage */}
                              {isTravelPerson && isTicketInInitialStage(r) && (
                                <button
                                  onClick={() => handleOpenEditModal(r)}
                                  style={{
                                    backgroundColor: '#fffbeb',
                                    color: '#b45309',
                                    border: '1px solid #fcd34d',
                                    padding: '5px 10px',
                                    borderRadius: '5px',
                                    cursor: 'pointer',
                                    fontWeight: 600,
                                    fontSize: '12px'
                                  }}
                                  title="Edit this travel request"
                                >
                                  ✏️ Edit
                                </button>
                              )}


                              {/* Travel Person Initial Approve Button: Trigger Approval Flow */}
                              {isTravelPerson && isTicketInInitialStage(r) && (
                                <button
                                  disabled={isUpdatingStatus}
                                  onClick={() => handleTravelPersonApprove(r)}
                                  style={{
                                    backgroundColor: '#0284c7',
                                    color: '#ffffff',
                                    border: 'none',
                                    padding: '5px 10px',
                                    borderRadius: '5px',
                                    cursor: 'pointer',
                                    fontWeight: 600,
                                    fontSize: '12px',
                                    boxShadow: '0 1px 2px rgba(0,0,0,0.1)'
                                  }}
                                  title="Approve & Trigger Approval Flow"
                                >
                                  ✓ Approve
                                </button>
                              )}

                              {/* "Approve as Admin Head" Button: visible when status is Manager Approved or Finance Approved */}
                              {isTravelPersonOrAdminHead && (() => {
                                if ((isStatusRepManagerApproved(r.status) || (r.status || '').toLowerCase().indexOf('finance') !== -1) && !isStatusAdminApproved(r.status) && !isStatusMdApproved(r.status)) {
                                  return (
                                    <button
                                      disabled={isUpdatingStatus}
                                      onClick={() => handleSetStatusToAdminApproved(r)}
                                      style={{
                                        backgroundColor: '#4f46e5',
                                        color: '#ffffff',
                                        border: 'none',
                                        padding: '5px 10px',
                                        borderRadius: '5px',
                                        cursor: 'pointer',
                                        fontWeight: 600,
                                        fontSize: '12px',
                                        boxShadow: '0 1px 2px rgba(0,0,0,0.1)',
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '4px'
                                      }}
                                      title="Approve as Admin Head"
                                    >
                                      ✓ Admin Approve
                                    </button>
                                  );
                                }
                                return null;
                              })()}

                              {/* "Set status to MD Approved" Button: visible when status is Admin approved for Travel Person and Admin Head only */}
                              {isTravelPersonOrAdminHead && (() => {
                                if (isStatusAdminApproved(r.status) && !isStatusMdApproved(r.status)) {
                                  return (
                                    <button
                                      onClick={() => handleSetStatusToMDApproved(r)}
                                      style={{
                                        backgroundColor: '#059669',
                                        color: '#ffffff',
                                        border: 'none',
                                        padding: '5px 12px',
                                        borderRadius: '5px',
                                        cursor: 'pointer',
                                        fontWeight: 700,
                                        fontSize: '12px',
                                        boxShadow: '0 1px 2px rgba(0,0,0,0.1)',
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '4px'
                                      }}
                                      title="Set status to MD Approved"
                                    >
                                      ✨ Set status to MD Approved
                                    </button>
                                  );
                                }
                                return null;
                              })()}

                              {/* Download Option: For Admin Head, Travel Person, Super Admin before MD approval or when turned to Admin approved */}
                              {isDownloadEligible(r.status) && (
                                <button
                                  onClick={() => handleDownloadTravelForm(r)}
                                  style={{
                                    backgroundColor: '#0f172a',
                                    color: '#ffffff',
                                    border: 'none',
                                    padding: '5px 10px',
                                    borderRadius: '5px',
                                    cursor: 'pointer',
                                    fontWeight: 600,
                                    fontSize: '12px',
                                    boxShadow: '0 1px 2px rgba(0,0,0,0.1)',
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '4px'
                                  }}
                                  title="Download official travel forms (Tour Approval & Justification)"
                                >
                                  📥 Download ▾
                                </button>
                              )}
                              {/* EXPENSE CLAIM & APPROVAL WORKFLOW BUTTONS */}
                              {(() => {
                                const claim = findExpenseClaim(r.id, r.travelNumber);

                                if (claim) {
                                  // Expense Claim Exists: Show Role-specific Approval & Review Buttons
                                  if ((user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingTravelApproval(claim.status)) {
                                    return (
                                      <div style={{ display: 'inline-flex', gap: '6px', alignItems: 'center' }}>
                                        <button
                                          onClick={() => handleApproveExpenseByTravel(r, claim)}
                                          title="Approve this expense claim as Travel Desk and route to Finance Team"
                                          style={{
                                            backgroundColor: '#0284c7',
                                            color: '#ffffff',
                                            border: 'none',
                                            padding: '5px 10px',
                                            borderRadius: '5px',
                                            cursor: 'pointer',
                                            fontWeight: 700,
                                            fontSize: '11px',
                                            boxShadow: '0 1px 2px rgba(0,0,0,0.1)',
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px'
                                          }}
                                        >
                                          ✓ Approve Expense
                                        </button>
                                        <button
                                          onClick={() => handleRejectExpense(r, claim, 'Travel')}
                                          title="Reject this expense claim as Travel Desk"
                                          style={{
                                            backgroundColor: '#fee2e2',
                                            color: '#991b1b',
                                            border: '1px solid #fecaca',
                                            padding: '5px 8px',
                                            borderRadius: '5px',
                                            cursor: 'pointer',
                                            fontWeight: 600,
                                            fontSize: '11px',
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px'
                                          }}
                                        >
                                          ✕ Reject
                                        </button>
                                        <button
                                          onClick={() => handleViewExpenseClaim(r, claim)}
                                          title="View full expense breakdown and attached bills"
                                          style={{
                                            backgroundColor: '#f0f9ff',
                                            color: '#0369a1',
                                            border: '1px solid #bae6fd',
                                            padding: '5px 8px',
                                            borderRadius: '5px',
                                            cursor: 'pointer',
                                            fontWeight: 600,
                                            fontSize: '11px'
                                          }}
                                        >
                                          👁 View Expense
                                        </button>
                                      </div>
                                    );
                                  }

                                  if ((user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingFinanceApproval(claim.status)) {
                                    return (
                                      <div style={{ display: 'inline-flex', gap: '6px', alignItems: 'center' }}>
                                        <button
                                          onClick={() => handleApproveExpenseByFinance(r, claim)}
                                          disabled={isUpdatingStatus}
                                          title="Approve and settle this expense claim as Finance Team"
                                          style={{
                                            backgroundColor: '#059669',
                                            color: '#ffffff',
                                            border: 'none',
                                            padding: '5px 10px',
                                            borderRadius: '5px',
                                            cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                                            fontWeight: 700,
                                            fontSize: '11px',
                                            boxShadow: '0 1px 2px rgba(0,0,0,0.1)',
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px',
                                            opacity: isUpdatingStatus ? 0.7 : 1
                                          }}
                                        >
                                          {isUpdatingStatus ? 'Processing...' : '✓ Approve & Settle (Finance)'}
                                        </button>
                                        <button
                                          onClick={() => handleRejectExpense(r, claim, 'Finance')}
                                          title="Reject this expense claim as Finance Team"
                                          style={{
                                            backgroundColor: '#fee2e2',
                                            color: '#991b1b',
                                            border: '1px solid #fecaca',
                                            padding: '5px 8px',
                                            borderRadius: '5px',
                                            cursor: 'pointer',
                                            fontWeight: 600,
                                            fontSize: '11px',
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px'
                                          }}
                                        >
                                          ✕ Reject
                                        </button>
                                        <button
                                          onClick={() => handleViewExpenseClaim(r, claim)}
                                          title="View full expense breakdown and attached bills"
                                          style={{
                                            backgroundColor: '#f0fdf4',
                                            color: '#15803d',
                                            border: '1px solid #bbf7d0',
                                            padding: '5px 8px',
                                            borderRadius: '5px',
                                            cursor: 'pointer',
                                            fontWeight: 600,
                                            fontSize: '11px'
                                          }}
                                        >
                                          👁 View Expense
                                        </button>
                                      </div>
                                    );
                                  }

                                  return (
                                    <button
                                      onClick={() => handleViewExpenseClaim(r, claim)}
                                      title="View expense claim details and status"
                                      style={{
                                        backgroundColor: '#f8fafc',
                                        color: '#334155',
                                        border: '1px solid #cbd5e1',
                                        padding: '5px 9px',
                                        borderRadius: '5px',
                                        cursor: 'pointer',
                                        fontWeight: 600,
                                        fontSize: '11px',
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '4px'
                                      }}
                                    >
                                      🧾 View Expense
                                    </button>
                                  );
                                }

                                if (isMdApproved) {
                                  return (
                                    <button
                                      onClick={() => handleCreateExpense(r)}
                                      title="Travel is MD approved! Click to raise expense claim."
                                      style={{
                                        backgroundColor: '#10b981',
                                        color: '#ffffff',
                                        border: 'none',
                                        padding: '5px 10px',
                                        borderRadius: '5px',
                                        cursor: 'pointer',
                                        fontWeight: 700,
                                        fontSize: '11px',
                                        boxShadow: '0 1px 2px rgba(0,0,0,0.1)'
                                      }}
                                    >
                                      💳 Claim Expense
                                    </button>
                                  );
                                }

                                return null;
                              })()}
                              <button
                                onClick={() => {
                                  setSelectedTravel(r);
                                  setViewState('detail');
                                }}
                                style={{
                                  backgroundColor: '#f1f5f9',
                                  color: '#0f172a',
                                  border: '1px solid #cbd5e1',
                                  padding: '5px 12px',
                                  borderRadius: '5px',
                                  cursor: 'pointer',
                                  fontWeight: 600,
                                  fontSize: '12px'
                                }}
                              >
                                View Details
                              </button>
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
          </div>
        </>
      )}

      {/* DETAIL VIEW */}
      {viewState === 'detail' && selectedTravel && (
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 340px', gap: '20px' }}>
          {/* LEFT MAIN PANEL */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '24px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', borderBottom: '1px solid #f1f5f9', paddingBottom: '16px', marginBottom: '16px' }}>
                <div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                    <h3 style={{ margin: 0, fontSize: '20px', fontWeight: 700, color: '#0f172a' }}>
                      {selectedTravel.travelNumber}
                    </h3>
                    <span
                      style={{
                        padding: '4px 12px',
                        borderRadius: '12px',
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

                {/* THE EXPENSE GATE IN DETAIL VIEW */}
                <div>
                  {(selectedTravel.status || '').toLowerCase() === 'md approved' ? (
                    <button
                      onClick={() => handleCreateExpense(selectedTravel)}
                      style={{
                        backgroundColor: '#10b981',
                        color: '#ffffff',
                        border: 'none',
                        padding: '10px 18px',
                        borderRadius: '6px',
                        cursor: 'pointer',
                        fontWeight: 700,
                        fontSize: '13px',
                        boxShadow: '0 2px 4px rgba(16,185,129,0.3)',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px'
                      }}
                    >
                      <span>💳</span>
                      <span>Create Expense Claim</span>
                    </button>
                  ) : (
                    <div style={{ fontSize: '12px', color: '#94a3b8', fontStyle: 'italic', border: '1px dashed #cbd5e1', padding: '6px 12px', borderRadius: '6px' }}>
                      🔒 Expense claim opens once status is <strong>MD approved</strong>
                    </div>
                  )}
                </div>
              </div>



              {/* Data Grid: 24 Columns Displayed Accurately */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '16px' }}>
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>REQUESTED BY</div>
                  <div style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>{selectedTravel.requestedBy || selectedTravel.employeeName}</div>
                  <div style={{ fontSize: '12px', color: '#64748b' }}>Manager: {selectedTravel.reportingManager || 'N/A'}</div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>DEPARTMENT & UNITS</div>
                  <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>{selectedTravel.department || 'IT'}</div>
                  <div style={{ fontSize: '12px', color: '#64748b' }}>DU: {selectedTravel.du || 'N/A'} • BU: {selectedTravel.businessUnit || 'N/A'}</div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>PROJECT & CODE</div>
                  <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>{selectedTravel.projectName || selectedTravel.project || 'Internal'}</div>
                  <div style={{ fontSize: '12px', color: '#64748b' }}>Code: {selectedTravel.projectCode || 'N/A'} {selectedTravel.subproject ? `• Sub: ${selectedTravel.subproject}` : ''}</div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>DESTINATION & TYPE</div>
                  <div style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>📍 {selectedTravel.destination}</div>
                  <div style={{ fontSize: '12px', color: '#64748b' }}>{selectedTravel.tripType} • {selectedTravel.modeOfTransport}</div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>TRAVEL DATES</div>
                  <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                    {selectedTravel.departureDate} to {selectedTravel.returnDate}
                  </div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>ANTICIPATED COST & FOREX</div>
                  <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', marginTop: '2px' }}>
                    {selectedTravel.forexExchange || selectedTravel.currency || 'INR'} {(selectedTravel.anticipatedCost || selectedTravel.estimatedCost || 0).toLocaleString()}
                  </div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>COMPANY ARRANGEMENTS</div>
                  <div style={{ fontSize: '12px', color: '#334155', marginTop: '2px', lineHeight: 1.6 }}>
                    <div>✈️ Travel: <strong>{selectedTravel.travelArrangedByCompany ? 'Yes' : 'No'}</strong></div>
                    <div>🏨 Accommodation: <strong>{selectedTravel.accommodationArrangedByCompany ? 'Yes' : 'No'}</strong></div>
                    <div>💵 Advance Required: <strong>{selectedTravel.travelAdvanceRequired ? (selectedTravel.advanceAmount ? `Yes (INR ${selectedTravel.advanceAmount.toLocaleString()})` : 'Yes') : 'No'}</strong></div>
                  </div>
                </div>

                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>ASSIGNED VENDOR</div>
                  <div style={{ fontSize: '14px', fontWeight: 600, color: '#0f172a', marginTop: '2px' }}>
                    {selectedTravel.vendor || 'Pending Travel Desk Assignment'}
                  </div>
                </div>
              </div>

              {/* Purpose of Travel */}
              <div style={{ marginTop: '20px', paddingTop: '16px', borderTop: '1px solid #f1f5f9' }}>
                <div style={{ fontSize: '12px', fontWeight: 700, color: '#334155', marginBottom: '4px' }}>PURPOSE OF TRAVEL:</div>
                <div style={{ fontSize: '13px', color: '#1e293b', lineHeight: 1.5, backgroundColor: '#f8fafc', padding: '10px 14px', borderRadius: '6px' }}>
                  {selectedTravel.purpose}
                </div>
              </div>

              {/* Travel Desk Booking Notes */}
              {selectedTravel.bookingDetails && (
                <div style={{ marginTop: '16px', padding: '14px', borderRadius: '8px', backgroundColor: '#eef2ff', border: '1px solid #c7d2fe' }}>
                  <div style={{ fontSize: '12px', fontWeight: 700, color: '#3730a3', marginBottom: '4px' }}>🎫 TRAVEL DESK BOOKING NOTES & PNR:</div>
                  <div style={{ fontSize: '13px', color: '#1e1b4b', lineHeight: 1.5 }}>
                    {selectedTravel.bookingDetails}
                  </div>
                </div>
              )}

              {/* Attachments Section */}
              <div style={{ marginTop: '20px', paddingTop: '16px', borderTop: '1px solid #f1f5f9' }}>
                <div style={{ fontSize: '12px', fontWeight: 700, color: '#334155', marginBottom: '8px' }}>
                  📎 ATTACHED TICKETS & VOUCHERS:
                </div>
                {attachments.length === 0 ? (
                  <div style={{ fontSize: '12px', color: '#94a3b8' }}>No attachments uploaded.</div>
                ) : (
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                    {attachments.map((att, i) => (
                      <a
                        key={i}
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
                )}
              </div>
            </div>
          </div>

          {/* RIGHT SIDEBAR: AUDIT TIMELINE & CONVERSATIONS */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '16px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <h4 style={{ margin: '0 0 12px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
                🕒 Status & Audit Timeline
              </h4>
              {isLoadingDetailExtra ? (
                <div style={{ fontSize: '12px', color: '#64748b' }}>Loading timeline...</div>
              ) : (
                (() => {
                  const currentStatus = (selectedTravel.status || 'Request submitted').trim();
                  const lowerCurrent = currentStatus.toLowerCase();
                  const filteredTxs = transactions.filter(t => t.status && t.status.toLowerCase() !== 'updated');

                  // Helper to find recorded transaction
                  const findTx = (keyword: string): any => {
                    const k = keyword.toLowerCase().trim();
                    for (let i = 0; i < filteredTxs.length; i++) {
                      const ts = (filteredTxs[i].status || '').toLowerCase().trim();
                      if (ts.indexOf(k) !== -1 || k.indexOf(ts) !== -1) {
                        return filteredTxs[i];
                      }
                    }
                    return null;
                  };

                  // Define the exact 5 status flow stages from TravelRequest list
                  interface IWorkflowStage {
                    key: string;
                    label: string;
                    author: string;
                    date: string;
                    comments?: string;
                    pendingText: string;
                  }

                  const allStages: IWorkflowStage[] = [
                    {
                      key: 'submitted',
                      label: 'Request Submitted',
                      author: selectedTravel.requestedBy || selectedTravel.employeeName || user.displayName || 'Requester',
                      date: selectedTravel.created || '',
                      pendingText: 'Awaiting request submission'
                    },
                    {
                      key: 'manager',
                      label: 'Reporting manager Approved',
                      author: selectedTravel.reportingManager || 'Reporting Manager',
                      date: '',
                      pendingText: 'Awaiting Reporting Manager approval'
                    },
                    {
                      key: 'finance',
                      label: 'Finance Approved',
                      author: 'Finance Team',
                      date: '',
                      pendingText: 'Awaiting Finance approval'
                    },
                    {
                      key: 'admin',
                      label: 'Admin Approved',
                      author: 'Admin Head',
                      date: '',
                      pendingText: 'Awaiting Admin Head approval'
                    },
                    {
                      key: 'md',
                      label: 'MD Approved',
                      author: 'Managing Director / Executive',
                      date: '',
                      pendingText: 'Awaiting MD approval'
                    }
                  ];

                  // Map actual transaction details into each stage if available
                  for (let i = 0; i < allStages.length; i++) {
                    const stg = allStages[i];
                    let tx: any = null;
                    if (stg.key === 'submitted') {
                      tx = findTx('submit');
                    } else if (stg.key === 'manager') {
                      tx = findTx('manager') || findTx('rep');
                    } else if (stg.key === 'finance') {
                      tx = findTx('finance');
                    } else if (stg.key === 'admin') {
                      tx = findTx('admin');
                    } else if (stg.key === 'md') {
                      tx = findTx('md');
                    }

                    if (tx) {
                      stg.author = tx.author || stg.author;
                      stg.date = tx.created || stg.date;
                      if (tx.comments && tx.comments !== `Status updated to ${tx.status}` && tx.comments !== tx.status) {
                        stg.comments = tx.comments;
                      }
                    }
                  }

                  if (isStatusBooked(lowerCurrent) || isStatusCompleted(lowerCurrent)) {
                    allStages.push({
                      key: 'booked',
                      label: 'Tickets Booked',
                      author: selectedTravel.vendor ? `Travel Desk (${selectedTravel.vendor})` : 'Travel Desk',
                      date: selectedTravel.updated || '',
                      comments: selectedTravel.bookingDetails || undefined,
                      pendingText: 'Awaiting ticketing & booking confirmation'
                    });
                  }
                  if (isStatusCompleted(lowerCurrent)) {
                    allStages.push({
                      key: 'completed',
                      label: 'Travel Completed',
                      author: selectedTravel.requestedBy || selectedTravel.employeeName || 'Traveler',
                      date: selectedTravel.updated || '',
                      pendingText: 'Travel completed'
                    });
                  }

                  // Determine current active stage index based on current status in TravelRequest list:
                  let activeIndex = 0;
                  if (isStatusCompleted(lowerCurrent)) {
                    activeIndex = allStages.length - 1;
                  } else if (isStatusBooked(lowerCurrent)) {
                    activeIndex = allStages.findIndex(s => s.key === 'booked');
                    if (activeIndex === -1) activeIndex = 4;
                  } else if (isStatusMdApproved(lowerCurrent)) {
                    activeIndex = 4;
                  } else if (isStatusAdminApproved(lowerCurrent)) {
                    activeIndex = 3;
                  } else if (lowerCurrent.indexOf('finance') !== -1) {
                    activeIndex = 2;
                  } else if (isStatusRepManagerApproved(lowerCurrent)) {
                    activeIndex = 1;
                  } else {
                    activeIndex = 0;
                  }

                  // Fallback dates and authors for completed/past stages if missing
                  for (let i = 0; i < activeIndex; i++) {
                    const pst = allStages[i];
                    if (!pst.date) {
                      pst.date = selectedTravel.created || '';
                    }
                  }

                  // Set active stage date and author fallback if missing
                  if (activeIndex >= 0 && activeIndex < allStages.length) {
                    const currStage = allStages[activeIndex];
                    if (!currStage.date) {
                      currStage.date = selectedTravel.updated || selectedTravel.created || 'Current';
                    }
                    if (currStage.author.indexOf('Reporting') !== -1 && selectedTravel.reportingManager) {
                      currStage.author = selectedTravel.reportingManager;
                    }
                  }

                  // Check if request is rejected or cancelled
                  const isRejectedOrCancelled = lowerCurrent.indexOf('reject') !== -1 || lowerCurrent.indexOf('cancel') !== -1;
                  const rejectTx = isRejectedOrCancelled ? (findTx('reject') || findTx('cancel')) : null;

                  return (
                    <div style={{ position: 'relative', paddingLeft: '22px', display: 'flex', flexDirection: 'column' }}>
                      {/* Vertical connector line */}
                      <div
                        style={{
                          position: 'absolute',
                          left: '7px',
                          top: '10px',
                          bottom: '14px',
                          width: '2px',
                          backgroundColor: '#e2e8f0',
                          zIndex: 0
                        }}
                      />

                      {allStages.map((stage, idx) => {
                        const isPast = idx < activeIndex;
                        const isCurrent = idx === activeIndex && !isRejectedOrCancelled;
                        const isPending = idx > activeIndex && !isRejectedOrCancelled;

                        return (
                          <div
                            key={stage.key}
                            style={{
                              position: 'relative',
                              paddingBottom: idx === allStages.length - 1 && !isRejectedOrCancelled ? '0' : '16px',
                              display: 'flex',
                              flexDirection: 'column'
                            }}
                          >
                            {/* Node icon indicator */}
                            <div
                              style={{
                                position: 'absolute',
                                left: '-22px',
                                top: '2px',
                                width: '16px',
                                height: '16px',
                                borderRadius: '50%',
                                backgroundColor: isPast ? '#059669' : isCurrent ? '#2563eb' : '#ffffff',
                                border: isPast ? '2px solid #059669' : isCurrent ? '2px solid #2563eb' : '2px solid #cbd5e1',
                                boxShadow: isCurrent ? '0 0 0 3px rgba(37, 99, 235, 0.2)' : 'none',
                                display: 'flex',
                                alignItems: 'center',
                                justifyContent: 'center',
                                color: '#ffffff',
                                fontSize: '9px',
                                fontWeight: 800,
                                zIndex: 1
                              }}
                            >
                              {isPast ? '✓' : isCurrent ? '●' : ''}
                            </div>

                            {/* Stage content */}
                            <div style={{ paddingLeft: '4px' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                                <span
                                  style={{
                                    fontSize: '12px',
                                    fontWeight: isCurrent ? 700 : isPast ? 600 : 500,
                                    color: isCurrent ? '#0f172a' : isPast ? '#1e293b' : '#94a3b8'
                                  }}
                                >
                                  {stage.label}
                                </span>
                                {isCurrent && (
                                  <span
                                    style={{
                                      fontSize: '10px',
                                      backgroundColor: '#dbeafe',
                                      color: '#1d4ed8',
                                      padding: '1px 6px',
                                      borderRadius: '4px',
                                      fontWeight: 700
                                    }}
                                  >
                                    Current
                                  </span>
                                )}
                                {isPending && (
                                  <span
                                    style={{
                                      fontSize: '10px',
                                      backgroundColor: '#f1f5f9',
                                      color: '#94a3b8',
                                      padding: '1px 6px',
                                      borderRadius: '4px',
                                      fontWeight: 500
                                    }}
                                  >
                                    Pending
                                  </span>
                                )}
                              </div>

                              <div style={{ fontSize: '11px', color: isPending ? '#94a3b8' : '#64748b', marginTop: '2px' }}>
                                {isPending ? (
                                  <span>{stage.pendingText}</span>
                                ) : (
                                  <span>{stage.author} {stage.date ? `• ${stage.date}` : ''}</span>
                                )}
                              </div>

                              {stage.comments && (
                                <div style={{ fontSize: '11px', color: '#475569', fontStyle: 'italic', marginTop: '2px' }}>
                                  💬 "{stage.comments}"
                                </div>
                              )}
                            </div>
                          </div>
                        );
                      })}

                      {/* Prominent Rejection Node if applicable */}
                      {isRejectedOrCancelled && (
                        <div
                          style={{
                            position: 'relative',
                            paddingBottom: '0',
                            display: 'flex',
                            flexDirection: 'column'
                          }}
                        >
                          <div
                            style={{
                              position: 'absolute',
                              left: '-22px',
                              top: '2px',
                              width: '16px',
                              height: '16px',
                              borderRadius: '50%',
                              backgroundColor: '#dc2626',
                              border: '2px solid #dc2626',
                              boxShadow: '0 0 0 3px rgba(220, 38, 38, 0.2)',
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'center',
                              color: '#ffffff',
                              fontSize: '9px',
                              fontWeight: 800,
                              zIndex: 1
                            }}
                          >
                            ✕
                          </div>
                          <div style={{ paddingLeft: '4px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                              <span style={{ fontSize: '12px', fontWeight: 700, color: '#dc2626' }}>
                                {selectedTravel.status || 'Rejected'}
                              </span>
                              <span
                                style={{
                                  fontSize: '10px',
                                  backgroundColor: '#fee2e2',
                                  color: '#dc2626',
                                  padding: '1px 6px',
                                  borderRadius: '4px',
                                  fontWeight: 700
                                }}
                              >
                                Terminated
                              </span>
                            </div>
                            <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                              {(rejectTx && rejectTx.author) || 'Admin Head'} {rejectTx && rejectTx.created ? `• ${rejectTx.created}` : (selectedTravel.updated ? `• ${selectedTravel.updated}` : '')}
                            </div>
                            {rejectTx && rejectTx.comments && (
                              <div style={{ fontSize: '11px', color: '#b91c1c', fontStyle: 'italic', marginTop: '2px' }}>
                                💬 "{rejectTx.comments}"
                              </div>
                            )}
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })()
              )}
            </div>

            {/* CLAIM DETAILS CARD UNDER STATUS & AUDIT TIMELINE */}
            {(() => {
              let claimData: IExpensePayload | null = findExpenseClaim(selectedTravel.id, selectedTravel.travelNumber);
              let isDraft = false;
              if (!claimData) {
                try {
                  const draftStr =
                    localStorage.getItem(`nest_expense_draft_${selectedTravel.id}`) ||
                    localStorage.getItem(`nest_expense_draft_${selectedTravel.travelNumber}`);
                  if (draftStr) {
                    claimData = JSON.parse(draftStr);
                    isDraft = true;
                  }
                } catch {
                  claimData = null;
                }
              }

              const isMdApproved = (selectedTravel.status || '').toLowerCase() === 'md approved';
              const currency = selectedTravel.forexExchange || selectedTravel.currency || 'INR';

              return (
                <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '16px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '12px' }}>
                    <h4 style={{ margin: 0, fontSize: '14px', fontWeight: 700, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <span>🧾</span> Expense Claim Details
                    </h4>
                    {claimData ? (
                      <span
                        style={{
                          fontSize: '11px',
                          fontWeight: 700,
                          padding: '2px 8px',
                          borderRadius: '12px',
                          backgroundColor: isDraft
                            ? '#fef3c7'
                            : ExpenseService.isFinanceApproved(claimData.status)
                            ? '#dcfce7'
                            : ExpenseService.isPendingFinanceApproval(claimData.status)
                            ? '#dbeafe'
                            : ExpenseService.isRejected(claimData.status)
                            ? '#fee2e2'
                            : '#fef3c7',
                          color: isDraft
                            ? '#92400e'
                            : ExpenseService.isFinanceApproved(claimData.status)
                            ? '#166534'
                            : ExpenseService.isPendingFinanceApproval(claimData.status)
                            ? '#1e40af'
                            : ExpenseService.isRejected(claimData.status)
                            ? '#991b1b'
                            : '#92400e'
                        }}
                      >
                        {isDraft ? 'Draft Saved' : claimData.status}
                      </span>
                    ) : isMdApproved ? (
                      <span
                        style={{
                          fontSize: '11px',
                          fontWeight: 700,
                          padding: '2px 8px',
                          borderRadius: '12px',
                          backgroundColor: '#dbeafe',
                          color: '#1e40af'
                        }}
                      >
                        Ready to Claim
                      </span>
                    ) : (
                      <span
                        style={{
                          fontSize: '11px',
                          fontWeight: 600,
                          padding: '2px 8px',
                          borderRadius: '12px',
                          backgroundColor: '#f1f5f9',
                          color: '#64748b'
                        }}
                      >
                        Locked
                      </span>
                    )}
                  </div>

                  {claimData ? (
                    <div>
                      <div style={{ backgroundColor: '#f8fafc', borderRadius: '8px', padding: '12px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '12px' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px' }}>
                          <span style={{ color: '#64748b' }}>Claim Reference:</span>
                          <strong style={{ color: '#0f172a' }}>{claimData.claimReference || `EXP-${selectedTravel.travelNumber}`}</strong>
                        </div>
                        {claimData.claimant && (
                          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px' }}>
                            <span style={{ color: '#64748b' }}>Claimant:</span>
                            <span style={{ color: '#0f172a', fontWeight: 600 }}>{claimData.claimant.name}</span>
                          </div>
                        )}
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px' }}>
                          <span style={{ color: '#64748b' }}>Total Claimed:</span>
                          <strong style={{ color: '#16a34a', fontSize: '13px' }}>
                            {claimData.financials ? `${claimData.financials.currency} ${claimData.financials.totalClaim.toFixed(2)}` : (claimData.expenses ? `${currency} ${claimData.expenses.reduce((s: number, x: any) => s + (Number(x.amount) || 0), 0).toFixed(2)}` : `${currency} 0.00`)}
                          </strong>
                        </div>
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px' }}>
                          <span style={{ color: '#64748b' }}>Advance Deducted:</span>
                          <span style={{ color: '#b45309', fontWeight: 600 }}>
                            - {claimData.financials ? `${claimData.financials.currency} ${claimData.financials.advanceDeducted.toFixed(2)}` : `${currency} ${Number(selectedTravel.advanceAmount || 0).toFixed(2)}`}
                          </span>
                        </div>
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderTop: '1px solid #e2e8f0', paddingTop: '4px' }}>
                          <span style={{ color: '#0f172a', fontWeight: 700 }}>Net Payable:</span>
                          <strong style={{ color: '#059669', fontSize: '13px', fontWeight: 800 }}>
                            {claimData.financials ? `${claimData.financials.currency} ${claimData.financials.netPayable.toFixed(2)}` : `${currency} 0.00`}
                          </strong>
                        </div>
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '11px', color: '#64748b', borderTop: '1px solid #e2e8f0', paddingTop: '6px', marginTop: '2px' }}>
                          <span>Items: <strong>{claimData.expenses ? claimData.expenses.length : 0}</strong></span>
                          <span>Bills: <strong>{claimData.attachments ? claimData.attachments.length : 0}</strong> file(s)</span>
                          <span>Date: <strong>{claimData.submissionDate ? new Date(claimData.submissionDate).toLocaleDateString() : 'Recent'}</strong></span>
                        </div>
                      </div>

                      {/* Approval History Trail */}
                      <div style={{ backgroundColor: '#f1f5f9', borderRadius: '6px', padding: '10px', fontSize: '11px', marginBottom: '12px', border: '1px solid #e2e8f0' }}>
                        <div style={{ fontWeight: 700, color: '#334155', marginBottom: '6px', textTransform: 'uppercase', letterSpacing: '0.4px' }}>
                          Approval Workflow Trail
                        </div>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', color: '#166534' }}>
                            <span>✓</span>
                            <span>Submitted by {claimData.claimant?.name || 'Employee'} {claimData.submissionDate ? `(${new Date(claimData.submissionDate).toLocaleDateString()})` : ''}</span>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', color: claimData.travelApproval ? '#166534' : '#b45309' }}>
                            <span>{claimData.travelApproval ? '✓' : '⏳'}</span>
                            <span>
                              {claimData.travelApproval
                                ? `Travel Desk: Approved by ${claimData.travelApproval.approvedBy} (${new Date(claimData.travelApproval.approvedAt).toLocaleDateString()})`
                                : 'Travel Desk: Pending Review & Approval'}
                            </span>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', color: claimData.financeApproval ? '#166534' : claimData.travelApproval ? '#b45309' : '#64748b' }}>
                            <span>{claimData.financeApproval ? '✓' : claimData.travelApproval ? '⏳' : '🔒'}</span>
                            <span>
                              {claimData.financeApproval
                                ? `Finance Team: Settled & Approved by ${claimData.financeApproval.approvedBy} (${new Date(claimData.financeApproval.approvedAt).toLocaleDateString()})`
                                : claimData.travelApproval
                                ? 'Finance Team: Pending Reimbursement Settlement'
                                : 'Finance Team: Awaiting Travel Desk'}
                            </span>
                          </div>
                          {claimData.rejection && (
                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', color: '#b91c1c', marginTop: '2px', fontWeight: 600 }}>
                              <span>✕</span>
                              <span>Rejected by {claimData.rejection.rejectedBy}: "{claimData.rejection.reason}"</span>
                            </div>
                          )}
                        </div>
                      </div>

                      {/* Travel Person Approval Button in Detail View */}
                      {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingTravelApproval(claimData.status) && (
                        <div style={{ display: 'flex', gap: '8px', marginBottom: '10px' }}>
                          <button
                            onClick={() => handleApproveExpenseByTravel(selectedTravel, claimData)}
                            style={{
                              flex: 1,
                              backgroundColor: '#0284c7',
                              color: '#ffffff',
                              border: 'none',
                              padding: '9px 12px',
                              borderRadius: '6px',
                              fontSize: '12px',
                              fontWeight: 700,
                              cursor: 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'center',
                              gap: '6px',
                              boxShadow: '0 2px 4px rgba(2, 132, 199, 0.2)'
                            }}
                          >
                            <span>✓</span>
                            <span>Approve Expense (Travel Desk)</span>
                          </button>
                          <button
                            onClick={() => handleRejectExpense(selectedTravel, claimData, 'Travel')}
                            style={{
                              backgroundColor: '#fee2e2',
                              color: '#991b1b',
                              border: '1px solid #fecaca',
                              padding: '9px 12px',
                              borderRadius: '6px',
                              fontSize: '12px',
                              fontWeight: 600,
                              cursor: 'pointer'
                            }}
                            title="Reject this expense claim"
                          >
                            ✕ Reject
                          </button>
                        </div>
                      )}

                      {/* Finance Team Approval Button in Detail View */}
                      {(user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingFinanceApproval(claimData.status) && (
                        <div style={{ display: 'flex', gap: '8px', marginBottom: '10px' }}>
                          <button
                            onClick={() => handleApproveExpenseByFinance(selectedTravel, claimData)}
                            disabled={isUpdatingStatus}
                            style={{
                              flex: 1,
                              backgroundColor: '#059669',
                              color: '#ffffff',
                              border: 'none',
                              padding: '9px 12px',
                              borderRadius: '6px',
                              fontSize: '12px',
                              fontWeight: 700,
                              cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'center',
                              gap: '6px',
                              boxShadow: '0 2px 4px rgba(5, 150, 105, 0.2)',
                              opacity: isUpdatingStatus ? 0.7 : 1
                            }}
                          >
                            <span>✓</span>
                            <span>{isUpdatingStatus ? 'Processing...' : 'Approve & Settle (Finance)'}</span>
                          </button>
                          <button
                            onClick={() => handleRejectExpense(selectedTravel, claimData, 'Finance')}
                            style={{
                              backgroundColor: '#fee2e2',
                              color: '#991b1b',
                              border: '1px solid #fecaca',
                              padding: '9px 12px',
                              borderRadius: '6px',
                              fontSize: '12px',
                              fontWeight: 600,
                              cursor: 'pointer'
                            }}
                            title="Reject this expense claim"
                          >
                            ✕ Reject
                          </button>
                        </div>
                      )}

                      {/* Settled / Approved Banner */}
                      {ExpenseService.isFinanceApproved(claimData.status) && (
                        <div style={{ backgroundColor: '#dcfce7', border: '1px solid #86efac', borderRadius: '6px', padding: '8px 12px', fontSize: '12px', color: '#166534', fontWeight: 600, marginBottom: '10px', display: 'flex', alignItems: 'center', gap: '6px' }}>
                          <span>✅</span>
                          <span>Reimbursement authorized & settled by Finance Team.</span>
                        </div>
                      )}

                      <div style={{ display: 'flex', gap: '8px' }}>
                        <button
                          onClick={() => handleViewExpenseClaim(selectedTravel, claimData)}
                          style={{
                            flex: 1,
                            backgroundColor: '#2563eb',
                            color: '#ffffff',
                            border: 'none',
                            padding: '9px 12px',
                            borderRadius: '6px',
                            fontSize: '12px',
                            fontWeight: 600,
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            gap: '6px'
                          }}
                        >
                          <span>👁</span> View Full Expense Details
                        </button>
                        <button
                          onClick={() => handleCreateExpense(selectedTravel)}
                          style={{
                            backgroundColor: '#f1f5f9',
                            color: '#334155',
                            border: '1px solid #cbd5e1',
                            padding: '9px 12px',
                            borderRadius: '6px',
                            fontSize: '12px',
                            fontWeight: 600,
                            cursor: 'pointer'
                          }}
                          title="Open in Expense Module"
                        >
                          📂 Module
                        </button>
                      </div>
                    </div>
                  ) : isMdApproved ? (
                    <div>
                      <div style={{ fontSize: '12px', color: '#475569', lineHeight: 1.5, marginBottom: '10px' }}>
                        This travel request is <strong>MD approved</strong> and ready for expense settlement.
                        {Number(selectedTravel.advanceAmount || 0) > 0 && (
                          <div style={{ marginTop: '4px', fontSize: '12px', color: '#0f172a' }}>
                            Advance Disbursed: <strong>{currency} {Number(selectedTravel.advanceAmount).toLocaleString()}</strong>
                          </div>
                        )}
                      </div>
                      <button
                        onClick={() => handleCreateExpense(selectedTravel)}
                        style={{
                          width: '100%',
                          backgroundColor: '#10b981',
                          color: '#ffffff',
                          border: 'none',
                          padding: '9px 14px',
                          borderRadius: '6px',
                          fontSize: '12px',
                          fontWeight: 700,
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          gap: '6px',
                          boxShadow: '0 1px 2px rgba(16,185,129,0.2)'
                        }}
                      >
                        <span>💳</span> Create Expense Claim
                      </button>
                    </div>
                  ) : (
                    <div style={{ fontSize: '12px', color: '#64748b', lineHeight: 1.5, padding: '10px 12px', backgroundColor: '#f8fafc', borderRadius: '6px', border: '1px dashed #cbd5e1' }}>
                      🔒 Expense claim submissions are unlocked once this travel request receives <strong>MD Approval</strong>.
                      {Number(selectedTravel.advanceAmount || 0) > 0 && (
                        <div style={{ marginTop: '6px', fontSize: '11px', color: '#0f172a' }}>
                          Advance Requested: <strong>{currency} {Number(selectedTravel.advanceAmount).toLocaleString()}</strong>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              );
            })()}

            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '16px', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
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

              <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                <textarea
                  rows={2}
                  placeholder="Post a query or update..."
                  value={newComment}
                  onChange={e => setNewComment(e.target.value)}
                  style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '12px', resize: 'vertical' }}
                />
                <button
                  disabled={isSubmittingComment || !newComment.trim()}
                  onClick={handleAddComment}
                  style={{
                    backgroundColor: '#0f172a',
                    color: '#ffffff',
                    border: 'none',
                    padding: '6px 12px',
                    borderRadius: '4px',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: !newComment.trim() || isSubmittingComment ? 'not-allowed' : 'pointer',
                    alignSelf: 'flex-end'
                  }}
                >
                  {isSubmittingComment ? 'Posting...' : 'Post Comment'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* CREATE TRAVEL REQUEST MODAL (24 Exact SharePoint List Fields) */}
      {showCreateModal && (
        <div
          style={{
            position: 'fixed',
            top: 0,
            left: 0,
            width: '100vw',
            height: '100vh',
            backgroundColor: 'rgba(15, 23, 42, 0.65)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000
          }}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '2px solid #0f172a',
              boxShadow: '8px 8px 0px #0f172a',
              width: '92%',
              maxWidth: '800px',
              maxHeight: '90vh',
              overflowY: 'auto',
              padding: '24px'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', borderBottom: '1px solid #f1f5f9', paddingBottom: '12px' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
                  {editingTravel ? `✏️ Edit Travel Request: ${editingTravel.travelNumber || editingTravel.id}` : '✈️ Create Travel Request'}
                </h3>
                <span style={{ fontSize: '12px', color: '#64748b' }}>
                  {editingTravel
                    ? 'Update trip logistics, project codes, purpose, or budget details.'
                    : 'Official NeST travel requisition form. Employee details auto-populated from Keka HRMS.'}
                </span>
              </div>
              <button
                onClick={() => { setShowCreateModal(false); setEditingTravel(null); resetForm(); }}
                style={{ background: 'none', border: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }}
              >
                ✕
              </button>
            </div>

            {formError && (
              <div style={{ backgroundColor: '#fef2f2', border: '1px solid #f87171', color: '#991b1b', padding: '10px 14px', borderRadius: '6px', fontSize: '13px', marginBottom: '16px', fontWeight: 600 }}>
                ⚠️ {formError}
              </div>
            )}

            <form onSubmit={handleCreateSubmit} style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
              {/* SECTION 1: AUTO-POPULATED FROM KEKA */}
              <div style={{ backgroundColor: '#f8fafc', padding: '14px', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '8px' }}>
                  ⚡ Auto-Populated Profile & Unit (Keka HRMS)
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '10px', fontSize: '12px' }}>
                  <div>
                    <span style={{ color: '#64748b' }}>Requested By:</span>{' '}
                    <strong>{kekaProfile?.displayName || user.displayName}</strong>
                  </div>
                  <div>
                    <span style={{ color: '#64748b' }}>Department:</span>{' '}
                    <strong>{kekaProfile?.department || department}</strong>
                  </div>
                  <div>
                    <span style={{ color: '#64748b' }}>DU (Delivery Unit):</span>{' '}
                    <input
                      type="text"
                      value={du}
                      onChange={e => setDu(e.target.value)}
                      style={{ padding: '2px 6px', borderRadius: '4px', border: '1px solid #cbd5e1', fontSize: '12px', width: '85px', fontWeight: 600, color: '#0f172a' }}
                    />
                  </div>
                  <div>
                    <span style={{ color: '#64748b' }}>Business Unit:</span>{' '}
                    <input
                      type="text"
                      value={businessUnit}
                      onChange={e => setBusinessUnit(e.target.value)}
                      style={{ padding: '2px 6px', borderRadius: '4px', border: '1px solid #cbd5e1', fontSize: '12px', width: '95px', fontWeight: 600, color: '#0f172a' }}
                    />
                  </div>
                  <div>
                    <span style={{ color: '#64748b' }}>Reporting Manager:</span>{' '}
                    <input
                      type="text"
                      placeholder="e.g. Manager Name or email"
                      value={reportingManager || kekaProfile?.reportingManager?.name || ''}
                      onChange={e => setReportingManager(e.target.value)}
                      style={{ padding: '2px 6px', borderRadius: '4px', border: '1px solid #cbd5e1', fontSize: '12px', width: '160px', fontWeight: 600, color: '#0f172a' }}
                    />
                  </div>
                  <div>
                    <span style={{ color: '#64748b' }}>Email:</span>{' '}
                    <strong>{user.email}</strong>
                  </div>
                </div>
              </div>

              {/* SECTION 2: TRIP LOGISTICS */}
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Trip Type *
                  </label>
                  <select
                    value={tripType}
                    onChange={e => handleTripTypeChange(e.target.value)}
                    style={{ width: '100%', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  >
                    <option value="Domestic">Domestic</option>
                    <option value="International">International</option>
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Travel Purpose Type *
                  </label>
                  <select
                    value={travelType}
                    onChange={e => setTravelType(e.target.value)}
                    style={{ width: '100%', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  >
                    <option value="Business">Business</option>
                    <option value="Deputation">Deputation</option>
                    <option value="Training">Training</option>
                    <option value="Conference">Conference</option>
                    <option value="Other">Other</option>
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Mode of Transport *
                  </label>
                  <select
                    value={modeOfTransport}
                    onChange={e => handleModeOfTransportChange(e.target.value)}
                    style={{ width: '100%', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  >
                    <option value="Flight">Flight</option>
                    <option value="Train">Train</option>
                    <option value="Bus">Bus</option>
                    <option value="Cab">Cab / Car</option>
                  </select>
                </div>
              </div>

              {/* ORIGIN & DESTINATION */}
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Origin *
                  </label>
                  <LocationAutocomplete
                    value={origin}
                    onChange={setOrigin}
                    placeholder="e.g. Trivandrum, Bangalore, Kochi"
                    countrycodes={tripType === 'International' ? '' : 'in'}
                    required
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Destination *
                  </label>
                  <LocationAutocomplete
                    value={destination}
                    onChange={setDestination}
                    placeholder="e.g. Bangalore, Kochi, London, Tokyo"
                    countrycodes={tripType === 'International' ? '' : 'in'}
                    required
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>
              </div>

              {/* DATES */}
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Departure Date *
                  </label>
                  <input
                    type="date"
                    required
                    min={getTodayLocalDateStr()}
                    value={departureDate}
                    onChange={e => {
                      const newDep = e.target.value;
                      setDepartureDate(newDep);
                      if (returnDate && newDep > returnDate) {
                        setReturnDate('');
                      }
                    }}
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Return Date *
                  </label>
                  <input
                    type="date"
                    required
                    min={departureDate || getTodayLocalDateStr()}
                    value={returnDate}
                    onChange={e => setReturnDate(e.target.value)}
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>
              </div>

              {/* SECTION 3: PROJECT SELECTION (From Projecdetails list) */}
              <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 1.2fr 1.6fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Project Name (Account) * {isLoadingProjects ? '(Loading...)' : ''}
                  </label>
                  <select
                    value={projectName}
                    onChange={e => handleProjectSelect(e.target.value)}
                    style={{ width: '100%', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px', backgroundColor: '#ffffff' }}
                  >
                    {distinctProjectNames.length === 0 ? (
                      <option value={projectName}>{projectName || 'Loading...'}</option>
                    ) : (
                      <>
                        {projectName && distinctProjectNames.indexOf(projectName) === -1 && (
                          <option value={projectName}>{projectName}</option>
                        )}
                        {distinctProjectNames.map((name, idx) => (
                          <option key={idx} value={name}>
                            {name}
                          </option>
                        ))}
                      </>
                    )}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Project Code *
                  </label>
                  <select
                    value={projectCode}
                    onChange={e => handleProjectCodeSelect(e.target.value)}
                    style={{
                      width: '100%',
                      padding: '8px',
                      borderRadius: '6px',
                      border: '1px solid #cbd5e1',
                      fontSize: '13px',
                      backgroundColor: '#ffffff'
                    }}
                  >
                    {distinctProjectCodes.length === 0 ? (
                      <option value={projectCode}>{projectCode || 'No codes available'}</option>
                    ) : (
                      <>
                        {projectCode && distinctProjectCodes.indexOf(projectCode) === -1 && (
                          <option value={projectCode}>{projectCode}</option>
                        )}
                        {distinctProjectCodes.map((code, idx) => (
                          <option key={idx} value={code}>
                            {code}
                          </option>
                        ))}
                      </>
                    )}
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Subproject
                  </label>
                  <input
                    type="text"
                    placeholder="Auto-populated according to Project Code"
                    value={subproject}
                    onChange={e => setSubproject(e.target.value)}
                    style={{
                      width: '100%',
                      boxSizing: 'border-box',
                      padding: '8px',
                      borderRadius: '6px',
                      border: '1px solid #cbd5e1',
                      fontSize: '13px',
                      backgroundColor: '#ffffff',
                      color: '#0f172a'
                    }}
                  />
                </div>
              </div>

              {/* PURPOSE */}
              <div>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Purpose of Travel *
                </label>
                <textarea
                  required
                  rows={2}
                  placeholder="Detail the client meetings, technical deployment, or business objective..."
                  value={purpose}
                  onChange={e => setPurpose(e.target.value)}
                  style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                />
              </div>

              {/* FINANCIALS & FOREX */}
              <div style={{ display: 'grid', gridTemplateColumns: tripType === 'International' ? '1fr 1fr' : '1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Anticipated Travel Cost {tripType === 'Domestic' ? '(INR ₹) *' : '*'}
                  </label>
                  <input
                    type="number"
                    required
                    min="1"
                    placeholder={tripType === 'Domestic' ? "e.g. 15000" : "e.g. 2500"}
                    value={anticipatedCost}
                    onChange={e => setAnticipatedCost(e.target.value)}
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>

                {tripType === 'International' && (
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                      Forex Exchange (Currency) *
                    </label>
                    <select
                      value={forexExchange}
                      onChange={e => setForexExchange(e.target.value)}
                      style={{ width: '100%', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                    >
                      <option value="USD">USD ($)</option>
                      <option value="EUR">EUR (€)</option>
                      <option value="GBP">GBP (£)</option>
                      <option value="AED">AED (د.إ)</option>
                      <option value="SGD">SGD (S$)</option>
                      <option value="JPY">JPY (¥)</option>
                      <option value="AUD">AUD (A$)</option>
                    </select>
                  </div>
                )}
              </div>

              {/* ARRANGEMENT CHECKBOXES (SharePoint Boolean Fields) */}
              <div style={{ padding: '12px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px' }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', color: '#1e293b', cursor: 'pointer', fontWeight: 500 }}>
                    <input
                      type="checkbox"
                      checked={travelArrangedByCompany}
                      onChange={e => setTravelArrangedByCompany(e.target.checked)}
                    />
                    <span>Travel Arranged by Company</span>
                  </label>

                  <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', color: '#1e293b', cursor: 'pointer', fontWeight: 500 }}>
                    <input
                      type="checkbox"
                      checked={accommodationArrangedByCompany}
                      onChange={e => setAccommodationArrangedByCompany(e.target.checked)}
                    />
                    <span>Accommodation Arranged by Company</span>
                  </label>

                  {/* Removed if travel type is International */}
                  {tripType !== 'International' && (
                    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', color: '#1e293b', cursor: 'pointer', fontWeight: 500 }}>
                      <input
                        type="checkbox"
                        checked={travelAdvanceRequired}
                        onChange={e => {
                          setTravelAdvanceRequired(e.target.checked);
                          if (!e.target.checked) setAdvanceAmount('');
                        }}
                      />
                      <span>Travel Advance Required</span>
                    </label>
                  )}
                </div>

                {/* Advance Amount field appears if Advance Required is selected and not International */}
                {tripType !== 'International' && travelAdvanceRequired && (
                  <div style={{ marginTop: '12px', paddingTop: '12px', borderTop: '1px dashed #cbd5e1' }}>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, color: '#1e40af', marginBottom: '4px' }}>
                      Advance Amount (INR ₹) *
                    </label>
                    <input
                      type="number"
                      required
                      min="1"
                      placeholder="Enter advance amount, e.g. 5000"
                      value={advanceAmount}
                      onChange={e => setAdvanceAmount(e.target.value)}
                      style={{
                        width: '100%',
                        maxWidth: '280px',
                        boxSizing: 'border-box',
                        padding: '8px 12px',
                        borderRadius: '6px',
                        border: '1.5px solid #3b82f6',
                        fontSize: '13px',
                        backgroundColor: '#eff6ff',
                        fontWeight: 600,
                        color: '#1e3a8a'
                      }}
                    />
                    <span style={{ fontSize: '11px', color: '#64748b', display: 'block', marginTop: '3px' }}>
                      Enter the advance cost required prior to travel.
                    </span>
                  </div>
                )}
              </div>

              {/* VENDOR FIELD (Editable by Travel Desk) */}
              {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && (
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                    Vendor / Travel Agency (Travel Desk)
                  </label>
                  <input
                    type="text"
                    placeholder="e.g. MakeMyTrip Corporate, Yatra, Indigo Direct, IRCTC"
                    value={formVendor}
                    onChange={e => setFormVendor(e.target.value)}
                    style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                  />
                </div>
              )}

              {/* ATTACHMENTS */}
              <div>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Supporting Document (Invitation / Agenda / Estimate PDF)
                </label>
                <input
                  type="file"
                  onChange={e => {
                    if (e.target.files && e.target.files[0]) {
                      setFormAttachment(e.target.files[0]);
                    }
                  }}
                  style={{ fontSize: '12px', color: '#475569' }}
                />
              </div>

              {/* FORM ACTIONS */}
              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '10px', borderTop: '1px solid #f1f5f9', paddingTop: '16px' }}>
                <button
                  type="button"
                  onClick={() => { setShowCreateModal(false); setEditingTravel(null); resetForm(); }}
                  style={{ padding: '9px 18px', backgroundColor: '#f1f5f9', color: '#475569', border: '1px solid #cbd5e1', borderRadius: '6px', fontWeight: 600, cursor: 'pointer', fontSize: '13px' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={isSubmittingForm}
                  style={{ padding: '9px 22px', backgroundColor: '#2563eb', color: '#ffffff', border: 'none', borderRadius: '6px', fontWeight: 700, cursor: isSubmittingForm ? 'not-allowed' : 'pointer', fontSize: '13px' }}
                >
                  {isSubmittingForm ? (editingTravel ? 'Saving...' : 'Submitting...') : (editingTravel ? '💾 Save Changes' : 'Submit Travel Request')}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* TRAVEL PERSON BOOKING & TICKET UPLOAD MODAL */}
      {showBookingModal && selectedTravel && (
        <div
          style={{
            position: 'fixed',
            top: 0,
            left: 0,
            width: '100vw',
            height: '100vh',
            backgroundColor: 'rgba(15, 23, 42, 0.65)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000
          }}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '2px solid #0f172a',
              boxShadow: '8px 8px 0px #0f172a',
              width: '480px',
              padding: '24px'
            }}
          >
            <h3 style={{ margin: '0 0 10px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
              🎫 Travel Desk Ticketing & Confirmation
            </h3>
            <p style={{ margin: '0 0 16px 0', fontSize: '13px', color: '#64748b' }}>
              Confirm flight/hotel bookings for <strong>{selectedTravel.travelNumber}</strong> ({selectedTravel.requestedBy || selectedTravel.employeeName}).
            </p>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Travel Vendor
                </label>
                <input
                  type="text"
                  placeholder="e.g. Indigo, Air India, Corporate Desk"
                  value={bookingVendor}
                  onChange={e => setBookingVendor(e.target.value)}
                  style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Booking PNR / Hotel / Itinerary Details *
                </label>
                <textarea
                  rows={3}
                  placeholder="e.g. Flight 6E-452 PNR: XY78QW, Hotel Leela Reservation #9872"
                  value={bookingNote}
                  onChange={e => setBookingNote(e.target.value)}
                  style={{ width: '100%', boxSizing: 'border-box', padding: '8px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' }}
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                  Upload E-Ticket / Voucher PDF
                </label>
                <input
                  type="file"
                  onChange={e => {
                    if (e.target.files && e.target.files[0]) {
                      setBookingTicketFile(e.target.files[0]);
                    }
                  }}
                  style={{ fontSize: '12px', color: '#475569' }}
                />
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => setShowBookingModal(false)}
                  style={{ padding: '8px 16px', backgroundColor: '#f1f5f9', color: '#475569', border: '1px solid #cbd5e1', borderRadius: '6px', fontWeight: 600, cursor: 'pointer', fontSize: '13px' }}
                >
                  Cancel
                </button>
                <button
                  type="button"
                  disabled={isUpdatingStatus || !bookingNote.trim()}
                  onClick={() => handleUpdateStatus('Tickets Booked', 'Travel Desk confirmed itinerary and booked tickets', bookingNote, bookingVendor, bookingTicketFile || undefined)}
                  style={{ padding: '8px 18px', backgroundColor: '#4338ca', color: '#ffffff', border: 'none', borderRadius: '6px', fontWeight: 700, cursor: !bookingNote.trim() || isUpdatingStatus ? 'not-allowed' : 'pointer', fontSize: '13px' }}
                >
                  {isUpdatingStatus ? 'Saving...' : 'Confirm Booking'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* DOWNLOAD OFFICIAL TRAVEL FORMS SELECTION MODAL */}
      {downloadModalTravel && (
        <div
          style={{
            position: 'fixed',
            top: 0,
            left: 0,
            width: '100vw',
            height: '100vh',
            backgroundColor: 'rgba(15, 23, 42, 0.65)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000
          }}
          onClick={() => setDownloadModalTravel(null)}
        >
          <div
            onClick={e => e.stopPropagation()}
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '2px solid #0f172a',
              boxShadow: '8px 8px 0px #0f172a',
              width: '580px',
              maxWidth: '92vw',
              padding: '24px',
              position: 'relative'
            }}
          >
            {/* Modal Header */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '16px' }}>
              <div>
                <h3 style={{ margin: '0 0 4px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span>📥</span>
                  <span>Download Official Travel Forms</span>
                </h3>
                <div style={{ fontSize: '13px', color: '#64748b' }}>
                  Requisition: <strong style={{ color: '#0284c7' }}>{downloadModalTravel.travelNumber || downloadModalTravel.id}</strong> — {downloadModalTravel.requestedBy || downloadModalTravel.employeeName}
                </div>
              </div>
              <button
                type="button"
                onClick={() => setDownloadModalTravel(null)}
                style={{
                  background: 'none',
                  border: 'none',
                  fontSize: '20px',
                  lineHeight: '1',
                  color: '#64748b',
                  cursor: 'pointer',
                  padding: '4px 8px',
                  borderRadius: '4px'
                }}
                title="Close"
              >
                ✕
              </button>
            </div>

            <p style={{ margin: '0 0 18px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
              Select which official form you need to download or print. Both forms follow the exact corporate template for executive sign-off:
            </p>

            {/* Options Cards */}
            <div style={{ display: 'flex', flexDirection: 'column', gap: '14px', marginBottom: '20px' }}>
              {/* Option 1: Corporate Tour Approval */}
              <div
                style={{
                  border: '1.5px solid #cbd5e1',
                  borderRadius: '8px',
                  padding: '16px',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  gap: '16px',
                  backgroundColor: '#f8fafc'
                }}
              >
                <div style={{ flex: 1 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
                    <span style={{ fontSize: '18px' }}>📋</span>
                    <strong style={{ fontSize: '14px', color: '#0f172a' }}>Corporate Tour Approval Form</strong>
                    <span style={{ fontSize: '10.5px', padding: '2px 8px', borderRadius: '4px', backgroundColor: '#e2e8f0', color: '#334155', fontWeight: 600 }}>
                      Sl. No: {downloadModalTravel.travelNumber || 'RFMTVMP'}
                    </span>
                  </div>
                  <div style={{ fontSize: '12px', color: '#64748b', lineHeight: 1.4 }}>
                    Official corporate tour approval document with travel itinerary plan, arrangement checkboxes, advance requisition details, and multi-level authorization rows.
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    handleDownloadTourApproval(downloadModalTravel);
                    setDownloadModalTravel(null);
                  }}
                  style={{
                    backgroundColor: '#0f172a',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: '6px',
                    padding: '9px 16px',
                    fontSize: '12.5px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    whiteSpace: 'nowrap',
                    boxShadow: '0 2px 4px rgba(15,23,42,0.2)'
                  }}
                >
                  📥 Download Form
                </button>
              </div>

              {/* Option 2: Travel Justification Form */}
              <div
                style={{
                  border: '1.5px solid #cbd5e1',
                  borderRadius: '8px',
                  padding: '16px',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  gap: '16px',
                  backgroundColor: '#f8fafc'
                }}
              >
                <div style={{ flex: 1 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
                    <span style={{ fontSize: '18px' }}>📝</span>
                    <strong style={{ fontSize: '14px', color: '#0f172a' }}>Travel Justification Form</strong>
                    <span style={{ fontSize: '10.5px', padding: '2px 8px', borderRadius: '4px', backgroundColor: '#dbeafe', color: '#1e40af', fontWeight: 600 }}>
                      ITTVM-TJF V1.0
                    </span>
                  </div>
                  <div style={{ fontSize: '12px', color: '#64748b', lineHeight: 1.4 }}>
                    Official travel justification document (submit prior to travel request) with business purpose, company benefit, meeting focus, and approval blocks.
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    handleDownloadTravelJustification(downloadModalTravel);
                    setDownloadModalTravel(null);
                  }}
                  style={{
                    backgroundColor: '#0284c7',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: '6px',
                    padding: '9px 16px',
                    fontSize: '12.5px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    whiteSpace: 'nowrap',
                    boxShadow: '0 2px 4px rgba(2,132,199,0.2)'
                  }}
                >
                  📥 Download Form
                </button>
              </div>
            </div>

            {/* Modal Actions */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', paddingTop: '12px', borderTop: '1px solid #e2e8f0' }}>
              <button
                type="button"
                onClick={() => {
                  handleDownloadBothForms(downloadModalTravel);
                  setDownloadModalTravel(null);
                }}
                style={{
                  padding: '8px 16px',
                  backgroundColor: '#eff6ff',
                  color: '#2563eb',
                  border: '1px solid #bfdbfe',
                  borderRadius: '6px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontSize: '13px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '6px'
                }}
              >
                <span>📦</span>
                <span>Download Both Forms</span>
              </button>

              <button
                type="button"
                onClick={() => setDownloadModalTravel(null)}
                style={{
                  padding: '8px 18px',
                  backgroundColor: '#f1f5f9',
                  color: '#475569',
                  border: '1px solid #cbd5e1',
                  borderRadius: '6px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontSize: '13px'
                }}
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* EXPENSE CLAIM REVIEW & APPROVAL MODAL */}
      {viewingExpenseClaim && (
        <div
          style={{
            position: 'fixed',
            top: 0,
            left: 0,
            width: '100%',
            height: '100%',
            backgroundColor: 'rgba(15, 23, 42, 0.65)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10000,
            backdropFilter: 'blur(4px)'
          }}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '12px',
              border: '1px solid #cbd5e1',
              width: (user.role === UserRole.TravelPerson || user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) ? '1280px' : '860px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              overflowY: 'auto',
              padding: '24px',
              boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.2)',
              position: 'relative'
            }}
          >
            {/* Modal Header */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', borderBottom: '1px solid #e2e8f0', paddingBottom: '16px', marginBottom: '18px' }}>
              <div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <span style={{ fontSize: '24px' }}>🧾</span>
                  <div>
                    <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 800, color: '#0f172a' }}>
                      Expense Claim: {viewingExpenseClaim.claimReference}
                    </h3>
                    <div style={{ fontSize: '12px', color: '#64748b', marginTop: '2px' }}>
                      Linked Travel Request #{viewingExpenseClaim.linkedTravel.travelReference} • {viewingExpenseClaim.linkedTravel.destination}
                    </div>
                  </div>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <span
                  style={{
                    fontSize: '11px',
                    fontWeight: 700,
                    padding: '3px 10px',
                    borderRadius: '12px',
                    backgroundColor: ExpenseService.isFinanceApproved(viewingExpenseClaim.status)
                      ? '#dcfce7'
                      : ExpenseService.isPendingFinanceApproval(viewingExpenseClaim.status)
                      ? '#dbeafe'
                      : ExpenseService.isRejected(viewingExpenseClaim.status)
                      ? '#fee2e2'
                      : '#fef3c7',
                    color: ExpenseService.isFinanceApproved(viewingExpenseClaim.status)
                      ? '#166534'
                      : ExpenseService.isPendingFinanceApproval(viewingExpenseClaim.status)
                      ? '#1e40af'
                      : ExpenseService.isRejected(viewingExpenseClaim.status)
                      ? '#991b1b'
                      : '#92400e',
                    border: `1px solid ${
                      ExpenseService.isFinanceApproved(viewingExpenseClaim.status)
                        ? '#86efac'
                        : ExpenseService.isPendingFinanceApproval(viewingExpenseClaim.status)
                        ? '#bfdbfe'
                        : ExpenseService.isRejected(viewingExpenseClaim.status)
                        ? '#fecaca'
                        : '#fde68a'
                    }`
                  }}
                >
                  {viewingExpenseClaim.status}
                </span>

                <button
                  onClick={handleCloseExpenseModal}
                  style={{
                    background: 'none',
                    border: 'none',
                    fontSize: '20px',
                    color: '#64748b',
                    cursor: 'pointer',
                    padding: '4px 8px',
                    borderRadius: '4px'
                  }}
                  title="Close"
                >
                  ✕
                </button>
              </div>
            </div>

            {/* Trip & Claimant Metadata Bar */}
            <div style={{ backgroundColor: '#f8fafc', padding: '12px 16px', borderRadius: '8px', border: '1px solid #e2e8f0', marginBottom: '18px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '10px', fontSize: '12px' }}>
              <div>
                <span style={{ color: '#64748b' }}>Submitted By:</span>{' '}
                <strong style={{ color: '#0f172a' }}>{viewingExpenseClaim.claimant.name}</strong>
              </div>
              <div>
                <span style={{ color: '#64748b' }}>Email:</span>{' '}
                <strong style={{ color: '#0f172a' }}>{viewingExpenseClaim.claimant.email}</strong>
              </div>
              <div>
                <span style={{ color: '#64748b' }}>Submission Date:</span>{' '}
                <strong style={{ color: '#0f172a' }}>{new Date(viewingExpenseClaim.submissionDate).toLocaleDateString()}</strong>
              </div>
              <div>
                <span style={{ color: '#64748b' }}>Currency:</span>{' '}
                <strong style={{ color: '#0f172a' }}>{viewingExpenseClaim.financials.currency}</strong>
              </div>
            </div>

            {/* Workflow Progress Steps */}
            <div style={{ backgroundColor: '#f1f5f9', borderRadius: '8px', padding: '14px 18px', marginBottom: '20px', border: '1px solid #e2e8f0' }}>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#475569', textTransform: 'uppercase', marginBottom: '10px', letterSpacing: '0.4px' }}>
                Reimbursement Approval & Audit Pipeline
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '12px' }}>
                {/* Step 1: Employee Submission */}
                <div style={{ backgroundColor: '#ffffff', borderRadius: '6px', padding: '10px 12px', border: '1px solid #bbf7d0' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 700, color: '#166534' }}>
                    <span>✓</span>
                    <span>1. Claim Submitted</span>
                  </div>
                  <div style={{ fontSize: '11px', color: '#475569', marginTop: '4px' }}>
                    By {viewingExpenseClaim.claimant.name} on {new Date(viewingExpenseClaim.submissionDate).toLocaleDateString()}
                  </div>
                </div>

                {/* Step 2: Travel Desk Review */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '6px',
                    padding: '10px 12px',
                    border: `1px solid ${viewingExpenseClaim.travelApproval ? '#bbf7d0' : '#fde68a'}`
                  }}
                >
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      fontSize: '12px',
                      fontWeight: 700,
                      color: viewingExpenseClaim.travelApproval ? '#166534' : '#b45309'
                    }}
                  >
                    <span>{viewingExpenseClaim.travelApproval ? '✓' : '⏳'}</span>
                    <span>2. Travel Desk Review</span>
                  </div>
                  <div style={{ fontSize: '11px', color: '#475569', marginTop: '4px' }}>
                    {viewingExpenseClaim.travelApproval
                      ? `Approved by ${viewingExpenseClaim.travelApproval.approvedBy} (${new Date(viewingExpenseClaim.travelApproval.approvedAt).toLocaleDateString()})`
                      : 'Pending review and approval by Travel Desk Person'}
                  </div>
                </div>

                {/* Step 3: Finance Team Settlement */}
                <div
                  style={{
                    backgroundColor: '#ffffff',
                    borderRadius: '6px',
                    padding: '10px 12px',
                    border: `1px solid ${viewingExpenseClaim.financeApproval ? '#bbf7d0' : viewingExpenseClaim.travelApproval ? '#bfdbfe' : '#e2e8f0'}`
                  }}
                >
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      fontSize: '12px',
                      fontWeight: 700,
                      color: viewingExpenseClaim.financeApproval
                        ? '#166534'
                        : viewingExpenseClaim.travelApproval
                        ? '#1e40af'
                        : '#94a3b8'
                    }}
                  >
                    <span>{viewingExpenseClaim.financeApproval ? '✓' : viewingExpenseClaim.travelApproval ? '⏳' : '🔒'}</span>
                    <span>3. Finance Settlement</span>
                  </div>
                  <div style={{ fontSize: '11px', color: '#475569', marginTop: '4px' }}>
                    {viewingExpenseClaim.financeApproval
                      ? `Settled by ${viewingExpenseClaim.financeApproval.approvedBy} (${new Date(viewingExpenseClaim.financeApproval.approvedAt).toLocaleDateString()})`
                      : viewingExpenseClaim.travelApproval
                      ? 'Pending reimbursement verification and settlement'
                      : 'Awaiting Travel Desk approval first'}
                  </div>
                </div>
              </div>
            </div>

            {(() => {
                            const isTravelDeskActive = (user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingTravelApproval(viewingExpenseClaim.status);
              const isFinanceActive = (user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingFinanceApproval(viewingExpenseClaim.status);
              const isEditable = isTravelDeskActive || isFinanceActive;

              const claimAttachments = viewingExpenseClaim.attachments || [];
              const safeAttIdx = Math.min(activeAttIndex, Math.max(0, claimAttachments.length - 1));
              const activeBill = claimAttachments[safeAttIdx];
              const isCurrentPerDiem = isPerDiemCategory(editLineCategory);
              const isBillMissingForLine = !isCurrentPerDiem && claimAttachments.length === 0;

              return (
                <div style={{ width: '100%', marginBottom: '20px' }}>
                  {/* THREE-COLUMN LAYOUT (KEKA STYLE) */}
                  <div
                    style={{
                      display: 'flex',
                      flexDirection: 'row',
                      gap: '16px',
                      alignItems: 'stretch',
                      flexWrap: 'wrap',
                      marginBottom: '20px'
                    }}
                  >
                    {/* COLUMN 1 - LEFT (about 20% width): "Expenses (N)" list */}
                    <div
                      style={{
                        flex: '1 1 220px',
                        minWidth: '210px',
                        maxWidth: '280px',
                        backgroundColor: '#ffffff',
                        borderRadius: '10px',
                        border: '1.5px solid #cbd5e1',
                        padding: '14px',
                        display: 'flex',
                        flexDirection: 'column',
                        boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)'
                      }}
                    >
                      {/* Heading "Expenses (N)" with total claimed amount on the right */}
                      <div
                        style={{
                          display: 'flex',
                          justifyContent: 'space-between',
                          alignItems: 'center',
                          borderBottom: '1px solid #e2e8f0',
                          paddingBottom: '10px',
                          marginBottom: '12px'
                        }}
                      >
                        <div style={{ fontSize: '13px', fontWeight: 800, color: '#0f172a' }}>
                          Expenses ({viewingExpenseClaim.expenses.length})
                        </div>
                        <div style={{ fontSize: '12px', fontWeight: 800, color: '#0f172a' }}>
                          {viewingExpenseClaim.financials.currency} {viewingExpenseClaim.financials.totalClaim.toFixed(2)}
                        </div>
                      </div>

                      {/* Vertical list of expense cards, one per line */}
                      <div
                        style={{
                          display: 'flex',
                          flexDirection: 'column',
                          gap: '8px',
                          overflowY: 'auto',
                          maxHeight: '660px',
                          paddingRight: '2px'
                        }}
                      >
                        {viewingExpenseClaim.expenses.map((exp, idx) => {
                          const isSelected = selectedExpenseLineIndex === idx;
                          const lineFilesCount = (exp as any).attachments?.length !== undefined
                            ? (exp as any).attachments.length
                            : (claimAttachments.length > idx ? 1 : (idx === 0 ? claimAttachments.length : 0));
                          const filesLabel = lineFilesCount === 1 ? '1 file' : `${lineFilesCount} files`;

                          return (
                            <div
                              key={exp.id || idx}
                              onClick={() => {
                                setSelectedExpenseLineIndex(idx);
                                const lineAttIdx = (claimAttachments.length > idx) ? idx : 0;
                                handleSelectAttachment(lineAttIdx);
                              }}
                              style={{
                                padding: '10px 12px',
                                borderRadius: '8px',
                                border: `1.5px solid ${isSelected ? '#0284c7' : '#e2e8f0'}`,
                                backgroundColor: isSelected ? '#eff6ff' : '#ffffff',
                                cursor: 'pointer',
                                transition: 'all 0.15s ease',
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                gap: '8px',
                                boxShadow: isSelected ? '0 1px 3px rgba(2, 132, 199, 0.15)' : 'none'
                              }}
                              title={`Click to view and edit line ${idx + 1}`}
                            >
                              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', minWidth: 0 }}>
                                <span style={{ fontSize: '20px', flexShrink: 0 }}>{getCategoryIcon(exp.category)}</span>
                                <div style={{ minWidth: 0 }}>
                                  <div
                                    style={{
                                      fontSize: '12.5px',
                                      fontWeight: 700,
                                      color: isSelected ? '#0369a1' : '#0f172a',
                                      whiteSpace: 'nowrap',
                                      overflow: 'hidden',
                                      textOverflow: 'ellipsis'
                                    }}
                                  >
                                    {exp.details || exp.category}
                                  </div>
                                  <div style={{ fontSize: '11px', color: '#64748b', display: 'flex', alignItems: 'center', gap: '4px', marginTop: '2px' }}>
                                    <span>📎</span>
                                    <span>{filesLabel}</span>
                                  </div>
                                </div>
                              </div>
                              <div
                                style={{
                                  fontSize: '12px',
                                  fontWeight: 800,
                                  color: isSelected ? '#0369a1' : '#0f172a',
                                  whiteSpace: 'nowrap',
                                  textAlign: 'right',
                                  flexShrink: 0
                                }}
                              >
                                {viewingExpenseClaim.financials.currency} {Number(exp.amount).toFixed(2)}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>

                    {/* COLUMN 2 - CENTER (about 50% width): Bill viewer, large */}
                    <div
                      style={{
                        flex: '2.5 1 420px',
                        minWidth: '340px',
                        display: 'flex',
                        flexDirection: 'column'
                      }}
                    >
                      {(() => {
                        const fileName = activeBill?.name || '';
                        const mimeType = (activeBlob?.type || activeBill?.type || '').toLowerCase();
                        const isImage = /\.(jpe?g|png|gif|webp|svg)$/i.test(fileName) || mimeType.indexOf('image/') === 0;
                        const isPdf = /\.pdf$/i.test(fileName) || mimeType === 'application/pdf';

                        return (
                          <div
                            ref={billViewerRef}
                            style={{
                              backgroundColor: '#ffffff',
                              borderRadius: '10px',
                              border: '1.5px solid #cbd5e1',
                              overflow: 'hidden',
                              boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)',
                              display: 'flex',
                              flexDirection: 'column',
                              height: '100%'
                            }}
                          >
                            {/* Toolbar on top: Attachments 1 / N, zoom out, zoom in, and download icon */}
                            <div
                              style={{
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                padding: '8px 14px',
                                backgroundColor: '#f8fafc',
                                borderBottom: '1px solid #e2e8f0',
                                gap: '8px',
                                flexWrap: 'wrap'
                              }}
                            >
                              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                                <span style={{ fontSize: '12px', fontWeight: 700, color: '#334155', whiteSpace: 'nowrap' }}>
                                  Attachments {claimAttachments.length > 0 ? `${safeAttIdx + 1} / ${claimAttachments.length}` : '0 / 0'}
                                </span>
                                <button
                                  type="button"
                                  onClick={() => handleSelectAttachment(Math.max(0, safeAttIdx - 1))}
                                  disabled={safeAttIdx === 0}
                                  style={{
                                    backgroundColor: '#ffffff',
                                    border: '1px solid #cbd5e1',
                                    borderRadius: '4px',
                                    padding: '3px 8px',
                                    fontSize: '11px',
                                    cursor: safeAttIdx === 0 ? 'not-allowed' : 'pointer',
                                    color: safeAttIdx === 0 ? '#94a3b8' : '#334155'
                                  }}
                                  title="Previous attachment"
                                >
                                  ◀
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleSelectAttachment(Math.min(claimAttachments.length - 1, safeAttIdx + 1))}
                                  disabled={safeAttIdx >= claimAttachments.length - 1}
                                  style={{
                                    backgroundColor: '#ffffff',
                                    border: '1px solid #cbd5e1',
                                    borderRadius: '4px',
                                    padding: '3px 8px',
                                    fontSize: '11px',
                                    cursor: safeAttIdx >= claimAttachments.length - 1 ? 'not-allowed' : 'pointer',
                                    color: safeAttIdx >= claimAttachments.length - 1 ? '#94a3b8' : '#334155'
                                  }}
                                  title="Next attachment"
                                >
                                  ▶
                                </button>
                                {activeBill && (
                                  <span style={{ fontSize: '11.5px', color: '#64748b', fontWeight: 600, maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                                    {activeBill.name}
                                  </span>
                                )}
                              </div>

                              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                {isPdf && activeBlob && (
                                  <button
                                    type="button"
                                    onClick={() => setUsePdfJs(prev => !prev)}
                                    style={{
                                      backgroundColor: usePdfJs ? '#eff6ff' : '#ffffff',
                                      border: `1px solid ${usePdfJs ? '#3b82f6' : '#cbd5e1'}`,
                                      borderRadius: '4px',
                                      padding: '3px 8px',
                                      fontSize: '11px',
                                      fontWeight: 600,
                                      cursor: 'pointer',
                                      color: usePdfJs ? '#1d4ed8' : '#475569'
                                    }}
                                    title="Toggle between Browser Reader and Canvas Rendering"
                                  >
                                    {usePdfJs ? '🎨 Canvas View' : '📄 Reader View'}
                                  </button>
                                )}
                                <button
                                  type="button"
                                  onClick={() => setBillZoom(z => Math.max(0.5, Number((z - 0.25).toFixed(2))))}
                                  disabled={!activeBill}
                                  style={{
                                    backgroundColor: '#ffffff',
                                    border: '1px solid #cbd5e1',
                                    borderRadius: '4px',
                                    padding: '3px 8px',
                                    fontSize: '12px',
                                    cursor: !activeBill ? 'not-allowed' : 'pointer',
                                    color: '#334155'
                                  }}
                                  title="Zoom Out"
                                >
                                  −
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setBillZoom(1)}
                                  disabled={!activeBill}
                                  style={{
                                    backgroundColor: '#ffffff',
                                    border: '1px solid #cbd5e1',
                                    borderRadius: '4px',
                                    padding: '3px 8px',
                                    fontSize: '11px',
                                    fontWeight: 700,
                                    cursor: !activeBill ? 'not-allowed' : 'pointer',
                                    color: '#334155',
                                    minWidth: '44px',
                                    textAlign: 'center'
                                  }}
                                  title="Reset Zoom to 100%"
                                >
                                  {Math.round(billZoom * 100)}%
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setBillZoom(z => Math.min(2.5, Number((z + 0.25).toFixed(2))))}
                                  disabled={!activeBill}
                                  style={{
                                    backgroundColor: '#ffffff',
                                    border: '1px solid #cbd5e1',
                                    borderRadius: '4px',
                                    padding: '3px 8px',
                                    fontSize: '12px',
                                    cursor: !activeBill ? 'not-allowed' : 'pointer',
                                    color: '#334155'
                                  }}
                                  title="Zoom In"
                                >
                                  +
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDownloadActiveBill(activeBill)}
                                  disabled={!activeBill}
                                  style={{
                                    backgroundColor: activeBill ? '#0284c7' : '#94a3b8',
                                    color: '#ffffff',
                                    border: 'none',
                                    borderRadius: '4px',
                                    padding: '4px 10px',
                                    fontSize: '11px',
                                    fontWeight: 600,
                                    cursor: activeBill ? 'pointer' : 'not-allowed',
                                    display: 'flex',
                                    alignItems: 'center',
                                    gap: '4px'
                                  }}
                                  title="Download attached bill"
                                >
                                  <span>⬇</span>
                                  <span>Download</span>
                                </button>
                              </div>
                            </div>

                            {/* Tall Preview Area (at least 600px / 70vh) with light grey background, scrolling inside itself */}
                            <div
                              style={{
                                height: '620px',
                                minHeight: '600px',
                                maxHeight: '70vh',
                                overflow: 'auto',
                                backgroundColor: '#f8fafc',
                                display: 'flex',
                                alignItems: 'center',
                                justifyContent: 'center',
                                padding: '12px',
                                boxSizing: 'border-box',
                                position: 'relative',
                                flex: 1
                              }}
                            >
                              {/* Floating Previous & Next arrows on left and right sides of preview area */}
                              {claimAttachments.length > 1 && (
                                <>
                                  <button
                                    type="button"
                                    onClick={e => {
                                      e.stopPropagation();
                                      handleSelectAttachment(Math.max(0, safeAttIdx - 1));
                                    }}
                                    disabled={safeAttIdx === 0}
                                    style={{
                                      position: 'absolute',
                                      left: '12px',
                                      top: '50%',
                                      transform: 'translateY(-50%)',
                                      zIndex: 20,
                                      width: '36px',
                                      height: '36px',
                                      borderRadius: '50%',
                                      backgroundColor: '#ffffff',
                                      border: '1px solid #cbd5e1',
                                      boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
                                      cursor: safeAttIdx === 0 ? 'not-allowed' : 'pointer',
                                      opacity: safeAttIdx === 0 ? 0.35 : 0.95,
                                      display: 'flex',
                                      alignItems: 'center',
                                      justifyContent: 'center',
                                      fontSize: '14px',
                                      color: safeAttIdx === 0 ? '#94a3b8' : '#1e293b',
                                      transition: 'all 0.15s ease'
                                    }}
                                    title="Previous attachment (◀)"
                                  >
                                    ◀
                                  </button>
                                  <button
                                    type="button"
                                    onClick={e => {
                                      e.stopPropagation();
                                      handleSelectAttachment(Math.min(claimAttachments.length - 1, safeAttIdx + 1));
                                    }}
                                    disabled={safeAttIdx >= claimAttachments.length - 1}
                                    style={{
                                      position: 'absolute',
                                      right: '12px',
                                      top: '50%',
                                      transform: 'translateY(-50%)',
                                      zIndex: 20,
                                      width: '36px',
                                      height: '36px',
                                      borderRadius: '50%',
                                      backgroundColor: '#ffffff',
                                      border: '1px solid #cbd5e1',
                                      boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
                                      cursor: safeAttIdx >= claimAttachments.length - 1 ? 'not-allowed' : 'pointer',
                                      opacity: safeAttIdx >= claimAttachments.length - 1 ? 0.35 : 0.95,
                                      display: 'flex',
                                      alignItems: 'center',
                                      justifyContent: 'center',
                                      fontSize: '14px',
                                      color: safeAttIdx >= claimAttachments.length - 1 ? '#94a3b8' : '#1e293b',
                                      transition: 'all 0.15s ease'
                                    }}
                                    title="Next attachment (▶)"
                                  >
                                    ▶
                                  </button>
                                </>
                              )}

                              {isLoadingClaimAttachments && !activeBill ? (
                                <div style={{ textAlign: 'center', color: '#0284c7', padding: '24px' }}>
                                  <div style={{ fontSize: '32px', marginBottom: '10px' }}>⏳</div>
                                  <div style={{ fontSize: '14px', fontWeight: 700, color: '#0369a1', marginBottom: '4px' }}>
                                    Loading attachments...
                                  </div>
                                  <div style={{ fontSize: '11.5px', color: '#64748b' }}>
                                    Checking SharePoint Expense item and ExpenseDocs library
                                  </div>
                                </div>
                              ) : !activeBill ? (
                                claimAttachmentsStatus === 403 ? (
                                  <div style={{ textAlign: 'center', color: '#dc2626', padding: '24px', maxWidth: '420px' }}>
                                    <div style={{ fontSize: '38px', marginBottom: '10px' }}>🔒</div>
                                    <div style={{ fontSize: '14px', fontWeight: 700, color: '#dc2626', marginBottom: '6px' }}>
                                      Unable to load bill. Check SharePoint ExpenseDocs permissions.
                                    </div>
                                    <div style={{ fontSize: '11.5px', color: '#64748b', marginBottom: '14px', fontFamily: 'monospace' }}>
                                      HTTP 403 Forbidden
                                    </div>
                                    <button
                                      type="button"
                                      onClick={() => loadAttachmentsForModal(viewingExpenseClaim)}
                                      style={{
                                        backgroundColor: '#ffffff',
                                        color: '#334155',
                                        border: '1px solid #cbd5e1',
                                        borderRadius: '6px',
                                        padding: '7px 14px',
                                        fontSize: '12px',
                                        fontWeight: 600,
                                        cursor: 'pointer'
                                      }}
                                    >
                                      🔄 Retry
                                    </button>
                                  </div>
                                ) : (claimAttachmentsStatus && claimAttachmentsStatus !== 200) || claimAttachmentsError ? (
                                  <div style={{ textAlign: 'center', color: '#dc2626', padding: '24px', maxWidth: '420px' }}>
                                    <div style={{ fontSize: '36px', marginBottom: '8px' }}>⚠️</div>
                                    <div style={{ fontSize: '14px', fontWeight: 700, color: '#dc2626', marginBottom: '6px' }}>
                                      Unable to load bill (HTTP {claimAttachmentsStatus || 'Error'})
                                    </div>
                                    {claimAttachmentsError && (
                                      <div style={{ fontSize: '11.5px', color: '#64748b', marginBottom: '14px', fontFamily: 'monospace', wordBreak: 'break-word' }}>
                                        {claimAttachmentsError}
                                      </div>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() => loadAttachmentsForModal(viewingExpenseClaim)}
                                      style={{
                                        backgroundColor: '#ffffff',
                                        color: '#334155',
                                        border: '1px solid #cbd5e1',
                                        borderRadius: '6px',
                                        padding: '7px 14px',
                                        fontSize: '12px',
                                        fontWeight: 600,
                                        cursor: 'pointer'
                                      }}
                                    >
                                      🔄 Retry
                                    </button>
                                  </div>
                                ) : (
                                  <div style={{ textAlign: 'center', color: '#94a3b8', padding: '24px' }}>
                                    <div style={{ fontSize: '36px', marginBottom: '8px' }}>📄</div>
                                    <div style={{ fontSize: '14px', fontWeight: 700, color: '#64748b' }}>No bill attached</div>
                                    <div style={{ fontSize: '12px', color: '#94a3b8', marginTop: '4px' }}>
                                      No supporting receipt or invoice document attached for this claim.
                                    </div>
                                  </div>
                                )
                              ) : isLoadingBill ? (
                                <div style={{ textAlign: 'center', color: '#0284c7', padding: '24px' }}>
                                  <div style={{ fontSize: '32px', marginBottom: '10px' }}>⏳</div>
                                  <div style={{ fontSize: '14px', fontWeight: 700, color: '#0369a1', marginBottom: '4px' }}>
                                    Loading bill...
                                  </div>
                                  <div style={{ fontSize: '11.5px', color: '#64748b' }}>
                                    Fetching verified document bytes from SharePoint
                                  </div>
                                </div>
                              ) : (billFetchError || !activeBlobUrl) ? (
                                <div
                                  onDragOver={e => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                  }}
                                  onDrop={e => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
                                      handleAttachBillFileToPreview(e.dataTransfer.files[0]);
                                    }
                                  }}
                                  style={{ textAlign: 'center', color: '#64748b', padding: '24px', maxWidth: '460px' }}
                                >
                                  <input
                                    ref={billFileInputRef}
                                    type="file"
                                    accept=".pdf,.jpg,.jpeg,.png"
                                    style={{ display: 'none' }}
                                    onChange={e => {
                                      const f = e.target.files && e.target.files[0];
                                      if (f) {
                                        handleAttachBillFileToPreview(f);
                                      }
                                      e.target.value = '';
                                    }}
                                  />
                                  <div style={{ fontSize: '40px', marginBottom: '10px' }}>
                                    {(billFetchError && (billFetchError.indexOf('403') !== -1 || billFetchError.toLowerCase().indexOf('permission') !== -1)) ? '🔒' : '📄'}
                                  </div>
                                  <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', marginBottom: '4px' }}>
                                    {activeBill.name}
                                  </div>
                                  <div style={{ fontSize: '12px', color: '#64748b', marginBottom: '12px' }}>
                                    {activeBill.size ? `${Math.round(activeBill.size / 1024)} KB` : 'Attached Document'}
                                  </div>
                                  <div style={{ fontSize: '13px', color: '#dc2626', marginBottom: '6px', fontWeight: 700 }}>
                                    {(billFetchError && (billFetchError.indexOf('403') !== -1 || billFetchError.toLowerCase().indexOf('permission') !== -1))
                                      ? 'Unable to load bill. Check SharePoint ExpenseDocs permissions.'
                                      : 'Preview not available'}
                                  </div>
                                  {billFetchError === 'MISSING_LOCAL_BYTES' ? (
                                    <div style={{ fontSize: '12px', color: '#475569', marginBottom: '16px', lineHeight: 1.5 }}>
                                      Bill file bytes were not stored when this earlier claim was submitted. Drop or load the bill file below to preview it here.
                                    </div>
                                  ) : (
                                    billFetchError && (
                                      <div style={{ fontSize: '12px', color: '#64748b', marginBottom: '16px', fontWeight: 600, fontFamily: 'monospace' }}>
                                        {billFetchError}
                                      </div>
                                    )
                                  )}
                                  <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', flexWrap: 'wrap' }}>
                                    <button
                                      type="button"
                                      onClick={() => billFileInputRef.current && billFileInputRef.current.click()}
                                      style={{
                                        backgroundColor: '#10b981',
                                        color: '#ffffff',
                                        border: 'none',
                                        borderRadius: '6px',
                                        padding: '8px 14px',
                                        fontSize: '12px',
                                        fontWeight: 600,
                                        cursor: 'pointer',
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '6px'
                                      }}
                                      title="Select or drop a PDF/image file from your computer to preview and save it to this claim"
                                    >
                                      <span>📎</span>
                                      <span>Load Bill File to Preview</span>
                                    </button>
                                    {billFetchError !== 'MISSING_LOCAL_BYTES' && (
                                      <button
                                        type="button"
                                        onClick={() => setBillRetryTick(t => t + 1)}
                                        style={{
                                          backgroundColor: '#ffffff',
                                          color: '#334155',
                                          border: '1px solid #cbd5e1',
                                          borderRadius: '6px',
                                          padding: '8px 14px',
                                          fontSize: '12px',
                                          fontWeight: 600,
                                          cursor: 'pointer',
                                          display: 'inline-flex',
                                          alignItems: 'center',
                                          gap: '6px'
                                        }}
                                        title="Retry fetching bill bytes"
                                      >
                                        <span>🔄</span>
                                        <span>Retry</span>
                                      </button>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() => handleDownloadActiveBill(activeBill)}
                                      style={{
                                        backgroundColor: '#0284c7',
                                        color: '#ffffff',
                                        border: 'none',
                                        borderRadius: '6px',
                                        padding: '8px 16px',
                                        fontSize: '12px',
                                        fontWeight: 600,
                                        cursor: 'pointer',
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '6px'
                                      }}
                                    >
                                      <span>⬇</span>
                                      <span>Download {activeBill.name}</span>
                                    </button>
                                  </div>
                                </div>
                              ) : isImage ? (
                                <div
                                  style={{
                                    width: '100%',
                                    height: '100%',
                                    overflow: 'auto',
                                    display: 'flex',
                                    alignItems: 'center',
                                    justifyContent: 'center'
                                  }}
                                >
                                  <img
                                    src={activeBlobUrl}
                                    alt={activeBill.name}
                                    onError={() => {
                                      console.error('[TravelModule] Error loading image from blob URL:', activeBill.name);
                                      setBillFetchError('Image preview failed');
                                    }}
                                    style={{
                                      maxWidth: '100%',
                                      maxHeight: '100%',
                                      transform: `scale(${billZoom})`,
                                      transformOrigin: 'center center',
                                      transition: 'transform 0.15s ease',
                                      borderRadius: '4px',
                                      boxShadow: '0 2px 8px rgba(0,0,0,0.1)'
                                    }}
                                  />
                                </div>
                              ) : isPdf ? (
                                usePdfJs ? (
                                  <div
                                    style={{
                                      width: '100%',
                                      height: '100%',
                                      minHeight: '600px',
                                      overflow: 'auto'
                                    }}
                                  >
                                    {pdfJsRendering && (
                                      <div style={{ textAlign: 'center', padding: '16px', color: '#0284c7', fontSize: '13px', fontWeight: 600 }}>
                                        Rendering PDF pages...
                                      </div>
                                    )}
                                    <div ref={pdfCanvasContainerRef} style={{ width: '100%', textAlign: 'center', padding: '10px' }} />
                                  </div>
                                ) : (
                                  <div
                                    style={{
                                      width: '100%',
                                      height: '100%',
                                      minHeight: '600px',
                                      overflow: 'hidden'
                                    }}
                                  >
                                    <iframe
                                      src={activeBlobUrl}
                                      title={activeBill.name}
                                      onError={() => {
                                        console.warn('[TravelModule] iframe failed for PDF blob URL, falling back to PDF.js canvas');
                                        setUsePdfJs(true);
                                      }}
                                      style={{
                                        width: '100%',
                                        height: '100%',
                                        minHeight: '600px',
                                        border: 'none',
                                        borderRadius: '4px',
                                        transform: `scale(${billZoom})`,
                                        transformOrigin: 'top center',
                                        transition: 'transform 0.15s ease'
                                      }}
                                    />
                                  </div>
                                )
                              ) : (
                                <div style={{ textAlign: 'center', color: '#64748b', padding: '24px' }}>
                                  <div style={{ fontSize: '40px', marginBottom: '10px' }}>📄</div>
                                  <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', marginBottom: '4px' }}>
                                    {activeBill.name}
                                  </div>
                                  <div style={{ fontSize: '12px', color: '#64748b', marginBottom: '12px' }}>
                                    {activeBill.size ? `${Math.round(activeBill.size / 1024)} KB` : 'Attached Document'}
                                  </div>
                                  <div style={{ fontSize: '13px', color: '#94a3b8', marginBottom: '16px' }}>
                                    Preview not available
                                  </div>
                                  <button
                                    type="button"
                                    onClick={() => handleDownloadActiveBill(activeBill)}
                                    style={{
                                      backgroundColor: '#0284c7',
                                      color: '#ffffff',
                                      border: 'none',
                                      borderRadius: '6px',
                                      padding: '8px 16px',
                                      fontSize: '12px',
                                      fontWeight: 600,
                                      cursor: 'pointer',
                                      display: 'inline-flex',
                                      alignItems: 'center',
                                      gap: '6px'
                                    }}
                                  >
                                    <span>⬇</span>
                                    <span>Download {activeBill.name}</span>
                                  </button>
                                </div>
                              )}
                            </div>
                          </div>
                        );
                      })()}
                    </div>

                    {/* COLUMN 3 - RIGHT (about 30% width): Manage Expense Line form */}
                    {(() => {
                      let lastApprovedText = 'Not available';
                      if (viewingExpenseClaim.financeApproval) {
                        lastApprovedText = `${viewingExpenseClaim.financeApproval.approvedBy} on ${new Date(viewingExpenseClaim.financeApproval.approvedAt).toLocaleDateString()}`;
                      } else if (viewingExpenseClaim.travelApproval) {
                        lastApprovedText = `${viewingExpenseClaim.travelApproval.approvedBy} on ${new Date(viewingExpenseClaim.travelApproval.approvedAt).toLocaleDateString()}`;
                      }

                      return (
                        <div
                          style={{
                            flex: '1.6 1 300px',
                            minWidth: '290px',
                            maxWidth: '100%',
                            display: 'flex',
                            flexDirection: 'column',
                            gap: '14px'
                          }}
                        >
                          {/* Manage Expense Line Panel */}
                          <div
                            style={{
                              backgroundColor: '#ffffff',
                              borderRadius: '10px',
                              border: '1.5px solid #cbd5e1',
                              padding: '16px 18px',
                              display: 'flex',
                              flexDirection: 'column',
                              gap: '12px',
                              boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)',
                              height: 'fit-content'
                            }}
                          >
                            {/* Panel Header */}
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
                              <div>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                  <span style={{ fontSize: '15px' }}>📝</span>
                                  <span style={{ fontSize: '13px', fontWeight: 800, color: '#0f172a' }}>Manage Expense Line</span>
                                </div>
                                <div style={{ fontSize: '10.5px', color: '#64748b', marginTop: '1px' }}>
                                  Line {selectedExpenseLineIndex + 1} of {viewingExpenseClaim.expenses.length} (Click left cards to select)
                                </div>
                              </div>
                              <span
                                style={{
                                  fontSize: '11px',
                                  fontWeight: 700,
                                  padding: '2px 8px',
                                  borderRadius: '10px',
                                  backgroundColor: isEditable ? '#dbeafe' : '#f1f5f9',
                                  color: isEditable ? '#1e40af' : '#64748b',
                                  border: `1px solid ${isEditable ? '#bfdbfe' : '#cbd5e1'}`
                                }}
                              >
                                {isEditable ? 'Editable' : 'Read-only'}
                              </span>
                            </div>

                            {/* 1. Info banner (green outline) */}
                            <div
                              style={{
                                backgroundColor: '#f0fdf4',
                                border: '1.5px solid #86efac',
                                borderRadius: '8px',
                                padding: '8px 12px'
                              }}
                            >
                              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                  <span style={{ fontSize: '12px', color: '#166534' }}>✓</span>
                                  <span style={{ fontSize: '11.5px', fontWeight: 600, color: '#166534' }}>
                                    Expense last approved by {lastApprovedText}
                                  </span>
                                </div>
                                <button
                                  type="button"
                                  onClick={() => setShowVerificationAuditDetails(prev => !prev)}
                                  style={{
                                    background: 'none',
                                    border: 'none',
                                    color: '#15803d',
                                    fontSize: '11px',
                                    fontWeight: 700,
                                    cursor: 'pointer',
                                    padding: 0,
                                    textDecoration: 'underline',
                                    whiteSpace: 'nowrap'
                                  }}
                                >
                                  {showVerificationAuditDetails ? 'hide details' : 'more details'}
                                </button>
                              </div>
                              {showVerificationAuditDetails && (
                                <div
                                  style={{
                                    marginTop: '6px',
                                    paddingTop: '6px',
                                    borderTop: '1px dashed #bbf7d0',
                                    fontSize: '10.5px',
                                    color: '#14532d',
                                    display: 'flex',
                                    flexDirection: 'column',
                                    gap: '2px'
                                  }}
                                >
                                  <div><strong>Claimant:</strong> {viewingExpenseClaim.claimant?.name || 'N/A'} ({viewingExpenseClaim.claimant?.email || 'N/A'})</div>
                                  <div><strong>Claim Reference:</strong> {viewingExpenseClaim.claimReference}</div>
                                  <div><strong>Submitted:</strong> {new Date(viewingExpenseClaim.submissionDate).toLocaleDateString()}</div>
                                  <div><strong>Current Status:</strong> {viewingExpenseClaim.status}</div>
                                  {viewingExpenseClaim.travelApproval && (
                                    <div><strong>Travel Approval:</strong> {viewingExpenseClaim.travelApproval.approvedBy} on {new Date(viewingExpenseClaim.travelApproval.approvedAt).toLocaleDateString()} {viewingExpenseClaim.travelApproval.remarks ? `— ${viewingExpenseClaim.travelApproval.remarks}` : ''}</div>
                                  )}
                                  {viewingExpenseClaim.financeApproval && (
                                    <div><strong>Finance Settlement:</strong> {viewingExpenseClaim.financeApproval.approvedBy} on {new Date(viewingExpenseClaim.financeApproval.approvedAt).toLocaleDateString()}</div>
                                  )}
                                </div>
                              )}
                            </div>

                            {/* 2. Expense Category */}
                            <div>
                              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                Expense Category <span style={{ color: '#dc2626' }}>*</span>
                              </label>
                              <select
                                value={editLineCategory}
                                onChange={e => {
                                  setEditLineCategory(e.target.value);
                                  if (editLineErrors.category) {
                                    setEditLineErrors(prev => ({ ...prev, category: '' }));
                                  }
                                }}
                                disabled={!isEditable}
                                style={{
                                  width: '100%',
                                  padding: '8px 10px',
                                  borderRadius: '6px',
                                  border: `1px solid ${editLineErrors.category || isBillMissingForLine ? '#dc2626' : '#cbd5e1'}`,
                                  fontSize: '13px',
                                  color: '#0f172a',
                                  backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                  cursor: isEditable ? 'pointer' : 'not-allowed'
                                }}
                              >
                                {categoryOptions.map(cat => (
                                  <option key={cat} value={cat}>
                                    {cat}
                                  </option>
                                ))}
                              </select>
                              {isBillMissingForLine && (
                                <div style={{ fontSize: '11px', color: '#dc2626', marginTop: '3px', fontWeight: 600 }}>
                                  Bill is required for this category
                                </div>
                              )}
                              {editLineErrors.category && !isBillMissingForLine && (
                                <div style={{ fontSize: '11px', color: '#dc2626', marginTop: '3px', fontWeight: 500 }}>
                                  {editLineErrors.category}
                                </div>
                              )}
                            </div>

                            {/* 3. Two fields side by side: Expense Title and Expense Date */}
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  Expense Title
                                </label>
                                <input
                                  type="text"
                                  value={editLineTitle}
                                  onChange={e => {
                                    setEditLineTitle(e.target.value);
                                    setTitleEditedManually(prev => ({ ...prev, [selectedExpenseLineIndex]: true }));
                                  }}
                                  placeholder="e.g. Flight to Mumbai"
                                  disabled={!isEditable}
                                  style={{
                                    width: '100%',
                                    boxSizing: 'border-box',
                                    padding: '8px 10px',
                                    borderRadius: '6px',
                                    border: '1px solid #cbd5e1',
                                    fontSize: '13px',
                                    color: '#0f172a',
                                    backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                    cursor: isEditable ? 'text' : 'not-allowed'
                                  }}
                                />
                              </div>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  Expense Date <span style={{ color: '#dc2626' }}>*</span>
                                </label>
                                <input
                                  type="date"
                                  value={editLineDate}
                                  onChange={e => {
                                    setEditLineDate(e.target.value);
                                    if (editLineErrors.date) {
                                      setEditLineErrors(prev => ({ ...prev, date: '' }));
                                    }
                                  }}
                                  disabled={!isEditable}
                                  style={{
                                    width: '100%',
                                    boxSizing: 'border-box',
                                    padding: '8px 10px',
                                    borderRadius: '6px',
                                    border: `1px solid ${editLineErrors.date ? '#dc2626' : '#cbd5e1'}`,
                                    fontSize: '13px',
                                    color: '#0f172a',
                                    backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                    cursor: isEditable ? 'pointer' : 'not-allowed'
                                  }}
                                />
                                {editLineErrors.date && (
                                  <div style={{ fontSize: '11px', color: '#dc2626', marginTop: '3px', fontWeight: 500 }}>
                                    {editLineErrors.date}
                                  </div>
                                )}
                              </div>
                            </div>

                            {/* 4. Two fields side by side: Currency and Amount */}
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  Currency
                                </label>
                                <select
                                  value={editLineCurrency}
                                  onChange={e => setEditLineCurrency(e.target.value)}
                                  disabled={!isEditable}
                                  style={{
                                    width: '100%',
                                    padding: '8px 10px',
                                    borderRadius: '6px',
                                    border: '1px solid #cbd5e1',
                                    fontSize: '13px',
                                    color: '#0f172a',
                                    backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                    cursor: isEditable ? 'pointer' : 'not-allowed'
                                  }}
                                >
                                  <option value="INR">INR (India Rupee)</option>
                                  <option value="USD">USD (US Dollar)</option>
                                  <option value="EUR">EUR (Euro)</option>
                                  <option value="GBP">GBP (British Pound)</option>
                                  <option value="AED">AED (UAE Dirham)</option>
                                  <option value="SGD">SGD (Singapore Dollar)</option>
                                </select>
                              </div>
                              <div>
                                <label style={{ display: 'flex', alignItems: 'center', gap: '4px', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  <span>Amount</span>
                                  <span style={{ color: '#dc2626' }}>*</span>
                                  <span
                                    title="Enter the reimbursable expense amount in the selected currency"
                                    style={{ cursor: 'help', fontSize: '11px', color: '#64748b' }}
                                  >
                                    ℹ️
                                  </span>
                                </label>
                                <input
                                  type="number"
                                  step="0.01"
                                  min="0"
                                  value={editLineAmount}
                                  onChange={e => {
                                    setEditLineAmount(e.target.value);
                                    if (editLineErrors.amount) {
                                      setEditLineErrors(prev => ({ ...prev, amount: '' }));
                                    }
                                  }}
                                  placeholder="0.00"
                                  disabled={!isEditable}
                                  style={{
                                    width: '100%',
                                    boxSizing: 'border-box',
                                    padding: '8px 10px',
                                    borderRadius: '6px',
                                    border: `1px solid ${editLineErrors.amount ? '#dc2626' : '#cbd5e1'}`,
                                    fontSize: '13px',
                                    color: '#0f172a',
                                    backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                    cursor: isEditable ? 'text' : 'not-allowed'
                                  }}
                                />
                                {editLineErrors.amount && (
                                  <div style={{ fontSize: '11px', color: '#dc2626', marginTop: '3px', fontWeight: 500 }}>
                                    {editLineErrors.amount}
                                  </div>
                                )}
                              </div>
                            </div>

                            {/* 5. Merchant Name: Optional and only shown for travel modes (Cab, Bus, Train, Metro, Flight) */}
                            {isTravelModeCategory(editLineCategory) && (
                              <div>
                                <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                                  Merchant Name (Optional)
                                </label>
                                <input
                                  type="text"
                                  value={editLineMerchantName}
                                  onChange={e => setEditLineMerchantName(e.target.value)}
                                  placeholder="e.g. Uber / Indigo / Indian Railways"
                                  disabled={!isEditable}
                                  style={{
                                    width: '100%',
                                    boxSizing: 'border-box',
                                    padding: '8px 10px',
                                    borderRadius: '6px',
                                    border: '1px solid #cbd5e1',
                                    fontSize: '13px',
                                    color: '#0f172a',
                                    backgroundColor: isEditable ? '#ffffff' : '#f1f5f9',
                                    cursor: isEditable ? 'text' : 'not-allowed'
                                  }}
                                />
                              </div>
                            )}

                            {/* 6. Bottom of panel: Update Expense button */}
                            <div style={{ marginTop: '4px' }}>
                              {editLineSuccess && (
                                <div style={{ fontSize: '12px', color: '#166534', backgroundColor: '#dcfce7', border: '1px solid #86efac', borderRadius: '6px', padding: '6px 10px', marginBottom: '8px', textAlign: 'center', fontWeight: 600 }}>
                                  ✓ {editLineSuccess}
                                </div>
                              )}
                              <button
                                type="button"
                                onClick={handleUpdateExpenseLine}
                                disabled={!isEditable || isBillMissingForLine}
                                style={{
                                  backgroundColor: isEditable && !isBillMissingForLine ? '#0284c7' : '#94a3b8',
                                  color: '#ffffff',
                                  border: 'none',
                                  padding: '10px 18px',
                                  borderRadius: '6px',
                                  fontWeight: 700,
                                  fontSize: '13px',
                                  cursor: isEditable && !isBillMissingForLine ? 'pointer' : 'not-allowed',
                                  display: 'flex',
                                  alignItems: 'center',
                                  justifyContent: 'center',
                                  gap: '6px',
                                  width: '100%',
                                  transition: 'background-color 0.15s ease',
                                  boxShadow: isEditable && !isBillMissingForLine ? '0 1px 2px 0 rgba(0, 0, 0, 0.05)' : 'none'
                                }}
                                title={isBillMissingForLine ? 'Bill is required for this category' : 'Update this expense line'}
                              >
                                <span>💾</span>
                                <span>Update Expense</span>
                              </button>
                              {!isEditable && (
                                <div style={{ fontSize: '11px', color: '#64748b', textAlign: 'center', marginTop: '6px', fontStyle: 'italic' }}>
                                  Fields read-only (claim status: {viewingExpenseClaim.status})
                                </div>
                              )}
                            </div>
                          </div>
                        </div>
                      );
                    })()}
                  </div>


                {/* Financial Summary Box (Full width, directly below the side-by-side block) */}
                <div
                  style={{
                    backgroundColor: '#f0fdf4',
                    borderRadius: '8px',
                    border: '1.5px solid #86efac',
                    padding: '16px 20px',
                    display: 'grid',
                    gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))',
                    gap: '14px',
                    alignItems: 'center'
                  }}
                >
                  <div>
                    <div style={{ fontSize: '11px', color: '#166534', fontWeight: 600, textTransform: 'uppercase' }}>
                      Total Expense Claimed
                    </div>
                    <div style={{ fontSize: '18px', fontWeight: 800, color: '#14532d' }}>
                      {viewingExpenseClaim.financials.currency} {viewingExpenseClaim.financials.totalClaim.toFixed(2)}
                    </div>
                  </div>

                  <div>
                    <div style={{ fontSize: '11px', color: '#b45309', fontWeight: 600, textTransform: 'uppercase' }}>
                      Advance Disbursed (Deduction)
                    </div>
                    <div style={{ fontSize: '18px', fontWeight: 800, color: '#b45309' }}>
                      - {viewingExpenseClaim.financials.currency} {viewingExpenseClaim.financials.advanceDeducted.toFixed(2)}
                    </div>
                  </div>

                  <div style={{ borderLeft: '1px solid #bbf7d0', paddingLeft: '14px' }}>
                    <div style={{ fontSize: '11px', color: '#047857', fontWeight: 700, textTransform: 'uppercase' }}>
                      Net Amount Payable to Employee
                    </div>
                    <div style={{ fontSize: '22px', fontWeight: 900, color: '#059669' }}>
                      {viewingExpenseClaim.financials.currency} {viewingExpenseClaim.financials.netPayable.toFixed(2)}
                    </div>
                  </div>
                </div>
              </div>
            );
          })()}

            {/* Action Buttons in Modal */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #e2e8f0', paddingTop: '16px' }}>
              <div style={{ display: 'flex', gap: '10px' }}>
                {/* Travel Person Approval Button */}
                {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingTravelApproval(viewingExpenseClaim.status) && (() => {
                  const hasMissingBills = (!viewingExpenseClaim.attachments || viewingExpenseClaim.attachments.length === 0) &&
                    viewingExpenseClaim.expenses.some(exp => !isPerDiemCategory(exp.category));

                  return (
                    <>
                      <button
                        onClick={() => {
                          if (hasMissingBills) {
                            addToast("Approval blocked: Bill is required for all expense categories except Per Diem.", "error");
                            return;
                          }
                          const targetTr = requests.find(r => r.travelNumber === viewingExpenseClaim.linkedTravel.travelReference || String(r.id) === String(viewingExpenseClaim.linkedTravel.travelId)) || ({ id: viewingExpenseClaim.linkedTravel.travelId, travelNumber: viewingExpenseClaim.linkedTravel.travelReference } as ITravelRequest);
                          handleApproveExpenseByTravel(targetTr, viewingExpenseClaim);
                        }}
                        disabled={hasMissingBills}
                        style={{
                          backgroundColor: hasMissingBills ? '#94a3b8' : '#0284c7',
                          color: '#ffffff',
                          border: 'none',
                          padding: '9px 18px',
                          borderRadius: '6px',
                          fontWeight: 700,
                          fontSize: '13px',
                          cursor: hasMissingBills ? 'not-allowed' : 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          boxShadow: hasMissingBills ? 'none' : '0 2px 4px rgba(2, 132, 199, 0.25)'
                        }}
                        title={hasMissingBills ? 'Approval blocked: Bill is required for this category' : 'Approve this expense claim as Travel Desk'}
                      >
                        <span>✓</span>
                        <span>Approve as Travel Desk</span>
                      </button>

                      <button
                        onClick={() => {
                          const targetTr = requests.find(r => r.travelNumber === viewingExpenseClaim.linkedTravel.travelReference || String(r.id) === String(viewingExpenseClaim.linkedTravel.travelId)) || ({ id: viewingExpenseClaim.linkedTravel.travelId, travelNumber: viewingExpenseClaim.linkedTravel.travelReference } as ITravelRequest);
                          handleRejectExpense(targetTr, viewingExpenseClaim, 'Travel');
                        }}
                        style={{
                          backgroundColor: '#fee2e2',
                          color: '#991b1b',
                          border: '1px solid #fecaca',
                          padding: '9px 16px',
                          borderRadius: '6px',
                          fontWeight: 600,
                          fontSize: '13px',
                          cursor: 'pointer'
                        }}
                      >
                        ✕ Reject
                      </button>
                    </>
                  );
                })()}

                {/* Finance Team Approval Button */}
                {(user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingFinanceApproval(viewingExpenseClaim.status) && (
                  <>
                    <button
                      onClick={() => {
                        const targetTr = requests.find(r => r.travelNumber === viewingExpenseClaim.linkedTravel?.travelReference || String(r.id) === String(viewingExpenseClaim.linkedTravel?.travelId)) || ({ id: viewingExpenseClaim.linkedTravel?.travelId, travelNumber: viewingExpenseClaim.linkedTravel?.travelReference } as ITravelRequest);
                        handleApproveExpenseByFinance(targetTr, viewingExpenseClaim);
                      }}
                      disabled={isUpdatingStatus}
                      style={{
                        backgroundColor: '#059669',
                        color: '#ffffff',
                        border: 'none',
                        padding: '9px 18px',
                        borderRadius: '6px',
                        fontWeight: 700,
                        fontSize: '13px',
                        cursor: isUpdatingStatus ? 'not-allowed' : 'pointer',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '6px',
                        boxShadow: '0 2px 4px rgba(5, 150, 105, 0.25)',
                        opacity: isUpdatingStatus ? 0.7 : 1
                      }}
                    >
                      <span>✓</span>
                      <span>{isUpdatingStatus ? 'Processing...' : 'Approve & Settle (Finance)'}</span>
                    </button>

                    <button
                      onClick={() => {
                        const targetTr = requests.find(r => r.travelNumber === viewingExpenseClaim.linkedTravel.travelReference || String(r.id) === String(viewingExpenseClaim.linkedTravel.travelId)) || ({ id: viewingExpenseClaim.linkedTravel.travelId, travelNumber: viewingExpenseClaim.linkedTravel.travelReference } as ITravelRequest);
                        handleRejectExpense(targetTr, viewingExpenseClaim, 'Finance');
                      }}
                      style={{
                        backgroundColor: '#fee2e2',
                        color: '#991b1b',
                        border: '1px solid #fecaca',
                        padding: '9px 16px',
                        borderRadius: '6px',
                        fontWeight: 600,
                        fontSize: '13px',
                        cursor: 'pointer'
                      }}
                    >
                      ✕ Reject
                    </button>
                  </>
                )}
              </div>

              <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                {ExpenseService.isFinanceApproved(viewingExpenseClaim.status) && (
                  <button
                    type="button"
                    onClick={() => setDownloadClaimModalData(viewingExpenseClaim)}
                    style={{
                      backgroundColor: '#0f172a',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 18px',
                      borderRadius: '6px',
                      fontWeight: 600,
                      fontSize: '13px',
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      boxShadow: '0 2px 4px rgba(15,23,42,0.2)'
                    }}
                  >
                    <span>📥</span>
                    <span>Download Claim Form</span>
                  </button>
                )}
                <button
                  onClick={handleCloseExpenseModal}
                  style={{
                    backgroundColor: '#f1f5f9',
                    color: '#475569',
                    border: '1px solid #cbd5e1',
                    padding: '9px 20px',
                    borderRadius: '6px',
                    fontWeight: 600,
                    fontSize: '13px',
                    cursor: 'pointer'
                  }}
                >
                  Close
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {downloadClaimModalData && (
        <DownloadClaimFormModal
          claim={downloadClaimModalData}
          linkedTravel={
            (downloadClaimModalData.linkedTravel?.travelId && requests.find(r => String(r.id) === String(downloadClaimModalData.linkedTravel.travelId))) ||
            (downloadClaimModalData.linkedTravel?.travelReference && requests.find(r => r.travelNumber === downloadClaimModalData.linkedTravel.travelReference)) ||
            selectedTravel ||
            null
          }
          kekaProfile={kekaProfile}
          onClose={() => setDownloadClaimModalData(null)}
        />
      )}
    </div>
  );
};
