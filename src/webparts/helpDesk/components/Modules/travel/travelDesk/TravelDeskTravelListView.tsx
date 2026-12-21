import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { IProjectData, ITravelRequest } from '../../../../services/TravelSPService';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { IEmployeeProfile } from '../../../../types/directory';
import {
  TripType,
  TypeOfTravel
} from '../../../../constants/travelStatuses';
import { LocationAutocomplete } from '../../LocationAutocomplete';
import {
  ITravelSchemaCheckResult,
  doesExpenseClaimMatchTravel,
  isOwnTravelRequest,
  isTravelApprovedForExpense
} from '../services/TravelDeskService';
import {
  TravelWorkflowStatus,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  isHrRequiredForTravel,
  isPendingHrReviewStatus
} from '../types/travelTypes';
import styles from '../../../wireframe.module.scss';

export interface ITravelDeskTravelListViewProps {
  user: IUserInfo;
  context: WebPartContext;
  requests: ITravelRequest[];
  expenseClaims: IExpensePayload[];
  projects: IProjectData[];
  schemaStatus: ITravelSchemaCheckResult | null;
  expenseCheckError: string | null;
  isLoading: boolean;
  isRefreshing: boolean;
  onRefresh: () => void;
  onSelectTravel: (travel: ITravelRequest) => void;
  onAddExpense: (travel: ITravelRequest) => void;
  onCreateRequest: (params: {
    mode: 'Self' | 'OnBehalf';
    payload: {
      requestedBy: string;
      employeeName: string;
      employeeId: string;
      designation: string;
      department: string;
      du: string;
      businessUnit: string;
      reportingManager: string;
      projectName: string;
      projectCode: string;
      subproject: string;
      travelType: TypeOfTravel;
      typeOfTravel: TypeOfTravel;
      tripType: TripType;
      modeOfTransport: string;
      travelClass: string;
      origin: string;
      destination: string;
      departureDate: string;
      returnDate: string;
      purpose: string;
      travelArrangedByCompany: boolean;
      accommodationArrangedByCompany: boolean;
      travelAdvanceRequired: boolean;
      advanceAmount: number;
      anticipatedCost: number;
      estimatedCost: number;
      totalCost?: number;
      forexExchange: string;
      currency: string;
      onBehalfEmployee?: string;
      onBehalfNote?: string;
    };
  }) => Promise<void>;
}

const TRIP_TYPES: TripType[] = ['Domestic', 'International'];
const TRAVEL_TYPES: TypeOfTravel[] = ['Business', 'Deputation'];
const TRANSPORT_MODES = ['Flight', 'Train', 'Bus', 'Cab'] as const;
const FOREX_CURRENCIES = ['USD', 'EUR', 'GBP', 'AED', 'SGD', 'JPY', 'AUD'] as const;

const controlStyle: React.CSSProperties = {
  padding: '9px 12px',
  borderRadius: '6px',
  border: '1px solid #cbd5e1',
  fontSize: '13px',
  backgroundColor: '#ffffff'
};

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

const stateBoxStyle: React.CSSProperties = {
  padding: '48px 24px',
  textAlign: 'center',
  backgroundColor: '#ffffff',
  borderRadius: '10px',
  border: '1px solid #e2e8f0'
};

const getTodayLocalDateStr = (): string => {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1);
  const d = String(now.getDate());
  return `${y}-${m.length < 2 ? '0' + m : m}-${d.length < 2 ? '0' + d : d}`;
};

const cleanProfileText = (val?: string | null): string => {
  const trimmed = (val || '').trim();
  const lower = trimmed.toLowerCase();
  if (
    !trimmed ||
    trimmed === '\u2014' ||
    trimmed === '-' ||
    lower === 'not available' ||
    lower === 'n/a' ||
    lower === 'none'
  ) {
    return '';
  }
  return trimmed;
};

export const TravelDeskTravelListView: React.FC<ITravelDeskTravelListViewProps> = ({
  user,
  context,
  requests,
  expenseClaims,
  projects,
  schemaStatus,
  expenseCheckError,
  isLoading,
  isRefreshing,
  onRefresh,
  onSelectTravel,
  onAddExpense,
  onCreateRequest
}) => {
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [scopeFilter, setScopeFilter] = React.useState<'all' | 'actionable' | 'onbehalf' | 'mine'>('all');
  const [sortOrder, setSortOrder] = React.useState<'newest' | 'oldest'>('newest');

  // Create / On-Behalf modal state
  const [modalMode, setModalMode] = React.useState<'Self' | 'OnBehalf' | null>(null);
  const [isLoadingProfile, setIsLoadingProfile] = React.useState<boolean>(false);
  const [isDuFromProfile, setIsDuFromProfile] = React.useState<boolean>(false);

  // Employee search (On-Behalf)
  const [empSearchQuery, setEmpSearchQuery] = React.useState<string>('');
  const [empSearchResults, setEmpSearchResults] = React.useState<IEmployeeProfile[]>([]);
  const [isSearchingEmp, setIsSearchingEmp] = React.useState<boolean>(false);
  const [empSearchError, setEmpSearchError] = React.useState<string | null>(null);
  const [selectedOnBehalfEmp, setSelectedOnBehalfEmp] = React.useState<IEmployeeProfile | null>(null);
  const [onBehalfNote, setOnBehalfNote] = React.useState<string>('');

  // Form fields
  const [requestedBy, setRequestedBy] = React.useState<string>(user.displayName || '');
  const [profileEmail, setProfileEmail] = React.useState<string>(user.email || '');
  const [employeeId, setEmployeeId] = React.useState<string>('');
  const [designation, setDesignation] = React.useState<string>('');
  const [department, setDepartment] = React.useState<string>(user.department || '');
  const [du, setDu] = React.useState<string>('');
  const [businessUnit, setBusinessUnit] = React.useState<string>('');
  const [reportingManager, setReportingManager] = React.useState<string>('');

  const [tripType, setTripType] = React.useState<TripType>('Domestic');
  const [travelType, setTravelType] = React.useState<string>('Business');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  const [origin, setOrigin] = React.useState<string>('');
  const [destination, setDestination] = React.useState<string>('');
  const [departureDate, setDepartureDate] = React.useState<string>('');
  const [returnDate, setReturnDate] = React.useState<string>('');
  const [projectName, setProjectName] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('');
  const [subproject, setSubproject] = React.useState<string>('');
  const [purpose, setPurpose] = React.useState<string>('');
  const [anticipatedCost, setAnticipatedCost] = React.useState<string>('');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  const [travelArrangedByCompany, setTravelArrangedByCompany] = React.useState<boolean>(true);
  const [accommodationArrangedByCompany, setAccommodationArrangedByCompany] = React.useState<boolean>(true);
  const [travelAdvanceRequired, setTravelAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');
  const [formErrors, setFormErrors] = React.useState<string[]>([]);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);

  const counts = React.useMemo(() => {
    const norm = (s?: string): string => (s || '').trim().toLowerCase();
    return {
      total: requests.length,
      rm: requests.filter(r => {
        const s = norm(r.status);
        return s === 'pending reporting manager' || s === 'request submitted';
      }).length,
      hr: requests.filter(r => isPendingHrReviewStatus(r.status)).length,
      fin: requests.filter(r => norm(r.status).indexOf('pending finance') !== -1).length,
      pa: requests.filter(r => norm(r.status).indexOf('pending purchase admin') !== -1).length,
      adminApproved: requests.filter(r => {
        const s = norm(r.status);
        return s === 'pending md approval';
      }).length,
      ok: requests.filter(r => isTravelApprovedForExpense(r.status)).length
    };
  }, [requests]);

  const filteredRequests = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const sf = statusFilter.trim().toLowerCase();

    return requests
      .filter(r => {
        if (scopeFilter === 'actionable') {
          const rs = (r.status || '').trim().toLowerCase();
          if (rs !== 'pending md approval') return false;
        } else if (scopeFilter === 'onbehalf') {
          if ((r.raisedMode || '').trim().toLowerCase() !== 'onbehalf') return false;
        } else if (scopeFilter === 'mine') {
          if (!isOwnTravelRequest(r, user)) return false;
        }

        if (statusFilter !== 'All') {
          const rs = (r.status || '').trim().toLowerCase();
          if (sf === 'pending reporting manager') {
            if (rs !== 'pending reporting manager' && rs !== 'request submitted') return false;
          } else if (sf === 'pending hr review') {
            if (!isPendingHrReviewStatus(r.status)) return false;
          } else if (sf === 'pending finance review') {
            if (rs.indexOf('pending finance') === -1 && rs !== 'finance approved') return false;
          } else if (sf === 'pending purchase admin') {
            if (rs.indexOf('pending purchase admin') === -1) return false;
          } else if (sf === 'pending md approval') {
            if (rs !== 'pending md approval') return false;
          } else if (sf === 'admin approved') {
            if (rs !== 'admin approved' && rs !== 'admin_approved') return false;
          } else if (sf === 'approved') {
            if (!isTravelApprovedForExpense(r.status)) return false;
          } else if (sf === 'rejected') {
            if (rs.indexOf('reject') === -1) return false;
          } else if (sf === 'cancelled') {
            if (rs.indexOf('cancel') === -1) return false;
          } else if (rs !== sf) {
            return false;
          }
        }

        if (q) {
          const hay = [
            r.travelNumber,
            r.requestedBy,
            r.employeeName,
            r.onBehalfEmployee,
            r.destination,
            r.origin,
            r.projectName,
            r.projectCode,
            getEffectiveTypeOfTravel(r)
          ]
            .filter(Boolean)
            .join(' ')
            .toLowerCase();
          if (hay.indexOf(q) === -1) return false;
        }

        return true;
      })
      .sort((a, b) => {
        const aId = Number(a.id) || 0;
        const bId = Number(b.id) || 0;
        return sortOrder === 'newest' ? bId - aId : aId - bId;
      });
  }, [requests, searchQuery, statusFilter, scopeFilter, sortOrder, user]);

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

  const applyProfileToForm = React.useCallback((profile: IEmployeeProfile | null, fallbackName: string, fallbackEmail: string, fallbackDept: string): void => {
    if (profile) {
      setRequestedBy(
        (profile.displayName && profile.displayName !== 'Current User' ? profile.displayName : '') ||
        fallbackName ||
        ''
      );
      setProfileEmail(profile.email || fallbackEmail || '');
      setEmployeeId(profile.employeeId || '');
      setDesignation(profile.designation || '');
      setDepartment(cleanProfileText(profile.department) || fallbackDept || '');
      setBusinessUnit(cleanProfileText(profile.businessUnit));
      const mgrName = cleanProfileText(profile.reportingManager?.name);
      setReportingManager(
        mgrName && mgrName.toLowerCase() !== 'reporting manager' ? mgrName : ''
      );
      const fetchedDu = cleanProfileText(profile.du);
      if (fetchedDu) {
        setDu(fetchedDu);
        setIsDuFromProfile(true);
      } else {
        setDu('');
        setIsDuFromProfile(false);
      }
    } else {
      setRequestedBy(fallbackName || '');
      setProfileEmail(fallbackEmail || '');
      setEmployeeId('');
      setDesignation('');
      setDepartment(fallbackDept || '');
      setBusinessUnit('');
      setReportingManager('');
      setDu('');
      setIsDuFromProfile(false);
    }
  }, []);

  const resetModalForm = (nextMode: 'Self' | 'OnBehalf'): void => {
    setFormErrors([]);
    setEmpSearchQuery('');
    setEmpSearchResults([]);
    setEmpSearchError(null);
    setSelectedOnBehalfEmp(null);
    setOnBehalfNote('');
    setTripType('Domestic');
    setTravelType('Business');
    setModeOfTransport('Flight');
    setOrigin('');
    setDestination('');
    setDepartureDate('');
    setReturnDate('');
    setProjectName('');
    setProjectCode('');
    setSubproject('');
    setPurpose('');
    setAnticipatedCost('');
    setTotalCost('');
    setForexExchange('USD');
    setTravelArrangedByCompany(true);
    setAccommodationArrangedByCompany(true);
    setTravelAdvanceRequired(false);
    setAdvanceAmount('');
    if (nextMode === 'OnBehalf') {
      applyProfileToForm(null, '', '', '');
    } else {
      applyProfileToForm(null, user.displayName || '', user.email || '', user.department || '');
    }
  };

  const handleOpenModal = (nextMode: 'Self' | 'OnBehalf'): void => {
    resetModalForm(nextMode);
    setModalMode(nextMode);

    if (nextMode === 'Self') {
      setIsLoadingProfile(true);
      const dir = EmployeeDirectoryService.fromContext(context);
      (user.email ? dir.getEmployeeProfile(user.email) : dir.getCurrentUserProfile())
        .then(profile => {
          applyProfileToForm(profile, user.displayName || '', user.email || '', user.department || '');
          setIsLoadingProfile(false);
        })
        .catch(() => {
          applyProfileToForm(null, user.displayName || '', user.email || '', user.department || '');
          setIsLoadingProfile(false);
        });
    } else {
      setIsLoadingProfile(false);
      setIsDuFromProfile(false);
    }
  };

  const handleEmployeeSearch = async (): Promise<void> => {
    const q = empSearchQuery.trim();
    if (!q) {
      setEmpSearchResults([]);
      setEmpSearchError('Enter an employee name or email to search.');
      return;
    }
    setIsSearchingEmp(true);
    setEmpSearchError(null);
    try {
      const dir = EmployeeDirectoryService.fromContext(context);
      const results =
        q.indexOf('@') !== -1
          ? await dir.getEmployeeProfile(q).then(p => (p ? [p] : []))
          : await dir.searchEmployees(q);
      setEmpSearchResults(results);
      if (results.length === 0) {
        setEmpSearchError(`No employees found matching "${q}" in Keka or Microsoft Graph.`);
      }
    } catch (err: any) {
      setEmpSearchError(err?.message || 'Employee search failed.');
      setEmpSearchResults([]);
    } finally {
      setIsSearchingEmp(false);
    }
  };

  const handleSelectOnBehalfEmployee = async (emp: IEmployeeProfile): Promise<void> => {
    setSelectedOnBehalfEmp(emp);
    setEmpSearchResults([]);
    setEmpSearchError(null);
    setEmpSearchQuery(emp.displayName ? `${emp.displayName} (${emp.email})` : emp.email);
    setIsLoadingProfile(true);
    try {
      const dir = EmployeeDirectoryService.fromContext(context);
      const fullProfile = emp.email ? await dir.getEmployeeProfile(emp.email) : emp;
      setSelectedOnBehalfEmp(fullProfile);
      applyProfileToForm(
        fullProfile,
        emp.displayName || emp.email,
        emp.email || '',
        cleanProfileText(emp.department)
      );
    } catch {
      applyProfileToForm(
        emp,
        emp.displayName || emp.email,
        emp.email || '',
        cleanProfileText(emp.department)
      );
    } finally {
      setIsLoadingProfile(false);
    }
  };

  const handleProjectNameChange = (val: string): void => {
    setProjectName(val);
    const matches = projects.filter(p => (p.account || p.projectName) === val);
    if (matches.length > 0) {
      const first = matches[0];
      setProjectCode(first.projectCode || '');
      setSubproject(first.subproject || first.projectName || '');
      if (first.department) setDepartment(first.department);
      if (!isDuFromProfile && first.du) setDu(first.du);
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
      if (!isDuFromProfile && match.du) setDu(match.du);
      if (match.businessUnit) setBusinessUnit(match.businessUnit);
    }
  };

  const handleModalSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    if (!modalMode || isSubmitting) return;

    const errors: string[] = [];
    const todayStr = getTodayLocalDateStr();
    const isInternational = tripType === 'International';

    if (modalMode === 'OnBehalf' && (!selectedOnBehalfEmp || !requestedBy.trim())) {
      errors.push('Select an employee for the On-Behalf Travel Request.');
    }
    if (!travelType || (travelType !== 'Business' && travelType !== 'Deputation')) {
      errors.push('Type of Travel is mandatory (Business or Deputation).');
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

    const antCostNum = Number(anticipatedCost);
    if (!anticipatedCost || isNaN(antCostNum) || antCostNum <= 0) {
      errors.push('Anticipated Travel Cost is mandatory and must be greater than 0.');
    }

    const totCostNum = Number(totalCost);
    if (isInternational && (!totalCost || isNaN(totCostNum) || totCostNum <= 0)) {
      errors.push('Total Cost is mandatory for International trips and must be greater than 0.');
    }

    if (travelAdvanceRequired) {
      const advNum = Number(advanceAmount);
      if (!advanceAmount || isNaN(advNum) || advNum <= 0) {
        errors.push('Enter a valid positive Advance Amount when Travel Advance is required.');
      }
    }

    if (errors.length > 0) {
      setFormErrors(errors);
      return;
    }

    setFormErrors([]);
    setIsSubmitting(true);
    try {
      const effectiveCurrency = isInternational ? forexExchange : 'INR';
      const targetEmployeeStr =
        modalMode === 'OnBehalf'
          ? selectedOnBehalfEmp?.email
            ? `${requestedBy.trim()} (${selectedOnBehalfEmp.email})`
            : requestedBy.trim()
          : undefined;

      await onCreateRequest({
        mode: modalMode,
        payload: {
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
          travelType: travelType as TypeOfTravel,
          typeOfTravel: travelType as TypeOfTravel,
          tripType,
          modeOfTransport,
          travelClass: modeOfTransport === 'Flight' ? 'Economy' : 'Standard',
          origin: origin.trim(),
          destination: destination.trim(),
          departureDate,
          returnDate,
          purpose: purpose.trim(),
          travelArrangedByCompany,
          accommodationArrangedByCompany,
          travelAdvanceRequired,
          advanceAmount: travelAdvanceRequired ? Number(advanceAmount) || 0 : 0,
          anticipatedCost: antCostNum,
          estimatedCost: antCostNum,
          totalCost: isInternational ? totCostNum : undefined,
          forexExchange: effectiveCurrency,
          currency: effectiveCurrency,
          onBehalfEmployee: targetEmployeeStr,
          onBehalfNote: modalMode === 'OnBehalf' ? onBehalfNote.trim() : undefined
        }
      });
      setModalMode(null);
    } catch (err: any) {
      setFormErrors([err?.message || 'Failed to submit travel request.']);
    } finally {
      setIsSubmitting(false);
    }
  };

  const renderStatCard = (
    label: string,
    value: number,
    hint: string,
    accent: string,
    isActive: boolean,
    onClick: () => void,
    valueColor?: string
  ): JSX.Element => (
    <div
      className={styles.card}
      role="button"
      tabIndex={0}
      onClick={onClick}
      onKeyDown={e => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          onClick();
        }
      }}
      style={{
        padding: '16px',
        cursor: 'pointer',
        border: isActive ? `1.5px solid ${accent}` : undefined
      }}
    >
      <h3>{label}</h3>
      <div className={styles.value} style={valueColor ? { color: valueColor } : undefined}>
        {value}
      </div>
      <p>{hint}</p>
    </div>
  );

  return (
    <div>
      {/* Header */}
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>
            {'\u2708'} Travel Requests
          </div>
          <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
            Reporting Manager (Verify/Edit Cost) {'\u2192'} Travel Desk + HR (Docs) {'\u2192'} Finance {'\u2192'} Purchase Admin
          </div>
        </div>

        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
          <button
            type="button"
            onClick={() => handleOpenModal('OnBehalf')}
            style={{
              backgroundColor: '#0284c7',
              color: '#ffffff',
              border: 'none',
              borderRadius: '8px',
              padding: '10px 16px',
              fontWeight: 600,
              fontSize: '13px',
              cursor: 'pointer'
            }}
          >
            + On-Behalf Travel Request
          </button>
          <button
            type="button"
            onClick={() => handleOpenModal('Self')}
            style={{
              backgroundColor: '#2563eb',
              color: '#ffffff',
              border: 'none',
              borderRadius: '8px',
              padding: '10px 16px',
              fontWeight: 600,
              fontSize: '13px',
              cursor: 'pointer'
            }}
          >
            + New Travel Request
          </button>
        </div>
      </div>

      {/* Missing SharePoint Schema Banner (never falls back silently) */}
      {schemaStatus && !schemaStatus.isReady && (
        <div
          role="alert"
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            color: '#991b1b',
            borderRadius: '10px',
            padding: '14px 16px',
            marginBottom: '18px',
            fontSize: '12.5px',
            lineHeight: 1.5
          }}
        >
          <div style={{ fontWeight: 800, marginBottom: '4px' }}>
            SharePoint TravelRequest schema setup required
          </div>
          <div>{schemaStatus.errorMessage}</div>
        </div>
      )}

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
          <strong>Expense check notice:</strong> {expenseCheckError}
        </div>
      )}

      {/* Stat Cards */}
      <div className={styles.grid} style={{ marginBottom: '22px' }}>
        {renderStatCard(
          'Total Travel',
          counts.total,
          'Visible to Travel Desk',
          '#0f172a',
          statusFilter === 'All' && scopeFilter === 'all',
          () => {
            setStatusFilter('All');
            setScopeFilter('all');
          }
        )}
        {renderStatCard(
          'Pending Rep. Manager',
          counts.rm,
          'Own / On-Behalf pre-RM',
          '#d97706',
          statusFilter === TravelWorkflowStatus.PendingReportingManager,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingReportingManager);
          },
          '#d97706'
        )}
        {renderStatCard(
          'Pending HR Review',
          counts.hr,
          'Intl / Deputation with HR',
          '#0284c7',
          statusFilter === TravelWorkflowStatus.PendingHRReview,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingHRReview);
          },
          '#0284c7'
        )}
        {renderStatCard(
          'Pending Finance',
          counts.fin,
          'With Finance team',
          '#4f46e5',
          statusFilter === TravelWorkflowStatus.PendingFinanceReview,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingFinanceReview);
          },
          '#4f46e5'
        )}
        {renderStatCard(
          'Pending Purchase Admin',
          counts.pa,
          'With Purchase Admin',
          '#9333ea',
          statusFilter === TravelWorkflowStatus.PendingPurchaseAdmin,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingPurchaseAdmin);
          },
          '#9333ea'
        )}
        {renderStatCard(
          'Pending MD Approval',
          counts.adminApproved,
          'Ready for MD Approval',
          '#c2410c',
          statusFilter === TravelWorkflowStatus.PendingMDApproval,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.PendingMDApproval);
          },
          '#c2410c'
        )}
        {renderStatCard(
          'Approved',
          counts.ok,
          'Final approved trips',
          '#16a34a',
          statusFilter === TravelWorkflowStatus.Approved,
          () => {
            setScopeFilter('all');
            setStatusFilter(TravelWorkflowStatus.Approved);
          },
          '#15803d'
        )}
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
          placeholder="Search by Request #, Employee, Destination, Project..."
          style={{ ...controlStyle, flex: '1 1 260px' }}
        />
        <select
          value={scopeFilter}
          onChange={e => setScopeFilter(e.target.value as 'all' | 'actionable' | 'onbehalf' | 'mine')}
          style={controlStyle}
          aria-label="Scope filter"
        >
          <option value="all">All Visible Requests</option>
          <option value="actionable">Ready for MD Approval ({counts.adminApproved})</option>
          <option value="onbehalf">On-Behalf Requests</option>
          <option value="mine">My Own Requests</option>
        </select>
        <select
          value={statusFilter}
          onChange={e => setStatusFilter(e.target.value)}
          style={controlStyle}
          aria-label="Status filter"
        >
          <option value="All">All Statuses</option>
          <option value={TravelWorkflowStatus.PendingReportingManager}>Pending Reporting Manager</option>
          <option value={TravelWorkflowStatus.PendingHRReview}>Pending HR Review</option>
          <option value={TravelWorkflowStatus.PendingFinanceReview}>Pending Finance Review</option>
          <option value={TravelWorkflowStatus.PendingPurchaseAdmin}>Pending Purchase Admin</option>
          <option value={TravelWorkflowStatus.AdminApproved}>Admin Approved</option>
          <option value={TravelWorkflowStatus.PendingMDApproval}>Pending MD Approval (MD Action)</option>
          <option value={TravelWorkflowStatus.Approved}>Approved</option>
          <option value={TravelWorkflowStatus.Rejected}>Rejected</option>
          <option value={TravelWorkflowStatus.Cancelled}>Cancelled</option>
        </select>
        <select
          value={sortOrder}
          onChange={e => setSortOrder(e.target.value as 'newest' | 'oldest')}
          style={controlStyle}
          aria-label="Sort order"
        >
          <option value="newest">Newest First</option>
          <option value="oldest">Oldest First</option>
        </select>
        <button
          type="button"
          onClick={onRefresh}
          disabled={isRefreshing}
          style={{
            ...controlStyle,
            fontWeight: 600,
            cursor: isRefreshing ? 'wait' : 'pointer',
            backgroundColor: '#f8fafc'
          }}
        >
          {isRefreshing ? 'Refreshing...' : '\u21BB Refresh'}
        </button>
      </div>

      {/* Table */}
      {isLoading ? (
        <div style={stateBoxStyle}>
          <div style={{ fontSize: '14px', color: '#64748b' }}>
            Loading Travel Desk requests from SharePoint...
          </div>
        </div>
      ) : filteredRequests.length === 0 ? (
        <div style={stateBoxStyle}>
          <div style={{ fontSize: '30px', marginBottom: '8px' }}>{'\u2708'}</div>
          <div style={{ fontSize: '16px', fontWeight: 700, color: '#0f172a', marginBottom: '4px' }}>
            No travel requests found
          </div>
          <div style={{ fontSize: '13px', color: '#64748b' }}>
            Requests become visible to Travel Desk after Reporting Manager approval, or when raised directly as Own / On-Behalf requests.
          </div>
        </div>
      ) : (
        <div className={styles.tableContainer} style={{ overflowX: 'auto' }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>Request #</th>
                <th>Requested By</th>
                <th>Trip / Type of Travel / Transport</th>
                <th>Destination &amp; Dates</th>
                <th>Anticipated Cost</th>
                <th>Status</th>
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {filteredRequests.map(r => {
                const badge = getTravelStatusBadgeStyle(r.status);
                const tType = getEffectiveTypeOfTravel(r);
                const isDeputation = tType.toLowerCase() === 'deputation';
                const hrRequired = isHrRequiredForTravel(r);
                const curr = r.tripType === 'International' && r.forexExchange ? r.forexExchange : r.currency || 'INR';
                const cost = Number(r.anticipatedCost || r.estimatedCost || 0);
                const isOnBehalf = (r.raisedMode || '').trim().toLowerCase() === 'onbehalf';
                const isOwn = isOwnTravelRequest(r, user);
                const canMdApprove =
                  (r.status || '').trim().toLowerCase() === TravelWorkflowStatus.PendingMDApproval.toLowerCase();
                const hasLinkedExpense = expenseClaims.some(c => doesExpenseClaimMatchTravel(c, r));
                const canAddExpense = isOwn && isTravelApprovedForExpense(r.status);

                return (
                  <tr key={r.id} style={{ cursor: 'pointer' }} onClick={() => onSelectTravel(r)}>
                    <td style={{ fontWeight: 700, color: '#1d4ed8', whiteSpace: 'nowrap' }}>
                      {r.travelNumber}
                      {isOnBehalf && (
                        <div style={{ fontSize: '10.5px', fontWeight: 700, color: '#0369a1', marginTop: '3px' }}>
                          On-Behalf
                        </div>
                      )}
                      {isOwn && !isOnBehalf && (
                        <div style={{ fontSize: '10.5px', fontWeight: 700, color: '#4338ca', marginTop: '3px' }}>
                          My Request
                        </div>
                      )}
                    </td>
                    <td>
                      <div style={{ fontWeight: 600, color: '#0f172a' }}>
                        {r.requestedBy || r.employeeName || 'Employee'}
                      </div>
                      <div style={{ fontSize: '11.5px', color: '#64748b' }}>
                        {r.department || '—'}
                        {r.du ? ` \u2022 ${r.du}` : ''}
                      </div>
                    </td>
                    <td>
                      <div style={{ fontWeight: 600, color: '#0f172a' }}>
                        {r.tripType || 'Domestic'} {'\u2022'} {r.modeOfTransport || 'Flight'}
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
                          {tType}
                        </span>
                        {(r.projectName || r.projectCode) && (
                          <span style={{ fontSize: '11.5px', color: '#64748b' }}>
                            {r.projectName || ''}{r.projectCode ? ` (${r.projectCode})` : ''}
                          </span>
                        )}
                      </div>
                    </td>
                    <td style={{ fontSize: '12px', color: '#334155', whiteSpace: 'nowrap' }}>
                      <div style={{ fontWeight: 600, color: '#0f172a' }}>
                        {r.origin ? `${r.origin} \u2192 ${r.destination}` : r.destination}
                      </div>
                      <div style={{ color: '#64748b', marginTop: '2px' }}>
                        {r.departureDate || '-'} to {r.returnDate || '-'}
                      </div>
                    </td>
                    <td style={{ fontWeight: 700, color: '#0f172a', whiteSpace: 'nowrap' }}>
                      {curr} {cost.toLocaleString('en-IN')}
                      {r.tripType === 'International' && r.totalCost !== undefined && (
                        <div style={{ fontSize: '11px', fontWeight: 500, color: '#475569', marginTop: '2px' }}>
                          Total: {curr} {Number(r.totalCost).toLocaleString('en-IN')}
                        </div>
                      )}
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
                        {r.status}
                      </span>
                      {!hrRequired && (
                        <div style={{ fontSize: '11px', color: '#64748b', marginTop: '4px' }}>
                          HR skipped (Domestic + Business)
                        </div>
                      )}
                      {r.visibleInTravelDesk && (
                        <div style={{ fontSize: '11px', color: '#15803d', fontWeight: 700, marginTop: '3px' }}>
                          {'\u2713'} Visible in Travel Desk
                        </div>
                      )}
                    </td>
                    <td onClick={e => e.stopPropagation()} style={{ whiteSpace: 'nowrap' }}>
                      <div style={{ display: 'inline-flex', gap: '6px', flexWrap: 'wrap' }}>
                        <button
                          type="button"
                          onClick={() => onSelectTravel(r)}
                          style={
                            canMdApprove
                              ? {
                                  padding: '5px 10px',
                                  borderRadius: '6px',
                                  border: 'none',
                                  backgroundColor: '#0f172a',
                                  color: '#ffffff',
                                  fontSize: '12px',
                                  fontWeight: 700,
                                  cursor: 'pointer'
                                }
                              : {
                                  padding: '5px 10px',
                                  borderRadius: '6px',
                                  border: '1px solid #cbd5e1',
                                  backgroundColor: '#ffffff',
                                  color: '#0f172a',
                                  fontSize: '12px',
                                  fontWeight: 600,
                                  cursor: 'pointer'
                                }
                          }
                        >
                          {canMdApprove ? 'Review / MD Approval' : 'View Details'}
                        </button>
                        {canAddExpense && (
                          <button
                            type="button"
                            onClick={() => onAddExpense(r)}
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
                        {hasLinkedExpense && (
                          <span style={{ fontSize: '11px', color: '#64748b', alignSelf: 'center' }}>
                            Expense linked
                          </span>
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

      {/* Create / On-Behalf Travel Request Modal */}
      {modalMode && (
        <div
          className={styles.travelModalBackdrop}
          onClick={() => !isSubmitting && setModalMode(null)}
        >
          <div
            className={styles.travelModalDialog}
            role="dialog"
            aria-modal="true"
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
                  style={{
                    margin: 0,
                    fontSize: '19px',
                    fontWeight: 800,
                    color: '#0f172a',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '8px'
                  }}
                >
                  <span>{'\u2708'}</span>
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
                onClick={() => setModalMode(null)}
                style={{
                  border: 'none',
                  background: 'transparent',
                  color: '#64748b',
                  fontSize: '20px',
                  lineHeight: 1,
                  padding: '4px 6px',
                  cursor: isSubmitting ? 'not-allowed' : 'pointer'
                }}
              >
                {'\u2715'}
              </button>
            </div>

            <form onSubmit={handleModalSubmit} style={{ padding: '18px 24px 22px 24px' }}>
              {/* TRAVEL PERSON — RAISE TRAVEL REQUEST ON BEHALF OF EMPLOYEE */}
              {modalMode === 'OnBehalf' && (
                <div
                  style={{
                    backgroundColor: '#eff6ff',
                    border: '1px solid #bfdbfe',
                    borderRadius: '8px',
                    padding: '14px 16px',
                    marginBottom: '16px'
                  }}
                >
                  <div
                    style={{
                      fontSize: '11px',
                      fontWeight: 700,
                      letterSpacing: '0.04em',
                      color: '#0369a1',
                      textTransform: 'uppercase',
                      marginBottom: '10px'
                    }}
                  >
                    TRAVEL PERSON — RAISE TRAVEL REQUEST ON BEHALF OF EMPLOYEE
                  </div>

                  <div className={styles.travelGrid2}>
                    <div style={{ position: 'relative' }}>
                      <label style={modalLabelStyle}>
                        Select Employee <span style={{ color: '#dc2626' }}>*</span>
                      </label>
                      <div style={{ display: 'flex', gap: '6px' }}>
                        <input
                          type="text"
                          value={empSearchQuery}
                          onChange={e => setEmpSearchQuery(e.target.value)}
                          onKeyDown={e => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              void handleEmployeeSearch();
                            }
                          }}
                          placeholder="Search employee name or email..."
                          style={modalInputStyle}
                        />
                        <button
                          type="button"
                          disabled={isSearchingEmp}
                          onClick={() => {
                            void handleEmployeeSearch();
                          }}
                          style={{
                            padding: '0 12px',
                            borderRadius: '6px',
                            border: '1px solid #0284c7',
                            backgroundColor: '#0284c7',
                            color: '#ffffff',
                            fontSize: '12px',
                            fontWeight: 600,
                            cursor: isSearchingEmp ? 'wait' : 'pointer',
                            whiteSpace: 'nowrap'
                          }}
                        >
                          {isSearchingEmp ? 'Searching...' : 'Search'}
                        </button>
                      </div>
                      {empSearchError && (
                        <div style={{ fontSize: '11.5px', color: '#b91c1c', marginTop: '4px' }}>
                          {empSearchError}
                        </div>
                      )}
                      {empSearchResults.length > 0 && (
                        <div
                          style={{
                            marginTop: '4px',
                            maxHeight: '160px',
                            overflowY: 'auto',
                            backgroundColor: '#ffffff',
                            border: '1px solid #cbd5e1',
                            borderRadius: '6px',
                            boxShadow: '0 4px 12px rgba(15, 23, 42, 0.1)'
                          }}
                        >
                          {empSearchResults.map((empItem, idx) => (
                            <button
                              key={`${empItem.email}-${idx}`}
                              type="button"
                              onClick={() => {
                                void handleSelectOnBehalfEmployee(empItem);
                              }}
                              style={{
                                display: 'block',
                                width: '100%',
                                textAlign: 'left',
                                padding: '8px 10px',
                                border: 'none',
                                borderBottom: '1px solid #f1f5f9',
                                backgroundColor: '#ffffff',
                                cursor: 'pointer',
                                fontSize: '12.5px'
                              }}
                            >
                              <div style={{ fontWeight: 700, color: '#0f172a' }}>
                                {empItem.displayName}
                              </div>
                              <div style={{ fontSize: '11.5px', color: '#64748b' }}>
                                {empItem.email}
                                {empItem.department ? ` \u2022 ${empItem.department}` : ''}
                                {empItem.du ? ` \u2022 ${empItem.du}` : ''}
                              </div>
                            </button>
                          ))}
                        </div>
                      )}
                    </div>

                    <div>
                      <label style={modalLabelStyle}>On-Behalf Note</label>
                      <input
                        type="text"
                        value={onBehalfNote}
                        onChange={e => setOnBehalfNote(e.target.value)}
                        placeholder="Booked/raised by Travel Desk on behalf of employee"
                        style={modalInputStyle}
                      />
                    </div>
                  </div>
                </div>
              )}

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
                  <span>{'\u26A1'}</span>
                  <span>AUTO-POPULATED PROFILE &amp; UNIT (KEKA HRMS)</span>
                </div>
                <div className={styles.travelGrid3} style={{ fontSize: '12.5px', color: '#475569', alignItems: 'center' }}>
                  <div>
                    Requested By:{' '}
                    <strong style={{ color: '#0f172a' }}>
                      {isLoadingProfile ? 'Loading...' : requestedBy || '—'}
                    </strong>
                  </div>
                  <div>
                    Department:{' '}
                    <strong style={{ color: '#0f172a' }}>{department || '—'}</strong>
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
                    Email: <strong style={{ color: '#0f172a' }}>{profileEmail || '—'}</strong>
                  </div>
                </div>
              </div>

              {formErrors.length > 0 && (
                <div
                  role="alert"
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
                  <div style={{ fontWeight: 700, marginBottom: '4px' }}>
                    Please fix the following before submitting:
                  </div>
                  <ul style={{ margin: 0, paddingLeft: '18px' }}>
                    {formErrors.map((err, i) => (
                      <li key={i}>{err}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Row 1: Trip Type, Type of Travel, Mode of Transport */}
              <div className={styles.travelGrid3} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Trip Type <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <select
                    value={tripType}
                    onChange={e => setTripType(e.target.value as TripType)}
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
                        borderRadius: '4px'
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
                    onChange={e => setModeOfTransport(e.target.value)}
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

              {/* Row 2: Origin & Destination */}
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

              {/* Row 3: Dates */}
              <div className={styles.travelGrid2} style={{ marginBottom: '14px' }}>
                <div>
                  <label style={modalLabelStyle}>
                    Departure Date <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <input
                    type="date"
                    min={getTodayLocalDateStr()}
                    value={departureDate}
                    onChange={e => {
                      const val = e.target.value;
                      setDepartureDate(val);
                      if (returnDate && val && returnDate < val) setReturnDate('');
                    }}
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

              {/* Row 4: Project */}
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

              {/* Row 5: Purpose */}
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

              {/* Row 6: Anticipated Travel Cost (+ Total Cost & Currency when International) */}
              <div
                className={tripType === 'International' ? styles.travelGrid3 : styles.travelGrid2}
                style={{ marginBottom: '14px' }}
              >
                <div>
                  <label style={modalLabelStyle}>
                    Anticipated Travel Cost ({tripType === 'International' ? forexExchange : 'INR \u20B9'}){' '}
                    <span style={{ color: '#dc2626' }}>*</span>
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="1"
                    value={anticipatedCost}
                    onChange={e => setAnticipatedCost(e.target.value)}
                    placeholder="e.g. 24000"
                    style={modalInputStyle}
                  />
                </div>

                {tripType === 'International' ? (
                  <>
                    <div>
                      <label style={modalLabelStyle}>
                        Total Cost ({forexExchange}) <span style={{ color: '#dc2626' }}>*</span>
                      </label>
                      <input
                        type="number"
                        min="0"
                        step="1"
                        value={totalCost}
                        onChange={e => setTotalCost(e.target.value)}
                        placeholder="e.g. 2400"
                        style={modalInputStyle}
                      />
                    </div>
                    <div>
                      <label style={modalLabelStyle}>Currency (International)</label>
                      <select
                        value={forexExchange}
                        onChange={e => setForexExchange(e.target.value)}
                        style={modalInputStyle}
                      >
                        {FOREX_CURRENCIES.map(c => (
                          <option key={c} value={c}>
                            {c}
                          </option>
                        ))}
                      </select>
                    </div>
                  </>
                ) : (
                  <div />
                )}
              </div>

              {/* Row 7: Arrangements */}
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
                  onClick={() => setModalMode(null)}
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
                  {isSubmitting ? 'Submitting...' : 'Submit Request \u2192 Reporting Manager'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
