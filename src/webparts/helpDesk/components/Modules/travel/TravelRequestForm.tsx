import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { UserRole } from '../../../services/RoleHelper';
import { TravelSPService, IProjectData } from '../../../services/TravelSPService';
import { KekaService, IKekaEmployee } from '../../../services/KekaService';
import {
  getInitialTravelStatus,
  TRAVEL_STATUS,
  TripType,
  TypeOfTravel
} from '../../../constants/travelStatuses';
import { IGroupEmployee, ITeamMember } from '../../../types/travel';
import {
  GraphTeamMemberProvider,
  GroupTravelService
} from '../../../services/travel/GroupTravelService';
import { LocationAutocomplete } from '../LocationAutocomplete';
import { getTransportClasses } from './types/travelTypes';
import styles from '../../wireframe.module.scss';

export interface ITravelRequestFormProps {
  mode: 'self' | 'group';
  user: IUserInfo;
  context: WebPartContext;
  onCancel: () => void;
  onCreated: (message?: string) => void;
  onNotify?: (message: string, type: 'success' | 'error' | 'info') => void;
}

const TRAVEL_TYPES = ['Business', 'Deputation'] as const;
const TRIP_TYPES = ['Domestic', 'International'] as const;
const TRANSPORT_MODES = ['Flight', 'Train', 'Bus', 'Cab'] as const;
const FOREX_CURRENCIES = ['USD', 'EUR', 'GBP', 'AED', 'SGD', 'JPY', 'AUD'] as const;

const getTodayLocalDateStr = (): string => {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1);
  const d = String(now.getDate());
  return `${y}-${m.length < 2 ? '0' + m : m}-${d.length < 2 ? '0' + d : d}`;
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
  fontFamily: 'inherit',
  outline: 'none'
};

export const TravelRequestForm: React.FC<ITravelRequestFormProps> = ({
  mode,
  user,
  context,
  onCancel,
  onCreated,
  onNotify
}) => {
  const isGroupMode = mode === 'group' && user.role === UserRole.ProjectManager;

  const travelSPService = React.useMemo(() => new TravelSPService(context), [context]);
  const kekaService = React.useMemo(() => new KekaService(context), [context]);

  // Group travel team selection (Project Manager only)
  const [teamMembers, setTeamMembers] = React.useState<ITeamMember[]>([]);
  const [selectedEmails, setSelectedEmails] = React.useState<string[]>([]);

  // Master data
  const [kekaProfile, setKekaProfile] = React.useState<IKekaEmployee | null>(null);
  const [projects, setProjects] = React.useState<IProjectData[]>([]);

  // Form fields (matching EndUserTravelModule wireframe modal)
  const [requestedBy, setRequestedBy] = React.useState<string>(user.displayName || user.email || '');
  const [employeeId, setEmployeeId] = React.useState<string>('');
  const [designation, setDesignation] = React.useState<string>('');
  const [department, setDepartment] = React.useState<string>(user.department || '');
  const [du, setDu] = React.useState<string>('');
  const [businessUnit, setBusinessUnit] = React.useState<string>('');
  const [reportingManager, setReportingManager] = React.useState<string>('');
  const [projectName, setProjectName] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('');
  const [subproject, setSubproject] = React.useState<string>('');

  const [travelType, setTravelType] = React.useState<string>('');
  const [tripType, setTripType] = React.useState<TripType>('Domestic');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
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

  const [formErrors, setFormErrors] = React.useState<string[]>([]);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);

  React.useEffect(() => {
    let cancelled = false;
    Promise.all([
      kekaService.getEmployeeProfile(user.email).catch(() => null),
      travelSPService.getProjectDataList().catch(() => [])
    ])
      .then(([emp, projList]) => {
        if (cancelled) return;
        if (emp) {
          setKekaProfile(emp);
          setRequestedBy((prev) =>
            (emp.displayName && emp.displayName !== 'Current User' ? emp.displayName : '') ||
            prev ||
            user.displayName ||
            ''
          );
          setEmployeeId((prev) => emp.employeeNumber || prev || '');
          setDesignation((prev) => emp.jobTitle || prev || '');
          setDepartment((prev) => emp.department || prev || user.department || '');
          setBusinessUnit((prev) => emp.businessUnit || prev || '');
          setReportingManager((prev) => {
            const empMgr =
              emp.reportingManager?.name &&
              emp.reportingManager.name.trim().toLowerCase() !== 'reporting manager'
                ? emp.reportingManager.name.trim()
                : '';
            const prevMgr =
              prev && prev.trim().toLowerCase() !== 'reporting manager' ? prev.trim() : '';
            return empMgr || prevMgr || '';
          });
        }
        if (Array.isArray(projList)) {
          setProjects(projList);
        }
      })
      .catch(console.error);

    return () => {
      cancelled = true;
    };
  }, [kekaService, travelSPService, user.email, user.displayName, user.department]);

  React.useEffect(() => {
    if (!isGroupMode) return;
    let cancelled = false;
    const provider = new GraphTeamMemberProvider(context);
    provider
      .getTeamMembers(user.email)
      .then((members) => {
        if (!cancelled) setTeamMembers(members);
      })
      .catch(console.error);
    return () => {
      cancelled = true;
    };
  }, [isGroupMode, context, user.email]);

  const projectGroups = React.useMemo(() => {
    const names: string[] = [];
    projects.forEach((p) => {
      const label = p.account || p.projectName || '';
      if (label && names.indexOf(label) === -1) names.push(label);
    });
    return names;
  }, [projects]);

  const matchingProjectVariants = React.useMemo(() => {
    if (!projectName) return [];
    return projects.filter((p) => (p.account || p.projectName) === projectName);
  }, [projects, projectName]);

  const handleProjectNameChange = (val: string): void => {
    setProjectName(val);
    const matches = projects.filter((p) => (p.account || p.projectName) === val);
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
    const match = matchingProjectVariants.find((p) => p.projectCode === code);
    if (match) {
      setSubproject(match.subproject || match.projectName || '');
      if (match.department) setDepartment(match.department);
      if (match.du) setDu(match.du);
      if (match.businessUnit) setBusinessUnit(match.businessUnit);
    }
  };

  const handleTripTypeChange = (nextTripType: TripType): void => {
    setTripType(nextTripType);
    if (nextTripType === 'Domestic') {
      setForexExchange('USD');
    }
  };

  const handleDepartureDateChange = (val: string): void => {
    setDepartureDate(val);
    if (returnDate && val && returnDate < val) {
      setReturnDate('');
    }
  };

  const toggleMember = (email: string): void => {
    setSelectedEmails((prev) =>
      prev.indexOf(email) !== -1 ? prev.filter((e) => e !== email) : [...prev, email]
    );
  };

  const validateForm = (): string[] => {
    const errors: string[] = [];
    const todayStr = getTodayLocalDateStr();

    if (isGroupMode && selectedEmails.length === 0) {
      errors.push('Please select at least one team employee for the Group Travel Request.');
    }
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

    return errors;
  };

  const targetStatus =
    travelType === 'Business' || travelType === 'Deputation'
      ? getInitialTravelStatus({
          raisedByRole: user.role,
          tripType,
          typeOfTravel: travelType as TypeOfTravel
        })
      : TRAVEL_STATUS.PendingReportingManager;

  const handleSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    if (isSubmitting) return;

    const errors = validateForm();
    if (errors.length > 0) {
      setFormErrors(errors);
      if (onNotify) onNotify(errors[0], 'error');
      return;
    }

    setFormErrors([]);
    setIsSubmitting(true);

    const effectiveCost = Number(totalCost) || 0;
    const effectiveCurrency = tripType === 'International' ? forexExchange : 'INR';
    const effectiveAdvance = travelAdvanceRequired ? Number(advanceAmount) || 0 : 0;

    try {
      if (isGroupMode) {
        const chosen: IGroupEmployee[] = teamMembers
          .filter((m) => selectedEmails.indexOf(m.email) !== -1)
          .map((m) => ({
            name: m.name,
            email: m.email,
            reportingManager: m.reportingManager,
            reportingManagerEmail: m.reportingManagerEmail
          }));

        const groupService = new GroupTravelService(context);
        await groupService.createGroupTravelRequest(
          {
            requestedBy: requestedBy.trim(),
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
            totalCost: tripType === 'International' ? effectiveCost : undefined,
            forexExchange: effectiveCurrency,
            currency: effectiveCurrency,
            groupEmployees: chosen
          },
          user
        );

        const msg = 'Group Travel Request submitted successfully.';
        if (onNotify) onNotify(msg, 'success');
        onCreated(msg);
      } else if (targetStatus !== TRAVEL_STATUS.PendingReportingManager) {
        const groupService = new GroupTravelService(context);
        await groupService.createSelfTravelRequest(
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
            travelType: travelType as TypeOfTravel,
            typeOfTravel: travelType as TypeOfTravel,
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
            totalCost: tripType === 'International' ? effectiveCost : undefined,
            forexExchange: effectiveCurrency,
            currency: effectiveCurrency
          },
          user
        );

        const msg = 'Travel request submitted successfully.';
        if (onNotify) onNotify(msg, 'success');
        onCreated(msg);
      } else {
        await travelSPService.createTravelRequest({
          requestedBy: requestedBy.trim(),
          employeeName: requestedBy.trim(),
          employeeId: employeeId.trim(),
          designation: designation.trim(),
          department: department.trim(),
          du: du.trim(),
          businessUnit: businessUnit.trim(),
          reportingManager: reportingManager.trim(),
          reportingManagerEmail: (kekaProfile?.reportingManager?.email || '').trim(),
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
          status: TRAVEL_STATUS.PendingReportingManager,
          authorEmail: user.email,
          authorName: user.displayName
        });

        const msg = 'Travel request submitted successfully.';
        if (onNotify) onNotify(msg, 'success');
        onCreated(msg);
      }
    } catch (err: any) {
      const errMsg = err?.message || 'Failed to submit travel request.';
      setFormErrors([errMsg]);
      if (onNotify) onNotify(errMsg, 'error');
    } finally {
      setIsSubmitting(false);
    }
  };

  const submitButtonLabel = isSubmitting
    ? 'Submitting...'
    : isGroupMode
    ? 'Submit Group Travel Request'
    : targetStatus === TRAVEL_STATUS.PendingHRReview
    ? 'Submit Request → HR'
    : targetStatus === TRAVEL_STATUS.PendingFinanceReview
    ? 'Submit Request → Finance Manager'
    : 'Submit Request → Reporting Manager';

  return (
    <div
      className={styles.travelModalBackdrop}
      onClick={() => !isSubmitting && onCancel()}
    >
      <div
        className={styles.travelModalDialog}
        role="dialog"
        aria-modal="true"
        aria-labelledby="create-travel-modal-title"
        onClick={(e) => e.stopPropagation()}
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
              <span>{'✈'}</span>
              <span>{isGroupMode ? 'Create Group Travel Request' : 'Create Travel Request'}</span>
            </h2>
            <p style={{ margin: '4px 0 0 0', fontSize: '12.5px', color: '#64748b' }}>
              Official NeST travel requisition form. Employee details auto-populated from Keka HRMS.
            </p>
          </div>
          <button
            type="button"
            aria-label="Close modal"
            disabled={isSubmitting}
            onClick={onCancel}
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

        <form onSubmit={handleSubmit} style={{ padding: '18px 24px 22px 24px' }}>
          {/* Group Travel Employee Selector (Project Manager only) */}
          {isGroupMode && (
            <div
              style={{
                backgroundColor: '#eef2ff',
                border: '1px solid #a5b4fc',
                borderRadius: '8px',
                padding: '12px 14px',
                marginBottom: '16px'
              }}
            >
              <div
                style={{
                  fontSize: '11px',
                  fontWeight: 700,
                  color: '#4338ca',
                  textTransform: 'uppercase',
                  marginBottom: '8px'
                }}
              >
                Project Manager — Group Travel Request (Employees Under You)
              </div>
              {teamMembers.length === 0 ? (
                <div style={{ fontSize: '12.5px', color: '#475569' }}>Loading team members...</div>
              ) : (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px' }}>
                  {teamMembers.map((member) => {
                    const checked = selectedEmails.indexOf(member.email) !== -1;
                    return (
                      <label
                        key={member.email}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '6px',
                          padding: '5px 10px',
                          borderRadius: '6px',
                          backgroundColor: checked ? '#e0e7ff' : '#ffffff',
                          border: `1px solid ${checked ? '#6366f1' : '#cbd5e1'}`,
                          fontSize: '12.5px',
                          fontWeight: 600,
                          color: '#1e293b',
                          cursor: 'pointer'
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleMember(member.email)}
                        />
                        <span>{member.name}</span>
                      </label>
                    );
                  })}
                </div>
              )}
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

          {/* Row 1 (3 cols): Trip Type*, Type of Travel* (NEW badge), Mode of Transport* */}
          <div className={styles.travelGrid3} style={{ marginBottom: '14px' }}>
            <div>
              <label style={modalLabelStyle}>
                Trip Type <span style={{ color: '#dc2626' }}>*</span>
              </label>
              <select
                value={tripType}
                onChange={(e) => handleTripTypeChange(e.target.value as TripType)}
                style={modalInputStyle}
              >
                {TRIP_TYPES.map((t) => (
                  <option key={t} value={t}>
                    {t}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label style={modalLabelStyle}>
                Type of Travel <span style={{ color: '#dc2626' }}>*</span>
              </label>
              <select
                value={travelType}
                onChange={(e) => setTravelType(e.target.value)}
                style={modalInputStyle}
              >
                <option value="">Select Type of Travel</option>
                {TRAVEL_TYPES.map((t) => (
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
                onChange={(e) => {
                  const nextMode = e.target.value;
                  setModeOfTransport(nextMode);
                  const allowed = getTransportClasses(nextMode);
                  if (allowed.indexOf(travelClass) === -1) {
                    setTravelClass(allowed[0]);
                  }
                }}
                style={modalInputStyle}
              >
                {TRANSPORT_MODES.map((m) => (
                  <option key={m} value={m}>
                    {m}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Row 2 (3 cols): Travel Class*, Origin*, Destination* */}
          <div className={styles.travelGrid3} style={{ marginBottom: '14px' }}>
            <div>
              <label style={modalLabelStyle}>
                Travel Class <span style={{ color: '#dc2626' }}>*</span>
              </label>
              <select
                value={travelClass}
                onChange={(e) => setTravelClass(e.target.value)}
                style={modalInputStyle}
              >
                {getTransportClasses(modeOfTransport).map((cls) => (
                  <option key={cls} value={cls}>
                    {cls}
                  </option>
                ))}
              </select>
            </div>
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
                onChange={(e) => handleDepartureDateChange(e.target.value)}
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
                onChange={(e) => setReturnDate(e.target.value)}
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
                  onChange={(e) => handleProjectNameChange(e.target.value)}
                  style={modalInputStyle}
                >
                  <option value="">Select Project / Account</option>
                  {projectGroups.map((name) => (
                    <option key={name} value={name}>
                      {name}
                    </option>
                  ))}
                </select>
              ) : (
                <input
                  type="text"
                  value={projectName}
                  onChange={(e) => setProjectName(e.target.value)}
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
                  onChange={(e) => handleProjectCodeChange(e.target.value)}
                  style={modalInputStyle}
                >
                  <option value="">Select Project Code</option>
                  {matchingProjectVariants.map((v) => (
                    <option key={v.projectCode} value={v.projectCode}>
                      {v.projectCode}
                    </option>
                  ))}
                </select>
              ) : (
                <input
                  type="text"
                  value={projectCode}
                  onChange={(e) => setProjectCode(e.target.value)}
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
                onChange={(e) => setSubproject(e.target.value)}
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
              onChange={(e) => setPurpose(e.target.value)}
              placeholder="Client technical workshop & hardware integration"
              style={{ ...modalInputStyle, minHeight: '64px', resize: 'vertical' }}
            />
          </div>

          {/* Row 6: Anticipated Travel Cost (always INR, + Currency for International) */}
          <div className={styles.travelGrid2} style={{ marginBottom: '14px' }}>
            <div>
              <label style={modalLabelStyle}>
                Anticipated Travel Cost (INR ₹){' '}
                <span style={{ color: '#dc2626' }}>*</span>
              </label>
              <input
                type="number"
                min="0"
                step="1"
                value={totalCost}
                onChange={(e) => setTotalCost(e.target.value)}
                placeholder="e.g. 24000"
                style={modalInputStyle}
              />
            </div>
            {tripType === 'International' ? (
              <div>
                <label style={modalLabelStyle}>Currency (International)</label>
                <select
                  value={forexExchange}
                  onChange={(e) => setForexExchange(e.target.value)}
                  style={modalInputStyle}
                >
                  {FOREX_CURRENCIES.map((cur) => (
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
                onChange={(e) => setTravelArrangedByCompany(e.target.checked)}
                style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
              />
              <span>Travel Arranged by Company</span>
            </label>

            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 500 }}>
              <input
                type="checkbox"
                checked={accommodationArrangedByCompany}
                onChange={(e) => setAccommodationArrangedByCompany(e.target.checked)}
                style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
              />
              <span>Accommodation Arranged by Company</span>
            </label>

            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontWeight: 500 }}>
              <input
                type="checkbox"
                checked={travelAdvanceRequired}
                onChange={(e) => {
                  setTravelAdvanceRequired(e.target.checked);
                  if (!e.target.checked) setAdvanceAmount('');
                }}
                style={{ width: '15px', height: '15px', accentColor: '#2563eb' }}
              />
              <span>{tripType === 'International' ? 'Travel Forex Advance Required' : 'Travel Advance Required'}</span>
            </label>
          </div>

          {travelAdvanceRequired && (
            <div className={styles.travelGrid2} style={{ marginBottom: '20px' }}>
              <div>
                <label style={modalLabelStyle}>
                  {tripType === 'International' ? `Advance Forex Amount (${forexExchange})` : 'Advance Amount (INR)'}{' '}
                  <span style={{ color: '#dc2626' }}>*</span>
                </label>
                <input
                  type="number"
                  min="1"
                  step="1"
                  value={advanceAmount}
                  onChange={(e) => setAdvanceAmount(e.target.value)}
                  placeholder={
                    tripType === 'International'
                      ? `Enter required forex advance amount in ${forexExchange}`
                      : 'Enter required advance amount in INR'
                  }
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
              onClick={onCancel}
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
              {submitButtonLabel}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
