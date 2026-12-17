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

  // Group travel team selection (only shown for Project Manager in group mode)
  const [teamMembers, setTeamMembers] = React.useState<ITeamMember[]>([]);
  const [selectedEmails, setSelectedEmails] = React.useState<string[]>([]);

  // Master data
  const [kekaProfile, setKekaProfile] = React.useState<IKekaEmployee | null>(null);
  const [projects, setProjects] = React.useState<IProjectData[]>([]);

  // Form fields (matching EndUserTravelModule)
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
  const [accommodationArrangedByCompany, setAccommodationArrangedByCompany] = React.useState<boolean>(false);
  const [travelAdvanceRequired, setTravelAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  const [attachedFiles, setAttachedFiles] = React.useState<File[]>([]);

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

    const effectiveCost = tripType === 'International' ? Number(totalCost) || 0 : 0;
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
          },
          attachedFiles
        );

        try {
          const mgrEmail = await kekaService.resolveManagerEmail(user.email, reportingManager);
          if (mgrEmail && created) {
            const mappedNew = await travelSPService.getTravelRequestById(
              created.Id || created.ID,
              created.Title
            );
            if (mappedNew) {
              await travelSPService.triggerTravelApprovalFlow(mappedNew, mgrEmail);
            }
          }
        } catch (flowErr) {
          console.warn('[TravelRequestForm] Approval flow trigger skipped or failed:', flowErr);
        }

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
    ? 'Submit Request → Finance'
    : 'Submit Travel Request';

  return (
    <div>
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          marginBottom: '20px',
          flexWrap: 'wrap',
          gap: '12px'
        }}
      >
        <div>
          <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 800, color: '#0f172a' }}>
            {isGroupMode ? 'New Group Travel Request' : 'New Travel Request'}
          </h2>
          <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#64748b' }}>
            {isGroupMode
              ? 'Select team employees under you and complete all mandatory fields (*) to submit a group travel requisition.'
              : 'Complete all mandatory fields (*) to submit your travel requisition.'}
          </p>
        </div>
        <button
          type="button"
          onClick={onCancel}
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
        <div
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            borderRadius: '8px',
            padding: '14px 18px',
            marginBottom: '18px',
            color: '#991b1b'
          }}
        >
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
        onSubmit={handleSubmit}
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
        {/* Group Travel Employee Selector (Project Manager only) */}
        {isGroupMode && (
          <div
            style={{
              backgroundColor: '#eef2ff',
              border: '1px solid #a5b4fc',
              borderRadius: '8px',
              padding: '14px'
            }}
          >
            <div
              style={{
                fontSize: '12px',
                fontWeight: 700,
                color: '#4338ca',
                textTransform: 'uppercase',
                marginBottom: '10px'
              }}
            >
              Project Manager — Group Travel Request (Employees Under You)
            </div>
            {teamMembers.length === 0 ? (
              <div style={{ fontSize: '12.5px', color: '#475569' }}>
                Loading team members...
              </div>
            ) : (
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '12px' }}>
                {teamMembers.map((member) => {
                  const checked = selectedEmails.indexOf(member.email) !== -1;
                  return (
                    <label
                      key={member.email}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: '6px',
                        padding: '6px 10px',
                        borderRadius: '6px',
                        backgroundColor: checked ? '#e0e7ff' : '#ffffff',
                        border: `1px solid ${checked ? '#6366f1' : '#cbd5e1'}`,
                        fontSize: '13px',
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
                      {member.department && (
                        <span style={{ fontSize: '11px', color: '#64748b', fontWeight: 500 }}>
                          ({member.department})
                        </span>
                      )}
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {/* Section 1: Employee & Keka Info */}
        <div>
          <h3
            style={{
              margin: '0 0 14px 0',
              fontSize: '15px',
              fontWeight: 700,
              color: '#1e3a8a',
              borderBottom: '1px solid #e2e8f0',
              paddingBottom: '8px'
            }}
          >
            1. Employee &amp; Organization Details
          </h3>
          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
              gap: '14px'
            }}
          >
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                Employee Name *
              </label>
              <input
                type="text"
                value={requestedBy}
                onChange={(e) => setRequestedBy(e.target.value)}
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
                onChange={(e) => setEmployeeId(e.target.value)}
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
                onChange={(e) => setDesignation(e.target.value)}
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
                onChange={(e) => setDepartment(e.target.value)}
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
                onChange={(e) => setBusinessUnit(e.target.value)}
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
                onChange={(e) => setReportingManager(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
              />
            </div>
          </div>
        </div>

        {/* Section 2: Project Allocation */}
        <div>
          <h3
            style={{
              margin: '0 0 14px 0',
              fontSize: '15px',
              fontWeight: 700,
              color: '#1e3a8a',
              borderBottom: '1px solid #e2e8f0',
              paddingBottom: '8px'
            }}
          >
            2. Project Allocation
          </h3>
          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
              gap: '14px'
            }}
          >
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                Project / Account
              </label>
              <select
                value={projectName}
                onChange={(e) => handleProjectNameChange(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
              >
                <option value="">-- Select Project / Account --</option>
                {projectGroups.map((name) => (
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
                  onChange={(e) => handleProjectCodeChange(e.target.value)}
                  className={styles.input}
                  style={{ marginBottom: 0 }}
                >
                  {matchingProjectVariants.map((v) => (
                    <option key={v.id} value={v.projectCode}>
                      {v.projectCode} {v.subproject ? `- ${v.subproject}` : ''} {v.du ? `[${v.du}]` : ''}
                    </option>
                  ))}
                </select>
              ) : (
                <input
                  type="text"
                  value={projectCode}
                  onChange={(e) => setProjectCode(e.target.value)}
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
                onChange={(e) => setSubproject(e.target.value)}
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
                onChange={(e) => setDu(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
              />
            </div>
          </div>
        </div>

        {/* Section 3: Travel & Itinerary */}
        <div>
          <h3
            style={{
              margin: '0 0 14px 0',
              fontSize: '15px',
              fontWeight: 700,
              color: '#1e3a8a',
              borderBottom: '1px solid #e2e8f0',
              paddingBottom: '8px'
            }}
          >
            3. Travel &amp; Itinerary Details
          </h3>
          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
              gap: '14px'
            }}
          >
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                Type of Travel *
              </label>
              <select
                aria-label="Type of Travel"
                value={travelType}
                onChange={(e) => setTravelType(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
                required
              >
                <option value="">-- Select Type of Travel --</option>
                {TRAVEL_TYPES.map((opt) => (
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
                onChange={(e) => handleTripTypeChange(e.target.value as TripType)}
                className={styles.input}
                style={{ marginBottom: 0 }}
                required
              >
                {TRIP_TYPES.map((opt) => (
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
                onChange={(e) => handleModeChange(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
              >
                {TRANSPORT_MODES.map((m) => (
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
                onChange={(e) => setTravelClass(e.target.value)}
                className={styles.input}
                style={{ marginBottom: 0 }}
              >
                {getTransportClasses(modeOfTransport).map((c) => (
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
                placeholder={
                  tripType === 'Domestic' ? 'e.g., Bangalore, Karnataka' : 'e.g., Frankfurt, Germany'
                }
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
                onChange={(e) => handleDepartureDateChange(e.target.value)}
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
                onChange={(e) => setReturnDate(e.target.value)}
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
              onChange={(e) => setPurpose(e.target.value)}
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
          <h3
            style={{
              margin: '0 0 14px 0',
              fontSize: '15px',
              fontWeight: 700,
              color: '#1e3a8a',
              borderBottom: '1px solid #e2e8f0',
              paddingBottom: '8px'
            }}
          >
            4. Arrangements, Cost &amp; Supporting Documents
          </h3>

          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', marginBottom: '16px' }}>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={travelArrangedByCompany}
                onChange={(e) => setTravelArrangedByCompany(e.target.checked)}
              />
              Travel Arranged by Company
            </label>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={accommodationArrangedByCompany}
                onChange={(e) => setAccommodationArrangedByCompany(e.target.checked)}
              />
              Accommodation Arranged by Company
            </label>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontSize: '13px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={travelAdvanceRequired}
                onChange={(e) => {
                  setTravelAdvanceRequired(e.target.checked);
                  if (!e.target.checked) setAdvanceAmount('');
                }}
              />
              Travel Advance Required
            </label>
          </div>

          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
              gap: '14px'
            }}
          >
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
                  onChange={(e) => setAdvanceAmount(e.target.value)}
                  className={styles.input}
                  style={{ marginBottom: 0 }}
                  placeholder="Enter advance amount"
                />
              </div>
            )}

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
                    onChange={(e) => setTotalCost(e.target.value)}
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
                    onChange={(e) => setForexExchange(e.target.value)}
                    className={styles.input}
                    style={{ marginBottom: 0 }}
                  >
                    {FOREX_CURRENCIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
              </>
            )}
          </div>

          {!isGroupMode && targetStatus === TRAVEL_STATUS.PendingReportingManager && (
            <div style={{ marginTop: '14px' }}>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                Supporting Documents (Optional)
              </label>
              <input
                type="file"
                multiple
                accept=".pdf,.jpg,.jpeg,.png,.doc,.docx"
                onChange={(e) => {
                  const files = e.target.files ? Array.prototype.slice.call(e.target.files) : [];
                  if (files.length > 0) {
                    setAttachedFiles((prev) => [...prev, ...files]);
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
                        onClick={() => setAttachedFiles((prev) => prev.filter((_, i) => i !== idx))}
                        style={{
                          border: 'none',
                          background: 'none',
                          color: '#dc2626',
                          cursor: 'pointer',
                          fontWeight: 700
                        }}
                      >
                        ✕
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>

        <div
          style={{
            display: 'flex',
            justifyContent: 'flex-end',
            gap: '12px',
            borderTop: '1px solid #e2e8f0',
            paddingTop: '16px'
          }}
        >
          <button
            type="button"
            disabled={isSubmitting}
            onClick={onCancel}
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
          <button type="submit" disabled={isSubmitting} className={styles.button}>
            {submitButtonLabel}
          </button>
        </div>
      </form>
    </div>
  );
};
