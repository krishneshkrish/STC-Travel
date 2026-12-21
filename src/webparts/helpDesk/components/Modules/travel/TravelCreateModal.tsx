import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import {
  getInitialTravelStatus,
  TRAVEL_STATUS,
  TripType,
  TypeOfTravel
} from '../../../constants/travelStatuses';
import { IGroupEmployee, ITeamMember } from '../../../types/travel';
import { DirectorySource } from '../../../types/directory';
import { EmployeeDirectoryService } from '../../../services/directory/EmployeeDirectoryService';
import { mapProfileToTravelColumns } from '../../../services/directory/EmployeeDirectoryMapper';
import { IProjectData } from '../../../services/TravelSPService';
import { LocationAutocomplete } from '../LocationAutocomplete';
import {
  GraphTeamMemberProvider,
  GroupTravelService
} from '../../../services/travel/GroupTravelService';
import styles from './travel.module.scss';

export interface ITravelCreateModalProps {
  mode: 'self' | 'group';
  user: IUserInfo;
  context: WebPartContext;
  onClose: () => void;
  onCreated: () => void;
}

export const TravelCreateModal: React.FC<ITravelCreateModalProps> = ({
  mode,
  user,
  context,
  onClose,
  onCreated
}) => {
  const [teamMembers, setTeamMembers] = React.useState<ITeamMember[]>([]);
  const [selectedEmails, setSelectedEmails] = React.useState<string[]>([]);
  const [submitting, setSubmitting] = React.useState<boolean>(false);
  const [errorMsg, setErrorMsg] = React.useState<string | null>(null);

  // Auto-populated editable profile fields (field_2, field_13, field_14, field_15, field_16)
  const [profileLoading, setProfileLoading] = React.useState<boolean>(true);
  const [profileSource, setProfileSource] = React.useState<DirectorySource>('keka');
  const [profileError, setProfileError] = React.useState<string | null>(null);
  const [requestedBy, setRequestedBy] = React.useState<string>(user.displayName || user.email);
  const [department, setDepartment] = React.useState<string>(user.department || '');
  const [du, setDu] = React.useState<string>('');
  const [bu, setBu] = React.useState<string>('');
  const [reportingManager, setReportingManager] = React.useState<string>('');
  const [lockedFields, setLockedFields] = React.useState<{
    requestedBy: boolean;
    department: boolean;
    du: boolean;
    bu: boolean;
    reportingManager: boolean;
  }>({
    requestedBy: false,
    department: false,
    du: false,
    bu: false,
    reportingManager: false
  });
  const [projects, setProjects] = React.useState<IProjectData[]>([]);
  const [projectsLoading, setProjectsLoading] = React.useState<boolean>(true);

  const [tripType, setTripType] = React.useState<TripType>('Domestic');
  const [typeOfTravel, setTypeOfTravel] = React.useState<TypeOfTravel>('Business');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  const [travelClass, setTravelClass] = React.useState<string>('');
  const [origin, setOrigin] = React.useState<string>('');
  const [destination, setDestination] = React.useState<string>('');
  const [departureDate, setDepartureDate] = React.useState<string>('');
  const [returnDate, setReturnDate] = React.useState<string>('');
  const [projectName, setProjectName] = React.useState<string>('');
  const [projectCode, setProjectCode] = React.useState<string>('');
  const [subproject, setSubproject] = React.useState<string>('');
  const [purpose, setPurpose] = React.useState<string>('');
  const [anticipatedCost, setAnticipatedCost] = React.useState<string>('');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [travelArranged, setTravelArranged] = React.useState<boolean>(true);
  const [accomArranged, setAccomArranged] = React.useState<boolean>(true);
  const [advanceRequired, setAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('');

  const cleanProfileValue = (v?: string): string => {
    const t = (v || '').trim();
    const l = t.toLowerCase();
    return l === 'not available' || l === 'n/a' || l === 'none' || l === '-' ? '' : t;
  };

  const cleanDuFromProfile = (v?: string): string => {
    const cleaned = cleanProfileValue(v);
    return cleaned.toLowerCase() === 'others' ? '' : cleaned;
  };

  React.useEffect(() => {
    let cancelled = false;
    setProfileLoading(true);
    setProfileError(null);
    const dir = EmployeeDirectoryService.fromContext(context);
    const targetEmail = (user.email || '').trim();
    (targetEmail ? dir.getEmployeeProfile(targetEmail) : dir.getCurrentUserProfile())
      .then((profile) => {
        if (cancelled) return;
        const cols = mapProfileToTravelColumns(profile);
        const nextReq = cleanProfileValue(cols.requestedBy) || user.displayName || user.email;
        const nextDept = cleanProfileValue(cols.department) || cleanProfileValue(user.department);
        const nextDu = cleanDuFromProfile(cols.du);
        const nextBu = cleanProfileValue(cols.businessUnit);
        const nextRm = cleanProfileValue(cols.reportingManager);
        setProfileSource(profile.source);
        setRequestedBy(nextReq);
        setDepartment(nextDept);
        setDu(nextDu);
        setBu(nextBu);
        setReportingManager(nextRm);
        setLockedFields({
          requestedBy: Boolean(nextReq.trim()),
          department: Boolean(nextDept.trim()),
          du: Boolean(nextDu.trim()),
          bu: Boolean(nextBu.trim()),
          reportingManager: Boolean(nextRm.trim())
        });
        setProfileLoading(false);
      })
      .catch((err: Error) => {
        if (cancelled) return;
        setProfileSource('graph');
        setProfileError(err.message || 'Unable to fetch employee profile.');
        setProfileLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [context, user.department, user.displayName, user.email]);

  React.useEffect(() => {
    let cancelled = false;
    setProjectsLoading(true);
    new GroupTravelService(context)
      .getProjects()
      .then((list) => {
        if (!cancelled) {
          setProjects(list || []);
          setProjectsLoading(false);
        }
      })
      .catch(() => {
        if (!cancelled) setProjectsLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [context]);

  const getProjectAccount = (p: IProjectData): string =>
    (p.account || p.projectName || '').trim();

  const getProjectSubproject = (p: IProjectData): string =>
    (p.subproject || p.projectName || '').trim();

  const projectNameOptions = React.useMemo(() => {
    const names: string[] = [];
    projects.forEach((p) => {
      const n = getProjectAccount(p);
      if (n && names.indexOf(n) === -1) names.push(n);
    });
    return names.sort();
  }, [projects]);

  const projectCodeOptions = React.useMemo(() => {
    const codes: string[] = [];
    projects.forEach((p) => {
      if (projectName && getProjectAccount(p) !== projectName) return;
      const c = (p.projectCode || '').trim();
      if (c && codes.indexOf(c) === -1) codes.push(c);
    });
    return codes.sort();
  }, [projects, projectName]);

  const subprojectOptions = React.useMemo(() => {
    const subs: string[] = [];
    projects.forEach((p) => {
      if (projectName && getProjectAccount(p) !== projectName) return;
      if (projectCode && (p.projectCode || '').trim() !== projectCode) return;
      const s = getProjectSubproject(p);
      if (s && subs.indexOf(s) === -1) subs.push(s);
    });
    return subs.sort();
  }, [projects, projectName, projectCode]);

  const projectDu = React.useMemo(() => {
    if (!projectName && !projectCode && !subproject) return '';
    const byName = projectName
      ? projects.filter((p) => getProjectAccount(p) === projectName)
      : projects;
    const byCode = projectCode
      ? byName.filter((p) => (p.projectCode || '').trim() === projectCode)
      : byName;
    const bySub = subproject
      ? byCode.filter((p) => getProjectSubproject(p) === subproject)
      : byCode;
    const candidates = bySub.length > 0 ? bySub : byCode.length > 0 ? byCode : byName;
    for (let i = 0; i < candidates.length; i++) {
      const val = cleanProfileValue(candidates[i].du);
      if (val) return val;
    }
    return '';
  }, [projects, projectName, projectCode, subproject]);

  React.useEffect(() => {
    if (profileLoading || lockedFields.du) return;
    setDu(projectDu);
  }, [profileLoading, lockedFields.du, projectDu]);

  const handleProjectNameChange = (nextName: string): void => {
    setProjectName(nextName);
    const matchingRows = projects.filter((p) => getProjectAccount(p) === nextName);
    const matchingCodes: string[] = [];
    matchingRows.forEach((p) => {
      const c = (p.projectCode || '').trim();
      if (c && matchingCodes.indexOf(c) === -1) matchingCodes.push(c);
    });
    if (matchingCodes.length === 1) {
      const singleCode = matchingCodes[0];
      setProjectCode(singleCode);
      const match = matchingRows.find((p) => (p.projectCode || '').trim() === singleCode);
      setSubproject(match ? getProjectSubproject(match) : '');
    } else {
      setProjectCode('');
      setSubproject('');
    }
  };

  const handleProjectCodeChange = (nextCode: string): void => {
    setProjectCode(nextCode);
    if (!nextCode) {
      setSubproject('');
      return;
    }
    const matchingRows = projects.filter(
      (p) =>
        (!projectName || getProjectAccount(p) === projectName) &&
        (p.projectCode || '').trim() === nextCode
    );
    setSubproject(matchingRows.length > 0 ? getProjectSubproject(matchingRows[0]) : '');
  };

  React.useEffect(() => {
    if (mode !== 'group') return;
    const provider = new GraphTeamMemberProvider(context);
    provider
      .getTeamMembers(user.email)
      .then((members) => setTeamMembers(members))
      .catch(console.error);
  }, [context, mode, user.email]);

  const toggleMember = (email: string): void => {
    setSelectedEmails((prev) =>
      prev.indexOf(email) !== -1 ? prev.filter((e) => e !== email) : [...prev, email]
    );
  };

  const targetStatus = getInitialTravelStatus({
    raisedByRole: user.role,
    tripType,
    typeOfTravel
  });
  const submitLabel =
    targetStatus === TRAVEL_STATUS.PendingHRReview
      ? 'Submit Request \u2192 HR'
      : targetStatus === TRAVEL_STATUS.PendingFinanceReview
      ? 'Submit Request \u2192 Finance'
      : 'Submit Request \u2192 Reporting Manager';

  const handleSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    if (submitting) return;
    setErrorMsg(null);

    if (!requestedBy.trim() || !department.trim() || !du.trim() || !bu.trim() || !reportingManager.trim()) {
      setErrorMsg('Please fill in all required profile fields (Requested By, Department, DU, Business Unit, Reporting Manager).');
      return;
    }

    if (tripType === 'International' && (!totalCost || Number(totalCost) <= 0)) {
      setErrorMsg('Total Cost is required for International trips.');
      return;
    }

    setSubmitting(true);
    try {
      const service = new GroupTravelService(context);
      const baseInput = {
        requestedBy: requestedBy.trim(),
        department: department.trim(),
        du: du.trim(),
        businessUnit: bu.trim(),
        reportingManager: reportingManager.trim(),
        profileSource,
        tripType,
        typeOfTravel,
        modeOfTransport,
        travelClass,
        origin,
        destination,
        departureDate,
        returnDate,
        projectName,
        projectCode,
        subproject,
        purpose,
        anticipatedCost: parseFloat(anticipatedCost) || 0,
        forexExchange: tripType === 'International' ? forexExchange : 'INR',
        totalCost: tripType === 'International' ? parseFloat(totalCost) || 0 : undefined,
        travelArrangedByCompany: travelArranged,
        accommodationArrangedByCompany: accomArranged,
        travelAdvanceRequired: tripType !== 'International' && advanceRequired,
        advanceAmount:
          tripType !== 'International' && advanceRequired ? parseFloat(advanceAmount) || 0 : 0
      };

      if (mode === 'group') {
        const chosen: IGroupEmployee[] = teamMembers
          .filter((m) => selectedEmails.indexOf(m.email) !== -1)
          .map((m) => ({
            name: m.name,
            email: m.email,
            reportingManager: m.reportingManager,
            reportingManagerEmail: m.reportingManagerEmail
          }));

        if (chosen.length === 0) {
          setErrorMsg('Please select at least one team employee.');
          setSubmitting(false);
          return;
        }

        await service.createGroupTravelRequest(
          {
            ...baseInput,
            groupEmployees: chosen
          },
          user
        );
      } else {
        await service.createSelfTravelRequest(baseInput, user);
      }

      onCreated();
    } catch (err) {
      setErrorMsg((err as Error).message || 'Failed to create Travel Request.');
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div className={styles.modalBackdrop}>
      <form className={styles.modalBox} onSubmit={handleSubmit}>
        <div
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            marginBottom: '14px',
            borderBottom: '1px solid #e2e8f0',
            paddingBottom: '10px'
          }}
        >
          <div>
            <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
              {mode === 'group' ? 'Create Group Travel Request' : 'New Travel Request'}
            </h3>
            <span style={{ fontSize: '12px', color: '#64748b' }}>
              {mode === 'group'
                ? 'Helpdesk travel requisition form for multiple team members.'
                : 'Helpdesk travel requisition form.'}
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            style={{
              background: 'none',
              border: 'none',
              fontSize: '18px',
              cursor: 'pointer',
              color: '#64748b'
            }}
          >
            ✕
          </button>
        </div>

        {errorMsg && <div className={`${styles.alert} ${styles.alertError}`}>{errorMsg}</div>}

        {mode === 'group' && (
          <div
            className={styles.kekaBox}
            style={{ backgroundColor: '#eef2ff', borderColor: '#a5b4fc' }}
          >
            <div className={styles.kekaTitle} style={{ color: '#4338ca' }}>
              Project Manager &mdash; Select Team Employees *
            </div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '12px', fontSize: '13px' }}>
              {teamMembers.map((member) => (
                <label
                  key={member.email}
                  style={{ display: 'flex', alignItems: 'center', gap: '6px', cursor: 'pointer' }}
                >
                  <input
                    type="checkbox"
                    checked={selectedEmails.indexOf(member.email) !== -1}
                    onChange={() => toggleMember(member.email)}
                  />
                  <span>
                    {member.name} ({member.department || 'Team'})
                  </span>
                </label>
              ))}
            </div>
          </div>
        )}

        <div className={styles.kekaBox}>
          <div className={styles.kekaTitle}>
            {profileLoading
              ? 'Fetching profile...'
              : profileSource === 'keka'
              ? 'Auto-populated from Keka HRMS'
              : 'Company Directory (Fallback)'}
          </div>
          {!profileLoading && profileSource === 'graph' && (
            <div className={`${styles.alert} ${styles.alertWarn}`} style={{ marginBottom: '10px' }}>
              Keka is unavailable. Some details were filled from the company directory. Please check
              DU, BU and Reporting Manager.
            </div>
          )}
          {profileError && (
            <div className={`${styles.alert} ${styles.alertError}`} style={{ marginBottom: '10px' }}>
              {profileError}
            </div>
          )}
          <div className={styles.formGrid3} style={{ marginBottom: 0 }}>
            <div>
              <label className={styles.formLabel}>Requested By *</label>
              <input
                className={styles.formControl}
                style={{
                  ...(lockedFields.requestedBy ? { backgroundColor: '#f1f5f9' } : {}),
                  ...(!requestedBy.trim() ? { borderColor: '#dc2626' } : {})
                }}
                placeholder="Not available"
                value={requestedBy}
                onChange={(e) => setRequestedBy(e.target.value)}
                readOnly={lockedFields.requestedBy && !profileLoading}
                required
              />
            </div>
            <div>
              <label className={styles.formLabel}>Department *</label>
              <input
                className={styles.formControl}
                style={{
                  ...(lockedFields.department ? { backgroundColor: '#f1f5f9' } : {}),
                  ...(!department.trim() ? { borderColor: '#dc2626' } : {})
                }}
                placeholder="Not available"
                value={department}
                onChange={(e) => setDepartment(e.target.value)}
                readOnly={lockedFields.department && !profileLoading}
                required
              />
            </div>
            <div>
              <label className={styles.formLabel}>Reporting Manager *</label>
              <input
                className={styles.formControl}
                style={{
                  ...(lockedFields.reportingManager ? { backgroundColor: '#f1f5f9' } : {}),
                  ...(!reportingManager.trim() ? { borderColor: '#dc2626' } : {})
                }}
                placeholder="Not available"
                value={reportingManager}
                onChange={(e) => setReportingManager(e.target.value)}
                readOnly={lockedFields.reportingManager && !profileLoading}
                required
              />
            </div>
          </div>
          <div className={styles.formGrid2} style={{ marginBottom: 0, marginTop: '10px' }}>
            <div>
              <label className={styles.formLabel}>DU (Delivery Unit) *</label>
              <input
                className={styles.formControl}
                style={{
                  ...(lockedFields.du || projectDu ? { backgroundColor: '#f1f5f9' } : {}),
                  ...(!du.trim() ? { borderColor: '#dc2626' } : {})
                }}
                placeholder={
                  profileLoading
                    ? 'Fetching...'
                    : !projectName
                    ? 'Select a project to populate DU'
                    : 'Not available'
                }
                value={du}
                onChange={(e) => setDu(e.target.value)}
                readOnly={!profileLoading && (lockedFields.du || Boolean(projectDu))}
                required
              />
            </div>
            <div>
              <label className={styles.formLabel}>Business Unit *</label>
              <input
                className={styles.formControl}
                style={{
                  ...(lockedFields.bu ? { backgroundColor: '#f1f5f9' } : {}),
                  ...(!bu.trim() ? { borderColor: '#dc2626' } : {})
                }}
                placeholder="Not available"
                value={bu}
                onChange={(e) => setBu(e.target.value)}
                readOnly={lockedFields.bu && !profileLoading}
                required
              />
            </div>
          </div>
        </div>

        <div className={styles.formGrid3}>
          <div>
            <label className={styles.formLabel}>Trip Type *</label>
            <select
              className={styles.formControl}
              value={tripType}
              onChange={(e) => setTripType(e.target.value as TripType)}
            >
              <option value="Domestic">Domestic</option>
              <option value="International">International</option>
            </select>
          </div>
          <div>
            <label className={styles.formLabel}>Type of Travel *</label>
            <select
              className={styles.formControl}
              value={typeOfTravel}
              onChange={(e) => setTypeOfTravel(e.target.value as TypeOfTravel)}
            >
              <option value="Business">Business</option>
              <option value="Deputation">Deputation</option>
            </select>
          </div>
          <div>
            <label className={styles.formLabel}>Mode of Transport *</label>
            <select
              className={styles.formControl}
              value={modeOfTransport}
              onChange={(e) => setModeOfTransport(e.target.value)}
            >
              <option value="Flight">Flight</option>
              <option value="Train">Train</option>
              <option value="Bus">Bus</option>
              <option value="Cab">Cab / Car</option>
            </select>
          </div>
        </div>

        <div className={styles.formGrid3}>
          <div>
            <label className={styles.formLabel}>Travel Class</label>
            <input
              className={styles.formControl}
              placeholder="e.g. Economy, 2AC, Sleeper"
              value={travelClass}
              onChange={(e) => setTravelClass(e.target.value)}
            />
          </div>
          <div>
            <label className={styles.formLabel}>Origin *</label>
            <LocationAutocomplete
              className={styles.formControl}
              placeholder="e.g. Kochi, Kerala"
              value={origin}
              onChange={setOrigin}
              countrycodes={tripType === 'International' ? '' : 'in'}
              required
            />
          </div>
          <div>
            <label className={styles.formLabel}>Destination *</label>
            <LocationAutocomplete
              className={styles.formControl}
              placeholder={
                tripType === 'International' ? 'e.g. Munich, Germany' : 'e.g. Bengaluru, Karnataka'
              }
              value={destination}
              onChange={setDestination}
              countrycodes={tripType === 'International' ? '' : 'in'}
              required
            />
          </div>
        </div>

        <div className={styles.formGrid2}>
          <div>
            <label className={styles.formLabel}>Departure Date *</label>
            <input
              type="date"
              className={styles.formControl}
              value={departureDate}
              onChange={(e) => setDepartureDate(e.target.value)}
              required
            />
          </div>
          <div>
            <label className={styles.formLabel}>Return Date *</label>
            <input
              type="date"
              className={styles.formControl}
              value={returnDate}
              onChange={(e) => setReturnDate(e.target.value)}
              required
            />
          </div>
        </div>

        <div className={styles.formGrid3}>
          <div>
            <label className={styles.formLabel}>Project Name *</label>
            {projects.length > 0 ? (
              <select
                className={styles.formControl}
                value={projectName}
                onChange={(e) => handleProjectNameChange(e.target.value)}
                required
              >
                <option value="">
                  {projectsLoading ? 'Loading projects...' : 'Select Project Name'}
                </option>
                {projectNameOptions.map((name) => (
                  <option key={name} value={name}>
                    {name}
                  </option>
                ))}
              </select>
            ) : (
              <input
                className={styles.formControl}
                placeholder={projectsLoading ? 'Loading projects...' : 'Enter Project Name'}
                value={projectName}
                onChange={(e) => setProjectName(e.target.value)}
                required
              />
            )}
          </div>
          <div>
            <label className={styles.formLabel}>Project Code *</label>
            {projects.length > 0 ? (
              <select
                className={styles.formControl}
                value={projectCode}
                onChange={(e) => handleProjectCodeChange(e.target.value)}
                required
              >
                <option value="">Select Project Code</option>
                {projectCodeOptions.map((code) => (
                  <option key={code} value={code}>
                    {code}
                  </option>
                ))}
              </select>
            ) : (
              <input
                className={styles.formControl}
                placeholder={projectsLoading ? 'Loading...' : 'Enter Project Code'}
                value={projectCode}
                onChange={(e) => setProjectCode(e.target.value)}
                required
              />
            )}
          </div>
          <div>
            <label className={styles.formLabel}>Subproject</label>
            {projects.length > 0 && subprojectOptions.length > 1 ? (
              <select
                className={styles.formControl}
                value={subproject}
                onChange={(e) => setSubproject(e.target.value)}
              >
                <option value="">Select Subproject</option>
                {subprojectOptions.map((sub) => (
                  <option key={sub} value={sub}>
                    {sub}
                  </option>
                ))}
              </select>
            ) : projects.length > 0 ? (
              <input
                className={styles.formControl}
                style={subproject ? { backgroundColor: '#f1f5f9' } : undefined}
                placeholder={
                  projectCode ? 'Not available' : 'Auto-filled from Project Code'
                }
                value={subproject}
                readOnly
              />
            ) : (
              <input
                className={styles.formControl}
                placeholder="Enter Subproject (optional)"
                value={subproject}
                onChange={(e) => setSubproject(e.target.value)}
              />
            )}
          </div>
        </div>

        <div style={{ marginBottom: '12px' }}>
          <label className={styles.formLabel}>Purpose of Travel *</label>
          <textarea
            rows={2}
            className={styles.formControl}
            placeholder="Describe the business purpose of this travel..."
            value={purpose}
            onChange={(e) => setPurpose(e.target.value)}
            required
          />
        </div>

        <div className={tripType === 'International' ? styles.formGrid3 : styles.formGrid2}>
          <div>
            <label className={styles.formLabel}>
              Anticipated Travel Cost ({tripType === 'International' ? forexExchange : 'INR'}) *
            </label>
            <input
              type="number"
              className={styles.formControl}
              placeholder="e.g. 24000"
              value={anticipatedCost}
              onChange={(e) => setAnticipatedCost(e.target.value)}
              required
            />
          </div>
          {tripType === 'International' && (
            <>
              <div>
                <label className={styles.formLabel}>Forex Exchange *</label>
                <select
                  className={styles.formControl}
                  value={forexExchange}
                  onChange={(e) => setForexExchange(e.target.value)}
                >
                  <option value="USD">USD</option>
                  <option value="EUR">EUR</option>
                  <option value="GBP">GBP</option>
                  <option value="AED">AED</option>
                  <option value="SGD">SGD</option>
                </select>
              </div>
              <div>
                <label className={styles.formLabel}>Total Cost *</label>
                <input
                  type="number"
                  className={styles.formControl}
                  placeholder="e.g. 3500"
                  value={totalCost}
                  onChange={(e) => setTotalCost(e.target.value)}
                  required
                />
              </div>
            </>
          )}
        </div>

        <div className={styles.kekaBox}>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '16px', fontSize: '13px' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
              <input
                type="checkbox"
                checked={travelArranged}
                onChange={(e) => setTravelArranged(e.target.checked)}
              />
              Travel Arranged by Company
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
              <input
                type="checkbox"
                checked={accomArranged}
                onChange={(e) => setAccomArranged(e.target.checked)}
              />
              Accommodation Arranged by Company
            </label>
            {tripType !== 'International' && (
              <label style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                <input
                  type="checkbox"
                  checked={advanceRequired}
                  onChange={(e) => setAdvanceRequired(e.target.checked)}
                />
                Travel Advance Required
              </label>
            )}
          </div>
          {tripType !== 'International' && advanceRequired && (
            <div style={{ marginTop: '10px' }}>
              <label className={styles.formLabel}>Advance Amount (INR)</label>
              <input
                type="number"
                className={styles.formControl}
                style={{ maxWidth: '240px' }}
                placeholder="e.g. 5000"
                value={advanceAmount}
                onChange={(e) => setAdvanceAmount(e.target.value)}
              />
            </div>
          )}
        </div>

        <div
          style={{
            display: 'flex',
            justifyContent: 'flex-end',
            gap: '10px',
            borderTop: '1px solid #e2e8f0',
            paddingTop: '14px'
          }}
        >
          <button
            type="button"
            className={styles.btnSecondary}
            onClick={onClose}
            disabled={submitting}
          >
            Cancel
          </button>
          <button type="submit" className={styles.btnPrimary} disabled={submitting}>
            {submitting ? 'Submitting...' : submitLabel}
          </button>
        </div>
      </form>
    </div>
  );
};
