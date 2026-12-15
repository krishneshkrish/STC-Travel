import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../services/AuthService';
import { UserRole } from '../../../services/RoleHelper';
import { TRAVEL_STATUS, TripType, TypeOfTravel } from '../../../constants/travelStatuses';
import { IGroupEmployee, ITeamMember, ITravelRequestExt } from '../../../types/travel';
import {
  GraphTeamMemberProvider,
  GroupTravelService
} from '../../../services/travel/GroupTravelService';
import { getStatusPillClass } from './ReportingManagerQueue';
import styles from './travel.module.scss';

export interface IProjectManagerViewProps {
  user: IUserInfo;
  context: WebPartContext;
  requests: ITravelRequestExt[];
  loading: boolean;
  onSelectRequest: (request: ITravelRequestExt) => void;
  onCreated: () => void;
}

export const ProjectManagerView: React.FC<IProjectManagerViewProps> = ({
  user,
  context,
  requests,
  loading,
  onSelectRequest,
  onCreated
}) => {
  const [showModal, setShowModal] = React.useState<boolean>(false);
  const [teamMembers, setTeamMembers] = React.useState<ITeamMember[]>([]);
  const [selectedEmails, setSelectedEmails] = React.useState<string[]>([]);
  const [searchQuery, setSearchQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [submitting, setSubmitting] = React.useState<boolean>(false);
  const [errorMsg, setErrorMsg] = React.useState<string | null>(null);

  // 24 existing fields + TypeOfTravel + International TotalCost
  const [du, setDu] = React.useState<string>('DU-1');
  const [bu, setBu] = React.useState<string>('BU-1');
  const [tripType, setTripType] = React.useState<TripType>('Domestic');
  const [typeOfTravel, setTypeOfTravel] = React.useState<TypeOfTravel>('Business');
  const [modeOfTransport, setModeOfTransport] = React.useState<string>('Flight');
  const [travelClass, setTravelClass] = React.useState<string>('Economy');
  const [origin, setOrigin] = React.useState<string>('Kochi');
  const [destination, setDestination] = React.useState<string>('Bengaluru');
  const [departureDate, setDepartureDate] = React.useState<string>('2026-12-20');
  const [returnDate, setReturnDate] = React.useState<string>('2026-12-23');
  const [projectName, setProjectName] = React.useState<string>('Automotive ADAS');
  const [projectCode, setProjectCode] = React.useState<string>('PRJ-ADAS-01');
  const [subproject, setSubproject] = React.useState<string>('Sensor Fusion Q4');
  const [purpose, setPurpose] = React.useState<string>('Group client workshop');
  const [anticipatedCost, setAnticipatedCost] = React.useState<string>('24000');
  const [forexExchange, setForexExchange] = React.useState<string>('USD');
  const [totalCost, setTotalCost] = React.useState<string>('');
  const [travelArranged, setTravelArranged] = React.useState<boolean>(true);
  const [accomArranged, setAccomArranged] = React.useState<boolean>(true);
  const [advanceRequired, setAdvanceRequired] = React.useState<boolean>(false);
  const [advanceAmount, setAdvanceAmount] = React.useState<string>('0');

  React.useEffect(() => {
    if (user.role !== UserRole.ProjectManager) return;
    const provider = new GraphTeamMemberProvider(context);
    provider
      .getTeamMembers(user.email)
      .then((members) => {
        setTeamMembers(members);
      })
      .catch(console.error);
  }, [context, user.email, user.role]);

  const toggleMember = (email: string): void => {
    setSelectedEmails((prev) =>
      prev.indexOf(email) !== -1 ? prev.filter((e) => e !== email) : [...prev, email]
    );
  };

  const handleSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    if (submitting) return;
    setErrorMsg(null);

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
      return;
    }

    if (tripType === 'International' && (!totalCost || Number(totalCost) <= 0)) {
      setErrorMsg('Total Cost is required for International trips.');
      return;
    }

    setSubmitting(true);
    try {
      const service = new GroupTravelService(context);
      await service.createGroupTravelRequest(
        {
          requestedBy: user.displayName || user.email,
          department: user.department || 'Delivery',
          du,
          businessUnit: bu,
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
            tripType !== 'International' && advanceRequired ? parseFloat(advanceAmount) || 0 : 0,
          groupEmployees: chosen
        },
        user
      );
      setShowModal(false);
      setSelectedEmails([]);
      onCreated();
    } catch (err) {
      setErrorMsg((err as Error).message || 'Failed to create Group Travel Request.');
    } finally {
      setSubmitting(false);
    }
  };

  const filtered = React.useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return requests.filter((req) => {
      const matchesStatus = statusFilter === 'All' || req.status === statusFilter;
      const matchesQuery =
        !q ||
        (req.travelNumber || '').toLowerCase().indexOf(q) !== -1 ||
        (req.requestedBy || '').toLowerCase().indexOf(q) !== -1 ||
        (req.destination || '').toLowerCase().indexOf(q) !== -1 ||
        (req.projectCode || '').toLowerCase().indexOf(q) !== -1;
      return matchesStatus && matchesQuery;
    });
  }, [requests, searchQuery, statusFilter]);

  return (
    <div>
      <div className={styles.pageHeader}>
        <div>
          <h2 className={styles.pageTitle}>Travel Requests &mdash; Project Manager</h2>
          <p className={styles.pageSub}>
            Read-only project-level visibility and Group Travel Request creation.
          </p>
        </div>
        {user.role === UserRole.ProjectManager && (
          <button
            type="button"
            className={styles.btnPrimary}
            style={{ backgroundColor: '#4f46e5' }}
            onClick={() => {
              setErrorMsg(null);
              setShowModal(true);
            }}
          >
            + Group Travel Request
          </button>
        )}
      </div>

      <div className={styles.filterBar}>
        <input
          type="text"
          className={styles.searchInput}
          placeholder="Search by Request #, Employee, Destination, Project..."
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
        />
        <select
          className={styles.filterSelect}
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value)}
        >
          <option value="All">All Statuses</option>
          <option value={TRAVEL_STATUS.PendingReportingManager}>
            {TRAVEL_STATUS.PendingReportingManager}
          </option>
          <option value={TRAVEL_STATUS.PendingHRReview}>{TRAVEL_STATUS.PendingHRReview}</option>
          <option value={TRAVEL_STATUS.PendingFinanceReview}>
            {TRAVEL_STATUS.PendingFinanceReview}
          </option>
          <option value={TRAVEL_STATUS.PendingPurchaseAdmin}>
            {TRAVEL_STATUS.PendingPurchaseAdmin}
          </option>
          <option value={TRAVEL_STATUS.AdminApproved}>{TRAVEL_STATUS.AdminApproved}</option>
          <option value={TRAVEL_STATUS.Approved}>{TRAVEL_STATUS.Approved}</option>
          <option value={TRAVEL_STATUS.Rejected}>{TRAVEL_STATUS.Rejected}</option>
          <option value={TRAVEL_STATUS.Cancelled}>{TRAVEL_STATUS.Cancelled}</option>
        </select>
      </div>

      <div className={styles.card}>
        {loading ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>
            Loading project travel requests...
          </div>
        ) : filtered.length === 0 ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>
            No Travel Requests found for your projects.
          </div>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>Request #</th>
                  <th>Requested By / Group</th>
                  <th>Trip / Type of Travel</th>
                  <th>Destination &amp; Dates</th>
                  <th>Anticipated Cost</th>
                  <th>Status</th>
                  <th style={{ textAlign: 'right' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((req) => {
                  const typeOfTravel = req.typeOfTravel || req.travelType || 'Business';
                  const isBus = typeOfTravel.toLowerCase() === 'business';
                  return (
                    <tr key={req.id} onClick={() => onSelectRequest(req)}>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>
                        {req.travelNumber || req.title}
                      </td>
                      <td>
                        <div style={{ fontWeight: 600, color: '#1e293b' }}>{req.requestedBy}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          Mode: {req.raisedMode || 'Self'}
                        </div>
                      </td>
                      <td>
                        <div>
                          {req.tripType} &bull; {req.modeOfTransport}
                        </div>
                        <span
                          className={`${styles.typeTag} ${isBus ? styles.typeBus : styles.typeDep}`}
                        >
                          {typeOfTravel}
                        </span>
                      </td>
                      <td>
                        <div style={{ fontWeight: 600 }}>{req.destination}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>
                          {req.departureDate} to {req.returnDate}
                        </div>
                      </td>
                      <td style={{ fontWeight: 600 }}>
                        {req.currency || 'INR'}{' '}
                        {Number(req.anticipatedCost || 0).toLocaleString('en-IN')}
                      </td>
                      <td>
                        <span className={`${styles.statusPill} ${getStatusPillClass(req.status)}`}>
                          {req.status}
                        </span>
                      </td>
                      <td style={{ textAlign: 'right' }} onClick={(e) => e.stopPropagation()}>
                        <button
                          type="button"
                          className={styles.btnView}
                          onClick={() => onSelectRequest(req)}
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

      {showModal && (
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
                  Create Group Travel Request
                </h3>
                <span style={{ fontSize: '12px', color: '#64748b' }}>
                  Helpdesk travel requisition form for multiple team members.
                </span>
              </div>
              <button
                type="button"
                onClick={() => setShowModal(false)}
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

            {/* Group Team Employee Multi-Select */}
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
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      cursor: 'pointer'
                    }}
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

            <div className={styles.kekaBox}>
              <div className={styles.kekaTitle}>Auto-Populated Profile &amp; Unit (HRMS)</div>
              <div className={styles.formGrid2} style={{ marginBottom: 0 }}>
                <div>
                  <label className={styles.formLabel}>DU (Delivery Unit)</label>
                  <input
                    className={styles.formControl}
                    value={du}
                    onChange={(e) => setDu(e.target.value)}
                  />
                </div>
                <div>
                  <label className={styles.formLabel}>Business Unit</label>
                  <input
                    className={styles.formControl}
                    value={bu}
                    onChange={(e) => setBu(e.target.value)}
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
                  value={travelClass}
                  onChange={(e) => setTravelClass(e.target.value)}
                />
              </div>
              <div>
                <label className={styles.formLabel}>Origin *</label>
                <input
                  className={styles.formControl}
                  value={origin}
                  onChange={(e) => setOrigin(e.target.value)}
                  required
                />
              </div>
              <div>
                <label className={styles.formLabel}>Destination *</label>
                <input
                  className={styles.formControl}
                  value={destination}
                  onChange={(e) => setDestination(e.target.value)}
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
                <input
                  className={styles.formControl}
                  value={projectName}
                  onChange={(e) => setProjectName(e.target.value)}
                  required
                />
              </div>
              <div>
                <label className={styles.formLabel}>Project Code *</label>
                <input
                  className={styles.formControl}
                  value={projectCode}
                  onChange={(e) => setProjectCode(e.target.value)}
                  required
                />
              </div>
              <div>
                <label className={styles.formLabel}>Subproject</label>
                <input
                  className={styles.formControl}
                  value={subproject}
                  onChange={(e) => setSubproject(e.target.value)}
                />
              </div>
            </div>

            <div style={{ marginBottom: '12px' }}>
              <label className={styles.formLabel}>Purpose of Travel *</label>
              <textarea
                rows={2}
                className={styles.formControl}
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
                onClick={() => setShowModal(false)}
                disabled={submitting}
              >
                Cancel
              </button>
              <button type="submit" className={styles.btnPrimary} disabled={submitting}>
                {submitting ? 'Submitting...' : 'Submit Request \u2192 Reporting Manager'}
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
