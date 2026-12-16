import * as assert from 'assert';
import {
  getInitialTravelStatus,
  getNextStatusAfterReportingManager,
  isHrRequired,
  MANAGER_RAISED_SKIPS_RM_STEP,
  TRAVEL_STATUS,
  wasReportingManagerStepSkipped
} from '../../src/webparts/helpDesk/constants/travelStatuses';
import { appendAuditEntry, parseAuditTrail } from '../../src/webparts/helpDesk/services/AuditTrailHelper';
import {
  buildReportingManagerApprovalPayload,
  matchesReportingManager
} from '../../src/webparts/helpDesk/services/travel/ReportingManagerRules';
import { UserRole } from '../../src/webparts/helpDesk/services/RoleHelper';
import { ITravelRequestExt } from '../../src/webparts/helpDesk/types/travel';

function makeBaseRequest(overrides: Partial<ITravelRequestExt> = {}): ITravelRequestExt {
  return {
    id: '101',
    travelNumber: 'TR-26-27/0101',
    title: 'TR-26-27/0101',
    requestedBy: 'Ananya Nair',
    tripType: 'Domestic',
    typeOfTravel: 'Business',
    modeOfTransport: 'Flight',
    destination: 'Bengaluru',
    departureDate: '2026-12-20',
    returnDate: '2026-12-22',
    purpose: 'Client Workshop',
    department: 'IT',
    reportingManager: 'rm.tester@helpdesk.local',
    travelAdvanceRequired: true,
    travelArrangedByCompany: true,
    accommodationArrangedByCompany: true,
    anticipatedCost: 20000,
    advanceAmount: 5000,
    forexExchange: 'INR',
    status: TRAVEL_STATUS.PendingReportingManager,
    created: '2026-12-15T00:00:00Z',
    updated: '2026-12-15T00:00:00Z',
    estimatedCost: 20000,
    currency: 'INR',
    visibleInTravelDesk: false,
    raisedMode: 'Self',
    ...overrides
  };
}

const rmActor = {
  displayName: 'Local Reporting Manager',
  email: 'rm.tester@helpdesk.local',
  role: UserRole.ReportingManager
};

// 1. isHrRequired & getNextStatusAfterReportingManager (all 4 TripType x TypeOfTravel combinations)
assert.strictEqual(isHrRequired('Domestic', 'Business'), false);
assert.strictEqual(isHrRequired('Domestic', 'Deputation'), true);
assert.strictEqual(isHrRequired('International', 'Business'), true);
assert.strictEqual(isHrRequired('International', 'Deputation'), true);

assert.strictEqual(
  getNextStatusAfterReportingManager('Domestic', 'Business'),
  TRAVEL_STATUS.PendingFinanceReview
);
assert.strictEqual(
  getNextStatusAfterReportingManager('Domestic', 'Deputation'),
  TRAVEL_STATUS.PendingHRReview
);
assert.strictEqual(
  getNextStatusAfterReportingManager('International', 'Business'),
  TRAVEL_STATUS.PendingHRReview
);
assert.strictEqual(
  getNextStatusAfterReportingManager('International', 'Deputation'),
  TRAVEL_STATUS.PendingHRReview
);

// 2. Audit append & parse
const audit1 = appendAuditEntry(null, {
  actorName: 'End User',
  actorEmail: 'user@helpdesk.local',
  actorRole: UserRole.EndUser,
  action: 'Created',
  toStatus: TRAVEL_STATUS.PendingReportingManager
});
const audit2 = appendAuditEntry(audit1, {
  actorName: rmActor.displayName,
  actorEmail: rmActor.email,
  actorRole: rmActor.role,
  action: 'Approved',
  fromStatus: TRAVEL_STATUS.PendingReportingManager,
  toStatus: TRAVEL_STATUS.PendingFinanceReview
});
const parsed = parseAuditTrail(audit2);
assert.strictEqual(parsed.length, 2);
assert.strictEqual(parsed[0].action, 'Created');
assert.strictEqual(parsed[1].toStatus, TRAVEL_STATUS.PendingFinanceReview);
assert.deepStrictEqual(parseAuditTrail('invalid-json'), []);

// 3. Original-cost preservation rule (first edit copies originals; subsequent edits never overwrite)
const reqFirstEdit = makeBaseRequest({ anticipatedCost: 20000, advanceAmount: 5000 });
const firstPayload = buildReportingManagerApprovalPayload(
  reqFirstEdit,
  { anticipatedCost: 25000, advanceAmount: 3000 },
  rmActor
);
assert.strictEqual(firstPayload.nextAnticipatedCost, 25000);
assert.strictEqual(firstPayload.nextAdvanceAmount, 3000);
assert.strictEqual(firstPayload.originalAnticipatedCost, 20000);
assert.strictEqual(firstPayload.originalAdvanceAmount, 5000);
assert.strictEqual(firstPayload.nextStatus, TRAVEL_STATUS.PendingFinanceReview);

const reqAlreadyHasOriginals = makeBaseRequest({
  anticipatedCost: 25000,
  advanceAmount: 3000,
  originalAnticipatedCost: 20000,
  originalAdvanceAmount: 5000
});
const secondPayload = buildReportingManagerApprovalPayload(
  reqAlreadyHasOriginals,
  { anticipatedCost: 27000, advanceAmount: 3500 },
  rmActor
);
assert.strictEqual(secondPayload.originalAnticipatedCost, 20000);
assert.strictEqual(secondPayload.originalAdvanceAmount, 5000);

// 4. Double-approve guard & role guard
assert.throws(() => {
  buildReportingManagerApprovalPayload(
    makeBaseRequest({ status: TRAVEL_STATUS.PendingFinanceReview }),
    {},
    rmActor
  );
}, /Cannot approve/);

assert.throws(() => {
  buildReportingManagerApprovalPayload(makeBaseRequest(), {}, {
    ...rmActor,
    role: UserRole.ProjectManager
  });
}, /Only users with the Reporting Manager role/);

// 5. Reporting Manager matching (email first, displayName fallback)
assert.strictEqual(
  matchesReportingManager(
    { reportingManager: 'rm.tester@helpdesk.local' },
    { email: 'rm.tester@helpdesk.local', displayName: 'Someone Else' }
  ),
  true
);
assert.strictEqual(
  matchesReportingManager(
    { reportingManager: 'Local Reporting Manager' },
    { email: 'other@helpdesk.local', displayName: 'Local Reporting Manager' }
  ),
  true
);

// 6. CR-1: getInitialTravelStatus (all 16 combinations: 4 raisers x 2 TripTypes x 2 TypeOfTravel)
assert.strictEqual(MANAGER_RAISED_SKIPS_RM_STEP, true);

const cr1Cases: Array<{
  role: string;
  tripType: 'Domestic' | 'International';
  typeOfTravel: 'Business' | 'Deputation';
  expected: string;
}> = [
  // EndUser -> always Pending Reporting Manager
  { role: UserRole.EndUser, tripType: 'Domestic', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.EndUser, tripType: 'Domestic', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.EndUser, tripType: 'International', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.EndUser, tripType: 'International', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingReportingManager },
  // TravelPerson (On-Behalf) -> always Pending Reporting Manager
  { role: UserRole.TravelPerson, tripType: 'Domestic', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.TravelPerson, tripType: 'Domestic', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.TravelPerson, tripType: 'International', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingReportingManager },
  { role: UserRole.TravelPerson, tripType: 'International', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingReportingManager },
  // ReportingManager -> skips RM step (Finance for Domestic+Business, HR otherwise)
  { role: UserRole.ReportingManager, tripType: 'Domestic', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingFinanceReview },
  { role: UserRole.ReportingManager, tripType: 'Domestic', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingHRReview },
  { role: UserRole.ReportingManager, tripType: 'International', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingHRReview },
  { role: UserRole.ReportingManager, tripType: 'International', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingHRReview },
  // ProjectManager -> skips RM step (Finance for Domestic+Business, HR otherwise)
  { role: UserRole.ProjectManager, tripType: 'Domestic', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingFinanceReview },
  { role: UserRole.ProjectManager, tripType: 'Domestic', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingHRReview },
  { role: UserRole.ProjectManager, tripType: 'International', typeOfTravel: 'Business', expected: TRAVEL_STATUS.PendingHRReview },
  { role: UserRole.ProjectManager, tripType: 'International', typeOfTravel: 'Deputation', expected: TRAVEL_STATUS.PendingHRReview }
];

for (const tc of cr1Cases) {
  assert.strictEqual(
    getInitialTravelStatus({
      raisedByRole: tc.role,
      tripType: tc.tripType,
      typeOfTravel: tc.typeOfTravel
    }),
    tc.expected
  );
  // When rollback flag is false, every combination returns Pending Reporting Manager
  assert.strictEqual(
    getInitialTravelStatus({
      raisedByRole: tc.role,
      tripType: tc.tripType,
      typeOfTravel: tc.typeOfTravel,
      skipsRmStep: false
    }),
    TRAVEL_STATUS.PendingReportingManager
  );
}

// 7. CR-1: wasReportingManagerStepSkipped & self-approval guard
const skippedAudit = parseAuditTrail(
  appendAuditEntry(null, {
    actorName: 'PM User',
    actorEmail: 'pm@helpdesk.local',
    actorRole: UserRole.ProjectManager,
    action: 'Reporting Manager step skipped: request raised by a Project Manager (Group)',
    toStatus: TRAVEL_STATUS.PendingFinanceReview
  })
);
assert.strictEqual(wasReportingManagerStepSkipped(skippedAudit), true);
assert.strictEqual(wasReportingManagerStepSkipped(parsed), false);

assert.throws(() => {
  buildReportingManagerApprovalPayload(
    makeBaseRequest({ authorEmail: 'rm.tester@helpdesk.local', requestedBy: 'Local Reporting Manager' }),
    {},
    rmActor
  );
}, /Cannot approve your own Travel Request/);

console.log('All Travel contracts unit tests passed!');
