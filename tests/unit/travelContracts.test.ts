import * as assert from 'assert';
import {
  getNextStatusAfterReportingManager,
  isHrRequired,
  TRAVEL_STATUS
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

console.log('All Travel contracts unit tests passed!');
