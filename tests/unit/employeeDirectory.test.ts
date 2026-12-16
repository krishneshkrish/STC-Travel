import * as assert from 'assert';
import {
  DirectoryProviderError,
  IDirectoryProvider,
  IEmployeeProfile,
  IKekaRawEmployee
} from '../../src/webparts/helpDesk/types/directory';
import {
  mapKekaEmployeeToProfile,
  mapProfileToTravelColumns
} from '../../src/webparts/helpDesk/services/directory/EmployeeDirectoryMapper';
import {
  EmployeeDirectoryService,
  IDirectoryLogEvent
} from '../../src/webparts/helpDesk/services/directory/EmployeeDirectoryService';

// Anonymised fixture matching real Keka /hris/employees response shape
const REAL_KEKA_FIXTURE: IKekaRawEmployee = {
  id: 'keka-emp-01',
  employeeNumber: 'EMP1001',
  firstName: 'Asha',
  lastName: 'Varma',
  displayName: 'Asha Varma',
  email: 'asha.varma@helpdesk.local',
  jobTitle: { title: 'Lead Engineer' },
  department: { name: 'Engineering' },
  du: { name: 'DU-2' },
  businessUnit: { name: 'BU-TVM' },
  reportingManager: {
    id: 'keka-mgr-09',
    employeeNumber: 'EMP0109',
    displayName: 'Vikram Nair',
    email: 'vikram.nair@helpdesk.local'
  }
};

const mappedFixture = mapKekaEmployeeToProfile(REAL_KEKA_FIXTURE);
assert.strictEqual(mappedFixture.source, 'keka');
assert.strictEqual(mappedFixture.employeeId, 'EMP1001');
assert.strictEqual(mappedFixture.displayName, 'Asha Varma');
assert.strictEqual(mappedFixture.du, 'DU-2');
assert.strictEqual(mappedFixture.businessUnit, 'BU-TVM');
assert.strictEqual(mappedFixture.reportingManager?.email, 'vikram.nair@helpdesk.local');
assert.deepStrictEqual(mappedFixture.missingFields, []);

const travelCols = mapProfileToTravelColumns(mappedFixture);
assert.strictEqual(travelCols.requestedBy, 'Asha Varma');
assert.strictEqual(travelCols.department, 'Engineering');
assert.strictEqual(travelCols.du, 'DU-2');
assert.strictEqual(travelCols.businessUnit, 'BU-TVM');
assert.strictEqual(travelCols.reportingManager, 'vikram.nair@helpdesk.local');

function makeGraphProfile(overrides: Partial<IEmployeeProfile> = {}): IEmployeeProfile {
  return {
    displayName: 'Asha Varma',
    email: 'asha.varma@helpdesk.local',
    department: 'Engineering',
    reportingManager: { name: 'Vikram Nair', email: 'vikram.nair@helpdesk.local' },
    source: 'graph',
    missingFields: ['du', 'businessUnit'],
    ...overrides
  };
}

async function runTests(): Promise<void> {
  // 1. Keka OK
  {
    const logs: IDirectoryLogEvent[] = [];
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => mappedFixture,
        searchEmployees: async () => [mappedFixture],
        getTeamMembers: async () => [mappedFixture]
      },
      graphProvider: {
        getEmployeeProfile: async () => {
          throw new Error('Graph should not be called');
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: (e) => logs.push(e)
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(p.source, 'keka');
    assert.strictEqual(p.du, 'DU-2');
    // Verify no PII in logs
    const serialized = JSON.stringify(logs);
    assert.strictEqual(serialized.indexOf('asha.varma'), -1);
    assert.strictEqual(serialized.indexOf('Asha Varma'), -1);
  }

  // 2. Keka timeout -> retry -> Graph fallback
  {
    let kekaCalls = 0;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => {
          kekaCalls++;
          throw new DirectoryProviderError('timeout', { isRetryable: true, errorType: 'timeout' });
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(kekaCalls, 2); // 1 initial + 1 retry
    assert.strictEqual(p.source, 'graph');
    assert.ok(p.missingFields.indexOf('du') !== -1);
  }

  // 3. Keka 5xx then retry succeeds
  {
    let kekaCalls = 0;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => {
          kekaCalls++;
          if (kekaCalls === 1) {
            throw new DirectoryProviderError('502', {
              statusCode: 502,
              isRetryable: true,
              errorType: 'server_error'
            });
          }
          return mappedFixture;
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(kekaCalls, 2);
    assert.strictEqual(p.source, 'keka');
  }

  // 4. Keka 429 -> retry -> Graph fallback
  {
    let kekaCalls = 0;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => {
          kekaCalls++;
          throw new DirectoryProviderError('429', {
            statusCode: 429,
            isRetryable: true,
            errorType: 'rate_limited'
          });
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(kekaCalls, 2);
    assert.strictEqual(p.source, 'graph');
  }

  // 5. Keka 4xx validation error -> NO fallback, throws
  {
    let graphCalled = false;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => {
          throw new DirectoryProviderError('Bad request', {
            statusCode: 400,
            isValidationError: true,
            errorType: 'validation_error'
          });
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => {
          graphCalled = true;
          return makeGraphProfile();
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    await assert.rejects(() => svc.getEmployeeProfile('bad'), /Bad request/);
    assert.strictEqual(graphCalled, false);
  }

  // 6. Keka returns not found (null) -> Graph fallback
  {
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => null,
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(p.source, 'graph');
  }

  // 7. Keka returns partial data (missing department & manager) -> Graph fills ONLY missing fields
  {
    const partialKeka: IEmployeeProfile = {
      employeeId: 'EMP1001',
      displayName: 'Asha Keka Name',
      email: 'asha.varma@helpdesk.local',
      du: 'DU-2',
      businessUnit: 'BU-TVM',
      source: 'keka',
      missingFields: ['department', 'reportingManager']
    };
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: {
        getEmployeeProfile: async () => partialKeka,
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () =>
          makeGraphProfile({ displayName: 'Graph Name Should Not Overwrite' }),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    const p = await svc.getCurrentUserProfile();
    assert.strictEqual(p.source, 'keka');
    assert.strictEqual(p.displayName, 'Asha Keka Name'); // Keka preserved
    assert.strictEqual(p.department, 'Engineering'); // Filled from Graph
    assert.strictEqual(p.reportingManager?.email, 'vikram.nair@helpdesk.local'); // Filled from Graph
  }

  // 8. Circuit breaker opens after 3 failures, skips Keka, then recovers after cooldown
  {
    let clock = 1000;
    let kekaCalls = 0;
    let shouldFail = true;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      circuitBreakerThreshold: 3,
      circuitBreakerCooldownMs: 300000,
      now: () => clock,
      kekaProvider: {
        getEmployeeProfile: async () => {
          kekaCalls++;
          if (shouldFail) {
            throw new DirectoryProviderError('down', { isRetryable: false, errorType: 'http_error' });
          }
          return mappedFixture;
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    await svc.getEmployeeProfile('u1@helpdesk.local');
    await svc.getEmployeeProfile('u2@helpdesk.local');
    await svc.getEmployeeProfile('u3@helpdesk.local');
    assert.strictEqual(kekaCalls, 3);

    // 4th call while circuit open -> Keka skipped!
    await svc.getEmployeeProfile('u4@helpdesk.local');
    assert.strictEqual(kekaCalls, 3);

    // Advance past cooldown -> Keka recovers
    clock += 300001;
    shouldFail = false;
    const recovered = await svc.getEmployeeProfile('u5@helpdesk.local');
    assert.strictEqual(kekaCalls, 4);
    assert.strictEqual(recovered.source, 'keka');
  }

  // 9. Both Keka and Graph fail -> clear error, no crash
  {
    const failProvider: IDirectoryProvider = {
      getEmployeeProfile: async () => {
        throw new DirectoryProviderError('fail', { errorType: 'network_error' });
      },
      searchEmployees: async () => {
        throw new DirectoryProviderError('fail', { errorType: 'network_error' });
      },
      getTeamMembers: async () => {
        throw new DirectoryProviderError('fail', { errorType: 'network_error' });
      }
    };
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      kekaProvider: failProvider,
      graphProvider: failProvider,
      logger: () => undefined
    });

    await assert.rejects(
      () => svc.getCurrentUserProfile(),
      /Keka and Microsoft Graph are both unavailable/
    );
  }

  // 10. Cache hit and TTL expiry
  {
    let clock = 5000;
    let kekaCalls = 0;
    const svc = new EmployeeDirectoryService({
      currentUserEmail: 'asha.varma@helpdesk.local',
      cacheTtlMs: 60000,
      now: () => clock,
      kekaProvider: {
        getEmployeeProfile: async () => {
          kekaCalls++;
          return mappedFixture;
        },
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      graphProvider: {
        getEmployeeProfile: async () => makeGraphProfile(),
        searchEmployees: async () => [],
        getTeamMembers: async () => []
      },
      logger: () => undefined
    });

    await svc.getCurrentUserProfile();
    await svc.getCurrentUserProfile();
    assert.strictEqual(kekaCalls, 1);

    clock += 60001;
    await svc.getCurrentUserProfile();
    assert.strictEqual(kekaCalls, 2);
  }

  console.log('All EmployeeDirectoryService unit tests passed!');
}

runTests().catch((err) => {
  console.error(err);
  process.exit(1);
});
