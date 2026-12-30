import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { EmployeeDirectoryService } from '../../../../services/directory/EmployeeDirectoryService';
import { IExpenseClaimGroup } from '../types/expenseTypes';
import {
  IUnresolvedManagerWarning,
  ReportingManagerExpenseService
} from '../services/ReportingManagerExpenseService';
import { ReportingManagerExpenseListView } from './ReportingManagerExpenseListView';
import { ReportingManagerExpenseDetailView } from './ReportingManagerExpenseDetailView';
import { ExpenseResponsiveStyles } from '../components/ExpenseResponsiveStyles';
import { EndUserExpenseModule } from '../endUser/EndUserExpenseModule';

export interface IReportingManagerExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

const isLocalDev =
  typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';

export const ReportingManagerExpenseModule: React.FC<IReportingManagerExpenseModuleProps> = ({
  user,
  context
}) => {
  const service = React.useMemo(() => new ReportingManagerExpenseService(context), [context]);

  const [activeUser, setActiveUser] = React.useState<IUserInfo>(user);
  const [activeTab, setActiveTab] = React.useState<'approvals' | 'myClaims'>('approvals');
  const [claims, setClaims] = React.useState<IExpenseClaimGroup[]>([]);
  const [unresolvedWarnings, setUnresolvedWarnings] = React.useState<IUnresolvedManagerWarning[]>([]);
  const [selectedClaim, setSelectedClaim] = React.useState<IExpenseClaimGroup | null>(null);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | null>(null);

  // DEV-only Reporting Manager lookup state
  const [managerQuery, setManagerQuery] = React.useState<string>('');
  const [lookupBusy, setLookupBusy] = React.useState<boolean>(false);
  const [lookupSource, setLookupSource] = React.useState<string | null>(null);
  const [lookupError, setLookupError] = React.useState<string | null>(null);

  React.useEffect(() => {
    setActiveUser(user);
    setLookupSource(null);
    setLookupError(null);
    setManagerQuery('');
    setSelectedClaim(null);
  }, [user]);

  const loadClaims = React.useCallback(async (keepClaimNumber?: string): Promise<void> => {
    setIsLoading(true);
    setError(null);
    try {
      const result = await service.getClaimsForManager(activeUser);
      setClaims(result.claims);
      setUnresolvedWarnings(result.unresolvedWarnings);

      if (keepClaimNumber) {
        const refreshed = result.claims.find(
          c => c.claimNumber.toLowerCase() === keepClaimNumber.toLowerCase()
        );
        setSelectedClaim(refreshed || null);
      }
    } catch (err: any) {
      setError(err?.message || 'Unable to load expense claims from SharePoint.');
    } finally {
      setIsLoading(false);
    }
  }, [service, activeUser]);

  React.useEffect(() => {
    void loadClaims();
  }, [service, activeUser]);

  const handleDevManagerLookup = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    const q = managerQuery.trim();
    if (!q || lookupBusy) return;
    setLookupBusy(true);
    setLookupError(null);
    try {
      const dir = EmployeeDirectoryService.fromContext(context);
      const matched =
        q.indexOf('@') !== -1
          ? await dir.getEmployeeProfile(q)
          : (await dir.searchEmployees(q))[0] || null;
      if (!matched) {
        setLookupError('No matching manager found in Keka or Microsoft Graph.');
      } else {
        setActiveUser({
          ...user,
          displayName: matched.displayName || matched.email,
          email: matched.email,
          department: matched.department || user.department
        });
        setLookupSource(matched.source);
        setSelectedClaim(null);
      }
    } catch (err: any) {
      setLookupError(err?.message || 'Failed to look up manager.');
    } finally {
      setLookupBusy(false);
    }
  };

  // Strict UI role guard (service layer also enforces this)
  if (!user || user.role !== UserRole.ReportingManager) {
    return (
      <div
        style={{
          padding: '24px',
          backgroundColor: '#fef2f2',
          border: '1px solid #fca5a5',
          borderRadius: '10px',
          color: '#991b1b',
          fontWeight: 600
        }}
      >
        Access Denied: Only Reporting Manager users can access this module.
      </div>
    );
  }

  return (
    <div className="hd-exp-container" style={{ maxWidth: '1260px', margin: '0 auto' }}>
      <ExpenseResponsiveStyles />
      {isLocalDev && (
        <form
          onSubmit={e => {
            void handleDevManagerLookup(e);
          }}
          style={{
            backgroundColor: '#fefce8',
            border: '1px solid #fde047',
            borderRadius: '8px',
            padding: '10px 14px',
            marginBottom: '16px',
            display: 'flex',
            flexWrap: 'wrap',
            gap: '8px',
            alignItems: 'center'
          }}
        >
          <strong style={{ fontSize: '12px', color: '#854d0e' }}>
            DEV Manager Switch ({user.role}):
          </strong>
          <input
            type="text"
            style={{
              maxWidth: '280px',
              flex: '1 1 200px',
              padding: '6px 10px',
              borderRadius: '6px',
              border: '1px solid #cbd5e1',
              fontSize: '13px',
              backgroundColor: '#ffffff'
            }}
            placeholder="Type manager name or email..."
            value={managerQuery}
            onChange={e => setManagerQuery(e.target.value)}
            disabled={lookupBusy}
          />
          <button
            type="submit"
            disabled={lookupBusy}
            style={{
              backgroundColor: '#2563eb',
              color: '#ffffff',
              border: 'none',
              padding: '7px 14px',
              borderRadius: '6px',
              fontWeight: 600,
              fontSize: '12.5px',
              cursor: lookupBusy ? 'wait' : 'pointer'
            }}
          >
            {lookupBusy ? 'Searching...' : 'Load Dashboard'}
          </button>
          {activeUser.email !== user.email && (
            <button
              type="button"
              onClick={() => {
                setActiveUser(user);
                setLookupSource(null);
                setLookupError(null);
                setManagerQuery('');
                setSelectedClaim(null);
              }}
              style={{
                backgroundColor: '#ffffff',
                color: '#0f172a',
                border: '1px solid #cbd5e1',
                padding: '7px 14px',
                borderRadius: '6px',
                fontWeight: 600,
                fontSize: '12.5px',
                cursor: 'pointer'
              }}
            >
              Reset
            </button>
          )}
          <span style={{ fontSize: '12px', color: '#475569' }}>
            Viewing as: <strong>{activeUser.displayName}</strong>
            {lookupSource ? ` (${lookupSource})` : ''}
          </span>
          {lookupError && (
            <span style={{ fontSize: '12px', color: '#dc2626', width: '100%' }}>
              {lookupError}
            </span>
          )}
        </form>
      )}

      <div
        style={{
          display: 'flex',
          gap: '8px',
          marginBottom: '16px',
          borderBottom: '1px solid #e2e8f0',
          paddingBottom: '10px'
        }}
      >
        <button
          type="button"
          onClick={() => setActiveTab('approvals')}
          style={{
            padding: '8px 16px',
            borderRadius: '6px',
            border: activeTab === 'approvals' ? '1px solid #2563eb' : '1px solid #cbd5e1',
            backgroundColor: activeTab === 'approvals' ? '#2563eb' : '#ffffff',
            color: activeTab === 'approvals' ? '#ffffff' : '#334155',
            fontWeight: 600,
            fontSize: '13px',
            cursor: 'pointer'
          }}
        >
          Team Approvals
        </button>
        <button
          type="button"
          onClick={() => {
            setSelectedClaim(null);
            setActiveTab('myClaims');
          }}
          style={{
            padding: '8px 16px',
            borderRadius: '6px',
            border: activeTab === 'myClaims' ? '1px solid #2563eb' : '1px solid #cbd5e1',
            backgroundColor: activeTab === 'myClaims' ? '#2563eb' : '#ffffff',
            color: activeTab === 'myClaims' ? '#ffffff' : '#334155',
            fontWeight: 600,
            fontSize: '13px',
            cursor: 'pointer'
          }}
        >
          My Expense Claims
        </button>
      </div>

      {activeTab === 'myClaims' ? (
        <EndUserExpenseModule user={activeUser} context={context} />
      ) : selectedClaim ? (
        <ReportingManagerExpenseDetailView
          user={activeUser}
          claim={selectedClaim}
          service={service}
          onBack={() => {
            setSelectedClaim(null);
          }}
          onReload={claimNumber => loadClaims(claimNumber)}
        />
      ) : (
        <ReportingManagerExpenseListView
          claims={claims}
          unresolvedWarnings={unresolvedWarnings}
          isLoading={isLoading}
          error={error}
          onRefresh={() => {
            void loadClaims();
          }}
          onSelectClaim={claim => {
            // Defense-in-depth: block On-Behalf direct selection
            if (claim.raisedMode === 'OnBehalf') return;
            setSelectedClaim(claim);
            if (claim.entries.some(e => e.bills.length === 0)) {
              service
                .ensureClaimBillsLoaded(claim)
                .then(updated => {
                  setClaims(prev =>
                    prev.map(c => (c.claimNumber === updated.claimNumber ? updated : c))
                  );
                  setSelectedClaim(prev =>
                    prev && prev.claimNumber === updated.claimNumber ? updated : prev
                  );
                })
                .catch(() => undefined);
            }
          }}
        />
      )}
    </div>
  );
};
