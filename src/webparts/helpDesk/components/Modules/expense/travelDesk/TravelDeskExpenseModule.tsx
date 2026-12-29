import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { IExpenseClaimGroup } from '../types/expenseTypes';
import { TravelDeskExpenseService } from '../services/TravelDeskExpenseService';
import { TravelDeskExpenseListView } from './TravelDeskExpenseListView';
import { TravelDeskExpenseDetailView } from './TravelDeskExpenseDetailView';
import { TravelDeskOnBehalfCreateView } from './TravelDeskOnBehalfCreateView';

export interface ITravelDeskExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

type ViewMode = 'list' | 'detail' | 'create';

export const TravelDeskExpenseModule: React.FC<ITravelDeskExpenseModuleProps> = ({
  user,
  context
}) => {
  const service = React.useMemo(() => new TravelDeskExpenseService(context), [context]);

  const [viewMode, setViewMode] = React.useState<ViewMode>('list');
  const [claims, setClaims] = React.useState<IExpenseClaimGroup[]>([]);
  const [selectedClaim, setSelectedClaim] = React.useState<IExpenseClaimGroup | null>(null);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | null>(null);

  const loadClaims = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    setError(null);
    try {
      const fetched = await service.getClaims(user);
      setClaims(fetched);
      if (selectedClaim) {
        const refreshed = fetched.find(c => c.claimNumber === selectedClaim.claimNumber);
        if (refreshed) setSelectedClaim(refreshed);
      }
    } catch (err: any) {
      setError(err?.message || 'Unable to load expense claims from SharePoint.');
    } finally {
      setIsLoading(false);
    }
  }, [service, user, selectedClaim]);

  React.useEffect(() => {
    loadClaims().catch(console.error);
  }, [service, user]);

  // Strict UI role guard (service layer also enforces this)
  if (!user || user.role !== UserRole.TravelPerson) {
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
        Access Denied: Only Travel Desk (TravelPerson) users can access this module.
      </div>
    );
  }

  const handleClaimUpdated = (updated: IExpenseClaimGroup): void => {
    setSelectedClaim(updated);
    setClaims(prev => {
      const exists = prev.some(c => c.claimNumber === updated.claimNumber);
      if (!exists) return [updated, ...prev];
      return prev.map(c => (c.claimNumber === updated.claimNumber ? updated : c));
    });
  };

  return (
    <div className="hd-exp-container" style={{ maxWidth: '1260px', margin: '0 auto' }}>
      {viewMode === 'list' && (
        <TravelDeskExpenseListView
          claims={claims}
          isLoading={isLoading}
          error={error}
          onRefresh={() => loadClaims().catch(console.error)}
          onSelectClaim={claim => {
            setSelectedClaim(claim);
            setViewMode('detail');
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
          onOpenOnBehalfCreate={() => setViewMode('create')}
        />
      )}

      {viewMode === 'detail' && selectedClaim && (
        <TravelDeskExpenseDetailView
          user={user}
          claim={selectedClaim}
          service={service}
          onBack={() => {
            setViewMode('list');
            loadClaims().catch(console.error);
          }}
          onClaimUpdated={handleClaimUpdated}
        />
      )}

      {viewMode === 'create' && (
        <TravelDeskOnBehalfCreateView
          user={user}
          service={service}
          onCancel={() => setViewMode('list')}
          onCreated={created => {
            handleClaimUpdated(created);
            setViewMode('detail');
          }}
        />
      )}
    </div>
  );
};
