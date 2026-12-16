import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { IEmployeeProfile } from '../../types/directory';
import { EmployeeDirectoryService } from '../../services/directory/EmployeeDirectoryService';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

export const ExpenseModule: React.FC<IExpenseModuleProps> = ({ user, context }) => {
  const [profile, setProfile] = React.useState<IEmployeeProfile | null>(null);
  const [loading, setLoading] = React.useState<boolean>(true);

  React.useEffect(() => {
    let cancelled = false;
    EmployeeDirectoryService.fromContext(context)
      .getCurrentUserProfile()
      .then((p) => {
        if (!cancelled) {
          setProfile(p);
          setLoading(false);
        }
      })
      .catch(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [context]);

  return (
    <div style={{ padding: '24px' }}>
      <h2 style={{ margin: '0 0 8px 0', color: '#0f172a' }}>Expense Claims</h2>
      <p style={{ margin: '0 0 12px 0', color: '#475569' }}>
        {loading
          ? 'Fetching profile...'
          : `Expense module starter shell (claimant: ${
              (profile && (profile.displayName || profile.email)) || user.displayName || user.email
            }). Ready to build.`}
      </p>
      {!loading && profile && profile.source === 'keka' && (
        <div style={{ fontSize: '12px', color: '#166534' }}>Auto-populated from Keka HRMS</div>
      )}
      {!loading && profile && profile.source === 'graph' && (
        <div
          style={{
            padding: '10px 14px',
            borderRadius: '8px',
            backgroundColor: '#fffbeb',
            border: '1px solid #fde68a',
            color: '#92400e',
            fontSize: '12.5px'
          }}
        >
          Keka is unavailable. Some details were filled from the company directory. Please check DU,
          BU and Reporting Manager.
        </div>
      )}
    </div>
  );
};
