import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

export const ExpenseModule: React.FC<IExpenseModuleProps> = ({ user }) => {
  return (
    <div style={{ padding: '24px' }}>
      <h2 style={{ margin: '0 0 8px 0', color: '#0f172a' }}>Expense Claims</h2>
      <p style={{ margin: 0, color: '#475569' }}>
        Expense module starter shell (logged in as {user.displayName || user.email}). Ready to build.
      </p>
    </div>
  );
};
