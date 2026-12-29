import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { EndUserExpenseModule } from './expense/endUser/EndUserExpenseModule';
import { FinanceExpenseModule } from './expense/finance/FinanceExpenseModule';
import { PurchaseAdminExpenseModule } from './expense/purchaseAdmin/PurchaseAdminExpenseModule';
import { ReportingManagerExpenseModule } from './expense/reportingManager/ReportingManagerExpenseModule';
import { TravelDeskExpenseModule } from './expense/travelDesk/TravelDeskExpenseModule';

export { EndUserExpenseModule } from './expense/endUser/EndUserExpenseModule';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

/**
 * Thin role-based router for the Expense Claims module.
 * Mirrors TravelModule.tsx: each role owns its own folder under `components/Modules/expense/`.
 */
export const ExpenseModule: React.FC<IExpenseModuleProps> = ({ user, context, onNavigate }) => {
  if (user.role === UserRole.TravelPerson) {
    return <TravelDeskExpenseModule user={user} context={context} />;
  }

  if (user.role === UserRole.ReportingManager) {
    return <ReportingManagerExpenseModule user={user} context={context} />;
  }

  if (user.role === UserRole.PurchaseAdmin) {
    return <PurchaseAdminExpenseModule user={user} context={context} />;
  }

  if (
    user.role === UserRole.PurchasePerson ||
    user.role === UserRole.FinanceTeam
  ) {
    return <FinanceExpenseModule user={user} context={context} />;
  }

  return <EndUserExpenseModule user={user} context={context} onNavigate={onNavigate} />;
};
