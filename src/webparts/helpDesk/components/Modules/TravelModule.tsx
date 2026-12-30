import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { EndUserTravelModule } from './travel/endUser/EndUserTravelModule';
import { ReportingManagerTravelModule } from './travel/reportingManager/ReportingManagerTravelModule';
import { ProjectManagerTravelModule } from './travel/projectManager/ProjectManagerTravelModule';
import { HRTravelModule } from './travel/hr/HRTravelModule';
import { FinanceTravelModule } from './travel/finance/FinanceTravelModule';
import { TravelDeskTravelModule } from './travel/travelDesk/TravelDeskTravelModule';
import { PurchaseAdminTravelModule } from './travel/purchaseAdmin/PurchaseAdminTravelModule';

export {
  EndUserTravelModule,
  isTravelApprovedForExpense
} from './travel/endUser/EndUserTravelModule';

export interface ITravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

/**
 * Thin role-based router for the Travel Request module.
 * Each role owns its own folder under `components/Modules/travel/`.
 */
export const TravelModule: React.FC<ITravelModuleProps> = ({ user, context, onNavigate }) => {
  if (user.role === UserRole.ReportingManager) {
    return <ReportingManagerTravelModule user={user} context={context} onNavigate={onNavigate} />;
  }

  if (user.role === UserRole.ProjectManager) {
    return <ProjectManagerTravelModule user={user} context={context} onNavigate={onNavigate} />;
  }

  if (user.role === UserRole.HR) {
    return <HRTravelModule user={user} context={context} />;
  }

  if (user.role === UserRole.PurchasePerson) {
    return <FinanceTravelModule user={user} context={context} />;
  }

  if (user.role === UserRole.TravelPerson) {
    return <TravelDeskTravelModule user={user} context={context} onNavigate={onNavigate} />;
  }

  if (user.role === UserRole.PurchaseAdmin) {
    return <PurchaseAdminTravelModule user={user} context={context} />;
  }

  return <EndUserTravelModule user={user} context={context} onNavigate={onNavigate} />;
};
