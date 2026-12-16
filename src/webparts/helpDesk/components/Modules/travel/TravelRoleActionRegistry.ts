import * as React from 'react';
import { UserRole } from '../../../services/RoleHelper';
import { IUserInfo } from '../../../services/AuthService';
import { ITravelRequestExt } from '../../../types/travel';

export interface ITravelRoleActionProps {
  request: ITravelRequestExt;
  currentUser: IUserInfo;
  onChanged: () => void;
}

export type TravelRoleActionComponent = React.FC<ITravelRoleActionProps>;

/**
 * Registry mapping each UserRole to its Detail View "Role Action" panel.
 * Other engineers register EndUser, HR, TravelPerson, FinanceTeam, and PurchaseAdmin here
 * or in their own module bootstrap.
 */
class RoleActionRegistry {
  private registry: Map<UserRole, TravelRoleActionComponent> = new Map();

  public register(role: UserRole, component: TravelRoleActionComponent): void {
    this.registry.set(role, component);
  }

  public get(role: UserRole): TravelRoleActionComponent | undefined {
    return this.registry.get(role);
  }

  public has(role: UserRole): boolean {
    return this.registry.has(role);
  }
}

export const TravelRoleActionRegistry = new RoleActionRegistry();
