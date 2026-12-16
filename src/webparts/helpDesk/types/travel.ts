import { ITravelRequest } from '../services/TravelSPService';
import { RaisedMode, TypeOfTravel } from '../constants/travelStatuses';

export interface IGroupEmployee {
  name: string;
  email: string;
  reportingManager?: string;
  reportingManagerEmail?: string;
}

export interface ITeamMember {
  name: string;
  email: string;
  department?: string;
  reportingManager?: string;
  reportingManagerEmail?: string;
}

export interface ITeamMemberProvider {
  getTeamMembers(pmEmail: string): Promise<ITeamMember[]>;
}

/**
 * Extended Travel Request model with revamped fields from BRD v1.1.
 * Extends the existing ITravelRequest interface so legacy consumers remain compatible.
 */
export interface ITravelRequestExt extends Omit<ITravelRequest, 'hrDocuments' | 'groupEmployees'> {
  typeOfTravel: TypeOfTravel | string;
  totalCost?: number;
  originalAnticipatedCost?: number;
  originalAdvanceAmount?: number;
  hrDocuments?: string[];
  visibleInTravelDesk: boolean;
  raisedMode: RaisedMode;
  onBehalfEmployee?: string;
  groupEmployees?: IGroupEmployee[];
  auditTrail?: string;
  reportingManagerEmail?: string;
}
