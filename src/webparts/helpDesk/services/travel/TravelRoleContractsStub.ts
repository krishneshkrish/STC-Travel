/* eslint-disable @typescript-eslint/no-unused-vars */
import { IUserInfo } from '../AuthService';
import { ITravelRequestInput } from '../TravelSPService';
import { ITravelRequestExt } from '../../types/travel';
import { TypeOfTravel } from '../../constants/travelStatuses';

const NOT_IMPLEMENTED = 'Not implemented: owned by parallel Travel role engineer.';

export async function createTravelRequestAsEndUser(
  _input: ITravelRequestInput & { typeOfTravel: TypeOfTravel; totalCost?: number }
): Promise<ITravelRequestExt> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function cancelTravelRequestAsEndUser(
  _id: number,
  _reason: string,
  _actor: IUserInfo
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function uploadHrDocsAndApprove(
  _id: number,
  _files: File[],
  _actor: IUserInfo,
  _comment?: string
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function rejectTravelAsHr(
  _id: number,
  _reason: string,
  _actor: IUserInfo
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function createOnBehalfTravelRequest(
  _input: ITravelRequestInput & {
    onBehalfEmployee: string;
    typeOfTravel: TypeOfTravel;
    totalCost?: number;
  },
  _actor: IUserInfo
): Promise<ITravelRequestExt> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function setStatusToMdApproval(_id: number, _actor: IUserInfo): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function cancelTravelAsTravelDesk(
  _id: number,
  _reason: string,
  _actor: IUserInfo
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function approveTravelAsFinance(
  _id: number,
  _actor: IUserInfo,
  _comment?: string
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function rejectTravelAsFinance(
  _id: number,
  _reason: string,
  _actor: IUserInfo
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function approveTravelAsPurchaseAdmin(
  _id: number,
  _actor: IUserInfo,
  _comment?: string
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}

export async function rejectTravelAsPurchaseAdmin(
  _id: number,
  _reason: string,
  _actor: IUserInfo
): Promise<void> {
  throw new Error(NOT_IMPLEMENTED);
}
