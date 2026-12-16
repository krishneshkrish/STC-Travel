import { IUserInfo } from '../AuthService';
import { UserRole } from '../RoleHelper';
import { appendAuditEntry } from '../AuditTrailHelper';
import {
  getNextStatusAfterReportingManager,
  RM_REJECT_REQUIRES_REASON,
  TRAVEL_STATUS
} from '../../constants/travelStatuses';
import { ITravelRequestExt } from '../../types/travel';

export interface IReportingManagerEdits {
  anticipatedCost?: number;
  advanceAmount?: number;
}

export interface IReportingManagerAuditPayload {
  nextAnticipatedCost: number;
  nextAdvanceAmount: number;
  originalAnticipatedCost: number;
  originalAdvanceAmount: number;
  nextStatus: string;
  auditTrailJson: string;
}

/**
 * Pure helper: matches a Travel Request's Reporting Manager field (field_16)
 * against the logged-in user (email first, displayName as fallback).
 */
export function matchesReportingManager(
  request: Pick<ITravelRequestExt, 'reportingManager' | 'reportingManagerEmail'>,
  user: Pick<IUserInfo, 'email' | 'displayName'>
): boolean {
  const userEmail = (user.email || '').trim().toLowerCase();
  const userName = (user.displayName || '').trim().toLowerCase();
  const rmEmail = (request.reportingManagerEmail || '').trim().toLowerCase();
  const rmField = (request.reportingManager || '').trim().toLowerCase();

  if (userEmail) {
    if (rmEmail && rmEmail === userEmail) return true;
    if (rmField && rmField === userEmail) return true;
    if (rmField && rmField.indexOf(userEmail) !== -1) return true;
  }

  if (userName && rmField) {
    if (rmField === userName) return true;
    if (rmField.indexOf(userName) !== -1) return true;
  }

  return false;
}

/**
 * Pure helper: computes the updated cost/advance fields, preserves originals
 * on the FIRST edit only, checks the double-approve guard, and appends the audit entry.
 */
export function buildReportingManagerApprovalPayload(
  current: ITravelRequestExt,
  edits: IReportingManagerEdits,
  actor: Pick<IUserInfo, 'displayName' | 'email' | 'role'>
): IReportingManagerAuditPayload {
  if (actor.role !== UserRole.ReportingManager) {
    throw new Error('Only users with the Reporting Manager role can approve at this stage.');
  }

  // CR-1 guard: a Reporting Manager cannot approve a request they raised themselves
  const actorEmail = (actor.email || '').trim().toLowerCase();
  const actorName = (actor.displayName || '').trim().toLowerCase();
  const authorEmail = (current.authorEmail || '').trim().toLowerCase();
  const requestedBy = (current.requestedBy || '').trim().toLowerCase();
  if (
    (actorEmail && authorEmail && actorEmail === authorEmail) ||
    (actorName && requestedBy && requestedBy === actorName)
  ) {
    throw new Error('Cannot approve your own Travel Request.');
  }

  if (current.status !== TRAVEL_STATUS.PendingReportingManager) {
    throw new Error(
      `Cannot approve: request status is "${current.status}", expected "${TRAVEL_STATUS.PendingReportingManager}".`
    );
  }

  const currentCost = Number(current.anticipatedCost || 0);
  const currentAdvance = Number(current.advanceAmount || 0);

  const nextCost =
    edits.anticipatedCost !== undefined && !isNaN(Number(edits.anticipatedCost))
      ? Number(edits.anticipatedCost)
      : currentCost;
  const nextAdvance =
    edits.advanceAmount !== undefined && !isNaN(Number(edits.advanceAmount))
      ? Number(edits.advanceAmount)
      : currentAdvance;

  // Preserve originals on FIRST edit; never overwrite once set.
  const hasOriginalCost =
    current.originalAnticipatedCost !== undefined && current.originalAnticipatedCost !== null;
  const hasOriginalAdvance =
    current.originalAdvanceAmount !== undefined && current.originalAdvanceAmount !== null;

  const originalAnticipatedCost = hasOriginalCost
    ? Number(current.originalAnticipatedCost)
    : currentCost;

  const originalAdvanceAmount = hasOriginalAdvance
    ? Number(current.originalAdvanceAmount)
    : currentAdvance;

  const costChanged = nextCost !== currentCost;
  const advanceChanged = nextAdvance !== currentAdvance;

  const changeParts: string[] = [];
  if (costChanged) {
    changeParts.push(`Anticipated Cost: ${currentCost} -> ${nextCost}`);
  }
  if (advanceChanged) {
    changeParts.push(`Travel Advance: ${currentAdvance} -> ${nextAdvance}`);
  }

  const nextStatus = getNextStatusAfterReportingManager(
    current.tripType,
    current.typeOfTravel || current.travelType || 'Business'
  );

  const editSummary = changeParts.length > 0 ? ` (edited ${changeParts.join('; ')})` : '';
  const actionText = `Reporting Manager approved${editSummary}; VisibleInTravelDesk = true`;

  const auditTrailJson = appendAuditEntry(current.auditTrail, {
    actorName: actor.displayName || actor.email,
    actorEmail: actor.email,
    actorRole: actor.role,
    action: actionText,
    fromStatus: current.status,
    toStatus: nextStatus
  });

  return {
    nextAnticipatedCost: nextCost,
    nextAdvanceAmount: nextAdvance,
    originalAnticipatedCost,
    originalAdvanceAmount,
    nextStatus,
    auditTrailJson
  };
}

/**
 * Pure helper: validates and builds the Rejection payload for Reporting Manager.
 */
export function buildReportingManagerRejectionPayload(
  current: ITravelRequestExt,
  reason: string,
  actor: Pick<IUserInfo, 'displayName' | 'email' | 'role'>
): { nextStatus: string; auditTrailJson: string } {
  if (actor.role !== UserRole.ReportingManager) {
    throw new Error('Only users with the Reporting Manager role can reject at this stage.');
  }

  if (current.status !== TRAVEL_STATUS.PendingReportingManager) {
    throw new Error(
      `Cannot reject: request status is "${current.status}", expected "${TRAVEL_STATUS.PendingReportingManager}".`
    );
  }

  const trimmedReason = (reason || '').trim();
  if (RM_REJECT_REQUIRES_REASON && !trimmedReason) {
    throw new Error('A rejection reason is required.');
  }

  const auditTrailJson = appendAuditEntry(current.auditTrail, {
    actorName: actor.displayName || actor.email,
    actorEmail: actor.email,
    actorRole: actor.role,
    action: 'Reporting Manager rejected Travel Request',
    fromStatus: current.status,
    toStatus: TRAVEL_STATUS.Rejected,
    comment: trimmedReason || undefined
  });

  return {
    nextStatus: TRAVEL_STATUS.Rejected,
    auditTrailJson
  };
}
