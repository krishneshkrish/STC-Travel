/**
 * Canonical Travel Request statuses, routing helpers, and reversible feature flags.
 * Single source of truth for all Travel Request workflow transitions.
 */

export const TRAVEL_STATUS = {
  PendingReportingManager: 'Pending Reporting Manager',
  PendingHRReview: 'Pending HR Review',
  PendingFinanceReview: 'Pending Finance Review',
  PendingPurchaseAdmin: 'Pending Purchase Admin',
  AdminApproved: 'Admin Approved',
  PendingMDApproval: 'Pending MD Approval',
  Approved: 'Approved',
  Rejected: 'Rejected',
  Cancelled: 'Cancelled'
} as const;

export type TravelStatus = typeof TRAVEL_STATUS[keyof typeof TRAVEL_STATUS];

export type TripType = 'Domestic' | 'International';
export type TypeOfTravel = 'Business' | 'Deputation';
export type RaisedMode = 'Self' | 'OnBehalf' | 'Group';

/**
 * CR-1 rollback switch: when true, Travel Requests raised by a Reporting Manager
 * or Project Manager skip the Reporting Manager step.
 * Set to false to restore the original behaviour where all requests start at Pending Reporting Manager.
 */
export const MANAGER_RAISED_SKIPS_RM_STEP = true;

/**
 * Open Question #1: Whether Reporting Manager must enter a reason when rejecting.
 * Guarded behind a named constant so it can be toggled without refactoring.
 */
export const RM_REJECT_REQUIRES_REASON = true;

/**
 * Open Question #2: How a Group Travel Request is routed when selected employees
 * have different Reporting Managers.
 * 'first_employee' routes to the first selected employee's Reporting Manager while
 * recording all employees' managers in the AuditTrail.
 */
export const GROUP_APPROVER_STRATEGY = 'first_employee' as const;

/**
 * Determines whether HR review is required for a Travel Request.
 * Per BRD v1.1: HR approval is skipped ONLY for Domestic + Business travel.
 */
export function isHrRequired(tripType: string, typeOfTravel: string): boolean {
  const normalizedTrip = (tripType || '').trim().toLowerCase();
  const normalizedTravel = (typeOfTravel || '').trim().toLowerCase();
  return !(normalizedTrip === 'domestic' && normalizedTravel === 'business');
}

/**
 * Returns the next Travel Request status after Reporting Manager approval.
 * Domestic + Business -> Pending Finance Review (HR skipped)
 * International or Deputation -> Pending HR Review
 */
export function getNextStatusAfterReportingManager(
  tripType: string,
  typeOfTravel: string
): TravelStatus {
  return isHrRequired(tripType, typeOfTravel)
    ? TRAVEL_STATUS.PendingHRReview
    : TRAVEL_STATUS.PendingFinanceReview;
}

export function isManagerRaiserRole(role: string): boolean {
  const normalized = (role || '').trim().toLowerCase();
  return normalized === 'reporting manager' || normalized === 'project manager';
}

export interface IInitialTravelStatusInput {
  raisedByRole: string;
  tripType: string;
  typeOfTravel: string;
  skipsRmStep?: boolean;
}

/**
 * Computes the initial status for a newly created Travel Request (CR-1).
 * Reporting Manager / Project Manager skip the Reporting Manager step when
 * MANAGER_RAISED_SKIPS_RM_STEP is true (routing to HR or Finance).
 * End User and Travel Desk (On-Behalf) always start at Pending Reporting Manager.
 */
export function getInitialTravelStatus(input: IInitialTravelStatusInput): TravelStatus {
  const skipEnabled =
    input.skipsRmStep !== undefined ? input.skipsRmStep : MANAGER_RAISED_SKIPS_RM_STEP;

  if (skipEnabled && isManagerRaiserRole(input.raisedByRole)) {
    return getNextStatusAfterReportingManager(input.tripType, input.typeOfTravel);
  }

  return TRAVEL_STATUS.PendingReportingManager;
}

/**
 * Reads the creation audit trail to detect whether the Reporting Manager step
 * was skipped (CR-1) without requiring an extra SharePoint column.
 */
export function wasReportingManagerStepSkipped(
  audit: Array<{ action?: string }> | null | undefined
): boolean {
  if (!audit || audit.length === 0) return false;
  return audit.some(
    (entry) =>
      typeof entry.action === 'string' &&
      entry.action.toLowerCase().indexOf('reporting manager step skipped') !== -1
  );
}
