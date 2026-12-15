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
  Approved: 'Approved',
  Rejected: 'Rejected',
  Cancelled: 'Cancelled'
} as const;

export type TravelStatus = typeof TRAVEL_STATUS[keyof typeof TRAVEL_STATUS];

export type TripType = 'Domestic' | 'International';
export type TypeOfTravel = 'Business' | 'Deputation';
export type RaisedMode = 'Self' | 'OnBehalf' | 'Group';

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
