import { ITravelRequest } from '../../../../services/TravelSPService';

export const TravelWorkflowStatus = {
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

export type TravelStatusValue = string;

export const getTransportClasses = (mode: string): string[] => {
  switch (mode) {
    case 'Flight':
      return ['Economy', 'Premium Economy', 'Business Class', 'First Class'];
    case 'Train':
      return ['1AC', '2AC', '3AC', 'AC Chair Car', 'Sleeper'];
    case 'Bus':
      return ['AC Sleeper', 'Sleeper', 'AC Seater', 'Semi-Sleeper'];
    case 'Cab':
      return ['Sedan', 'SUV', 'Hatchback'];
    default:
      return ['Standard'];
  }
};

export interface ITravelAuditEntry {
  time: string;
  actor?: string;
  role?: string;
  text: string;
}

export interface ITravelAttachment {
  FileName: string;
  ServerRelativeUrl: string;
}

export interface ITravelTransactionItem {
  id: number | string;
  status: string;
  comments?: string;
  author: string;
  created: string;
}

export interface ITravelConversationItem {
  id: number | string;
  comment: string;
  author: string;
  created: string;
}

export interface IStatusBadgeStyle {
  bg: string;
  color: string;
  border: string;
}

/**
 * Returns the effective Type of Travel ('Business' | 'Deputation' | raw value).
 * Checks BRD `typeOfTravel` first, falling back to `travelType` if populated.
 */
export const getEffectiveTypeOfTravel = (travel: ITravelRequest): string => {
  const raw = (travel.typeOfTravel || travel.travelType || '').trim();
  if (!raw) {
    return 'Business';
  }
  return raw;
};

/**
 * BRD Section 2.1 Conditional HR Rule:
 * If Trip Type = Domestic AND Type of Travel = Business, HR approval is skipped.
 * For International or Deputation, it routes through HR (Pending HR Review).
 * Also returns true if the item is currently in 'Pending HR Review' status.
 */
export const isHrRequiredForTravel = (travel: ITravelRequest): boolean => {
  if (isPendingHrReviewStatus(travel.status)) {
    return true;
  }
  const tripLower = (travel.tripType || '').trim().toLowerCase();
  const typeLower = getEffectiveTypeOfTravel(travel).toLowerCase();
  return !(tripLower === 'domestic' && typeLower === 'business');
};

export const isPendingHrReviewStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s === 'pending hr review' || s === 'pending hr';
};

export const isRejectedOrCancelledStatus = (status?: string): boolean => {
  const s = (status || '').trim().toLowerCase();
  return s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1;
};

export const getTravelStatusBadgeStyle = (status?: string): IStatusBadgeStyle => {
  const s = (status || '').trim().toLowerCase();
  if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) {
    return { bg: '#fee2e2', color: '#991b1b', border: '#fecaca' };
  }
  if (s === 'approved' || s === 'md approved' || s === 'booked' || s === 'completed' || s === 'travel completed') {
    return { bg: '#dcfce7', color: '#15803d', border: '#bbf7d0' };
  }
  if (s === 'pending md approval' || s.indexOf('pending md') !== -1) {
    return { bg: '#ffedd5', color: '#9a3412', border: '#fed7aa' };
  }
  if (s.indexOf('purchase admin') !== -1 || s === 'admin approved' || s === 'admin_approved') {
    return { bg: '#fae8ff', color: '#86198f', border: '#f5d0fe' };
  }
  if (s.indexOf('finance') !== -1) {
    return { bg: '#ede9fe', color: '#5b21b6', border: '#ddd6fe' };
  }
  if (s.indexOf('hr') !== -1) {
    return { bg: '#e0f2fe', color: '#075985', border: '#bae6fd' };
  }
  if (s.indexOf('reporting manager') !== -1 || s.indexOf('rep.manager') !== -1 || s.indexOf('rep manager') !== -1) {
    return { bg: '#fef3c7', color: '#92400e', border: '#fde68a' };
  }
  return { bg: '#f1f5f9', color: '#334155', border: '#cbd5e1' };
};

export const parseHrDocuments = (raw?: string): string[] => {
  if (!raw) return [];
  const trimmed = raw.trim();
  if (!trimmed) return [];
  if (trimmed.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        return parsed.map(x => String(x || '').trim()).filter(Boolean);
      }
    } catch {
      // fall through to delimiter split
    }
  }
  return trimmed
    .split(/[;,\n]+/)
    .map(s => s.trim())
    .filter(Boolean);
};

export const parseAuditTrail = (raw?: string): ITravelAuditEntry[] => {
  if (!raw) return [];
  const trimmed = raw.trim();
  if (!trimmed) return [];
  if (trimmed.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        return parsed
          .filter(Boolean)
          .map((item: any) => {
            const baseText = String(item.text || item.action || item.details || '').trim();
            const comment = item.comment ? String(item.comment).trim() : '';
            let text = baseText;
            if (comment && baseText.toLowerCase().indexOf(comment.toLowerCase()) === -1) {
              text = baseText ? `${baseText}. Reason: ${comment}` : comment;
            }
            return {
              time: String(item.time || item.timestamp || ''),
              actor: item.actor ? String(item.actor) : undefined,
              role: item.role ? String(item.role) : undefined,
              text
            };
          })
          .filter(e => Boolean(e.text));
      }
    } catch {
      // fall through
    }
  }
  return trimmed
    .split('\n')
    .map(line => line.trim())
    .filter(Boolean)
    .map(line => ({ time: '', text: line }));
};
