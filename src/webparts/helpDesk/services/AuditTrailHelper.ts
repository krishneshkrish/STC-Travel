/**
 * Generic Audit Trail helper shared across Helpdesk modules (Travel & Expense).
 * Stores chronological entries as a JSON array string in SharePoint multi-line text fields.
 */

export interface IAuditEntry {
  timestamp: string;
  actorName: string;
  actorEmail: string;
  actorRole: string;
  action: string;
  fromStatus?: string;
  toStatus?: string;
  comment?: string;
}

/**
 * Safely parses an AuditTrail JSON string into an array of IAuditEntry.
 * Returns an empty array if the input is empty, null, or malformed.
 */
export function parseAuditTrail(json?: string | null): IAuditEntry[] {
  if (!json || typeof json !== 'string') {
    return [];
  }
  const trimmed = json.trim();
  if (!trimmed) {
    return [];
  }
  try {
    const parsed: unknown = JSON.parse(trimmed);
    if (!Array.isArray(parsed)) {
      return [];
    }
    return parsed.filter(
      (item): item is IAuditEntry =>
        Boolean(item) &&
        typeof item === 'object' &&
        typeof (item as IAuditEntry).action === 'string' &&
        typeof (item as IAuditEntry).timestamp === 'string'
    );
  } catch {
    return [];
  }
}

/**
 * Appends a new IAuditEntry to an existing AuditTrail JSON string and returns
 * the serialized JSON array string. Does not mutate the input.
 */
export function appendAuditEntry(
  json: string | null | undefined,
  entry: Omit<IAuditEntry, 'timestamp'> & { timestamp?: string }
): string {
  const existing = parseAuditTrail(json);
  const nextEntry: IAuditEntry = {
    ...entry,
    timestamp: entry.timestamp || new Date().toISOString()
  };
  return JSON.stringify([...existing, nextEntry]);
}
