/**
 * Configuration and feature flags for EmployeeDirectoryService.
 * Separated from endpoints.ts to avoid touching shared protected-module imports.
 */

export const DIRECTORY_PRIMARY: 'keka' | 'graph' = 'keka';
export const GRAPH_FALLBACK_ENABLED = true;

export const KEKA_TIMEOUT_MS = 8000;
export const CACHE_TTL_MS = 10 * 60 * 1000; // 10 minutes
export const CIRCUIT_BREAKER_THRESHOLD = 3;
export const CIRCUIT_BREAKER_COOLDOWN_MS = 5 * 60 * 1000; // 5 minutes

/**
 * Dev-only switch to simulate Keka failure and verify the Graph fallback.
 * Can also be toggled in local dev via localStorage.setItem('helpdesk_force_keka_failure', 'true').
 */
export const FORCE_KEKA_FAILURE = false;

export function isForceKekaFailure(): boolean {
  if (FORCE_KEKA_FAILURE) return true;
  try {
    const isDev =
      typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
    if (isDev && typeof window !== 'undefined' && window.localStorage) {
      return window.localStorage.getItem('helpdesk_force_keka_failure') === 'true';
    }
  } catch {
    // ignore storage errors
  }
  return false;
}
