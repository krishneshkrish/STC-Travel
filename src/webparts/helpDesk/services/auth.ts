/**
 * DEV-ONLY role override for local testing with `gulp serve`.
 * Guarded by webpack's `DEBUG` flag and `process.env.NODE_ENV !== 'production'`
 * so it is completely disabled and stripped from `gulp bundle --ship` builds.
 *
 * Maps `localStorage.getItem('stc_dev_role')` to the existing Entra ID security
 * group names evaluated by `RoleHelper.determineRole`.
 * NOTE: This changes ONLY the UI role; SharePoint REST calls still use your real account.
 */

export const DEV_ROLE_STORAGE_KEY = 'stc_dev_role';

export type DevTestRoleLabel =
  | 'Submitter'
  | 'TravelDesk'
  | 'Finance'
  | 'ReportingManager'
  | 'HR'
  | 'ProjectManager';

const DEV_ROLE_TO_ENTRA_GROUP: {
  [normalizedKey: string]: { label: DevTestRoleLabel; group: string };
} = {
  submitter: { label: 'Submitter', group: 'STC_HelpDesk_EndUsers' },
  enduser: { label: 'Submitter', group: 'STC_HelpDesk_EndUsers' },
  'end user': { label: 'Submitter', group: 'STC_HelpDesk_EndUsers' },
  traveldesk: { label: 'TravelDesk', group: 'STC_HelpDesk_TravelPersons' },
  travelperson: { label: 'TravelDesk', group: 'STC_HelpDesk_TravelPersons' },
  'travel desk': { label: 'TravelDesk', group: 'STC_HelpDesk_TravelPersons' },
  'travel person': { label: 'TravelDesk', group: 'STC_HelpDesk_TravelPersons' },
  finance: { label: 'Finance', group: 'STC_HelpDesk_FinanceTeam' },
  financeteam: { label: 'Finance', group: 'STC_HelpDesk_FinanceTeam' },
  'finance team': { label: 'Finance', group: 'STC_HelpDesk_FinanceTeam' },
  reportingmanager: { label: 'ReportingManager', group: 'STC_HelpDesk_ReportingManagers' },
  'reporting manager': { label: 'ReportingManager', group: 'STC_HelpDesk_ReportingManagers' },
  rm: { label: 'ReportingManager', group: 'STC_HelpDesk_ReportingManagers' },
  hr: { label: 'HR', group: 'STC_HelpDesk_HR' },
  projectmanager: { label: 'ProjectManager', group: 'STC_HelpDesk_ProjectManagers' },
  'project manager': { label: 'ProjectManager', group: 'STC_HelpDesk_ProjectManagers' },
  pm: { label: 'ProjectManager', group: 'STC_HelpDesk_ProjectManagers' }
};

export const isDevOverrideAllowed = (): boolean =>
  typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';

export const getDevGroupsOverride = (): { label: DevTestRoleLabel; groups: string[] } | null => {
  if (!isDevOverrideAllowed()) {
    return null;
  }

  try {
    if (typeof window === 'undefined' || !window.localStorage) {
      return null;
    }
    const raw = window.localStorage.getItem(DEV_ROLE_STORAGE_KEY);
    if (!raw) {
      return null;
    }
    const normalized = raw.trim().toLowerCase();
    const mapped = DEV_ROLE_TO_ENTRA_GROUP[normalized];
    if (!mapped) {
      console.warn(
        `[auth.ts] Unknown ${DEV_ROLE_STORAGE_KEY} value "${raw}". Valid values: Submitter, TravelDesk, Finance.`
      );
      return null;
    }
    return {
      label: mapped.label,
      groups: [mapped.group]
    };
  } catch {
    return null;
  }
};

export const getActiveDevRoleLabel = (): DevTestRoleLabel | null => {
  const override = getDevGroupsOverride();
  return override ? override.label : null;
};