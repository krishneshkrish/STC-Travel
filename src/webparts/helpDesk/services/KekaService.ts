import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import { Endpoints } from '../constants/endpoints';

export interface IKekaEmployee {
  id?: string;
  employeeNumber?: string;
  firstName?: string;
  lastName?: string;
  displayName: string;
  email: string;
  jobTitle?: string;
  department?: string;
  reportingManager?: {
    id?: string;
    name?: string;
    email?: string;
  };
  location?: string;
  businessUnit?: string;
}

export class KekaService {
  private context: WebPartContext;
  private static cache: { [email: string]: IKekaEmployee } = {};

  constructor(context: WebPartContext) {
    this.context = context;
  }

  private static cleanMeaningfulValue(val: any): string {
    if (val === undefined || val === null) return '';
    const trimmed = String(val).trim();
    if (!trimmed) return '';
    if (trimmed.toLowerCase() === 'reporting manager') return '';
    return trimmed;
  }

  private static hasUsefulProfileData(profile: IKekaEmployee | null | undefined): boolean {
    if (!profile) return false;
    const mgrName = KekaService.cleanMeaningfulValue(profile.reportingManager && profile.reportingManager.name);
    const mgrEmail = KekaService.cleanMeaningfulValue(profile.reportingManager && profile.reportingManager.email);
    return Boolean(
      KekaService.cleanMeaningfulValue(profile.jobTitle) ||
      KekaService.cleanMeaningfulValue(profile.department) ||
      KekaService.cleanMeaningfulValue(profile.employeeNumber) ||
      KekaService.cleanMeaningfulValue(profile.businessUnit) ||
      mgrName ||
      mgrEmail
    );
  }

  private static extractHttpStatus(err: any): string {
    if (!err) return 'unknown';
    const status = err.statusCode ?? err.status ?? err?.response?.status;
    if (status !== undefined && status !== null && status !== '') return String(status);
    const msg = String(err.message || err);
    const m = msg.match(/\b([45]\d{2})\b/);
    return m ? m[1] : (err.code ? String(err.code) : 'unknown');
  }

  private static cleanClaimOrDisplayName(raw: string): string {
    const trimmed = String(raw || '').trim();
    if (!trimmed) return '';
    // Strip SharePoint claims prefix such as i:0#.f|membership|user@domain.com
    const claimsMatch = trimmed.match(/^i:0#\.[fw]\|[^|]*\|(.+)$/i);
    const resolved = claimsMatch && claimsMatch[1] ? claimsMatch[1].trim() : trimmed;
    return KekaService.cleanMeaningfulValue(resolved);
  }

  /**
   * Fetches employee profile from Microsoft Graph, SharePoint User Profile Service,
   * SharePoint site user endpoints, and SharePoint lists, merging field by field
   * so later sources only fill fields that are still empty.
   */
  public async getEmployeeProfile(email?: string): Promise<IKekaEmployee> {
    const pageUser = this.context && this.context.pageContext ? this.context.pageContext.user : undefined;
    const rawPageEmail = KekaService.cleanClaimOrDisplayName(
      (pageUser && (pageUser.email || pageUser.loginName)) || ''
    ).toLowerCase();
    const rawArgEmail = KekaService.cleanClaimOrDisplayName(email || '').toLowerCase();
    const isDummyEmail = (v: string): boolean =>
      Boolean(v && (v.indexOf('.tester@') !== -1 || v.indexOf('pr.requester@') !== -1 || v === 'user@nestgroup.net'));
    const targetEmail = (rawArgEmail && !isDummyEmail(rawArgEmail))
      ? rawArgEmail
      : (rawPageEmail || rawArgEmail);

    const webUrl = (
      (this.context && this.context.pageContext && this.context.pageContext.web && this.context.pageContext.web.absoluteUrl) ||
      ''
    ).replace(/\/$/, '');

    console.log('[PROFILE] KekaService.getEmployeeProfile called:', {
      requestedEmail: email,
      targetEmail,
      hasContext: Boolean(this.context),
      webUrl,
      siteUrl: Endpoints.SiteUrl,
      hasMsGraphClientFactory: Boolean(this.context && this.context.msGraphClientFactory),
      hasSpHttpClient: Boolean(this.context && this.context.spHttpClient),
      pageContextUser: pageUser
        ? { displayName: pageUser.displayName, email: pageUser.email, loginName: pageUser.loginName }
        : null
    });

    const hasAllFiveProfileFields = (p: IKekaEmployee | null | undefined): boolean => {
      if (!p) return false;
      const mgrName = KekaService.cleanMeaningfulValue(p.reportingManager && p.reportingManager.name);
      const mgrEmail = KekaService.cleanMeaningfulValue(p.reportingManager && p.reportingManager.email);
      return Boolean(
        KekaService.cleanMeaningfulValue(p.employeeNumber) &&
        KekaService.cleanMeaningfulValue(p.jobTitle) &&
        KekaService.cleanMeaningfulValue(p.department) &&
        KekaService.cleanMeaningfulValue(p.businessUnit) &&
        (mgrName || mgrEmail)
      );
    };

    // Check in-memory cache (only if profile contains Keka/complete employee metadata, never partial TravelRequest-only cache)
    const memCached = targetEmail ? KekaService.cache[targetEmail] : undefined;
    if (
      memCached &&
      KekaService.hasUsefulProfileData(memCached) &&
      (hasAllFiveProfileFields(memCached) || KekaService.cleanMeaningfulValue(memCached.employeeNumber) || KekaService.cleanMeaningfulValue(memCached.jobTitle))
    ) {
      console.log('[PROFILE] Returned profile from KekaService.cache (memory):', memCached);
      return memCached;
    }
    console.log('[PROFILE] KekaService.cache miss or incomplete for:', targetEmail || '(no email)');

    const cacheKey = `keka_emp_${targetEmail}`;
    const profile: IKekaEmployee = {
      displayName: (pageUser && pageUser.displayName) || 'Current User',
      email: targetEmail || 'user@nestgroup.net',
      department: '',
      jobTitle: '',
      employeeNumber: '',
      businessUnit: '',
      location: 'Trivandrum',
      reportingManager: undefined
    };

    const fieldSources: { [field: string]: string } = {};

    const setIfEmpty = (
      field: 'employeeNumber' | 'jobTitle' | 'department' | 'businessUnit',
      val: any,
      source: string
    ): void => {
      const cleaned = KekaService.cleanMeaningfulValue(val);
      if (!KekaService.cleanMeaningfulValue(profile[field]) && cleaned) {
        profile[field] = cleaned;
        fieldSources[field] = source;
      }
    };

    const setManagerIfEmpty = (nameVal: any, emailVal: any, source: string, idVal?: any): void => {
      const existingName = KekaService.cleanMeaningfulValue(profile.reportingManager && profile.reportingManager.name);
      const existingEmail = KekaService.cleanMeaningfulValue(profile.reportingManager && profile.reportingManager.email);
      if (existingName || existingEmail) return;
      const cleanedName = KekaService.cleanClaimOrDisplayName(String(nameVal || ''));
      const cleanedEmail = KekaService.cleanMeaningfulValue(emailVal);
      if (cleanedName || cleanedEmail) {
        profile.reportingManager = {
          id: idVal,
          name: cleanedName || cleanedEmail,
          email: cleanedEmail || (cleanedName.indexOf('@') !== -1 ? cleanedName : '')
        };
        fieldSources.reportingManager = source;
      }
    };

    let kekaCallFailed = false;
    let kekaResolvedAny = false;

    try {
      // 1. Check session storage cache (ignore empty or partial fallback-only entries)
      if (targetEmail) {
        try {
          const cachedStr = sessionStorage.getItem(cacheKey);
          if (cachedStr) {
            const parsed = JSON.parse(cachedStr) as IKekaEmployee;
            if (
              KekaService.hasUsefulProfileData(parsed) &&
              (hasAllFiveProfileFields(parsed) || KekaService.cleanMeaningfulValue(parsed.employeeNumber) || KekaService.cleanMeaningfulValue(parsed.jobTitle))
            ) {
              console.log('[PROFILE] Returned profile from sessionStorage:', cacheKey, parsed);
              KekaService.cache[targetEmail] = parsed;
              return parsed;
            }
            console.log('[PROFILE] sessionStorage entry incomplete/stale, ignoring:', cacheKey, parsed);
          } else {
            console.log('[PROFILE] sessionStorage miss for:', cacheKey);
          }
        } catch (ssErr) {
          console.log('[PROFILE] sessionStorage read error:', ssErr);
        }
      }

      // 2a-0. Source 0: Keka Employee Lookup (Power Automate Flow in prod, or local dev proxy in DEBUG when flow URL is not pasted)
      const isLocalDev = typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
      const configuredFlowUrl = String((Endpoints.Flows as any).KekaEmployeeLookupFlow || '').trim();
      const hasFlowUrl = Boolean(
        configuredFlowUrl &&
        configuredFlowUrl !== 'PASTE_FLOW_URL_HERE' &&
        configuredFlowUrl.indexOf('http') === 0
      );
      const kekaEndpointUrl = hasFlowUrl
        ? configuredFlowUrl
        : (isLocalDev ? 'https://localhost:3001/employee' : '');

      if (!kekaEndpointUrl) {
        console.warn('[PROFILE] Keka flow URL not configured');
      } else if ((targetEmail && targetEmail !== 'user@nestgroup.net') || (!hasFlowUrl && profile.displayName && profile.displayName !== 'Current User')) {
        if (!hasFlowUrl) {
          console.warn('[PROFILE] Keka flow URL not configured; trying local Keka dev proxy at https://localhost:3001/employee');
        }
        try {
          const kekaResp = await fetch(kekaEndpointUrl, {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              Accept: 'application/json'
            },
            body: JSON.stringify({
              email: targetEmail && targetEmail !== 'user@nestgroup.net' ? targetEmail : '',
              displayName: profile.displayName && profile.displayName !== 'Current User' ? profile.displayName : ''
            })
          });
          console.log(`[PROFILE] Keka HTTP status: ${kekaResp.status} (${hasFlowUrl ? 'Flow' : 'LocalProxy'})`);
          if (kekaResp.ok) {
            const kekaData: any = await kekaResp.json().catch(() => null);
            console.log('[PROFILE] Keka response payload:', kekaData);
            if (kekaData && typeof kekaData === 'object') {
              const rawJobTitle = typeof kekaData.jobTitle === 'object' && kekaData.jobTitle !== null
                ? kekaData.jobTitle.title
                : kekaData.jobTitle;
              const rawGroups: any[] = Array.isArray(kekaData.groups) ? kekaData.groups : [];
              const deptGroup = rawGroups.find((g: any) => Number(g?.groupType) === 2);
              const buGroup = rawGroups.find((g: any) => Number(g?.groupType) === 1);
              const rawMgrName =
                kekaData.reportingManagerName ||
                (kekaData.reportsTo
                  ? [kekaData.reportsTo.firstName, kekaData.reportsTo.lastName].filter(Boolean).join(' ')
                  : '');
              const rawMgrEmail =
                kekaData.reportingManagerEmail ||
                (kekaData.reportsTo ? kekaData.reportsTo.email : '');

              setIfEmpty('employeeNumber', kekaData.employeeNumber, 'Keka');
              setIfEmpty('jobTitle', rawJobTitle, 'Keka');
              setIfEmpty('department', kekaData.department || (deptGroup && deptGroup.title), 'Keka');
              setIfEmpty('businessUnit', kekaData.businessUnit || (buGroup && buGroup.title), 'Keka');
              setManagerIfEmpty(rawMgrName, rawMgrEmail, 'Keka');
              if (kekaData.displayName && (!profile.displayName || profile.displayName === 'Current User')) {
                profile.displayName = String(kekaData.displayName).trim();
              }
              kekaResolvedAny = Boolean(
                fieldSources.employeeNumber === 'Keka' ||
                fieldSources.jobTitle === 'Keka' ||
                fieldSources.department === 'Keka' ||
                fieldSources.businessUnit === 'Keka' ||
                fieldSources.reportingManager === 'Keka'
              );
            }
          } else {
            kekaCallFailed = true;
            console.warn(`[PROFILE] Keka lookup failed (HTTP status: ${kekaResp.status})`);
          }
        } catch (kekaErr: any) {
          kekaCallFailed = true;
          console.warn(
            `[PROFILE] Keka lookup error (HTTP status: ${KekaService.extractHttpStatus(kekaErr)}):`,
            kekaErr?.message || String(kekaErr)
          );
        }
      }

      // 2a. Source 1: Microsoft Graph /me and /me/manager
      if (!this.context || !this.context.msGraphClientFactory) {
        console.log('[PROFILE] Skipping MS Graph: msGraphClientFactory missing on context');
      } else {
        try {
          const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
          try {
            let userRes: any = null;
            try {
              userRes = await client.api('/me')
                .select('id,displayName,mail,jobTitle,department,officeLocation,employeeId,companyName')
                .get();
            } catch (fullSelectErr: any) {
              console.warn(
                `[KekaService] MS Graph /me extended select failed (HTTP status: ${KekaService.extractHttpStatus(fullSelectErr)}), retrying basic User.Read fields...`
              );
              userRes = await client.api('/me')
                .select('id,displayName,mail,jobTitle,department,officeLocation')
                .get();
            }
            console.log('[PROFILE] Graph /me HTTP 200 raw response:', userRes);

            if (userRes) {
              if (userRes.displayName && (!profile.displayName || profile.displayName === 'Current User')) {
                profile.displayName = String(userRes.displayName).trim();
              }
              if (userRes.mail && (!profile.email || profile.email === 'user@nestgroup.net')) {
                profile.email = String(userRes.mail).trim();
              }
              setIfEmpty('jobTitle', userRes.jobTitle, 'Graph /me');
              setIfEmpty('department', userRes.department, 'Graph /me');
              if (userRes.officeLocation) {
                profile.location = String(userRes.officeLocation).trim();
              }
              setIfEmpty('employeeNumber', userRes.employeeId, 'Graph /me');
              setIfEmpty('businessUnit', userRes.companyName, 'Graph /me');
            }
          } catch (meErr: any) {
            const st = KekaService.extractHttpStatus(meErr);
            console.warn(`[KekaService] MS Graph /me failed (HTTP status: ${st}):`, meErr);
            console.log('[PROFILE] Graph /me error:', {
              status: st,
              message: meErr?.message || String(meErr),
              raw: meErr
            });
          }

          try {
            const mgrRes = await client.api('/me/manager')
              .select('id,displayName,mail,userPrincipalName')
              .get();
            console.log('[PROFILE] Graph /me/manager HTTP 200 raw response:', mgrRes);
            if (mgrRes) {
              setManagerIfEmpty(mgrRes.displayName, mgrRes.mail || mgrRes.userPrincipalName, 'Graph /me/manager', mgrRes.id);
            }
          } catch (mgrErr: any) {
            const st = KekaService.extractHttpStatus(mgrErr);
            console.warn(`[KekaService] MS Graph /me/manager failed (HTTP status: ${st}):`, mgrErr);
            console.log('[PROFILE] Graph /me/manager error:', {
              status: st,
              message: mgrErr?.message || String(mgrErr),
              raw: mgrErr
            });
          }
        } catch (clientErr: any) {
          const st = KekaService.extractHttpStatus(clientErr);
          console.warn(`[KekaService] MS Graph client initialization failed (HTTP status: ${st}):`, clientErr);
          console.log('[PROFILE] Graph client error:', {
            status: st,
            message: clientErr?.message || String(clientErr),
            raw: clientErr
          });
        }
      }

      const hasMissingTargetFields = (): boolean =>
        !profile.jobTitle ||
        !profile.department ||
        !profile.employeeNumber ||
        !profile.businessUnit ||
        !profile.reportingManager ||
        (!profile.reportingManager.name && !profile.reportingManager.email);

      const sitesToTry: string[] = [];
      const addSite = (s?: string): void => {
        const clean = String(s || '').replace(/\/$/, '');
        if (clean && sitesToTry.indexOf(clean) === -1) sitesToTry.push(clean);
      };
      addSite(webUrl);
      addSite(Endpoints.SiteUrl);

      // 2b. Source 2: SharePoint User Profile Service GetMyProperties
      if (hasMissingTargetFields() && this.context && this.context.spHttpClient) {
        for (let sIdx = 0; sIdx < sitesToTry.length && hasMissingTargetFields(); sIdx++) {
          const baseSite = sitesToTry[sIdx];
          const spProfileUrl = `${baseSite}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`;
          try {
            const spResp = await this.context.spHttpClient.get(spProfileUrl, SPHttpClient.configurations.v1);
            if (spResp.ok) {
              const spJson = await spResp.json();
              const propsObj = spJson?.d || spJson || {};
              const rawPropsList: any[] = Array.isArray(propsObj.UserProfileProperties)
                ? propsObj.UserProfileProperties
                : (propsObj.UserProfileProperties && Array.isArray(propsObj.UserProfileProperties.results)
                  ? propsObj.UserProfileProperties.results
                  : []);

              const propMap: { [lowerKey: string]: string } = {};
              const kvPairs: Array<{ Key: string; Value: string }> = [];
              for (let i = 0; i < rawPropsList.length; i++) {
                const entry = rawPropsList[i];
                if (entry && entry.Key) {
                  const val = entry.Value !== undefined && entry.Value !== null ? String(entry.Value).trim() : '';
                  if (val) {
                    propMap[String(entry.Key).toLowerCase()] = val;
                    kvPairs.push({ Key: String(entry.Key), Value: val });
                  }
                }
              }

              console.log(`[PROFILE] SharePoint GetMyProperties (${baseSite}) HTTP ${spResp.status}:`, {
                DisplayName: propsObj.DisplayName,
                Email: propsObj.Email,
                Title: propsObj.Title,
                Department: propsObj.Department,
                Manager: propsObj.Manager,
                UserProfileProperties: kvPairs
              });

              const getSpProp = (keys: string[]): string => {
                for (let i = 0; i < keys.length; i++) {
                  const v = propMap[keys[i].toLowerCase()];
                  if (v) return v;
                }
                return '';
              };

              const spDisplayName = String(propsObj.DisplayName || getSpProp(['PreferredName']) || '').trim();
              if (spDisplayName && (!profile.displayName || profile.displayName === 'Current User')) {
                profile.displayName = spDisplayName;
              }

              const spEmail = String(propsObj.Email || getSpProp(['WorkEmail', 'UserName']) || '').trim();
              if (spEmail && (!profile.email || profile.email === 'user@nestgroup.net')) {
                profile.email = spEmail;
              }

              setIfEmpty('jobTitle', propsObj.Title || getSpProp(['Title', 'SPS-JobTitle']), 'SP GetMyProperties');
              setIfEmpty('department', propsObj.Department || getSpProp(['Department', 'SPS-Department']), 'SP GetMyProperties');
              setIfEmpty('employeeNumber', getSpProp(['EmployeeID', 'EmployeeId', 'SPS-EmployeeID', 'EmployeeNumber']), 'SP GetMyProperties');

              const spOffice = getSpProp(['Office', 'SPS-Location']);
              if ((!profile.location || profile.location === 'Trivandrum') && spOffice) {
                profile.location = spOffice;
              }

              setIfEmpty('businessUnit', propsObj.Company || getSpProp(['Company', 'SPS-Company', 'BusinessUnit', 'BU']), 'SP GetMyProperties');
              const extMgrList: any[] = Array.isArray(propsObj.ExtendedManagers)
                ? propsObj.ExtendedManagers
                : (propsObj.ExtendedManagers && Array.isArray(propsObj.ExtendedManagers.results)
                  ? propsObj.ExtendedManagers.results
                  : []);
              const rawSpMgr =
                propsObj.Manager ||
                getSpProp(['Manager', 'SPS-Manager']) ||
                (extMgrList.length > 0 ? extMgrList[extMgrList.length - 1] : '');
              setManagerIfEmpty(rawSpMgr, undefined, 'SP GetMyProperties');
              if (
                profile.reportingManager &&
                profile.reportingManager.email &&
                profile.reportingManager.name === profile.reportingManager.email
              ) {
                try {
                  const mgrUserResp = await this.context.spHttpClient.get(
                    `${baseSite}/_api/web/siteusers?$select=Title,Email&$filter=${encodeURIComponent(`Email eq '${profile.reportingManager.email.replace(/'/g, "''")}'`)}&$top=1`,
                    SPHttpClient.configurations.v1
                  );
                  if (mgrUserResp.ok) {
                    const mgrUserJson = await mgrUserResp.json();
                    const mgrUser = (mgrUserJson?.value || mgrUserJson?.d?.results || [])[0];
                    if (mgrUser && mgrUser.Title) {
                      profile.reportingManager.name = String(mgrUser.Title).trim();
                    }
                  }
                } catch {
                  // keep email fallback
                }
              }
            } else {
              console.warn(`[KekaService] SharePoint GetMyProperties failed (HTTP status: ${spResp.status}):`, spResp.statusText);
              console.log(`[PROFILE] SharePoint GetMyProperties (${baseSite}) error HTTP ${spResp.status}:`, spResp.statusText);
            }
          } catch (spErr: any) {
            const st = KekaService.extractHttpStatus(spErr);
            console.warn(`[KekaService] SharePoint GetMyProperties failed (HTTP status: ${st}):`, spErr);
            console.log(`[PROFILE] SharePoint GetMyProperties (${baseSite}) exception HTTP ${st}:`, spErr);
          }
        }
      }

      // 2c. Source 3: SharePoint /_api/web/currentuser, /_api/web/siteusers, and /_api/web/siteuserinfolist/items
      if (hasMissingTargetFields() && this.context && this.context.spHttpClient) {
        for (let sIdx = 0; sIdx < sitesToTry.length && hasMissingTargetFields(); sIdx++) {
          const baseSite = sitesToTry[sIdx];
          let currentSpUserId: number | null = null;
          let currentSpEmail = '';

          try {
            const curResp = await this.context.spHttpClient.get(
              `${baseSite}/_api/web/currentuser`,
              SPHttpClient.configurations.v1
            );
            if (curResp.ok) {
              const curJson = await curResp.json();
              const curUser = curJson?.d || curJson || {};
              currentSpUserId = curUser.Id || null;
              currentSpEmail = String(curUser.Email || '').trim();
              console.log(`[PROFILE] SharePoint currentuser (${baseSite}) HTTP ${curResp.status}:`, curUser);

              if (curUser.Title && (!profile.displayName || profile.displayName === 'Current User')) {
                profile.displayName = String(curUser.Title).trim();
              }
              if (currentSpEmail && (!profile.email || profile.email === 'user@nestgroup.net')) {
                profile.email = currentSpEmail;
              }
              setIfEmpty('department', curUser.Department, 'SP currentuser');
              setIfEmpty('jobTitle', curUser.JobTitle, 'SP currentuser');
            } else {
              console.warn(`[KekaService] SharePoint currentuser failed (HTTP status: ${curResp.status})`);
              console.log(`[PROFILE] SharePoint currentuser (${baseSite}) HTTP ${curResp.status}`);
            }
          } catch (curErr: any) {
            console.warn(`[KekaService] SharePoint currentuser error (HTTP status: ${KekaService.extractHttpStatus(curErr)}):`, curErr);
          }

          // Query siteusers
          const lookupEmail = currentSpEmail || (profile.email !== 'user@nestgroup.net' ? profile.email : targetEmail);
          if (hasMissingTargetFields() && (currentSpUserId || lookupEmail)) {
            const suFilter = currentSpUserId
              ? `Id eq ${currentSpUserId}`
              : `Email eq '${lookupEmail.replace(/'/g, "''")}'`;
            try {
              const suResp = await this.context.spHttpClient.get(
                `${baseSite}/_api/web/siteusers?$filter=${encodeURIComponent(suFilter)}`,
                SPHttpClient.configurations.v1
              );
              if (suResp.ok) {
                const suJson = await suResp.json();
                const suList = suJson?.value || suJson?.d?.results || [];
                const su = suList[0];
                console.log(`[PROFILE] SharePoint siteusers (${baseSite}) HTTP ${suResp.status}:`, su || null);
                if (su) {
                  if (!currentSpUserId && su.Id) currentSpUserId = su.Id;
                  if (su.Title && (!profile.displayName || profile.displayName === 'Current User')) {
                    profile.displayName = String(su.Title).trim();
                  }
                  if (su.Email && (!profile.email || profile.email === 'user@nestgroup.net')) {
                    profile.email = String(su.Email).trim();
                  }
                  setIfEmpty('department', su.Department, 'SP siteusers');
                  setIfEmpty('jobTitle', su.JobTitle, 'SP siteusers');
                }
              } else {
                console.log(`[PROFILE] SharePoint siteusers (${baseSite}) HTTP ${suResp.status}`);
              }
            } catch (suErr: any) {
              console.warn(`[KekaService] SharePoint siteusers error (HTTP status: ${KekaService.extractHttpStatus(suErr)}):`, suErr);
            }
          }

          // Query SharePoint built-in User Information List (siteuserinfolist) where Department / JobTitle / Office live
          if (hasMissingTargetFields() && (currentSpUserId || lookupEmail)) {
            const uifFilter = currentSpUserId
              ? `Id eq ${currentSpUserId}`
              : `EMail eq '${lookupEmail.replace(/'/g, "''")}'`;
            try {
              const uifResp = await this.context.spHttpClient.get(
                `${baseSite}/_api/web/siteuserinfolist/items?$select=*&$filter=${encodeURIComponent(uifFilter)}&$top=1`,
                SPHttpClient.configurations.v1
              );
              if (uifResp.ok) {
                const uifJson = await uifResp.json();
                const uifList = uifJson?.value || uifJson?.d?.results || [];
                const uif = uifList[0];
                console.log(`[PROFILE] SharePoint siteuserinfolist (${baseSite}) HTTP ${uifResp.status}:`, uif || null);
                if (uif) {
                  setIfEmpty('jobTitle', uif.JobTitle || uif.Title_x0020_Role, 'SP siteuserinfolist');
                  setIfEmpty('department', uif.Department, 'SP siteuserinfolist');
                  setIfEmpty('businessUnit', uif.Company || uif.BusinessUnit, 'SP siteuserinfolist');
                  setIfEmpty('employeeNumber', uif.EmployeeID || uif.EmployeeId || uif.EmployeeNumber, 'SP siteuserinfolist');
                  if ((!profile.location || profile.location === 'Trivandrum') && uif.Office) {
                    profile.location = String(uif.Office).trim();
                  }
                }
              } else {
                console.log(`[PROFILE] SharePoint siteuserinfolist (${baseSite}) HTTP ${uifResp.status}`);
              }
            } catch (uifErr: any) {
              console.warn(`[KekaService] SharePoint siteuserinfolist error (HTTP status: ${KekaService.extractHttpStatus(uifErr)}):`, uifErr);
            }
          }
        }
      }

      // 2d. Source 4: SharePoint master/request lists fallback (if an Employee/Keka list exists on site, else latest TravelRequest)
      const matchEmail = (profile.email && profile.email !== 'user@nestgroup.net' ? profile.email : targetEmail).toLowerCase().trim();
      if (hasMissingTargetFields() && this.context && this.context.spHttpClient && matchEmail) {
        const siteUrl = Endpoints.SiteUrl.replace(/\/$/, '');
        try {
          const listsResp = await this.context.spHttpClient.get(
            `${siteUrl}/_api/web/lists?$select=Title&$filter=Hidden eq false`,
            SPHttpClient.configurations.v1
          );
          if (listsResp.ok) {
            const listsJson = await listsResp.json();
            const allLists: Array<{ Title: string }> = listsJson?.value || listsJson?.d?.results || [];
            const empListNames = ['employee', 'employees', 'employeemaster', 'employee master', 'keka', 'keka employees'];
            const matchedEmpList = allLists.find(l => l.Title && empListNames.indexOf(l.Title.toLowerCase().trim()) !== -1);
            console.log('[PROFILE] SharePoint master employee list discovery on', siteUrl, '->', matchedEmpList ? matchedEmpList.Title : 'none');

            if (matchedEmpList) {
              try {
                const escTitle = matchedEmpList.Title.replace(/'/g, "''");
                const empItemsResp = await this.context.spHttpClient.get(
                  `${siteUrl}/_api/web/lists/getByTitle('${escTitle}')/items?$select=*&$top=500`,
                  SPHttpClient.configurations.v1
                );
                if (empItemsResp.ok) {
                  const empItemsJson = await empItemsResp.json();
                  const empItems: any[] = empItemsJson?.value || empItemsJson?.d?.results || [];
                  const row = empItems.find((it: any) => {
                    const rowEmails = [it.Email, it.EMail, it.WorkEmail, it.Mail, it.Title, it.EmployeeEmail]
                      .filter(Boolean)
                      .map(v => String(v).toLowerCase().trim());
                    return rowEmails.indexOf(matchEmail) !== -1;
                  });
                  console.log(`[PROFILE] SharePoint ${matchedEmpList.Title} match for ${matchEmail}:`, row || null);
                  if (row) {
                    setIfEmpty('employeeNumber', row.EmployeeID || row.EmployeeId || row.EmployeeNumber || row.EmpCode, `SP ${matchedEmpList.Title}`);
                    setIfEmpty('jobTitle', row.Designation || row.JobTitle || row.Role, `SP ${matchedEmpList.Title}`);
                    setIfEmpty('department', row.Department || row.Dept, `SP ${matchedEmpList.Title}`);
                    setIfEmpty('businessUnit', row.BusinessUnit || row.BU || row.Company, `SP ${matchedEmpList.Title}`);
                    setManagerIfEmpty(row.ReportingManager || row.Manager || row.ManagerName, row.ManagerEmail, `SP ${matchedEmpList.Title}`);
                  }
                }
              } catch (empListErr: any) {
                console.warn(`[KekaService] Employee list lookup failed (HTTP status: ${KekaService.extractHttpStatus(empListErr)}):`, empListErr);
              }
            }
          }
        } catch (discErr: any) {
          console.log('[PROFILE] List discovery skipped/failed:', KekaService.extractHttpStatus(discErr));
        }

        // Check TravelRequest list for requester's own latest item if fields remain empty
        if (hasMissingTargetFields()) {
          const trList = Endpoints.Lists.TravelRequests || 'TravelRequest';
          try {
            const trResp = await this.context.spHttpClient.get(
              `${siteUrl}/_api/web/lists/getByTitle('${trList}')/items?$select=Id,field_2,field_13,field_15,field_16,Author/EMail&$expand=Author&$filter=${encodeURIComponent(`Author/EMail eq '${matchEmail.replace(/'/g, "''")}'`)}&$orderby=Created desc&$top=1`,
              SPHttpClient.configurations.v1
            );
            if (trResp.ok) {
              const trJson = await trResp.json();
              const trItems = trJson?.value || trJson?.d?.results || [];
              const latestTr = trItems[0];
              console.log(`[PROFILE] SharePoint ${trList} latest-request fallback HTTP ${trResp.status}:`, latestTr || null);
              if (latestTr) {
                setIfEmpty('department', latestTr.field_13, `SP ${trList}`);
                setIfEmpty('businessUnit', latestTr.field_15, `SP ${trList}`);
                setManagerIfEmpty(latestTr.field_16, undefined, `SP ${trList}`);
              }
            } else {
              console.log(`[PROFILE] SharePoint ${trList} fallback HTTP ${trResp.status}`);
            }
          } catch (trErr: any) {
            console.log(`[PROFILE] SharePoint ${trList} fallback error:`, KekaService.extractHttpStatus(trErr));
          }
        }
      }

      // Report any fields with no source anywhere
      const trackedFields: Array<{ key: 'employeeNumber' | 'jobTitle' | 'department' | 'businessUnit' | 'reportingManager'; hasVal: boolean }> = [
        { key: 'employeeNumber', hasVal: Boolean(profile.employeeNumber) },
        { key: 'jobTitle', hasVal: Boolean(profile.jobTitle) },
        { key: 'department', hasVal: Boolean(profile.department) },
        { key: 'businessUnit', hasVal: Boolean(profile.businessUnit) },
        { key: 'reportingManager', hasVal: Boolean(profile.reportingManager && (profile.reportingManager.name || profile.reportingManager.email)) }
      ];
      for (let fIdx = 0; fIdx < trackedFields.length; fIdx++) {
        if (!trackedFields[fIdx].hasVal) {
          console.log(`[PROFILE] no source for ${trackedFields[fIdx].key}`);
        }
      }
      console.log('[PROFILE] Final merged profile & sources:', { profile, fieldSources });

      // 3. Cache only when Keka did not fail and either Keka succeeded or full profile metadata was resolved
      if (
        targetEmail &&
        !kekaCallFailed &&
        KekaService.hasUsefulProfileData(profile) &&
        (kekaResolvedAny || hasAllFiveProfileFields(profile))
      ) {
        KekaService.cache[targetEmail] = profile;
        try {
          sessionStorage.setItem(cacheKey, JSON.stringify(profile));
        } catch {
          // ignore storage quota errors
        }
      }

      return profile;
    } catch (error) {
      console.warn(`[KekaService] Error retrieving employee profile (HTTP status: ${KekaService.extractHttpStatus(error)}):`, error);
      return profile;
    }
  }

  /**
   * Resolves the email address of a reporting manager given the requester's email or manager name.
   */
  public async resolveManagerEmail(authorEmail?: string, managerName?: string): Promise<string> {
    if (managerName && managerName.indexOf('@') !== -1) {
      return managerName.trim().toLowerCase();
    }

    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');

      // 1. If authorEmail is provided, query manager directly from Graph
      if (authorEmail && authorEmail.indexOf('@') !== -1) {
        try {
          const mgr = await client.api(`/users/${encodeURIComponent(authorEmail)}/manager`)
            .select('id,displayName,mail,userPrincipalName')
            .get();
          if (mgr && (mgr.mail || mgr.userPrincipalName)) {
            return (mgr.mail || mgr.userPrincipalName).toLowerCase().trim();
          }
        } catch {
          // May be restricted or not set, continue fallback
        }
      }

      // 2. If manager name is available, query Graph users by displayName
      if (managerName && managerName !== 'Reporting Manager' && managerName !== 'N/A' && managerName !== 'Assigned Manager') {
        try {
          const cleanName = managerName.replace(/'/g, "''").trim();
          const searchRes = await client.api('/users')
            .header('ConsistencyLevel', 'eventual')
            .filter(`displayName eq '${cleanName}' or startswith(displayName, '${cleanName}')`)
            .select('mail,userPrincipalName')
            .top(1)
            .get();
          if (searchRes && searchRes.value && searchRes.value.length > 0) {
            const u = searchRes.value[0];
            return (u.mail || u.userPrincipalName).toLowerCase().trim();
          }
        } catch {
          // ignore
        }
      }

      // 3. Fallback to current user profile manager if author matches current user
      const currentUserEmail = (this.context.pageContext.user.email || this.context.pageContext.user.loginName || '').toLowerCase();
      if (!authorEmail || authorEmail.toLowerCase() === currentUserEmail) {
        const myProfile = await this.getEmployeeProfile();
        if (myProfile.reportingManager?.email) {
          return myProfile.reportingManager.email.toLowerCase().trim();
        }
      }
    } catch (err) {
      console.warn("[KekaService] Could not resolve reporting manager email:", err);
    }

    return '';
  }
}
