import { WebPartContext } from '@microsoft/sp-webpart-base';
import {
  CACHE_TTL_MS,
  CIRCUIT_BREAKER_COOLDOWN_MS,
  CIRCUIT_BREAKER_THRESHOLD,
  DIRECTORY_PRIMARY,
  GRAPH_FALLBACK_ENABLED,
  isForceKekaFailure
} from '../../constants/directoryConfig';
import {
  DirectoryProviderError,
  IDirectoryProvider,
  IEmployeeProfile
} from '../../types/directory';
import { computeMissingProfileFields } from './EmployeeDirectoryMapper';
import { KekaDirectoryProvider } from './KekaDirectoryProvider';
import { GraphDirectoryProvider } from './GraphDirectoryProvider';

export interface IDirectoryLogEvent {
  source: 'keka' | 'graph' | 'cache';
  operation: string;
  durationMs: number;
  errorType?: string;
}

export interface IEmployeeDirectoryOptions {
  kekaProvider: IDirectoryProvider;
  graphProvider: IDirectoryProvider;
  currentUserEmail: string;
  primarySource?: 'keka' | 'graph';
  graphFallbackEnabled?: boolean;
  cacheTtlMs?: number;
  circuitBreakerThreshold?: number;
  circuitBreakerCooldownMs?: number;
  forceKekaFailure?: () => boolean;
  now?: () => number;
  logger?: (event: IDirectoryLogEvent) => void;
}

interface ICacheEntry<T> {
  value: T;
  expiresAt: number;
}

const defaultLogger = (event: IDirectoryLogEvent): void => {
  if (event.errorType) {
    console.warn(
      `[EmployeeDirectory] source=${event.source} op=${event.operation} durationMs=${event.durationMs} errorType=${event.errorType}`
    );
  } else {
    console.info(
      `[EmployeeDirectory] source=${event.source} op=${event.operation} durationMs=${event.durationMs}`
    );
  }
};

export class EmployeeDirectoryService {
  private kekaProvider: IDirectoryProvider;
  private graphProvider: IDirectoryProvider;
  private currentUserEmail: string;
  private primarySource: 'keka' | 'graph';
  private graphFallbackEnabled: boolean;
  private cacheTtlMs: number;
  private cbThreshold: number;
  private cbCooldownMs: number;
  private forceKekaFailure: () => boolean;
  private now: () => number;
  private logger: (event: IDirectoryLogEvent) => void;

  private cache: Map<string, ICacheEntry<unknown>> = new Map();
  private consecutiveKekaFailures = 0;
  private circuitOpenUntil = 0;

  constructor(options: IEmployeeDirectoryOptions) {
    this.kekaProvider = options.kekaProvider;
    this.graphProvider = options.graphProvider;
    this.currentUserEmail = (options.currentUserEmail || '').trim().toLowerCase();
    this.primarySource = options.primarySource || DIRECTORY_PRIMARY;
    this.graphFallbackEnabled =
      options.graphFallbackEnabled !== undefined
        ? options.graphFallbackEnabled
        : GRAPH_FALLBACK_ENABLED;
    this.cacheTtlMs =
      options.cacheTtlMs !== undefined ? options.cacheTtlMs : CACHE_TTL_MS;
    this.cbThreshold =
      options.circuitBreakerThreshold !== undefined
        ? options.circuitBreakerThreshold
        : CIRCUIT_BREAKER_THRESHOLD;
    this.cbCooldownMs =
      options.circuitBreakerCooldownMs !== undefined
        ? options.circuitBreakerCooldownMs
        : CIRCUIT_BREAKER_COOLDOWN_MS;
    this.forceKekaFailure = options.forceKekaFailure || isForceKekaFailure;
    this.now = options.now || (() => Date.now());
    this.logger = options.logger || defaultLogger;
  }

  public static fromContext(context: WebPartContext): EmployeeDirectoryService {
    const email =
      context?.pageContext?.user?.email ||
      context?.pageContext?.user?.loginName ||
      '';
    return new EmployeeDirectoryService({
      kekaProvider: new KekaDirectoryProvider(),
      graphProvider: new GraphDirectoryProvider(context),
      currentUserEmail: email
    });
  }

  private getCached<T>(key: string): T | null {
    const entry = this.cache.get(key);
    if (!entry) return null;
    if (this.now() >= entry.expiresAt) {
      this.cache.delete(key);
      return null;
    }
    return entry.value as T;
  }

  private setCached<T>(key: string, value: T): void {
    this.cache.set(key, {
      value,
      expiresAt: this.now() + this.cacheTtlMs
    });
  }

  private isCircuitOpen(): boolean {
    if (this.circuitOpenUntil === 0) return false;
    if (this.now() >= this.circuitOpenUntil) {
      // Cooldown elapsed: allow half-open retry
      this.circuitOpenUntil = 0;
      this.consecutiveKekaFailures = 0;
      return false;
    }
    return true;
  }

  private recordKekaSuccess(): void {
    this.consecutiveKekaFailures = 0;
    this.circuitOpenUntil = 0;
  }

  private recordKekaFailure(): void {
    this.consecutiveKekaFailures += 1;
    if (this.consecutiveKekaFailures >= this.cbThreshold) {
      this.circuitOpenUntil = this.now() + this.cbCooldownMs;
    }
  }

  private async callKekaWithRetry<T>(
    operation: string,
    fn: () => Promise<T>
  ): Promise<T> {
    if (this.forceKekaFailure()) {
      throw new DirectoryProviderError('Simulated Keka failure', {
        isRetryable: false,
        errorType: 'forced_failure'
      });
    }

    const start = this.now();
    try {
      const result = await fn();
      this.recordKekaSuccess();
      this.logger({
        source: 'keka',
        operation,
        durationMs: this.now() - start
      });
      return result;
    } catch (err) {
      const providerErr =
        err instanceof DirectoryProviderError
          ? err
          : new DirectoryProviderError('Keka error', { errorType: 'unknown' });

      if (providerErr.isValidationError) {
        this.logger({
          source: 'keka',
          operation,
          durationMs: this.now() - start,
          errorType: providerErr.errorType
        });
        throw providerErr;
      }

      if (providerErr.isRetryable) {
        try {
          const retryResult = await fn();
          this.recordKekaSuccess();
          this.logger({
            source: 'keka',
            operation,
            durationMs: this.now() - start
          });
          return retryResult;
        } catch (retryErr) {
          const rErr =
            retryErr instanceof DirectoryProviderError
              ? retryErr
              : new DirectoryProviderError('Keka retry error', { errorType: 'unknown' });
          this.recordKekaFailure();
          this.logger({
            source: 'keka',
            operation,
            durationMs: this.now() - start,
            errorType: rErr.errorType
          });
          throw rErr;
        }
      }

      this.recordKekaFailure();
      this.logger({
        source: 'keka',
        operation,
        durationMs: this.now() - start,
        errorType: providerErr.errorType
      });
      throw providerErr;
    }
  }

  private hasMissingGraphSuppliableField(profile: IEmployeeProfile): boolean {
    return (
      !profile.displayName ||
      !profile.email ||
      !profile.department ||
      !profile.designation ||
      !profile.reportingManager ||
      !profile.reportingManager.name ||
      !profile.reportingManager.email
    );
  }

  private fillEmptyFieldsFromGraph(
    kekaProfile: IEmployeeProfile,
    graphProfile: IEmployeeProfile
  ): IEmployeeProfile {
    const kekaMgr = kekaProfile.reportingManager;
    const graphMgr = graphProfile.reportingManager;
    const mergedMgr =
      kekaMgr && kekaMgr.name
        ? {
            name: kekaMgr.name,
            email: kekaMgr.email || (graphMgr && graphMgr.email) || undefined,
            employeeId: kekaMgr.employeeId || (graphMgr && graphMgr.employeeId) || undefined
          }
        : graphMgr;

    const mergedBase = {
      employeeId: kekaProfile.employeeId || graphProfile.employeeId,
      displayName: kekaProfile.displayName || graphProfile.displayName,
      email: kekaProfile.email || graphProfile.email,
      department: kekaProfile.department || graphProfile.department,
      du: kekaProfile.du,
      businessUnit: kekaProfile.businessUnit,
      location: kekaProfile.location || graphProfile.location,
      designation: kekaProfile.designation || graphProfile.designation,
      reportingManager: mergedMgr
    };

    return {
      ...mergedBase,
      source: 'keka',
      missingFields: computeMissingProfileFields(mergedBase)
    };
  }

  public async getCurrentUserProfile(): Promise<IEmployeeProfile> {
    return this.getEmployeeProfile(this.currentUserEmail);
  }

  public async getEmployeeProfile(email: string): Promise<IEmployeeProfile> {
    const cleanEmail = (email || this.currentUserEmail || '').trim().toLowerCase();
    const cacheKey = `profile:${cleanEmail}`;
    const cached = this.getCached<IEmployeeProfile>(cacheKey);
    if (cached) {
      this.logger({ source: 'cache', operation: 'getEmployeeProfile', durationMs: 0 });
      return cached;
    }

    let kekaResult: IEmployeeProfile | null = null;
    let kekaError: DirectoryProviderError | null = null;

    if (this.primarySource === 'keka' && !this.isCircuitOpen()) {
      try {
        kekaResult = await this.callKekaWithRetry('getEmployeeProfile', () =>
          this.kekaProvider.getEmployeeProfile(cleanEmail)
        );
      } catch (err) {
        const pErr =
          err instanceof DirectoryProviderError
            ? err
            : new DirectoryProviderError('Keka failure', { errorType: 'unknown' });
        if (pErr.isValidationError) {
          throw pErr;
        }
        kekaError = pErr;
      }
    }

    if (kekaResult && !this.hasMissingGraphSuppliableField(kekaResult)) {
      this.setCached(cacheKey, kekaResult);
      return kekaResult;
    }

    if (!this.graphFallbackEnabled && this.primarySource === 'keka') {
      if (kekaResult) {
        this.setCached(cacheKey, kekaResult);
        return kekaResult;
      }
      throw kekaError || new Error('Employee profile not found in Keka.');
    }

    // Fallback to Graph (or fill ONLY fields Keka left empty)
    const gStart = this.now();
    try {
      const graphResult = await this.graphProvider.getEmployeeProfile(cleanEmail);
      this.logger({
        source: 'graph',
        operation: 'getEmployeeProfile',
        durationMs: this.now() - gStart
      });

      if (kekaResult && graphResult) {
        const filled = this.fillEmptyFieldsFromGraph(kekaResult, graphResult);
        this.setCached(cacheKey, filled);
        return filled;
      }

      if (graphResult) {
        this.setCached(cacheKey, graphResult);
        return graphResult;
      }

      if (kekaResult) {
        this.setCached(cacheKey, kekaResult);
        return kekaResult;
      }

      throw new Error('Employee profile could not be found in Keka or Microsoft Graph.');
    } catch (gErr) {
      this.logger({
        source: 'graph',
        operation: 'getEmployeeProfile',
        durationMs: this.now() - gStart,
        errorType: gErr instanceof DirectoryProviderError ? gErr.errorType : 'graph_error'
      });
      if (kekaResult) {
        this.setCached(cacheKey, kekaResult);
        return kekaResult;
      }
      throw new Error(
        'Unable to load employee profile: Keka and Microsoft Graph are both unavailable.'
      );
    }
  }

  public async searchEmployees(query: string): Promise<IEmployeeProfile[]> {
    const cleanQuery = (query || '').trim();
    if (!cleanQuery) return [];

    const cacheKey = `search:${cleanQuery.toLowerCase()}`;
    const cached = this.getCached<IEmployeeProfile[]>(cacheKey);
    if (cached) {
      this.logger({ source: 'cache', operation: 'searchEmployees', durationMs: 0 });
      return cached;
    }

    if (this.primarySource === 'keka' && !this.isCircuitOpen()) {
      try {
        const kekaRes = await this.callKekaWithRetry('searchEmployees', () =>
          this.kekaProvider.searchEmployees(cleanQuery)
        );
        if (kekaRes.length > 0 || !this.graphFallbackEnabled) {
          this.setCached(cacheKey, kekaRes);
          return kekaRes;
        }
      } catch (err) {
        if (err instanceof DirectoryProviderError && err.isValidationError) {
          throw err;
        }
      }
    }

    if (!this.graphFallbackEnabled && this.primarySource === 'keka') {
      throw new Error('Employee search unavailable: Keka failed and Graph fallback is disabled.');
    }

    const gStart = this.now();
    try {
      const graphRes = await this.graphProvider.searchEmployees(cleanQuery);
      this.logger({
        source: 'graph',
        operation: 'searchEmployees',
        durationMs: this.now() - gStart
      });
      this.setCached(cacheKey, graphRes);
      return graphRes;
    } catch (gErr) {
      this.logger({
        source: 'graph',
        operation: 'searchEmployees',
        durationMs: this.now() - gStart,
        errorType: gErr instanceof DirectoryProviderError ? gErr.errorType : 'graph_error'
      });
      throw new Error(
        'Unable to search employees: Keka and Microsoft Graph are both unavailable.'
      );
    }
  }

  public async getTeamMembers(managerEmail: string): Promise<IEmployeeProfile[]> {
    const cleanEmail = (managerEmail || this.currentUserEmail || '').trim().toLowerCase();
    const cacheKey = `team:${cleanEmail}`;
    const cached = this.getCached<IEmployeeProfile[]>(cacheKey);
    if (cached) {
      this.logger({ source: 'cache', operation: 'getTeamMembers', durationMs: 0 });
      return cached;
    }

    if (this.primarySource === 'keka' && !this.isCircuitOpen()) {
      try {
        const kekaTeam = await this.callKekaWithRetry('getTeamMembers', () =>
          this.kekaProvider.getTeamMembers(cleanEmail)
        );
        if (kekaTeam.length > 0) {
          this.setCached(cacheKey, kekaTeam);
          return kekaTeam;
        }
      } catch (err) {
        if (err instanceof DirectoryProviderError && err.isValidationError) {
          throw err;
        }
      }
    }

    if (!this.graphFallbackEnabled && this.primarySource === 'keka') {
      return [];
    }

    const gStart = this.now();
    try {
      const graphTeam = await this.graphProvider.getTeamMembers(cleanEmail);
      this.logger({
        source: 'graph',
        operation: 'getTeamMembers',
        durationMs: this.now() - gStart
      });
      this.setCached(cacheKey, graphTeam);
      return graphTeam;
    } catch (gErr) {
      this.logger({
        source: 'graph',
        operation: 'getTeamMembers',
        durationMs: this.now() - gStart,
        errorType: gErr instanceof DirectoryProviderError ? gErr.errorType : 'graph_error'
      });
      throw new Error(
        'Unable to load team members: Keka and Microsoft Graph are both unavailable.'
      );
    }
  }
}
