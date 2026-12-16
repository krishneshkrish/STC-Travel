/* eslint-disable @typescript-eslint/no-explicit-any */
import { Endpoints } from '../../constants/endpoints';
import { KEKA_TIMEOUT_MS } from '../../constants/directoryConfig';
import {
  DirectoryProviderError,
  IDirectoryProvider,
  IEmployeeProfile,
  IKekaRawEmployee
} from '../../types/directory';
import { mapKekaEmployeeToProfile } from './EmployeeDirectoryMapper';

export class KekaDirectoryProvider implements IDirectoryProvider {
  private endpointUrl: string;
  private timeoutMs: number;

  constructor(endpointUrl?: string, timeoutMs: number = KEKA_TIMEOUT_MS) {
    const isLocalDev =
      typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production';
    this.endpointUrl =
      endpointUrl !== undefined
        ? endpointUrl
        : Endpoints.Flows.KekaLookup || (isLocalDev ? 'http://localhost:3001/keka' : '');
    this.timeoutMs = timeoutMs;
  }

  private async postProxy(payload: Record<string, unknown>): Promise<any> {
    if (!this.endpointUrl) {
      throw new DirectoryProviderError('Keka endpoint is not configured', {
        isRetryable: false,
        errorType: 'not_configured'
      });
    }

    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller
      ? setTimeout(() => {
          controller.abort();
        }, this.timeoutMs)
      : null;

    try {
      const res = await window.fetch(this.endpointUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
        ...(controller ? { signal: controller.signal } : {})
      });

      if (res.status === 404) {
        return null;
      }

      if (res.status === 400 || res.status === 422) {
        throw new DirectoryProviderError(`Validation error from directory proxy (${res.status})`, {
          statusCode: res.status,
          isValidationError: true,
          isRetryable: false,
          errorType: 'validation_error'
        });
      }

      if (res.status === 429 || res.status >= 500) {
        throw new DirectoryProviderError(`Keka proxy returned ${res.status}`, {
          statusCode: res.status,
          isRetryable: true,
          errorType: res.status === 429 ? 'rate_limited' : 'server_error'
        });
      }

      if (!res.ok) {
        throw new DirectoryProviderError(`Keka proxy error (${res.status})`, {
          statusCode: res.status,
          isRetryable: false,
          errorType: 'http_error'
        });
      }

      return await res.json();
    } catch (err: any) {
      if (err instanceof DirectoryProviderError) {
        throw err;
      }
      if (err && err.name === 'AbortError') {
        throw new DirectoryProviderError('Keka proxy request timed out', {
          isRetryable: true,
          errorType: 'timeout'
        });
      }
      throw new DirectoryProviderError('Network error calling Keka proxy', {
        isRetryable: true,
        errorType: 'network_error'
      });
    } finally {
      if (timer) {
        clearTimeout(timer);
      }
    }
  }

  public async getEmployeeProfile(email: string): Promise<IEmployeeProfile | null> {
    const cleanEmail = (email || '').trim().toLowerCase();
    if (!cleanEmail) {
      throw new DirectoryProviderError('Email is required for employee lookup', {
        statusCode: 400,
        isValidationError: true,
        isRetryable: false,
        errorType: 'validation_error'
      });
    }
    const raw = (await this.postProxy({ action: 'employee', email: cleanEmail })) as
      | IKekaRawEmployee
      | null;
    if (!raw) return null;
    return mapKekaEmployeeToProfile(raw);
  }

  public async searchEmployees(query: string): Promise<IEmployeeProfile[]> {
    const cleanQuery = (query || '').trim();
    if (!cleanQuery) {
      return [];
    }
    const raw = await this.postProxy({ action: 'search', query: cleanQuery });
    const list: IKekaRawEmployee[] = Array.isArray(raw)
      ? raw
      : raw && Array.isArray(raw.items)
      ? raw.items
      : [];
    return list.map(mapKekaEmployeeToProfile);
  }

  public async getTeamMembers(managerEmail: string): Promise<IEmployeeProfile[]> {
    const cleanEmail = (managerEmail || '').trim().toLowerCase();
    if (!cleanEmail) {
      return [];
    }
    const raw = await this.postProxy({ action: 'team', managerEmail: cleanEmail });
    const list: IKekaRawEmployee[] = Array.isArray(raw)
      ? raw
      : raw && Array.isArray(raw.items)
      ? raw.items
      : [];
    return list.map(mapKekaEmployeeToProfile);
  }
}
