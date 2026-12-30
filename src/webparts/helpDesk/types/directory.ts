export type DirectorySource = 'keka' | 'graph';

export interface IReportingManagerRef {
  name: string;
  email?: string;
  employeeId?: string;
}

export interface IEmployeeProfile {
  employeeId?: string;
  displayName: string;
  email: string;
  department?: string;
  du?: string;
  businessUnit?: string;
  location?: string;
  designation?: string;
  reportingManager?: IReportingManagerRef;
  source: DirectorySource;
  missingFields: string[];
}

export interface IKekaRawEmployee {
  id?: string;
  employeeNumber?: string;
  employeeId?: string;
  firstName?: string;
  lastName?: string;
  displayName?: string;
  email?: string;
  workEmail?: string;
  jobTitle?: string | { title?: string };
  department?: string | { name?: string };
  du?: string | { name?: string };
  deliveryUnit?: string | { name?: string };
  businessUnit?: string | { name?: string };
  location?: string | { name?: string };
  reportsTo?: {
    id?: string;
    employeeNumber?: string;
    displayName?: string;
    firstName?: string;
    lastName?: string;
    name?: string;
    email?: string;
  };
  reportingManager?: {
    id?: string;
    employeeNumber?: string;
    displayName?: string;
    name?: string;
    email?: string;
  };
  manager?: {
    id?: string;
    displayName?: string;
    name?: string;
    email?: string;
  };
}

export interface IDirectoryProvider {
  getEmployeeProfile(email: string): Promise<IEmployeeProfile | null>;
  searchEmployees(query: string): Promise<IEmployeeProfile[]>;
  getTeamMembers(managerEmail: string): Promise<IEmployeeProfile[]>;
}

export class DirectoryProviderError extends Error {
  public readonly statusCode?: number;
  public readonly isValidationError: boolean;
  public readonly isRetryable: boolean;
  public readonly errorType: string;

  constructor(
    message: string,
    opts: {
      statusCode?: number;
      isValidationError?: boolean;
      isRetryable?: boolean;
      errorType?: string;
    } = {}
  ) {
    super(message);
    this.name = 'DirectoryProviderError';
    this.statusCode = opts.statusCode;
    this.isValidationError = Boolean(opts.isValidationError);
    this.isRetryable = Boolean(opts.isRetryable);
    this.errorType = opts.errorType || 'provider_error';
  }
}
