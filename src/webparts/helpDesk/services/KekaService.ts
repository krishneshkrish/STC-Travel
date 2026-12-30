import { WebPartContext } from '@microsoft/sp-webpart-base';
import { EmployeeDirectoryService } from './directory/EmployeeDirectoryService';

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

/**
 * Facade preserved for backward compatibility with existing Travel & Expense callers.
 * Delegates all employee/manager lookups to EmployeeDirectoryService (Keka primary -> Graph fallback).
 */
export class KekaService {
  private directoryService: EmployeeDirectoryService;

  constructor(context: WebPartContext) {
    this.directoryService = EmployeeDirectoryService.fromContext(context);
  }

  public async getEmployeeProfile(email?: string): Promise<IKekaEmployee> {
    const profile = email
      ? await this.directoryService.getEmployeeProfile(email)
      : await this.directoryService.getCurrentUserProfile();

    return {
      id: profile.employeeId,
      employeeNumber: profile.employeeId,
      displayName: profile.displayName,
      email: profile.email,
      jobTitle: profile.designation,
      department: profile.department,
      businessUnit: profile.businessUnit,
      location: profile.location,
      reportingManager: profile.reportingManager
        ? {
            id: profile.reportingManager.employeeId,
            name: profile.reportingManager.name,
            email: profile.reportingManager.email
          }
        : undefined
    };
  }

  public async resolveManagerEmail(authorEmail?: string, managerName?: string): Promise<string> {
    if (managerName && managerName.indexOf('@') !== -1) {
      return managerName.trim().toLowerCase();
    }

    try {
      const profile = authorEmail
        ? await this.directoryService.getEmployeeProfile(authorEmail)
        : await this.directoryService.getCurrentUserProfile();
      if (profile.reportingManager && profile.reportingManager.email) {
        return profile.reportingManager.email.trim().toLowerCase();
      }
    } catch {
      // Fallback handled by EmployeeDirectoryService
    }

    return '';
  }
}
