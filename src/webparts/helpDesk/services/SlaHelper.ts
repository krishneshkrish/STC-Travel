import { ISLADetail } from './SPService';

export interface ITicketSlaInput {
  status: string;
  priority?: string;
  responseDueTime?: string;
  resolutionDueTime?: string;
  actualResponseMinute?: string | number;
  actualResolutionMinutes?: string | number;
  created: string | Date;
  rawCreated?: string;
  rawModified?: string;
}

export interface ISlaEvaluation {
  responseTargetMins: number | null;
  resolutionTargetMins: number | null;
  responseBreached: boolean;
  resolutionBreached: boolean;
  isSlaBreached: boolean;
  hasSla: boolean;
}

export class SlaHelper {
  public static evaluateTicketSla(ticket: ITicketSlaInput, slas: ISLADetail[]): ISlaEvaluation {
    let responseBreached = false;
    let resolutionBreached = false;
    let hasResponseTarget = false;
    let hasResolutionTarget = false;

    // 1. Get Response Target Minutes
    let responseTargetMins: number | null = null;
    if (ticket.responseDueTime) {
      const mins = parseInt(ticket.responseDueTime, 10);
      if (!isNaN(mins)) {
        responseTargetMins = mins;
      }
    } else {
      const severity = ticket.priority || 'Medium';
      const filtered = slas.filter(s => s.Priority && s.Priority.toLowerCase().trim() === severity.toLowerCase().trim());
      if (filtered.length > 0) {
        responseTargetMins = parseInt(filtered[0].ResponseTime, 10) || 0;
      }
    }
    if (responseTargetMins !== null) {
      hasResponseTarget = true;
    }

    // 2. Get Resolution Target Minutes
    let resolutionTargetMins: number | null = null;
    if (ticket.resolutionDueTime) {
      const mins = parseInt(ticket.resolutionDueTime, 10);
      if (!isNaN(mins)) {
        resolutionTargetMins = mins;
      }
    } else {
      const severity = ticket.priority || 'Medium';
      const filtered = slas.filter(s => s.Priority && s.Priority.toLowerCase().trim() === severity.toLowerCase().trim());
      if (filtered.length > 0) {
        resolutionTargetMins = parseInt(filtered[0].ResolutionTime, 10) || 0;
      }
    }
    if (resolutionTargetMins !== null) {
      hasResolutionTarget = true;
    }

    const createdDate = ticket.rawCreated 
      ? new Date(ticket.rawCreated) 
      : (ticket.created 
          ? new Date(ticket.created as any) 
          : new Date());

    // 3. Evaluate Response SLA Breach
    if (hasResponseTarget && responseTargetMins !== null) {
      if (ticket.actualResponseMinute !== undefined && ticket.actualResponseMinute !== null && ticket.actualResponseMinute !== '') {
        responseBreached = Number(ticket.actualResponseMinute) > responseTargetMins;
      } else {
        const isResponded = ['In Progress', 'Pending', 'Resolved', 'Closed'].indexOf(ticket.status) !== -1;
        if (isResponded) {
          // Estimate response date using rawModified (when the agent updated status from Assigned)
          const responseDate = ticket.rawModified ? new Date(ticket.rawModified) : new Date();
          const elapsed = (responseDate.getTime() - createdDate.getTime()) / (60 * 1000);
          responseBreached = elapsed > responseTargetMins;
        } else {
          // Ticket is still New or Assigned, compare current time
          const elapsed = (new Date().getTime() - createdDate.getTime()) / (60 * 1000);
          responseBreached = elapsed > responseTargetMins;
        }
      }
    }

    // 4. Evaluate Resolution SLA Breach
    if (hasResolutionTarget && resolutionTargetMins !== null) {
      if (ticket.actualResolutionMinutes !== undefined && ticket.actualResolutionMinutes !== null && ticket.actualResolutionMinutes !== '') {
        resolutionBreached = Number(ticket.actualResolutionMinutes) > resolutionTargetMins;
      } else {
        const isResolved = ['Resolved', 'Closed'].indexOf(ticket.status) !== -1;
        if (isResolved) {
          // Estimate resolution date using rawModified
          const resolutionDate = ticket.rawModified ? new Date(ticket.rawModified) : new Date();
          const elapsed = (resolutionDate.getTime() - createdDate.getTime()) / (60 * 1000);
          resolutionBreached = elapsed > resolutionTargetMins;
        } else {
          // Ticket is New, Assigned, In Progress or Pending
          // Only evaluate active resolution SLA if status is In Progress or Pending
          if (ticket.status === 'In Progress' || ticket.status === 'Pending') {
            const elapsed = (new Date().getTime() - createdDate.getTime()) / (60 * 1000);
            resolutionBreached = elapsed > resolutionTargetMins;
          }
        }
      }
    }

    return {
      responseTargetMins,
      resolutionTargetMins,
      responseBreached,
      resolutionBreached,
      isSlaBreached: responseBreached || resolutionBreached,
      hasSla: hasResponseTarget || hasResolutionTarget
    };
  }
}
