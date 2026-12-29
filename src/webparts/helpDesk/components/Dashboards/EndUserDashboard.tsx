import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { UserRole } from '../../services/RoleHelper';

export interface IEndUserDashboardProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate: (module: string) => void;
}

export const EndUserDashboard: React.FC<IEndUserDashboardProps> = ({ user, context, onNavigate }) => {

  return (
    <div>
      <h1 className={styles.pageHeader}>Welcome, {user.displayName}</h1>

      <h3>Quick Actions</h3>
      <div className={styles.grid}>
        <div className={styles.quickActionCard} onClick={() => onNavigate('Tickets / IT Support')}>
          <div className={styles.cardIcon}>🖥️</div>
          <h3>IT Support</h3>
          <p>Create new support tickets or view and reply to existing tickets</p>
        </div>
        <div className={styles.quickActionCard} onClick={() => onNavigate('Travel Requests')}>
          <div className={styles.cardIcon}>✈️</div>
          <h3>Travel</h3>
          <p>Submit and track domestic & international travel requests, approvals, and bookings</p>
        </div>
        {user.role !== UserRole.Unauthorized && (
          <div className={styles.quickActionCard} onClick={() => onNavigate('Expense Claims')}>
            <div className={styles.cardIcon}>💳</div>
            <h3>Expenses</h3>
            <p>
              {user.role === UserRole.ReportingManager
                ? 'Review team expense claims, preview bills, and approve or reject'
                : user.role === UserRole.TravelPerson
                ? 'Verify separate bills by expense type and raise on-behalf claims'
                : 'Submit and track travel expense claims, receipts, and approvals'}
            </p>
          </div>
        )}
        {user.role !== UserRole.EndUser &&
          user.role !== UserRole.FinanceTeam &&
          user.role !== UserRole.TravelPerson &&
          user.role !== UserRole.ReportingManager &&
          user.role !== UserRole.HR &&
          user.role !== UserRole.ProjectManager && (
          <div className={styles.quickActionCard} onClick={() => onNavigate('Purchase Requests')}>
            <div className={styles.cardIcon}>🛒</div>
            <h3>Purchase Request</h3>
            <p>Submit or track hardware, software, and peripheral purchases</p>
          </div>
        )}
      </div>
    </div>
  );
};
