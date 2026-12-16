import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService, ISLADetail } from '../../services/SPService';
import { ITicket, mapSharePointTicket } from '../Modules/TicketsModule';

import { SlaHelper } from '../../services/SlaHelper';

export interface IAgentDashboardProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (module: string) => void;
}

export const AgentDashboard: React.FC<IAgentDashboardProps> = ({ user, context, onNavigate }) => {
  const [tickets, setTickets] = React.useState<ITicket[]>([]);
  const [slaDetails, setSlaDetails] = React.useState<ISLADetail[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  React.useEffect(() => {
    const loadDashboardData = async (): Promise<void> => {
      try {
        const spService = new SPService(context);
        
        // 1. Fetch SLA details
        const slas = await spService.getSLADetails();
        setSlaDetails(slas);

        // 2. Fetch all tickets
        const raw = await spService.getUserTickets();
        const mapped = raw.map(mapSharePointTicket);
        setTickets(mapped);
      } catch (err) {
        console.error("Failed to load dashboard data:", err);
      } finally {
        setIsLoading(false);
      }
    };

    loadDashboardData().catch(err => console.error("Unhandled promise rejection in dashboard:", err));
  }, [context]);

  // Compute stats
  const myTickets = tickets.filter(t => t.assignedAgentEmail && t.assignedAgentEmail.toLowerCase() === user.email.toLowerCase());
  
  const totalAssigned = myTickets.length;
  
  const resolvedCount = myTickets.filter(t => t.status === 'Resolved' || t.status === 'Closed').length;
  
  const pendingCount = myTickets.filter(t => ['New', 'Assigned', 'In Progress', 'Pending'].indexOf(t.status) !== -1).length;

  let performanceScore = 0;
  const mySlaTickets = myTickets.filter(t => {
    const evalData = SlaHelper.evaluateTicketSla(t, slaDetails);
    return evalData.hasSla;
  });
  const totalMySlaTickets = mySlaTickets.length;
  if (totalMySlaTickets > 0) {
    const metCount = mySlaTickets.filter(t => {
      const evalData = SlaHelper.evaluateTicketSla(t, slaDetails);
      return !evalData.isSlaBreached;
    }).length;
    performanceScore = Math.round((metCount / totalMySlaTickets) * 100);
  } else {
    performanceScore = 100;
  }

  if (isLoading) {
    return (
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', minHeight: '300px' }}>
        <div style={{
          width: '40px',
          height: '40px',
          border: '3px solid #e2e8f0',
          borderTop: '3px solid #2563eb',
          borderRadius: '50%',
          animation: 'spin 1s linear infinite'
        }} />
        <p style={{ marginTop: '12px', color: '#64748b', fontSize: '14px', fontWeight: 500 }}>Loading dashboard statistics...</p>
        <style>{`
          @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
          }
        `}</style>
      </div>
    );
  }

  return (
    <div>
      {/* Welcome Hero Card */}
      <div className={styles.welcomeCard}>
        <h1>Agent Dashboard</h1>
        <p>Welcome back, {user.displayName}. View and resolve your assigned IT support tickets and monitor SLA compliance.</p>
      </div>
      
      {/* Quick Actions */}
      {onNavigate && (
        <div style={{ marginBottom: '28px' }}>
          <h3 style={{ fontSize: '15px', fontWeight: 600, color: '#334155', margin: '0 0 12px 0' }}>Quick Actions</h3>
          <div className={styles.grid}>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Tickets / IT Support')}>
              <div className={styles.cardIcon}>🖥️</div>
              <h3>IT Support</h3>
              <p>View and resolve assigned support tickets</p>
            </div>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Travel Requests')}>
              <div className={styles.cardIcon}>✈️</div>
              <h3>Travel</h3>
              <p>Submit and track domestic & international travel requests, approvals, and bookings</p>
            </div>
            <div className={styles.quickActionCard} onClick={() => onNavigate('My Travel Requests')}>
              <div className={styles.cardIcon}>🧳</div>
              <h3>My Travel Requests</h3>
              <p>Raise and manage your own personal travel requests as an End User</p>
            </div>
          </div>
        </div>
      )}
      
      <h3 className={styles.sectionTitle}>
        My Assigned Ticket Metrics <span className={styles.pillBadge}>ACTIVE QUEUE</span>
      </h3>
      <div className={styles.grid}>
        <div className={styles.card}>
          <h3>ASSIGNED TICKETS</h3>
          <div className={styles.value}>{totalAssigned}</div>
          <p>Total in your queue</p>
        </div>
        <div className={styles.card}>
          <h3>RESOLVED TICKETS</h3>
          <div className={styles.value} style={{ color: '#22c55e' }}>{resolvedCount}</div>
          <p>Closed successfully</p>
        </div>
        <div className={styles.card}>
          <h3>PENDING TICKETS</h3>
          <div className={styles.value} style={{ color: '#f97316' }}>{pendingCount}</div>
          <p>Awaiting resolution</p>
        </div>
        <div className={styles.card}>
          <h3>PERFORMANCE SCORE</h3>
          <div className={styles.value} style={{ color: '#2563eb' }}>{performanceScore}%</div>
          <p>SLA compliance rate</p>
        </div>
      </div>
    </div>
  );
};
