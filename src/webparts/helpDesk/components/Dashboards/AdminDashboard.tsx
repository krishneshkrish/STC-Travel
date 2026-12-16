import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService } from '../../services/SPService';
import { ITicket, mapSharePointTicket } from '../Modules/TicketsModule';

export interface IAdminDashboardProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (module: string) => void;
}

export const AdminDashboard: React.FC<IAdminDashboardProps> = ({ user, context, onNavigate }) => {
  const [tickets, setTickets] = React.useState<ITicket[]>([]);
  const [totalStoredTickets, setTotalStoredTickets] = React.useState<number | null>(null);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  React.useEffect(() => {
    const loadDashboardData = async (): Promise<void> => {
      try {
        const spService = new SPService(context);
        const [rawTickets, totalCount] = await Promise.all([
          spService.getUserTickets(),
          spService.getTicketsTotalCount()
        ]);
        const mapped = rawTickets.map(mapSharePointTicket);
        setTickets(mapped);
        if (typeof totalCount === 'number' && totalCount > 0) {
          setTotalStoredTickets(totalCount);
        }
      } catch (err) {
        console.error("Failed to load admin dashboard data:", err);
      } finally {
        setIsLoading(false);
      }
    };

    loadDashboardData().catch(err => console.error("Unhandled promise rejection in admin dashboard:", err));
  }, [context]);

  // General Metrics calculations
  const totalTickets = totalStoredTickets !== null && totalStoredTickets > 0 ? totalStoredTickets : tickets.length;
  const assignedTicketsCount = tickets.filter(t => t.status === 'Assigned').length;
  const resolvedTicketsCount = tickets.filter(t => t.status === 'Resolved' || t.status === 'Closed').length;
  const openTicketsCount = tickets.filter(t => ['New', 'Assigned', 'In Progress', 'Pending'].indexOf(t.status) !== -1).length;
  const criticalTicketsCount = tickets.filter(t => t.priority === 'Critical' || t.priority === 'High').length;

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
        <p style={{ marginTop: '12px', color: '#64748b', fontSize: '14px', fontWeight: 500 }}>Loading dashboard analytics...</p>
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
        <h1>Super Admin Dashboard</h1>
        <p>Welcome back, {user.displayName}. Access organization-wide metrics and monitor support system status.</p>
      </div>

      {/* Quick Actions */}
      {onNavigate && (
        <div style={{ marginBottom: '28px' }}>
          <h3 style={{ fontSize: '15px', fontWeight: 600, color: '#334155', margin: '0 0 12px 0' }}>Quick Actions</h3>
          <div className={styles.grid}>
            <div className={styles.quickActionCard} onClick={() => onNavigate('Tickets / IT Support')}>
              <div className={styles.cardIcon}>🖥️</div>
              <h3>IT Support</h3>
              <p>Manage and review organization support tickets</p>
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
            <div className={styles.quickActionCard} onClick={() => onNavigate('Purchase Requests')}>
              <div className={styles.cardIcon}>🛒</div>
              <h3>Purchase Request</h3>
              <p>Manage purchase requests and procurement workflows</p>
            </div>
          </div>
        </div>
      )}

      {/* SECTION 2: IT SUPPORT TICKETS */}
      <div style={{ marginBottom: '35px' }}>
        <h3 className={styles.sectionTitle} style={{ borderBottom: '2.5px solid #fee2e2', paddingBottom: '8px', marginBottom: '16px' }}>
          🎫 IT SUPPORT & HELP DESK <span className={styles.pillBadge} style={{ backgroundColor: '#ef4444', color: '#fff' }}>TICKET OVERVIEW</span>
        </h3>
        <div className={styles.grid}>
          <div className={styles.card} style={{ borderLeft: '5px solid #0f172a' }}>
            <h3>Total Tickets</h3>
            <div className={styles.value}>{totalTickets}</div>
            <p>Tickets logged to date</p>
          </div>
          <div className={styles.card} style={{ borderLeft: '5px solid #3b82f6' }}>
            <h3>Assigned Tickets</h3>
            <div className={styles.value} style={{ color: '#3b82f6' }}>{assignedTicketsCount}</div>
            <p>Assigned to support agents</p>
          </div>
          <div className={styles.card} style={{ borderLeft: '5px solid #22c55e' }}>
            <h3>Resolved Tickets</h3>
            <div className={styles.value} style={{ color: '#22c55e' }}>{resolvedTicketsCount}</div>
            <p>Closed successfully</p>
          </div>
          <div className={styles.card} style={{ borderLeft: '5px solid #f97316' }}>
            <h3>Active Queue</h3>
            <div className={styles.value} style={{ color: '#f97316' }}>{openTicketsCount}</div>
            <p>Awaiting agent resolution</p>
          </div>
          <div className={styles.card} style={{ borderLeft: '5px solid #b91c1c' }}>
            <h3>Critical / High Priority</h3>
            <div className={styles.value} style={{ color: '#b91c1c' }}>{criticalTicketsCount}</div>
            <p>Requires immediate attention</p>
          </div>
        </div>
      </div>
    </div>
  );
};
