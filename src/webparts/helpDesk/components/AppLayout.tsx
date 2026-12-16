import * as React from 'react';
import styles from './wireframe.module.scss';
import { IUserInfo } from '../services/AuthService';
import { UserRole } from '../services/RoleHelper';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService } from '../services/SPService';
import { ALL_DUMMY_ROLES, DummyRoleKey, getDummyRole, setDummyRole } from '../services/dummyAuth';

export interface IAppLayoutProps {
  user: IUserInfo;
  activeTab: string;
  onTabChange: (tab: string) => void;
  children: React.ReactNode;
  context: WebPartContext;
}

const getNavItemIcon = (item: string, isActive: boolean): React.ReactNode => {
  const strokeColor = isActive ? '#444ce7' : '#475569';
  switch (item) {
    case 'Dashboard':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <rect x="3" y="3" width="7" height="9"></rect>
          <rect x="14" y="3" width="7" height="5"></rect>
          <rect x="14" y="12" width="7" height="9"></rect>
          <rect x="3" y="16" width="7" height="5"></rect>
        </svg>
      );
    case 'Tickets / IT Support':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"></path>
          <line x1="4" y1="22" x2="4" y2="15"></line>
        </svg>
      );
    case 'Purchase Requests':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <circle cx="9" cy="21" r="1"></circle>
          <circle cx="20" cy="21" r="1"></circle>
          <path d="M1 1h4l2.68 13.39a2 2 0 0 0 2 1.61h9.72a2 2 0 0 0 2-1.61L23 6H6"></path>
        </svg>
      );
    case 'Travel':
    case 'Travel Requests':
    case 'My Travel Requests':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <path d="M22 2L11 13"></path>
          <path d="M22 2l-7 20-4-9-9-4 20-7z"></path>
        </svg>
      );
    case 'Expenses':
    case 'Expense Claims':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <rect x="2" y="4" width="20" height="16" rx="2"></rect>
          <line x1="2" y1="10" x2="22" y2="10"></line>
          <line x1="7" y1="15" x2="7.01" y2="15"></line>
          <line x1="11" y1="15" x2="13" y2="15"></line>
        </svg>
      );
    case 'Upload Quote':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
          <polyline points="17 8 12 3 7 8"></polyline>
          <line x1="12" y1="3" x2="12" y2="15"></line>
        </svg>
      );
    case 'Reports':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <line x1="18" y1="20" x2="18" y2="10"></line>
          <line x1="12" y1="20" x2="12" y2="4"></line>
          <line x1="6" y1="20" x2="6" y2="14"></line>
        </svg>
      );
    case 'Settings':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <circle cx="12" cy="12" r="3"></circle>
          <path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"></path>
        </svg>
      );
    case 'FAQs':
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <circle cx="12" cy="12" r="10"></circle>
          <path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"></path>
          <line x1="12" y1="17" x2="12.01" y2="17"></line>
        </svg>
      );
    default:
      return (
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke={strokeColor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
          <circle cx="12" cy="12" r="10"></circle>
          <line x1="12" y1="8" x2="12" y2="12"></line>
          <line x1="12" y1="16" x2="12.01" y2="16"></line>
        </svg>
      );
  }
};

export const AppLayout: React.FC<IAppLayoutProps> = ({ user, activeTab, onTabChange, children, context }) => {
  const [isSidebarCollapsed, setIsSidebarCollapsed] = React.useState<boolean>(true);
  const [isAvailable, setIsAvailable] = React.useState<boolean>(false);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [isUpdating, setIsUpdating] = React.useState<boolean>(false);
  const [showResumeModal, setShowResumeModal] = React.useState<boolean>(false);
  const wasAutoSetInactive = React.useRef<boolean>(false);

  interface IToast {
    message: string;
    type: 'success' | 'error';
    id: number;
  }
  const [toasts, setToasts] = React.useState<IToast[]>([]);

  const addToast = (message: string, type: 'success' | 'error'): void => {
    const id = Date.now();
    setToasts(prev => [...prev, { message, type, id }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4000);
  };

  React.useEffect(() => {
    if (user.role !== UserRole.ServiceDeskAgent) {
      setIsLoading(false);
      return;
    }

    const loadStatus = async (): Promise<void> => {
      try {
        const spService = new SPService(context);
        const active = await spService.getAgentAvailability();
        setIsAvailable(active);
      } catch (error) {
        console.error("Failed to load agent availability status:", error);
        addToast("Failed to load availability status from SharePoint.", "error");
      } finally {
        setIsLoading(false);
      }
    };
    loadStatus().catch(console.error);
  }, [context, user.role]);

  const lastActivityRef = React.useRef<number>(Date.now());

  React.useEffect(() => {
    if (user.role !== UserRole.ServiceDeskAgent) return;

    const handleActivity = (): void => {
      lastActivityRef.current = Date.now();
      if (wasAutoSetInactive.current) {
        wasAutoSetInactive.current = false;
        setShowResumeModal(true);
      }
    };

    // Listen to user interactions to reset the inactivity timer
    window.addEventListener('mousemove', handleActivity);
    window.addEventListener('keydown', handleActivity);
    window.addEventListener('click', handleActivity);
    window.addEventListener('scroll', handleActivity);

    // Periodically check if the user is inactive
    const interval = setInterval(async () => {
      const INACTIVITY_LIMIT = 2 * 60 * 60 * 1000;

      // If the user is currently available and has been inactive for >= 2 hours
      if (isAvailable && (Date.now() - lastActivityRef.current >= INACTIVITY_LIMIT)) {
        try {
          setIsAvailable(false);
          wasAutoSetInactive.current = true;
          setIsUpdating(true);
          const spService = new SPService(context);
          await spService.setAgentAvailability(false);
          addToast("Status updated: Set to Not Available due to inactivity.", "success");
        } catch (error) {
          console.error("Failed to automatically set agent inactive:", error);
        } finally {
          setIsUpdating(false);
        }
      }
    }, 10000); // Check every 10 seconds

    return () => {
      window.removeEventListener('mousemove', handleActivity);
      window.removeEventListener('keydown', handleActivity);
      window.removeEventListener('click', handleActivity);
      window.removeEventListener('scroll', handleActivity);
      clearInterval(interval);
    };
  }, [user.role, isAvailable, context]);

  const handleToggleChange = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    if (isUpdating) return;
    const newValue = e.target.checked;

    // Optimistically update the UI
    setIsAvailable(newValue);
    setIsUpdating(true);

    try {
      const spService = new SPService(context);
      await spService.setAgentAvailability(newValue);
      addToast(
        newValue ? "Status updated: Available for work." : "Status updated: Not Available.",
        "success"
      );
    } catch (error) {
      console.error("Failed to update agent availability status:", error);
      // Revert UI on failure
      setIsAvailable(!newValue);
      addToast((error as Error).message || "Failed to update availability status on SharePoint.", "error");
    } finally {
      setIsUpdating(false);
    }
  };

  const getNavItems = (): string[] => {
    const items = ['Dashboard', 'Tickets / IT Support'];

    // Travel Requests & End User My Travel Requests entry point are applicable for every role
    items.push('Travel Requests');
    items.push('My Travel Requests');
    items.push('Expense Claims');

    if (
      user.role !== UserRole.EndUser &&
      user.role !== UserRole.FinanceTeam &&
      user.role !== UserRole.TravelPerson &&
      user.role !== UserRole.ReportingManager &&
      user.role !== UserRole.HR &&
      user.role !== UserRole.ProjectManager
    ) {
      items.push('Purchase Requests');
    }

    if (user.role === UserRole.PurchaseAdmin) {
      items.push('Reports');
    }

    if (user.role === UserRole.PurchasePerson) {
      items.push('Upload Quote', 'Close Purchase');
    }

    if (user.role === UserRole.SuperAdmin) {
      items.push('Reports', 'Settings');
    }

    // FAQs always last
    items.push('FAQs');

    return items;
  };

  const navItems = getNavItems();

  return (
    <div className={styles.wireframeContainer}>
      {/* Toast Messages Portal */}
      {toasts.length > 0 && (
        <div className={styles.toastContainer}>
          {toasts.map(t => (
            <div key={t.id} className={`${styles.toast} ${t.type === 'success' ? styles.toastSuccess : styles.toastError}`}>
              <span>{t.type === 'success' ? '✅' : '❌'}</span>
              <span>{t.message}</span>
            </div>
          ))}
        </div>
      )}

      {/* Resume Availability Modal */}
      {showResumeModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          width: '100%',
          height: '100%',
          backgroundColor: 'rgba(15, 23, 42, 0.6)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 10000,
          backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '12px',
            border: '2px solid #0f172a',
            padding: '24px',
            width: '380px',
            boxShadow: '8px 8px 0px #0f172a',
            textAlign: 'center'
          }}>
            <div style={{ fontSize: '32px', marginBottom: '12px' }}>👋</div>
            <h3 style={{ fontSize: '18px', fontWeight: 700, color: '#0f172a', margin: '0 0 8px 0', fontFamily: 'Inter, sans-serif' }}>Welcome Back!</h3>
            <p style={{ fontSize: '14px', color: '#475569', margin: '0 0 20px 0', lineHeight: '1.5', fontFamily: 'Inter, sans-serif' }}>
              You were set to <strong>Not Available</strong> due to inactivity. Would you like to switch your status back to <strong>Available</strong>?
            </p>
            <div style={{ display: 'flex', gap: '12px', justifyContent: 'center' }}>
              <button
                onClick={async () => {
                  setShowResumeModal(false);
                  // Turn availability back on
                  setIsAvailable(true);
                  setIsUpdating(true);
                  try {
                    const spService = new SPService(context);
                    await spService.setAgentAvailability(true);
                    addToast("Status updated: Available for work.", "success");
                  } catch (error) {
                    console.error("Failed to set agent active on resume:", error);
                    setIsAvailable(false);
                    addToast("Failed to update status on SharePoint.", "error");
                  } finally {
                    setIsUpdating(false);
                  }
                }}
                style={{
                  flex: 1,
                  padding: '10px 16px',
                  backgroundColor: '#0f172a',
                  color: '#ffffff',
                  border: 'none',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontFamily: 'Inter, sans-serif',
                  transition: 'background-color 0.2s'
                }}
              >
                Set Available
              </button>
              <button
                onClick={() => setShowResumeModal(false)}
                style={{
                  flex: 1,
                  padding: '10px 16px',
                  backgroundColor: '#f1f5f9',
                  color: '#475569',
                  border: '1.5px solid #cbd5e1',
                  borderRadius: '6px',
                  fontSize: '13px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontFamily: 'Inter, sans-serif',
                  transition: 'background-color 0.2s'
                }}
              >
                Keep Offline
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Dev-only role override banner (stripped from --ship production builds) */}
      {typeof DEBUG !== 'undefined' && DEBUG && process.env.NODE_ENV !== 'production' && (() => {
        const devRoleLabel = getDummyRole();
        if (!devRoleLabel) return null;
        return (
          <div
            style={{
              backgroundColor: '#fef3c7',
              color: '#92400e',
              borderBottom: '1px solid #f59e0b',
              padding: '4px 16px',
              fontSize: '12px',
              fontWeight: 700,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between'
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
              <span>DEV ROLE: {devRoleLabel}</span>
              <select
                value={devRoleLabel}
                onChange={(e) => {
                  setDummyRole(e.target.value as DummyRoleKey);
                  window.location.reload();
                }}
                style={{
                  fontSize: '11px',
                  fontWeight: 600,
                  padding: '2px 6px',
                  borderRadius: '4px',
                  border: '1px solid #d97706',
                  backgroundColor: '#fffbeb',
                  color: '#92400e',
                  cursor: 'pointer'
                }}
              >
                {ALL_DUMMY_ROLES.map((r) => (
                  <option key={r} value={r}>{r}</option>
                ))}
              </select>
            </div>
            <span style={{ fontWeight: 500, fontSize: '11px' }}>
              UI override only — SharePoint REST calls use your real account
            </span>
          </div>
        );
      })()}

      {/* Top Navigation Bar */}
      <div className={styles.topNav}>
        <div>STC Helpdesk</div>
        <div className={styles.topNavRight}>
          {/* Availability Toggle for Service Desk Agents */}
          {user.role === UserRole.ServiceDeskAgent && (
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginRight: '10px' }}>
              {isLoading ? (
                <span style={{ fontSize: '11px', color: '#cbd5e1' }}>Loading...</span>
              ) : (
                <span
                  className={`${styles.availabilityText} ${isAvailable ? styles.available : styles.unavailable}`}
                  style={{ border: 'none', padding: '2px 6px', fontSize: '11px', lineHeight: 'normal' }}
                >
                  {isAvailable ? 'Available' : 'Not Available'}
                </span>
              )}
              <label className={styles.switch} style={{ transform: 'scale(0.8)', margin: 0 }}>
                <input
                  type="checkbox"
                  checked={isAvailable}
                  disabled={isLoading || isUpdating}
                  onChange={handleToggleChange}
                />
                <span className={styles.slider} />
              </label>
            </div>
          )}
          <div>👤 {user.displayName}</div>
        </div>
      </div>

      <div className={styles.mainLayout}>
        <style>{`
          .hamburger-button:hover {
            background-color: #f1f5f9;
          }
        `}</style>

        {/* Left Sidebar */}
        <div
          className={styles.sidebar}
          style={{
            width: isSidebarCollapsed ? '76px' : '260px',
            padding: isSidebarCollapsed ? '16px 12px' : '16px 16px',
            transition: 'width 0.3s cubic-bezier(0.4, 0, 0.2, 1), padding 0.3s ease',
            position: 'relative',
            overflowX: 'hidden'
          }}
        >
          {/* Hamburger Menu Toggle on Top (Simple and Aesthetic, No logos) */}
          <div style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: isSidebarCollapsed ? 'center' : 'flex-start',
            padding: isSidebarCollapsed ? '8px 0' : '8px 14px',
            marginBottom: '16px',
            width: '100%'
          }}>
            <button
              onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
              style={{
                background: 'none',
                border: 'none',
                cursor: 'pointer',
                padding: '6px',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                borderRadius: '6px',
                transition: 'background-color 0.2s ease',
              }}
              className="hamburger-button"
              title={isSidebarCollapsed ? "Expand Sidebar" : "Collapse Sidebar"}
            >
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#475569" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
                <line x1="3" y1="12" x2="21" y2="12"></line>
                <line x1="3" y1="6" x2="21" y2="6"></line>
                <line x1="3" y1="18" x2="21" y2="18"></line>
              </svg>
            </button>
          </div>

          <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', width: '100%' }}>
            {navItems.map(item => {
              const isActive = activeTab === item;
              const icon = getNavItemIcon(item, isActive);

              if (isSidebarCollapsed) {
                return (
                  <div
                    key={item}
                    className={`${styles.navItem} ${isActive ? styles.active : ''}`}
                    onClick={() => onTabChange(item)}
                    style={{
                      justifyContent: 'center',
                      padding: '10px 0',
                      borderRadius: '6px',
                      width: '40px',
                      height: '40px',
                      margin: '4px auto',
                      transition: 'all 0.2s ease'
                    }}
                  >
                    {icon}
                  </div>
                );
              }

              return (
                <div
                  key={item}
                  className={`${styles.navItem} ${isActive ? styles.active : ''}`}
                  onClick={() => onTabChange(item)}
                  style={{
                    padding: '10px 14px',
                    transition: 'all 0.2s ease'
                  }}
                >
                  {icon}
                  <span style={{ fontFamily: 'Inter, sans-serif' }}>{item}</span>
                </div>
              );
            })}
          </div>
        </div>

        {/* Main Content Area */}
        <div className={styles.contentArea}>
          {children}
        </div>
      </div>
    </div>
  );
};
