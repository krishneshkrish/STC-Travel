import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService, ITicketSubmitData, ICategory, ISubCategory, ISeverityLevel, ISLADetail } from '../../services/SPService';

export interface ITicket {
  id: string;
  ticketIdDisplay: string;
  title: string;
  description: string;
  category: string;
  subcategory: string;
  status: string;
  priority: string;
  created: string;
  updated: string;
  attachmentUrl?: string;
  requesterName?: string;
  requesterEmail?: string;
  assignedAgentName?: string;
  assignedAgentEmail?: string;
  responseDueTime?: string;
  resolutionDueTime?: string;
  responseTimeRemaining?: string;
  resolutionTimeRemaining?: string;
  rawCreated?: string;
  rawModified?: string;
  actualResponseMinute?: number;
  actualResolutionMinutes?: number;
  requesterDepartment?: string;
  requesterLocation?: string;
}

const stripHtml = (html: string): string => {
  if (!html) return '';
  const tmp = document.createElement('div');
  tmp.innerHTML = html;
  return tmp.textContent || tmp.innerText || '';
};

// eslint-disable-next-line @typescript-eslint/no-explicit-any
export const mapSharePointTicket = (t: any): ITicket => {
  const createdDate = new Date(t.Created);
  const modifiedDate = new Date(t.Modified);
  const rawDescription = t.Description || '';

  return {
    id: String(t.Id),
    ticketIdDisplay: t.TicketID || ('Ticket#' + t.Id),
    title: t.Title || '',
    description: rawDescription ? stripHtml(rawDescription) : '',
    category: t.Category || '',
    subcategory: t.Subcategory || '',
    status: t.Status || '',
    priority: t.Severity || '',
    created: createdDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
    updated: modifiedDate.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }),
    attachmentUrl: t._attachmentUrl,
    requesterName: t.Author ? t.Author.Title : '',
    requesterEmail: t.Author ? t.Author.EMail : '',
    requesterDepartment: t.Author ? t.Author.Department : '',
    requesterLocation: t.Author ? t.Author.Office : '',
    assignedAgentName: t.AssignedAgent ? t.AssignedAgent.Title : '',
    assignedAgentEmail: t.AssignedAgent ? t.AssignedAgent.EMail : '',
    responseDueTime: t.ResponseDueTime,
    resolutionDueTime: t.ResolutionDueTime,
    responseTimeRemaining: t.ResponseTimeRemaining,
    resolutionTimeRemaining: t.ResolutionTimeRemaining,
    rawCreated: t.Created,
    rawModified: t.Modified,
    actualResponseMinute: t.ActualResponseMinute !== undefined && t.ActualResponseMinute !== null ? Number(t.ActualResponseMinute) : undefined,
    actualResolutionMinutes: t.ActualResolutionMinutes !== undefined && t.ActualResolutionMinutes !== null ? Number(t.ActualResolutionMinutes) : undefined
  };
};

export const SLATimer: React.FC<{
  ticket: ITicket;
  slaDetails: ISLADetail[];
  status: string;
  transactions?: any[];
}> = ({ ticket, slaDetails, status, transactions = [] }) => {
  const [timeLeft, setTimeLeft] = React.useState<number | null>(null);
  const [isBreached, setIsBreached] = React.useState<boolean>(false);

  React.useEffect(() => {
    let dueDate: Date | null = null;
    
    // Resolve start date considering reassignment
    let startDate = ticket.rawCreated ? new Date(ticket.rawCreated) : new Date(ticket.created);
    if (transactions && transactions.length > 0) {
      const reassignTxs = transactions.filter(tx => 
        tx.Status === 'Reassign' || 
        tx.Status === 'Reassigned' ||
        (tx.Commands && tx.Commands.toLowerCase().indexOf('reassigned') !== -1)
      );
      if (reassignTxs.length > 0) {
        const sortedReassign = [...reassignTxs].sort((a, b) => {
          const dateA = new Date(a.Modified_x0020_on || a.Created || a.Modified || a.Modifiedon || 0).getTime();
          const dateB = new Date(b.Modified_x0020_on || b.Created || b.Modified || b.Modifiedon || 0).getTime();
          return dateB - dateA;
        });
        const latestTx = sortedReassign[0];
        const dateVal = new Date(latestTx.Modified_x0020_on || latestTx.Created || latestTx.Modified || latestTx.Modifiedon || 0);
        if (!isNaN(dateVal.getTime())) {
          startDate = dateVal;
        }
      }
    }

    // Check if SharePoint gave us direct due dates
    if (status === 'Assigned' && ticket.responseDueTime) {
      const mins = parseInt(ticket.responseDueTime, 10);
      if (!isNaN(mins)) {
        dueDate = new Date(startDate.getTime() + mins * 60 * 1000);
      } else {
        dueDate = new Date(ticket.responseDueTime);
      }
    } else if (status === 'In Progress' && ticket.resolutionDueTime) {
      const mins = parseInt(ticket.resolutionDueTime, 10);
      if (!isNaN(mins)) {
        dueDate = new Date(startDate.getTime() + mins * 60 * 1000);
      } else {
        dueDate = new Date(ticket.resolutionDueTime);
      }
    } else {
      // Fallback calculation using SLA list and Severity/Priority
      const severity = ticket.priority || 'Medium';
      const filteredSla = slaDetails.filter((s: ISLADetail) => s.Priority && s.Priority.toLowerCase().trim() === severity.toLowerCase().trim());
      const sla = filteredSla.length > 0 ? filteredSla[0] : undefined;
      
      if (sla) {
        if (status === 'Assigned') {
          const mins = parseInt(sla.ResponseTime, 10) || 0;
          dueDate = new Date(startDate.getTime() + mins * 60 * 1000);
        } else if (status === 'In Progress') {
          const mins = parseInt(sla.ResolutionTime, 10) || 0;
          dueDate = new Date(startDate.getTime() + mins * 60 * 1000);
        }
      }
    }

    if (!dueDate || isNaN(dueDate.getTime())) {
      setTimeLeft(null);
      return;
    }

    const targetDueTime = dueDate.getTime();
    const updateTimer = () => {
      const now = new Date().getTime();
      const diff = targetDueTime - now;
      if (diff <= 0) {
        if (status === 'Assigned' || status === 'In Progress') {
          setTimeLeft(0);
          setIsBreached(false);
        } else {
          setTimeLeft(Math.abs(diff));
          setIsBreached(true);
        }
      } else {
        setTimeLeft(diff);
        setIsBreached(false);
      }
    };

    updateTimer();
    const interval = setInterval(updateTimer, 1000);
    return () => clearInterval(interval);
  }, [ticket, slaDetails, status, transactions]);

  if (timeLeft === null) {
    return <span style={{ color: '#64748b', fontWeight: 500 }}>No SLA target set</span>;
  }

  const totalSeconds = Math.floor(timeLeft / 1000);
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);
  const seconds = totalSeconds % 60;

  const pad = (num: number): string => {
    const s = String(num);
    return s.length < 2 ? '0' + s : s;
  };
  const timeString = `${pad(hours)}:${pad(minutes)}:${pad(seconds)}`;

  if (isBreached) {
    return (
      <span style={{ color: '#ef4444', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
        🔴 Breached by {timeString}
      </span>
    );
  }

  return (
    <span style={{ color: '#16a34a', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
      🟢 {timeString}
    </span>
  );
};

export interface ITicketsModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

export const TicketsModule: React.FC<ITicketsModuleProps> = ({ user, context }) => {
  const [viewState, setViewState] = React.useState<'list' | 'create' | 'detail' | 'edit'>('list');
  const [selectedTicket, setSelectedTicket] = React.useState<ITicket | null>(null);

  const [agentStatus, setAgentStatus] = React.useState<string>('');
  const [isUpdatingAgentTicket, setIsUpdatingAgentTicket] = React.useState<boolean>(false);

  // Data states
  const [tickets, setTickets] = React.useState<ITicket[]>([]);
  const [totalStoredTickets, setTotalStoredTickets] = React.useState<number | null>(null);
  const [isLoadingTickets, setIsLoadingTickets] = React.useState<boolean>(true);
  const [transactions, setTransactions] = React.useState<any[]>([]);
  const [isLoadingTransactions, setIsLoadingTransactions] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isSubmittingComment, setIsSubmittingComment] = React.useState<boolean>(false);

  // Agent Assignment states
  const [availableAgents, setAvailableAgents] = React.useState<Array<{ Id: number; Email: string; DisplayName: string }>>([]);
  const [isReassigning, setIsReassigning] = React.useState<boolean>(false);


  // Filter and Search states
  const [searchQuery, setSearchQuery] = React.useState('');
  const [statusFilter, setStatusFilter] = React.useState('All');
  const [categoryFilter, setCategoryFilter] = React.useState('All');
  const [priorityFilter, setPriorityFilter] = React.useState('All');
  const [sortOrder, setSortOrder] = React.useState('Newest');
  const [agentFilterTab, setAgentFilterTab] = React.useState<'assigned' | 'my-tickets'>('assigned');
  const [adminFilterTab, setAdminFilterTab] = React.useState<'all' | 'my-tickets'>('all');

  // Create Form states
  const [createCategory, setCreateCategory] = React.useState('');
  const [createSubCategory, setCreateSubCategory] = React.useState('');
  const [createTitle, setCreateTitle] = React.useState('');
  const [createDescription, setCreateDescription] = React.useState('');
  const [createSeverity, setCreateSeverity] = React.useState('Medium');
  const [createFile, setCreateFile] = React.useState<File | null>(null);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [submitError, setSubmitError] = React.useState<string | null>(null);

  // Dynamic categories and subcategories from SharePoint Lists
  const [categories, setCategories] = React.useState<ICategory[]>([]);
  const [subCategories, setSubCategories] = React.useState<ISubCategory[]>([]);
  const [severityLevels, setSeverityLevels] = React.useState<ISeverityLevel[]>([]);
  const [slaDetails, setSlaDetails] = React.useState<ISLADetail[]>([]);
  const [statusChoices, setStatusChoices] = React.useState<string[]>(['New', 'Assigned', 'In Progress', 'Pending', 'Resolved', 'Closed']);
  const [isLoadingCats, setIsLoadingCats] = React.useState<boolean>(false);

  React.useEffect(() => {
    const fetchCats = async (): Promise<void> => {
      setIsLoadingCats(true);
      try {
        const spService = new SPService(context);
        const [cats, subs, sevs, slas, statuses] = await Promise.all([
          spService.getCategories(),
          spService.getSubCategories(),
          spService.getSeverityLevels(),
          spService.getSLADetails(),
          spService.getTicketStatusChoices()
        ]);
        setCategories(cats);
        setSubCategories(subs);
        setSeverityLevels(sevs);
        setSlaDetails(slas);
        setStatusChoices(statuses);
        if (sevs.length > 0) {
          const mediumSevs = sevs.filter(s => s.Title.toLowerCase().indexOf('medium') !== -1);
          const match = mediumSevs.length > 0 ? mediumSevs[0] : sevs[0];
          setCreateSeverity(match.Title);
        }
      } catch (err) {
        console.error("Error loading ticket categories/subcategories/severities/slas/statuses:", err);
      } finally {
        setIsLoadingCats(false);
      }
    };
    fetchCats().catch(console.error);
  }, [context]);

  React.useEffect(() => {
    if (user.role === UserRole.SuperAdmin) {
      const fetchAgents = async (): Promise<void> => {
        try {
          const spService = new SPService(context);
          const agents = await spService.getQueueAgents();
          setAvailableAgents(agents);
        } catch (err) {
          console.error("Failed to load queue agents for dropdown:", err);
        }
      };
      fetchAgents().catch(console.error);
    }
  }, [context, user]);

  const categoryMap = React.useMemo(() => {
    const map: { [key: string]: string[] } = {};
    categories.forEach(cat => {
      map[cat.Title] = subCategories
        .filter(sub => sub.CategoryId === cat.Id)
        .map(sub => sub.Title);
    });
    return map;
  }, [categories, subCategories]);

  React.useEffect(() => {
    let active = true;
    const fetchTickets = async (showLoading: boolean): Promise<void> => {
      if (showLoading) setIsLoadingTickets(true);
      try {
        const spService = new SPService(context);
        const [spTickets, totalCount] = await Promise.all([
          spService.getUserTickets(
            user.role === UserRole.EndUser || user.role === UserRole.PurchaseRequester || user.role === UserRole.PurchaseAdmin || user.role === UserRole.PurchasePerson ? user.email : undefined
          ),
          spService.getTicketsTotalCount()
        ]);

        if (!active) return;
        const mappedTickets: ITicket[] = spTickets.map(mapSharePointTicket);

        setTickets(mappedTickets);
        if (typeof totalCount === 'number' && totalCount > 0) {
          setTotalStoredTickets(totalCount);
        }

        // Keep selectedTicket updated with latest fields if one is currently opened
        setSelectedTicket(prevSelected => {
          if (!prevSelected) return null;
          const updated = mappedTickets.filter(t => t.id === prevSelected.id)[0];
          return updated ? updated : prevSelected;
        });

        console.log('📊 Ticket Counts updated:', mappedTickets.length);
      } catch (error) {
        console.error("Error fetching tickets:", error);
      } finally {
        if (showLoading && active) setIsLoadingTickets(false);
      }
    };

    // Initial fetch
    fetchTickets(true).catch(console.error);

    // Setup periodic polling interval (every 10 seconds)
    const intervalId = setInterval(() => {
      fetchTickets(false).catch(console.error);
    }, 10000);

    return () => {
      active = false;
      clearInterval(intervalId);
    };
  }, [context, user]);

  React.useEffect(() => {
    if (selectedTicket) {
      setIsLoadingTransactions(true);
      const spService = new SPService(context);
      const queryId = selectedTicket.id;
      (spService as any).getTicketTransactions(queryId)
        .then((txs: any[]) => {
          const sorted = txs.sort((a, b) => {
            const dateA = new Date(a.Modified_x0020_on || a.Created || a.Modified || 0).getTime();
            const dateB = new Date(b.Modified_x0020_on || b.Created || b.Modified || 0).getTime();
            return dateA - dateB;
          });
          setTransactions(sorted);
          setIsLoadingTransactions(false);
        })
        .catch((err: any) => {
          console.error("Error fetching transactions:", err);
          setIsLoadingTransactions(false);
        });
    } else {
      setTransactions([]);
    }
  }, [selectedTicket, context]);

  const baseRoleTickets = React.useMemo(() => {
    let result = [...tickets];
    if (user.role === UserRole.SuperAdmin) {
      if (adminFilterTab === 'my-tickets') {
        result = result.filter(t => t.requesterEmail && t.requesterEmail.toLowerCase() === user.email.toLowerCase());
      }
    } else if (user.role === UserRole.ServiceDeskAgent) {
      if (agentFilterTab === 'assigned') {
        result = result.filter(t => t.assignedAgentEmail && t.assignedAgentEmail.toLowerCase() === user.email.toLowerCase());
      } else if (agentFilterTab === 'my-tickets') {
        result = result.filter(t => t.requesterEmail && t.requesterEmail.toLowerCase() === user.email.toLowerCase());
      }
    } else if (user.role === UserRole.EndUser || user.role === UserRole.PurchaseRequester || user.role === UserRole.PurchaseAdmin || user.role === UserRole.PurchasePerson) {
      result = result.filter(t => t.requesterEmail && t.requesterEmail.toLowerCase() === user.email.toLowerCase());
    }
    return result;
  }, [tickets, user, agentFilterTab, adminFilterTab]);

  const filteredTickets = React.useMemo(() => {
    let result = [...baseRoleTickets];
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase();
      result = result.filter(t => t.id.toLowerCase().indexOf(q) !== -1 || t.title.toLowerCase().indexOf(q) !== -1);
    }
    if (statusFilter !== 'All') result = result.filter(t => t.status === statusFilter);
    if (categoryFilter !== 'All') result = result.filter(t => t.category === categoryFilter);
    if (priorityFilter !== 'All') result = result.filter(t => t.priority === priorityFilter);
    if (sortOrder === 'Newest') result = [...result].sort((a, b) => new Date(b.created).getTime() - new Date(a.created).getTime());
    else if (sortOrder === 'Oldest') result = [...result].sort((a, b) => new Date(a.created).getTime() - new Date(b.created).getTime());
    return result;
  }, [baseRoleTickets, searchQuery, statusFilter, categoryFilter, priorityFilter, sortOrder]);



  const handleCreateClick = (): void => {
    setViewState('create');
  };

  const handleViewClick = (ticket: ITicket): void => {
    setSelectedTicket(ticket);
    setAgentStatus(ticket.status);
    setViewState('detail');
  };

  const isTicketEditable = (ticket: ITicket | null): boolean => {
    if (!ticket) return false;
    if (!user.email || !ticket.requesterEmail || user.email.toLowerCase().trim() !== ticket.requesterEmail.toLowerCase().trim()) {
      return false;
    }
    const statusLower = (ticket.status || '').toLowerCase().trim();
    return statusLower === 'new' || statusLower === 'assigned';
  };

  const handleEditClick = (): void => {
    if (isTicketEditable(selectedTicket)) {
      setCreateTitle(selectedTicket!.title);
      setCreateDescription(selectedTicket!.description);
      setCreateCategory(selectedTicket!.category);
      setCreateSubCategory(selectedTicket!.subcategory);
      setCreateSeverity(selectedTicket!.priority);
      setCreateFile(null); // Optional new file
      setViewState('edit');
    }
  };

  const handleUpdateTicket = async (): Promise<void> => {
    setSubmitError(null);

    // Validation
    if (!createTitle || !createDescription || !createCategory || !createSubCategory || !createSeverity) {
      setSubmitError('Please fill out all mandatory fields.');
      return;
    }

    if (!selectedTicket || !isTicketEditable(selectedTicket)) {
      setSubmitError('You are not authorized to edit this ticket, or it is no longer in an editable status.');
      return;
    }

    setIsSubmitting(true);
    try {
      const spService = new SPService(context);
      const ticketData: ITicketSubmitData = {
        Title: createTitle,
        Description: createDescription,
        Category: createCategory,
        Subcategory: createSubCategory,
        Severity: createSeverity
      };

      await (spService as any).updateTicket(Number(selectedTicket.id), ticketData, createFile || undefined);
      await spService.logUserAction(`Updated ticket: ${createTitle} (ID: ${selectedTicket.ticketIdDisplay || selectedTicket.id})`);


      // Reset form and go back
      setCreateTitle('');
      setCreateDescription('');
      setCreateCategory('');
      setCreateSubCategory('');
      const mediumSevs = severityLevels.filter(s => s.Title.toLowerCase().indexOf('medium') !== -1);
      const defaultSev = mediumSevs.length > 0 ? mediumSevs[0] : severityLevels[0];
      setCreateSeverity(defaultSev ? defaultSev.Title : '');
      setCreateFile(null);

      // Refresh list
      const spTickets = await spService.getUserTickets(
        user.role === UserRole.EndUser || user.role === UserRole.PurchaseRequester || user.role === UserRole.PurchaseAdmin || user.role === UserRole.PurchasePerson ? user.email : undefined
      );
      const mappedTickets: ITicket[] = spTickets.map(mapSharePointTicket);

      setTickets(mappedTickets);
      setViewState('list');
      setSelectedTicket(null);
      alert('Ticket successfully updated!');
    } catch (error) {
      setSubmitError((error as Error).message || 'An error occurred while updating the ticket.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const resetTicketForm = (): void => {
    setCreateTitle('');
    setCreateDescription('');
    setCreateCategory('');
    setCreateSubCategory('');
    setCreateSeverity('Medium');
    setCreateFile(null);
    setSubmitError(null);
  };

  const handleBack = (): void => {
    resetTicketForm();
    setViewState('list');
    setSelectedTicket(null);
  };

  const handleCancelEdit = (): void => {
    resetTicketForm();
    setViewState('detail');
  };

  const handleReopenClick = (): void => {
    if (selectedTicket && user.email && selectedTicket.requesterEmail && user.email.toLowerCase() === selectedTicket.requesterEmail.toLowerCase()) {
      setCreateTitle(selectedTicket.title);
      setCreateDescription(`[Reopened from Closed Ticket: ${selectedTicket.ticketIdDisplay || selectedTicket.id}]\n\n${selectedTicket.description}`);
      setCreateCategory(selectedTicket.category);
      setCreateSubCategory(selectedTicket.subcategory);
      setCreateSeverity(selectedTicket.priority);
      setCreateFile(null);
      setViewState('create');
    }
  };

  const handleSubmitTicket = async (): Promise<void> => {
    setSubmitError(null);

    // Validation
    if (!createTitle || !createDescription || !createCategory || !createSubCategory || !createSeverity) {
      setSubmitError('Please fill out all mandatory fields.');
      return;
    }

    setIsSubmitting(true);
    try {
      const spService = new SPService(context);
      const ticketData: ITicketSubmitData = {
        Title: createTitle,
        Description: createDescription,
        Category: createCategory,
        Subcategory: createSubCategory,
        Severity: createSeverity
      };

      await spService.createTicket(ticketData, createFile || undefined);
      await spService.logUserAction(`Created Ticket: ${createTitle}`);
      setTotalStoredTickets(prev => prev !== null ? prev + 1 : null);


      // Reset form and go back
      setCreateTitle('');
      setCreateDescription('');
      setCreateCategory('');
      setCreateSubCategory('');
      const mediumSevs = severityLevels.filter(s => s.Title.toLowerCase().indexOf('medium') !== -1);
      const defaultSev = mediumSevs.length > 0 ? mediumSevs[0] : severityLevels[0];
      setCreateSeverity(defaultSev ? defaultSev.Title : '');
      setCreateFile(null);
      setViewState('list');
      alert('Ticket successfully created!');
    } catch (error) {
      setSubmitError((error as Error).message || 'An error occurred while creating the ticket.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    if (e.target.files && e.target.files.length > 0) {
      setCreateFile(e.target.files[0]);
    } else {
      setCreateFile(null);
    }
  };

  const handleAddComment = async (): Promise<void> => {
    if (!newComment.trim() || !selectedTicket) return;
    setIsSubmittingComment(true);
    try {
      const spService = new SPService(context);
      await spService.addTicketTransaction(Number(selectedTicket.id), '', newComment.trim());
      await spService.logUserAction(`Added comment to ticket ID: ${selectedTicket.ticketIdDisplay || selectedTicket.id}`);
      setNewComment('');
      
      // Refresh transactions for timeline and conversations
      const txs = await spService.getTicketTransactions(selectedTicket.id);
      const sorted = txs.sort((a, b) => {
        const dateA = new Date(a.Modified_x0020_on || a.Created || a.Modified || 0).getTime();
        const dateB = new Date(b.Modified_x0020_on || b.Created || b.Modified || 0).getTime();
        return dateA - dateB;
      });
      setTransactions(sorted);
    } catch (err) {
      console.error("Error saving comment:", err);
      alert("Failed to save comment: " + (err as Error).message);
    } finally {
      setIsSubmittingComment(false);
    }
  };

  const getStatusBadge = (status: string): React.ReactElement => {
    let badgeClass = styles.badge;
    switch (status) {
      case 'Open': badgeClass += ` ${styles.badgeOpen}`; break;
      case 'In Progress': badgeClass += ` ${styles.badgeInProgress}`; break;
      case 'Pending': badgeClass += ` ${styles.badgePending}`; break;
      default: badgeClass += ` ${styles.badgeOpen}`;
    }
    return <span className={badgeClass}>{status}</span>;
  };

  const getPriorityBadge = (priority: string): React.ReactElement => {
    let badgeClass = styles.badge;
    switch (priority) {
      case 'High': badgeClass += ` ${styles.badgeHigh}`; break;
      case 'Medium': badgeClass += ` ${styles.badgeMedium}`; break;
      case 'Low': badgeClass += ` ${styles.badgeLow}`; break;
      default: badgeClass += ` ${styles.badgeLow}`;
    }
    return <span className={badgeClass}>{priority}</span>;
  };

  const getSlaStartDate = (ticket: ITicket): Date => {
    let startDate = ticket.rawCreated ? new Date(ticket.rawCreated) : new Date(ticket.created);
    if (transactions && transactions.length > 0) {
      const reassignTxs = transactions.filter(tx => 
        tx.Status === 'Reassign' || 
        tx.Status === 'Reassigned' ||
        (tx.Commands && tx.Commands.toLowerCase().indexOf('reassigned') !== -1)
      );
      if (reassignTxs.length > 0) {
        const sortedReassign = [...reassignTxs].sort((a, b) => {
          const dateA = new Date(a.Modified_x0020_on || a.Created || a.Modified || a.Modifiedon || 0).getTime();
          const dateB = new Date(b.Modified_x0020_on || b.Created || b.Modified || b.Modifiedon || 0).getTime();
          return dateB - dateA;
        });
        const latestTx = sortedReassign[0];
        const dateVal = new Date(latestTx.Modified_x0020_on || latestTx.Created || latestTx.Modified || latestTx.Modifiedon || 0);
        if (!isNaN(dateVal.getTime())) {
          startDate = dateVal;
        }
      }
    }
    return startDate;
  };

  const checkResponseSla = (ticket: ITicket): { status: 'Met' | 'Breached' | 'Active' | 'NoTarget' | 'Pending', label: string, color: string } => {
    // 1. If status is New or Open, response SLA timer should NOT trigger
    if (ticket.status === 'New' || ticket.status === 'Open') {
      return { status: 'Pending', label: '⏳ Not Triggered', color: '#64748b' };
    }

    // 2. If status is Assigned, response SLA timer should run without calculation (never mark as breached)
    if (ticket.status === 'Assigned') {
      return { status: 'Active', label: '', color: '' };
    }

    // 2. If status is In Progress, Pending, Resolved, or Closed:
    // Calculate using "ResponseDueTime" and "ActualResponseMinute"
    if (ticket.actualResponseMinute !== undefined && ticket.responseDueTime !== undefined) {
      if (Number(ticket.actualResponseMinute) <= Number(ticket.responseDueTime)) {
        return { status: 'Met', label: '✅ Met', color: '#16a34a' };
      } else {
        return { status: 'Breached', label: '🔴 SLA Breached', color: '#ef4444' };
      }
    }

    // Fallback: transaction/time-based check
    let dueDateFallback: Date | null = null;
    const startDate = getSlaStartDate(ticket);
    if (ticket.responseDueTime) {
      const mins = parseInt(ticket.responseDueTime, 10);
      if (!isNaN(mins)) {
        dueDateFallback = new Date(startDate.getTime() + mins * 60 * 1000);
      } else {
        dueDateFallback = new Date(ticket.responseDueTime);
      }
    } else {
      const severity = ticket.priority || 'Medium';
      const filteredSla = slaDetails.filter((s: ISLADetail) => s.Priority && s.Priority.toLowerCase().trim() === severity.toLowerCase().trim());
      const sla = filteredSla.length > 0 ? filteredSla[0] : undefined;
      if (sla) {
        const mins = parseInt(sla.ResponseTime, 10) || 0;
        dueDateFallback = new Date(startDate.getTime() + mins * 60 * 1000);
      }
    }

    if (!dueDateFallback || isNaN(dueDateFallback.getTime())) {
      return { status: 'NoTarget', label: 'No SLA target', color: '#64748b' };
    }

    const sortedTxs = [...transactions]
      .filter(tx => {
        const txDate = new Date(tx.Created || tx.Modified_x0020_on || tx.Modified || tx.Modifiedon || 0);
        return txDate.getTime() >= startDate.getTime();
      })
      .sort((a, b) => new Date(a.Created || a.Modified_x0020_on || a.Modifiedon || 0).getTime() - new Date(b.Created || b.Modified_x0020_on || b.Modifiedon || 0).getTime());
    const responseTx = sortedTxs.filter(tx => tx.Status === 'In Progress' || tx.Status === 'Pending' || tx.Status === 'Resolved' || tx.Status === 'Closed')[0];
    
    let actualDate: Date;
    if (responseTx) {
      actualDate = new Date(responseTx.Created || responseTx.Modified_x0020_on || responseTx.Modifiedon);
    } else {
      actualDate = ticket.rawModified ? new Date(ticket.rawModified) : (ticket.updated ? new Date(ticket.updated) : new Date());
    }

    if (actualDate.getTime() > dueDateFallback.getTime()) {
      return { status: 'Breached', label: '🔴 SLA Breached', color: '#ef4444' };
    } else {
      return { status: 'Met', label: '✅ Met', color: '#16a34a' };
    }
  };

  const checkResolutionSla = (ticket: ITicket): { status: 'Met' | 'Breached' | 'Active' | 'Pending' | 'NoTarget', label: string, color: string } => {
    // 1. If status is New, Open, or Assigned, resolution SLA timer shouldn't trigger
    if (ticket.status === 'New' || ticket.status === 'Open' || ticket.status === 'Assigned') {
      return { status: 'Pending', label: '⏳ Not Triggered', color: '#64748b' };
    }

    // 2. If status is In Progress or Pending, resolution SLA timer should start/run (never mark as breached)
    if (ticket.status === 'In Progress' || ticket.status === 'Pending') {
      return { status: 'Active', label: '', color: '' };
    }

    // 3. If status is Resolved or Closed, calculate when the status is in Resolved:
    // Compare "ResolutionDueTime" and "ActualResolutionMinutes"
    if (ticket.actualResolutionMinutes !== undefined && ticket.resolutionDueTime !== undefined) {
      if (Number(ticket.actualResolutionMinutes) <= Number(ticket.resolutionDueTime)) {
        return { status: 'Met', label: '✅ Met', color: '#16a34a' };
      } else {
        return { status: 'Breached', label: '🔴 SLA Breached', color: '#ef4444' };
      }
    }

    // Fallback: transaction/time-based check
    let dueDateFallback: Date | null = null;
    const startDate = getSlaStartDate(ticket);
    if (ticket.resolutionDueTime) {
      const mins = parseInt(ticket.resolutionDueTime, 10);
      if (!isNaN(mins)) {
        dueDateFallback = new Date(startDate.getTime() + mins * 60 * 1000);
      } else {
        dueDateFallback = new Date(ticket.resolutionDueTime);
      }
    } else {
      const severity = ticket.priority || 'Medium';
      const filteredSla = slaDetails.filter((s: ISLADetail) => s.Priority && s.Priority.toLowerCase().trim() === severity.toLowerCase().trim());
      const sla = filteredSla.length > 0 ? filteredSla[0] : undefined;
      if (sla) {
        const mins = parseInt(sla.ResolutionTime, 10) || 0;
        dueDateFallback = new Date(startDate.getTime() + mins * 60 * 1000);
      }
    }

    if (!dueDateFallback || isNaN(dueDateFallback.getTime())) {
      return { status: 'NoTarget', label: 'No SLA target', color: '#64748b' };
    }

    const sortedTxs = [...transactions]
      .filter(tx => {
        const txDate = new Date(tx.Created || tx.Modified_x0020_on || tx.Modified || tx.Modifiedon || 0);
        return txDate.getTime() >= startDate.getTime();
      })
      .sort((a, b) => new Date(a.Created || a.Modified_x0020_on || a.Modifiedon || 0).getTime() - new Date(b.Created || b.Modified_x0020_on || b.Modifiedon || 0).getTime());
    const resolutionTx = sortedTxs.filter(tx => tx.Status === 'Resolved' || tx.Status === 'Closed')[0];
    
    let actualDate: Date;
    if (resolutionTx) {
      actualDate = new Date(resolutionTx.Created || resolutionTx.Modified_x0020_on || resolutionTx.Modifiedon);
    } else {
      actualDate = ticket.rawModified ? new Date(ticket.rawModified) : (ticket.updated ? new Date(ticket.updated) : new Date());
    }

    if (actualDate.getTime() > dueDateFallback.getTime()) {
      return { status: 'Breached', label: '🔴 SLA Breached', color: '#ef4444' };
    } else {
      return { status: 'Met', label: '✅ Met', color: '#16a34a' };
    }
  };

  const renderSlaStatusCard = (ticket: ITicket) => {
    const responseSla = checkResponseSla(ticket);
    const resolutionSla = checkResolutionSla(ticket);

    return (
      <div className={styles.card} style={{ width: '100%', padding: '20px', textAlign: 'left', alignItems: 'flex-start', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '4px 4px 0px rgba(15, 23, 42, 0.05)', backgroundColor: '#fff', boxSizing: 'border-box' }}>
        <h3 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#475569', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
          SLA Status
        </h3>
        
        {/* Response Time SLA Row */}
        <div style={{ display: 'flex', justifyContent: 'space-between', width: '100%', paddingBottom: '12px', borderBottom: '1px solid #f1f5f9', marginBottom: '12px', alignItems: 'center' }}>
          <span style={{ fontSize: '14px', fontWeight: 500, color: '#334155' }}>Response Time</span>
          {responseSla.status === 'Active' ? (
            <SLATimer ticket={ticket} slaDetails={slaDetails} status="Assigned" transactions={transactions} />
          ) : (
            <span style={{ color: responseSla.color, fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
              {responseSla.label}
            </span>
          )}
        </div>

        {/* Resolution Time SLA Row */}
        <div style={{ display: 'flex', justifyContent: 'space-between', width: '100%', alignItems: 'center' }}>
          <span style={{ fontSize: '14px', fontWeight: 500, color: '#334155' }}>Resolution Time</span>
          {resolutionSla.status === 'Active' ? (
            <SLATimer ticket={ticket} slaDetails={slaDetails} status="In Progress" transactions={transactions} />
          ) : (
            <span style={{ color: resolutionSla.color, fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
              {resolutionSla.label}
            </span>
          )}
        </div>
      </div>
    );
  };

  const renderTicketInformationCard = (ticket: ITicket): JSX.Element => {
    return (
      <div className={styles.card} style={{ width: '100%', padding: '20px', textAlign: 'left', alignItems: 'flex-start', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '4px 4px 0px rgba(15, 23, 42, 0.05)', backgroundColor: '#fff', boxSizing: 'border-box' }}>
        <h3 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#475569', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
          Ticket Information
        </h3>
        
        {/* Requester Row */}
        <div style={{ marginBottom: '12px' }}>
          <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Requester</div>
          <div style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b' }}>{ticket.requesterName || 'Unknown'}</div>
          {ticket.requesterEmail && (
            <div style={{ fontSize: '12px', color: '#64748b' }}>{ticket.requesterEmail}</div>
          )}
        </div>

        {/* Department Row */}
        <div style={{ marginBottom: '12px' }}>
          <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Department</div>
          <div style={{ fontSize: '14px', color: '#334155' }}>
            {ticket.requesterDepartment || 'Not Available'}
          </div>
        </div>

        {/* Assigned Agent Row */}
        <div>
          <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Assigned Agent</div>
          <div style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b' }}>
            {ticket.assignedAgentName || 'Unassigned'}
            {ticket.assignedAgentEmail && (
              <div style={{ fontSize: '12px', color: '#64748b', fontWeight: 'normal' }}>{ticket.assignedAgentEmail}</div>
            )}
          </div>
        </div>
      </div>
    );
  };

  if (viewState === 'create') {
    return (
      <div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
          <h1 style={{ margin: 0, fontSize: '28px' }}>Create Ticket</h1>
          <button
            className={styles.button}
            style={{
              backgroundColor: '#2563eb',
              color: '#fff',
              borderColor: '#2563eb',
              padding: '0',
              width: '38px',
              height: '38px',
              borderRadius: '50%',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
              fontSize: '18px',
              cursor: 'pointer'
            }}
            onClick={handleBack}
            title="Back to List"
          >
            ⬅️
          </button>
        </div>
        <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start' }}>
          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Title *</label>
            <input type="text" className={styles.input} value={createTitle} onChange={(e) => setCreateTitle(e.target.value)} />
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Description *</label>
            <textarea className={styles.input} rows={4} value={createDescription} onChange={(e) => setCreateDescription(e.target.value)} />
          </div>

          <div style={{ display: 'flex', gap: '20px', width: '100%' }}>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label>Category *</label>
              <select className={styles.input} disabled={isLoadingCats} value={createCategory} onChange={(e) => { setCreateCategory(e.target.value); setCreateSubCategory(''); }}>
                <option value="">{isLoadingCats ? 'Loading categories...' : 'Select category...'}</option>
                {categories.map(cat => (
                  <option key={cat.Id} value={cat.Title}>{cat.Title}</option>
                ))}
              </select>
            </div>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label>Sub Category *</label>
              <select className={styles.input} disabled={!createCategory} value={createSubCategory} onChange={(e) => setCreateSubCategory(e.target.value)}>
                <option value="">Select sub category...</option>
                {createCategory && categoryMap[createCategory]?.map(sub => (
                  <option key={sub} value={sub}>{sub}</option>
                ))}
              </select>
            </div>
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Severity *</label>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginTop: '10px' }}>
              {isLoadingCats ? (
                <span style={{ fontSize: '13px', color: '#64748b' }}>Loading severity levels...</span>
              ) : (
                severityLevels.map(sev => (
                  <label key={sev.Id} style={{ fontWeight: 'normal', color: '#333', display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer' }}>
                    <input type="radio" name="severity" value={sev.Title} style={{ margin: 0, width: '16px', height: '16px' }} checked={createSeverity === sev.Title} onChange={(e) => setCreateSeverity(e.target.value)} />
                    {sev.Title}
                  </label>
                ))
              )}
            </div>
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Attachment</label>
            <input type="file" className={styles.input} style={{ padding: '7px' }} onChange={handleFileChange} />
          </div>

          {submitError && (
            <div style={{ color: 'red', marginTop: '10px', marginBottom: '10px' }}>
              {submitError}
            </div>
          )}

          <div style={{ marginTop: '20px' }}>
            <button className={styles.primaryButton} onClick={handleSubmitTicket} disabled={isSubmitting}>
              {isSubmitting ? 'Submitting...' : 'Submit Ticket'}
            </button>
          </div>
        </div>
      </div>
    );
  }

  if (viewState === 'edit' && selectedTicket) {
    return (
      <div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
          <h1 style={{ margin: 0, fontSize: '28px' }}>Edit Ticket: {selectedTicket.ticketIdDisplay || selectedTicket.id}</h1>
          <button
            className={styles.button}
            style={{
              backgroundColor: '#2563eb',
              color: '#fff',
              borderColor: '#2563eb',
              padding: '0',
              width: '38px',
              height: '38px',
              borderRadius: '50%',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
              fontSize: '18px',
              cursor: 'pointer'
            }}
            onClick={handleCancelEdit}
            title="Cancel"
          >
            ⬅️
          </button>
        </div>
        <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start' }}>
          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Title *</label>
            <input type="text" className={styles.input} value={createTitle} onChange={(e) => setCreateTitle(e.target.value)} />
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Description *</label>
            <textarea className={styles.input} rows={4} value={createDescription} onChange={(e) => setCreateDescription(e.target.value)} />
          </div>

          <div style={{ display: 'flex', gap: '20px', width: '100%' }}>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label>Category *</label>
              <select className={styles.input} disabled={isLoadingCats} value={createCategory} onChange={(e) => { setCreateCategory(e.target.value); setCreateSubCategory(''); }}>
                <option value="">{isLoadingCats ? 'Loading categories...' : 'Select category...'}</option>
                {categories.map(cat => (
                  <option key={cat.Id} value={cat.Title}>{cat.Title}</option>
                ))}
              </select>
            </div>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label>Sub Category *</label>
              <select className={styles.input} disabled={!createCategory} value={createSubCategory} onChange={(e) => setCreateSubCategory(e.target.value)}>
                <option value="">Select sub category...</option>
                {createCategory && categoryMap[createCategory]?.map(sub => (
                  <option key={sub} value={sub}>{sub}</option>
                ))}
              </select>
            </div>
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Severity *</label>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginTop: '10px' }}>
              {isLoadingCats ? (
                <span style={{ fontSize: '13px', color: '#64748b' }}>Loading severity levels...</span>
              ) : (
                severityLevels.map(sev => (
                  <label key={sev.Id} style={{ fontWeight: 'normal', color: '#333', display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer' }}>
                    <input type="radio" name="severity" value={sev.Title} style={{ margin: 0, width: '16px', height: '16px' }} checked={createSeverity === sev.Title} onChange={(e) => setCreateSeverity(e.target.value)} />
                    {sev.Title}
                  </label>
                ))
              )}
            </div>
          </div>

          <div className={styles.formGroup} style={{ width: '100%' }}>
            <label>Attachment (Optional - Upload to replace or add attachment)</label>
            <input type="file" className={styles.input} style={{ padding: '7px' }} onChange={handleFileChange} />
          </div>

          {submitError && (
            <div style={{ color: 'red', marginTop: '10px', marginBottom: '10px' }}>
              {submitError}
            </div>
          )}

          <div style={{ marginTop: '20px' }}>
            <button className={styles.primaryButton} onClick={handleUpdateTicket} disabled={isSubmitting}>
              {isSubmitting ? 'Saving...' : 'Save Changes'}
            </button>
          </div>
        </div>
      </div>
    );
  }

  if (viewState === 'detail' && selectedTicket) {


    const getStatusSelectBadge = (ticket: ITicket) => {
      const isAgent = user.role === UserRole.ServiceDeskAgent;
      const isAssignedToMe = ticket.assignedAgentEmail && ticket.assignedAgentEmail.toLowerCase() === user.email.toLowerCase();
      
      if (!isAgent || !isAssignedToMe) {
        return getStatusBadge(ticket.status);
      }

      const val = agentStatus || ticket.status;

      let bg = '#e0f2fe';
      let color = '#0369a1';
      let border = '1px solid transparent';
      
      if (val === 'In Progress') {
        bg = '#ffffff';
        color = '#374151';
        border = '1px solid #cbd5e1';
      } else if (val === 'Pending') {
        bg = '#f3f4f6';
        color = '#6b7280';
      } else if (val === 'Resolved' || val === 'Closed') {
        bg = '#dcfce7';
        color = '#15803d';
        border = '1px solid #15803d';
      }

      const handleChange = async (e: React.ChangeEvent<HTMLSelectElement>) => {
        const nextVal = e.target.value;
        setAgentStatus(nextVal);
        
        if (user.email && ticket.requesterEmail && user.email.toLowerCase() === ticket.requesterEmail.toLowerCase() && !isAssignedToMe) {
          alert('You cannot change the status of a ticket you created.');
          setAgentStatus(ticket.status);
          return;
        }

        if (confirm(`Do you want to change the ticket status to ${nextVal} immediately?`)) {
          setIsUpdatingAgentTicket(true);
          try {
            const spService = new SPService(context);
            await spService.updateTicketStatus(Number(ticket.id), nextVal);
            await spService.addTicketTransaction(Number(ticket.id), nextVal, `Status changed to ${nextVal} via header status selector.`);
            await spService.logUserAction(`Updated ticket status to ${nextVal} for ticket ID: ${ticket.ticketIdDisplay || ticket.id}`);
            alert(`Ticket status updated to ${nextVal}!`);
            
            // Reload tickets
            const loadedTickets = await spService.getUserTickets();
            const mappedTickets = loadedTickets.map(mapSharePointTicket);
            setTickets(mappedTickets);
            
            const filteredMatched = mappedTickets.filter((t: ITicket) => String(t.id) === ticket.id);
            const matched = filteredMatched.length > 0 ? filteredMatched[0] : undefined;
            if (matched) {
              setSelectedTicket(matched);
              // Refresh transactions for timeline and conversations
              setIsLoadingTransactions(true);
              const txs = await spService.getTicketTransactions(matched.id);
              setTransactions(txs);
              setIsLoadingTransactions(false);
            } else {
              setViewState('list');
              setSelectedTicket(null);
            }
          } catch (err) {
            console.error(err);
            alert('Failed to update status: ' + (err as Error).message);
          } finally {
            setIsUpdatingAgentTicket(false);
          }
        } else {
          setAgentStatus(ticket.status);
        }
      };

      const currentIndex = statusChoices.indexOf(ticket.status);
      const allowedStatuses = currentIndex !== -1 ? statusChoices.slice(currentIndex) : statusChoices;

      return (
        <select
          value={val}
          onChange={handleChange}
          disabled={isUpdatingAgentTicket}
          style={{
            backgroundColor: bg,
            color: color,
            border: border,
            padding: '6px 28px 6px 12px',
            borderRadius: '9999px',
            fontSize: '13px',
            fontWeight: 700,
            cursor: 'pointer',
            appearance: 'none',
            backgroundImage: 'url("data:image/svg+xml;charset=utf-8,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' viewBox=\'0 0 20 20\' fill=\'none\'%3E%3Cpath d=\'M7 9l3 3 3-3\' stroke=\'%236B7280\' stroke-width=\'1.5\' stroke-linecap=\'round\' stroke-linejoin=\'round\'/%3E%3C/svg%3E")',
            backgroundRepeat: 'no-repeat',
            backgroundPosition: 'right 8px center',
            backgroundSize: '16px',
            outline: 'none',
            boxShadow: '0 1px 2px rgba(0,0,0,0.05)',
            transition: 'all 0.15s ease'
          }}
        >
          {allowedStatuses.map(statusName => (
            <option key={statusName} value={statusName}>{statusName}</option>
          ))}
        </select>
      );
    };

    return (
      <div>
        {/* Header */}
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
          <h1 className={styles.pageHeader} style={{ margin: 0, borderBottom: 'none', paddingBottom: 0, flex: 1 }}>Ticket Detail: {selectedTicket.ticketIdDisplay || selectedTicket.id}</h1>
          <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
            {selectedTicket.status === 'Closed' && user.email && selectedTicket.requesterEmail && user.email.toLowerCase() === selectedTicket.requesterEmail.toLowerCase() && (
              <button
                className={styles.button}
                style={{
                  backgroundColor: '#fff',
                  color: '#16a34a',
                  borderColor: '#16a34a',
                  padding: '0',
                  width: '38px',
                  height: '38px',
                  borderRadius: '50%',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
                  fontSize: '18px',
                  cursor: 'pointer'
                }}
                onClick={handleReopenClick}
                title="Reopen Ticket (Copy & Auto-populate)"
              >
                🔄
              </button>
            )}
            {isTicketEditable(selectedTicket) && (
              <button
                className={styles.button}
                style={{
                  backgroundColor: '#fff',
                  color: '#2563eb',
                  borderColor: '#2563eb',
                  padding: '0',
                  width: '38px',
                  height: '38px',
                  borderRadius: '50%',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
                  fontSize: '18px',
                  cursor: 'pointer'
                }}
                onClick={handleEditClick}
                title="Edit Ticket"
              >
                ✏️
              </button>
            )}
            <button
              className={styles.button}
              style={{
                backgroundColor: '#2563eb',
                color: '#fff',
                borderColor: '#2563eb',
                padding: '0',
                width: '38px',
                height: '38px',
                borderRadius: '50%',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
                fontSize: '18px',
                cursor: 'pointer'
              }}
              onClick={handleBack}
              title="Back to List"
            >
              ⬅️
            </button>
          </div>
        </div>

        {/* Desktop Two-Column Layout */}
        <div style={{ display: 'flex', gap: '24px', width: '100%', alignItems: 'flex-start', flexWrap: 'wrap' }}>
          
          {/* Left Column (Main Details & Timeline & Conversations) */}
          <div style={{ flex: '3', minWidth: '350px', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
              
              {/* Title + Status Selector badge row */}
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', width: '100%', marginBottom: '20px' }}>
                <h2 style={{ margin: 0, color: '#1a1a1a', fontSize: '22px', flex: 1, paddingRight: '20px' }}>{selectedTicket.title}</h2>
                <div style={{ display: 'flex', gap: '12px', alignItems: 'center', flexShrink: 0 }}>
                  {getStatusSelectBadge(selectedTicket)}
                  {getPriorityBadge(selectedTicket.priority)}
                </div>
              </div>

              {/* Meta details grid */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(120px, 1fr))', gap: '16px', width: '100%', backgroundColor: '#f8f9fa', borderRadius: '6px', padding: '16px', marginBottom: '24px', boxSizing: 'border-box', border: '1px solid #e2e8f0' }}>
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Category</div>
                  <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedTicket.category}</div>
                </div>
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Subcategory</div>
                  <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedTicket.subcategory}</div>
                </div>
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Created</div>
                  <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedTicket.created}</div>
                </div>
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Last Updated</div>
                  <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedTicket.updated}</div>
                </div>
              </div>

              {/* Description body */}
              <div style={{ width: '100%', marginBottom: '24px' }}>
                <h3 style={{ margin: '0 0 10px 0', color: '#1a1a1a', fontSize: '16px' }}>Description</h3>
                <div style={{ backgroundColor: '#f8f9fa', padding: '16px', borderRadius: '6px', color: '#444', fontSize: '14px', lineHeight: '1.6', whiteSpace: 'pre-wrap', border: '1px solid #e8e8e8', marginBottom: '16px' }}>
                  {selectedTicket.description}
                </div>

                {/* Assigned Agent Selector inside Description Div */}
                <div style={{ marginTop: '16px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <div style={{ fontSize: '12px', fontWeight: 600, color: '#475569', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Assigned Agent</div>
                  {user.role === UserRole.SuperAdmin ? (
                    <div style={{ maxWidth: '300px', position: 'relative' }}>
                      <select
                        value={selectedTicket.assignedAgentEmail || ''}
                        disabled={isReassigning || selectedTicket.status === 'Resolved' || selectedTicket.status === 'Closed'}
                        onChange={async (e) => {
                          const val = e.target.value;
                          const filteredAgents = availableAgents.filter((a: { Email: string }) => a.Email === val);
                          const selectedAgent = filteredAgents.length > 0 ? filteredAgents[0] : null;
                          if (!selectedAgent) return;

                          if (confirm(`Do you want to reassign this ticket to ${selectedAgent.DisplayName} (${selectedAgent.Email})?`)) {
                            setIsReassigning(true);
                            try {
                              const spService = new SPService(context);
                              await spService.reassignAgent(Number(selectedTicket.id), selectedAgent.Email, selectedAgent.DisplayName);
                              await spService.addTicketTransaction(Number(selectedTicket.id), 'Reassigned', `Agent reassigned to ${selectedAgent.DisplayName} (${selectedAgent.Email}) by Administrator.`);
                              await spService.logUserAction(`Reassigned ticket ID: ${selectedTicket.ticketIdDisplay || selectedTicket.id} to agent: ${selectedAgent.DisplayName} (${selectedAgent.Email})`);
                              alert(`Ticket successfully reassigned to ${selectedAgent.DisplayName}!`);

                              // Reload tickets to update state
                              const loadedTickets = await spService.getUserTickets();
                              const mappedTickets = loadedTickets.map(mapSharePointTicket);
                              setTickets(mappedTickets);

                              const filteredMatched = mappedTickets.filter((t: ITicket) => String(t.id) === String(selectedTicket.id));
                              const updatedTicket = filteredMatched.length > 0 ? filteredMatched[0] : null;
                              if (updatedTicket) {
                                setSelectedTicket(updatedTicket);
                                
                                // Also refresh transactions
                                const txs = await spService.getTicketTransactions(updatedTicket.id);
                                setTransactions(txs);
                              }
                            } catch (err) {
                              console.error("Error reassigning agent:", err);
                              alert("Failed to reassign agent: " + (err as Error).message);
                            } finally {
                              setIsReassigning(false);
                            }
                          }
                        }}
                        style={{
                          width: '100%',
                          padding: '8px 30px 8px 12px',
                          borderRadius: '6px',
                          border: '1.5px solid #cbd5e1',
                          backgroundColor: '#fff',
                          color: '#334155',
                          fontSize: '14px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          appearance: 'none',
                          backgroundImage: 'url("data:image/svg+xml;charset=utf-8,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' viewBox=\'0 0 20 20\' fill=\'none\'%3E%3Cpath d=\'M7 9l3 3 3-3\' stroke=\'%236B7280\' stroke-width=\'1.5\' stroke-linecap=\'round\' stroke-linejoin=\'round\'/%3E%3C/svg%3E")',
                          backgroundRepeat: 'no-repeat',
                          backgroundPosition: 'right 10px center',
                          backgroundSize: '16px',
                          outline: 'none',
                          transition: 'border-color 0.15s ease'
                        }}
                      >
                        <option value="">Unassigned</option>
                        {availableAgents.map(agent => (
                          <option key={agent.Id} value={agent.Email}>
                            {agent.DisplayName}
                          </option>
                        ))}
                      </select>
                      {selectedTicket.status === 'Resolved' || selectedTicket.status === 'Closed' ? (
                        <span style={{ fontSize: '12px', color: '#b91c1c', marginTop: '4px', display: 'block', fontWeight: 500 }}>
                          ⚠️ Agent assignment cannot be changed for Resolved or Closed tickets.
                        </span>
                      ) : isReassigning && (
                        <span style={{ fontSize: '11px', color: '#3b82f6', marginTop: '4px', display: 'block' }}>Reassigning agent...</span>
                      )}
                    </div>
                  ) : (
                    <div style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b' }}>
                      {selectedTicket.assignedAgentName || 'Unassigned'}
                      {selectedTicket.assignedAgentEmail && (
                        <span style={{ fontSize: '13px', color: '#64748b', fontWeight: 'normal', marginLeft: '8px' }}>({selectedTicket.assignedAgentEmail})</span>
                      )}
                    </div>
                  )}
                </div>
              </div>

              {/* Attachments link */}
              <div style={{ width: '100%' }}>
                <h3 style={{ margin: '0 0 10px 0', color: '#1a1a1a', fontSize: '16px' }}>Attachments</h3>
                {selectedTicket.attachmentUrl ? (
                  <a
                    href={selectedTicket.attachmentUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', padding: '10px 16px', backgroundColor: '#f3f2f1', borderRadius: '6px', textDecoration: 'none', color: '#0078d4', fontSize: '14px', fontWeight: 500, border: '1px solid #e0e0e0' }}
                  >
                    📎 View Attached File
                  </a>
                ) : (
                  <p style={{ color: '#888', fontSize: '14px', margin: 0 }}>No attachments.</p>
                )}
              </div>
            </div>

            {/* Status Timeline */}
            <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
              <h3 style={{ margin: '0 0 20px 0', color: '#1a1a1a', fontSize: '16px' }}>Status Timeline</h3>
              {isLoadingTransactions ? (
                <div style={{ color: '#666', fontSize: '14px' }}>Loading status history...</div>
              ) : transactions.filter(tx => tx.Status).length === 0 ? (
                <div style={{ color: '#888', fontSize: '14px', fontStyle: 'italic' }}>No status transactions recorded for this ticket.</div>
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '0', width: '100%' }}>
                  {transactions
                    .filter(tx => tx.Status)
                    .map((tx, idx, arr) => {
                      const dateVal = new Date(tx.Modified_x0020_on || tx.Modifiedon || tx.Created || 0);
                      const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';
                      return (
                        <div key={tx.Id || idx} style={{ display: 'flex', alignItems: 'flex-start', gap: '16px', position: 'relative', width: '100%' }}>
                          {idx < arr.length - 1 && (
                            <div style={{ position: 'absolute', left: '9px', top: '22px', width: '2px', height: '36px', backgroundColor: '#0078d4' }} />
                          )}
                          <div style={{ width: '20px', height: '20px', borderRadius: '50%', backgroundColor: '#0078d4', flexShrink: 0, marginTop: '2px', boxShadow: '0 0 0 3px rgba(0,120,212,0.15)' }} />
                          <div style={{ paddingBottom: '28px' }}>
                            <div style={{ fontWeight: 600, color: '#1a1a1a', fontSize: '14px' }}>{tx.Status}</div>
                            <div style={{ fontSize: '12px', color: '#666', marginTop: '2px' }}>
                              {dateStr}
                            </div>
                          </div>
                        </div>
                      );
                    })}
                </div>
              )}
            </div>

            {/* Conversations comments section */}
            <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
              <h3 style={{ margin: '0 0 20px 0', color: '#1a1a1a', fontSize: '16px' }}>Conversations</h3>
              {isLoadingTransactions ? (
                <div style={{ color: '#666', fontSize: '14px' }}>Loading conversations...</div>
              ) : transactions.filter(tx => (tx.Commands && tx.Commands.trim()) || (tx.Comments && tx.Comments.trim())).length === 0 ? (
                <div style={{ color: '#888', fontSize: '14px', fontStyle: 'italic' }}>No comments recorded for this ticket.</div>
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', width: '100%' }}>
                  {transactions
                    .filter(tx => (tx.Commands && tx.Commands.trim()) || (tx.Comments && tx.Comments.trim()))
                    .map((tx, idx) => {
                      const dateVal = new Date(tx.Modified_x0020_on || tx.Modifiedon || tx.Created || 0);
                      const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';
                      const commenter = tx.Commentedby?.Title || tx.Commentedby || tx.Modifiedby?.Title || tx.Modifiedby || tx.Author?.Title || tx.Author || 'System';

                      return (
                        <div
                          key={tx.Id || idx}
                          style={{
                            backgroundColor: '#f8f9fa',
                            border: '1px solid #e8e8e8',
                            borderRadius: '8px',
                            padding: '12px 16px',
                            display: 'flex',
                            flexDirection: 'column',
                            gap: '6px',
                            width: '100%',
                            boxSizing: 'border-box'
                          }}
                        >
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                            <span style={{ fontWeight: 600, fontSize: '14px', color: '#0078d4' }}>{commenter}</span>
                            <span style={{ fontSize: '12px', color: '#888' }}>{dateStr}</span>
                          </div>
                          <div style={{ fontSize: '14px', color: '#333', lineHeight: '1.5', whiteSpace: 'pre-wrap', wordBreak: 'break-word', overflowWrap: 'break-word', maxWidth: '100%' }}>
                            {tx.Commands || tx.Comments}
                          </div>
                        </div>
                      );
                    })}
                </div>
              )}

              {/* Comment Input Tab/Box */}
              <div style={{ marginTop: '24px', paddingTop: '20px', borderTop: '1px solid #e2e8f0', width: '100%' }}>
                <h4 style={{ margin: '0 0 12px 0', color: '#475569', fontSize: '14px', fontWeight: 600 }}>
                  Add a Comment
                </h4>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '12px', width: '100%' }}>
                  <textarea
                    className={styles.input}
                    placeholder="Type your message here..."
                    rows={3}
                    style={{
                      width: '100%',
                      boxSizing: 'border-box',
                      borderRadius: '8px',
                      border: '1.5px solid #cbd5e1',
                      padding: '12px',
                      fontSize: '14px',
                      fontFamily: 'inherit',
                      resize: 'vertical',
                      outline: 'none',
                      transition: 'border-color 0.2s ease, box-shadow 0.2s ease',
                      minHeight: '80px'
                    }}
                    value={newComment}
                    onChange={(e) => setNewComment(e.target.value)}
                  />
                  <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                    <button
                      className={styles.primaryButton}
                      onClick={handleAddComment}
                      disabled={isSubmittingComment || !newComment.trim()}
                      style={{
                        padding: '8px 20px',
                        fontSize: '14px',
                        fontWeight: 600,
                        backgroundColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                        borderColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                        color: '#fff',
                        cursor: newComment.trim() ? 'pointer' : 'not-allowed',
                        transition: 'all 0.2s ease',
                        boxShadow: newComment.trim() ? '0 2px 4px rgba(37, 99, 235, 0.2)' : 'none'
                      }}
                    >
                      {isSubmittingComment ? 'Sending...' : 'Send Message 💬'}
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* Right Column (Sidebar Cards) */}
          <div style={{ flex: '1', minWidth: '300px', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            
            {/* 2. SLA Status Card */}
            {(user.role === UserRole.SuperAdmin || (
              user.role === UserRole.ServiceDeskAgent &&
              selectedTicket.assignedAgentEmail &&
              user.email &&
              selectedTicket.assignedAgentEmail.toLowerCase() === user.email.toLowerCase() &&
              (!selectedTicket.requesterEmail || selectedTicket.requesterEmail.toLowerCase() !== user.email.toLowerCase())
            )) && renderSlaStatusCard(selectedTicket)}

            {/* 3. Ticket Information Card */}
            {renderTicketInformationCard(selectedTicket)}

          </div>
        </div>
      </div>
    );
  }

  return (
    <div>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
        <h1 style={{ margin: 0, fontSize: '28px' }}>Tickets</h1>
        <button className={styles.primaryButton} onClick={handleCreateClick}>+ Create Ticket</button>
      </div>

      {user.role === UserRole.SuperAdmin && (
        <div style={{ display: 'flex', gap: '8px', marginBottom: '20px' }}>
          <button
            onClick={() => setAdminFilterTab('all')}
            style={{
              padding: '8px 16px',
              borderRadius: '20px',
              border: '1px solid #0078d4',
              backgroundColor: adminFilterTab === 'all' ? '#0078d4' : '#fff',
              color: adminFilterTab === 'all' ? '#fff' : '#0078d4',
              fontWeight: 600,
              cursor: 'pointer',
              transition: 'all 0.2s ease',
              boxShadow: adminFilterTab === 'all' ? '0 2px 4px rgba(0, 120, 212, 0.25)' : 'none'
            }}
          >
            🌐 All Tickets ({totalStoredTickets !== null && totalStoredTickets > 0 ? totalStoredTickets : tickets.length})
          </button>
          <button
            onClick={() => setAdminFilterTab('my-tickets')}
            style={{
              padding: '8px 16px',
              borderRadius: '20px',
              border: '1px solid #0078d4',
              backgroundColor: adminFilterTab === 'my-tickets' ? '#0078d4' : '#fff',
              color: adminFilterTab === 'my-tickets' ? '#fff' : '#0078d4',
              fontWeight: 600,
              cursor: 'pointer',
              transition: 'all 0.2s ease',
              boxShadow: adminFilterTab === 'my-tickets' ? '0 2px 4px rgba(0, 120, 212, 0.25)' : 'none'
            }}
          >
            👤 Created by Me ({tickets.filter(t => t.requesterEmail && t.requesterEmail.toLowerCase() === user.email.toLowerCase()).length})
          </button>
        </div>
      )}

      {user.role === UserRole.ServiceDeskAgent && (
        <div style={{ display: 'flex', gap: '8px', marginBottom: '20px' }}>
          <button
            onClick={() => setAgentFilterTab('assigned')}
            style={{
              padding: '8px 16px',
              borderRadius: '20px',
              border: '1px solid #0078d4',
              backgroundColor: agentFilterTab === 'assigned' ? '#0078d4' : '#fff',
              color: agentFilterTab === 'assigned' ? '#fff' : '#0078d4',
              fontWeight: 600,
              cursor: 'pointer',
              transition: 'all 0.2s ease',
              boxShadow: agentFilterTab === 'assigned' ? '0 2px 4px rgba(0, 120, 212, 0.25)' : 'none'
            }}
          >
            📥 Assigned to Me ({tickets.filter(t => t.assignedAgentEmail && t.assignedAgentEmail.toLowerCase() === user.email.toLowerCase()).length})
          </button>
          <button
            onClick={() => setAgentFilterTab('my-tickets')}
            style={{
              padding: '8px 16px',
              borderRadius: '20px',
              border: '1px solid #0078d4',
              backgroundColor: agentFilterTab === 'my-tickets' ? '#0078d4' : '#fff',
              color: agentFilterTab === 'my-tickets' ? '#fff' : '#0078d4',
              fontWeight: 600,
              cursor: 'pointer',
              transition: 'all 0.2s ease',
              boxShadow: agentFilterTab === 'my-tickets' ? '0 2px 4px rgba(0, 120, 212, 0.25)' : 'none'
            }}
          >
            👤 Raised by Me ({tickets.filter(t => t.requesterEmail && t.requesterEmail.toLowerCase() === user.email.toLowerCase()).length})
          </button>
        </div>
      )}

      <div className={styles.grid} style={{ marginBottom: '24px' }}>
        <div className={styles.card}>
          <h3>Total Tickets</h3>
          <div className={styles.value}>{isLoadingTickets ? '...' : (adminFilterTab === 'all' && totalStoredTickets !== null && totalStoredTickets > 0 ? totalStoredTickets : baseRoleTickets.length)}</div>
        </div>
        <div className={styles.card}>
          <h3>Open Tickets</h3>
          <div className={styles.value} style={{ color: '#ef4444' }}>{isLoadingTickets ? '...' : baseRoleTickets.filter(t => t.status === 'Open').length}</div>
        </div>
        <div className={styles.card}>
          <h3>In Progress</h3>
          <div className={styles.value} style={{ color: '#3b82f6' }}>{isLoadingTickets ? '...' : baseRoleTickets.filter(t => t.status === 'In Progress').length}</div>
        </div>
        <div className={styles.card}>
          <h3>Resolved</h3>
          <div className={styles.value} style={{ color: '#22c55e' }}>{isLoadingTickets ? '...' : baseRoleTickets.filter(t => t.status === 'Resolved').length}</div>
        </div>
        <div className={styles.card}>
          <h3>Closed Tickets</h3>
          <div className={styles.value} style={{ color: '#64748b' }}>{isLoadingTickets ? '...' : baseRoleTickets.filter(t => t.status === 'Closed').length}</div>
        </div>
      </div>

      <div style={{ display: 'flex', gap: '10px', marginBottom: '16px', flexWrap: 'wrap', alignItems: 'center' }}>
        <input
          type="text"
          className={styles.input}
          placeholder="Search tickets..."
          style={{ flex: 1, minWidth: '180px', marginBottom: 0, padding: '8px 12px', height: '38px' }}
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
        />
        <select className={styles.input} style={{ width: '140px', marginBottom: 0, padding: '8px', height: '38px' }} value={statusFilter} onChange={(e) => setStatusFilter(e.target.value)}>
          <option value="All">All Status</option>
          {statusChoices.map(statusName => (
            <option key={statusName} value={statusName}>{statusName}</option>
          ))}
        </select>
        <select className={styles.input} style={{ width: '200px', marginBottom: 0, padding: '8px', height: '38px' }} value={categoryFilter} onChange={(e) => setCategoryFilter(e.target.value)}>
          <option value="All">All Categories</option>
          {categories.map(cat => (
            <option key={cat.Id} value={cat.Title}>{cat.Title}</option>
          ))}
        </select>
        <select className={styles.input} style={{ width: '150px', marginBottom: 0, padding: '8px', height: '38px' }} value={priorityFilter} onChange={(e) => setPriorityFilter(e.target.value)}>
          <option value="All">All Priorities</option>
          {severityLevels.map(sev => (
            <option key={sev.Id} value={sev.Title}>{sev.Title}</option>
          ))}
        </select>
        <select className={styles.input} style={{ width: '140px', marginBottom: 0, padding: '8px', height: '38px' }} value={sortOrder} onChange={(e) => setSortOrder(e.target.value)}>
          <option value="Newest">Newest First</option>
          <option value="Oldest">Oldest First</option>
        </select>
      </div>

      <div style={{ overflowX: 'auto', border: '1px solid #eee', borderRadius: '4px' }}>
        <table style={{ width: '100%', borderCollapse: 'collapse', whiteSpace: 'nowrap', fontSize: '14px' }}>
          <thead>
            <tr>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '90px' }}>Ticket Id</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', whiteSpace: 'normal', minWidth: '140px' }}>Title</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', whiteSpace: 'normal', maxWidth: '250px' }}>Description</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '150px' }}>Category</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '150px' }}>Subcategory</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '100px' }}>Severity</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '110px' }}>Status</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '120px' }}>Created Date</th>
              <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '70px' }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {isLoadingTickets ? (
              <tr>
                <td colSpan={9} style={{ textAlign: 'center', padding: '40px', color: '#666' }}>
                  Loading your tickets...
                </td>
              </tr>
            ) : filteredTickets.length === 0 ? (
              <tr>
                <td colSpan={9} style={{ textAlign: 'center', padding: '20px', color: '#666' }}>
                  No tickets match your filters.
                </td>
              </tr>
            ) : (
              filteredTickets.map(t => (
                <tr key={t.id} style={{ borderBottom: '1px solid #f0f0f0' }}>
                  <td style={{ verticalAlign: 'middle', fontWeight: 600, color: '#333', padding: '12px 10px' }}>{t.ticketIdDisplay}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px', whiteSpace: 'normal', fontWeight: 600 }}>{t.title}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px', whiteSpace: 'normal', maxWidth: '250px', textOverflow: 'ellipsis', overflow: 'hidden', color: '#666' }}>
                    {t.description.length > 60 ? t.description.substring(0, 60) + '...' : t.description}
                  </td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>{t.category}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>{t.subcategory}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>{getPriorityBadge(t.priority)}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>{getStatusBadge(t.status)}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>{t.created}</td>
                  <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                    <button className={styles.actionLink} onClick={() => handleViewClick(t)}>View</button>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};
