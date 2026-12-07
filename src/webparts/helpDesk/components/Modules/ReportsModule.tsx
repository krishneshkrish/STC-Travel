import * as React from 'react';
import styles from '../wireframe.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService, ISLADetail } from '../../services/SPService';
import { ITicket, mapSharePointTicket } from './TicketsModule';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { CurrencyHelper } from '../../services/CurrencyHelper';
import { SlaHelper } from '../../services/SlaHelper';

export interface IReportsModuleProps {
  context: WebPartContext;
  user: IUserInfo;
}

const getClassification = (materialType: string, choices: string[]): string => {
  if (!materialType) return 'Others';
  const normalizedChoices = choices
    .map(c => c.trim().toLowerCase())
    .filter(c => c !== 'others');
  const normalizedInput = materialType.trim().toLowerCase();
  const matchIndex = normalizedChoices.indexOf(normalizedInput);
  if (matchIndex !== -1) {
    return choices.filter(c => c.trim().toLowerCase() !== 'others')[matchIndex];
  }
  return 'Others';
};

const normalizeDepartment = (dept: string): string => {
  if (!dept) return 'Other';
  const d = dept.trim().toLowerCase();
  if (d === 'it' || d === 'it support' || d === 'information technology' || d === 'it department') {
    return 'IT';
  }
  if (d === 'hr' || d === 'human resources' || d === 'hr department') {
    return 'HR';
  }
  if (d === 'engineering' || d === 'engg') {
    return 'Engineering';
  }
  if (d === 'finance' || d === 'accounts') {
    return 'Finance';
  }
  if (d === 'sales' || d === 'marketing') {
    return 'Sales & Marketing';
  }
  // Title-case default
  return dept.trim().split(/\s+/).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ');
};

export const ReportsModule: React.FC<IReportsModuleProps> = ({ context, user }) => {
  const [tickets, setTickets] = React.useState<ITicket[]>([]);
  const [prs, setPrs] = React.useState<any[]>([]);
  const [logs, setLogs] = React.useState<any[]>([]);
  const [slaDetails, setSlaDetails] = React.useState<ISLADetail[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [isLogsLoading, setIsLogsLoading] = React.useState<boolean>(true);
  const [isModalOpen, setIsModalOpen] = React.useState<boolean>(false);
  const [isPurchaseModalOpen, setIsPurchaseModalOpen] = React.useState<boolean>(false);
  const [activePurchaseTab, setActivePurchaseTab] = React.useState<'materials' | 'budget'>('materials');
  const [currentPage, setCurrentPage] = React.useState<number>(1);
  const logsPerPage = 10;

  // Unified Advanced Analytics Filter States
  const [datePreset, setDatePreset] = React.useState<string>('All');
  const [startDate, setStartDate] = React.useState<string>('');
  const [endDate, setEndDate] = React.useState<string>('');
  const [selectedAgent, setSelectedAgent] = React.useState<string>('All');
  const [selectedSlaAgent, setSelectedSlaAgent] = React.useState<string>('All');
  const [selectedMaterial, setSelectedMaterial] = React.useState<string>('All');
  const [selectedDepartment, setSelectedDepartment] = React.useState<string>('All');

  // Audit Logs Filter States
  const [auditUserFilter, setAuditUserFilter] = React.useState<string>('All');
  const [auditRoleFilter, setAuditRoleFilter] = React.useState<string>('All');
  const [auditDatePreset, setAuditDatePreset] = React.useState<string>('All');
  const [auditStartDate, setAuditStartDate] = React.useState<string>('');
  const [auditEndDate, setAuditEndDate] = React.useState<string>('');
  const [materialTypeChoices, setMaterialTypeChoices] = React.useState<string[]>([]);
  const [yearlyBudget, setYearlyBudget] = React.useState<number>(5000000);
  const [actualSpend, setActualSpend] = React.useState<number>(0);
  const [balance, setBalance] = React.useState<number>(5000000);

  React.useEffect(() => {
    const loadReportsData = async (): Promise<void> => {
      try {
        const spService = new SPService(context);
        const matChoices = await spService.getMaterialTypeChoices().catch(err => {
          console.error("Failed to load material type choices:", err);
          return ['Others'];
        });
        setMaterialTypeChoices(matChoices);
        let rawTickets: any[] = [];
        let rawPrs: any[] = [];
        let rawLogs: any[] = [];
        let rawSla: any[] = [];

        if (user.role === UserRole.SuperAdmin) {
          const [t, l, s] = await Promise.all([
            spService.getUserTickets(),
            spService.getUserLogs().catch(err => {
              console.error("Failed to load user logs:", err);
              return [];
            }),
            spService.getSLADetails().catch(err => {
              console.error("Failed to load SLA details:", err);
              return [];
            })
          ]);
          rawTickets = t;
          rawLogs = l;
          rawSla = s;
        } else if (user.role === UserRole.PurchaseAdmin) {
          const [fetchedPrs, budgetDetails] = await Promise.all([
            spService.getPurchaseRequests(),
            spService.getBudgetData().catch(err => {
              console.warn("Failed to fetch yearly budget details from list, using default:", err);
              const saved = localStorage.getItem('yearlyBudgetAllocation');
              const budgetVal = saved ? Number(saved) : 5000000;
              return { budget: budgetVal, actualSpend: 0, balance: budgetVal };
            })
          ]);
          rawPrs = fetchedPrs;
          setYearlyBudget(budgetDetails.budget);
          setActualSpend(budgetDetails.actualSpend);
          setBalance(budgetDetails.balance);
        }

        const mapped = rawTickets.map(mapSharePointTicket);
        setTickets(mapped);
        setPrs(rawPrs);
        setLogs(rawLogs);
        setSlaDetails(rawSla);
      } catch (err) {
        console.error("Failed to load reports data:", err);
      } finally {
        setIsLoading(false);
        setIsLogsLoading(false);
      }
    };

    loadReportsData().catch(err => console.error("Unhandled promise rejection in reports:", err));
  }, [context, user]);

  React.useEffect(() => {
    const approved = prs.filter(p => {
      const s = (p.status || '').toLowerCase();
      return s === 'purchase initiated' || s === 'closed';
    });
    const calculated = approved.reduce((sum, p) => {
      const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
      return sum + CurrencyHelper.getINRAmount(amt, p.currency);
    }, 0);
    setActualSpend(calculated);
    setBalance(yearlyBudget - calculated);

    if (prs.length > 0) {
      const spService = new SPService(context);
      spService.updateYearlyBudget(yearlyBudget, calculated, yearlyBudget - calculated)
        .catch(err => console.warn("Failed to auto-sync updated actual spend to SharePoint:", err));
    }
  }, [prs, yearlyBudget, context]);

  const downloadAuditLogs = (): void => {
    if (filteredLogs.length === 0) {
      alert("No matching audit logs available to download.");
      return;
    }
    let csv = "Timestamp,User,Role,Action\n";
    filteredLogs.forEach(l => {
      const sanitizedUser = (l.user || '').replace(/"/g, '""');
      const sanitizedAction = (l.action || '').replace(/"/g, '""');
      csv += `"${l.timestamp}","${sanitizedUser}","${l.role || ''}","${sanitizedAction}"\n`;
    });

    try {
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `IT_HelpDesk_Audit_Logs_${new Date().toISOString().split('T')[0]}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      const spService = new SPService(context);
      spService.logUserAction("Downloaded Audit Logs as CSV").catch(e => console.error("Error logging action:", e));
    } catch (e) {
      console.error("Error generating CSV download:", e);
      alert("Failed to download CSV: " + (e as Error).message);
    }
  };

  // Helpers
  const parseDateString = (dateStr: string): Date | null => {
    if (!dateStr) return null;
    const d = new Date(dateStr);
    if (!isNaN(d.getTime())) return d;
    const parts = dateStr.split(' ');
    if (parts.length === 3) {
      const day = parseInt(parts[0], 10);
      const months: { [key: string]: number } = {
        Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5,
        Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11
      };
      const month = months[parts[1]];
      const year = parseInt(parts[2], 10);
      if (!isNaN(day) && month !== undefined && !isNaN(year)) {
        return new Date(year, month, day);
      }
    }
    return null;
  };

  const isWithinDateRange = React.useCallback((dateObj: Date | null): boolean => {
    if (!dateObj) return true;

    let start: Date | null = null;
    let end: Date | null = null;

    if (datePreset === 'Today') {
      start = new Date();
      start.setHours(0, 0, 0, 0);
      end = new Date();
      end.setHours(23, 59, 59, 999);
    } else if (datePreset === 'ThisMonth') {
      const now = new Date();
      start = new Date(now.getFullYear(), now.getMonth(), 1);
      end = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999);
    } else if (datePreset === 'Last30Days') {
      start = new Date();
      start.setDate(start.getDate() - 30);
      start.setHours(0, 0, 0, 0);
      end = new Date();
      end.setHours(23, 59, 59, 999);
    } else if (datePreset === 'ThisYear') {
      const now = new Date();
      start = new Date(now.getFullYear(), 0, 1);
      end = new Date(now.getFullYear(), 11, 31, 23, 59, 59, 999);
    } else if (datePreset === 'Custom') {
      if (startDate) {
        start = new Date(startDate);
        start.setHours(0, 0, 0, 0);
      }
      if (endDate) {
        end = new Date(endDate);
        end.setHours(23, 59, 59, 999);
      }
    }

    if (start && dateObj < start) return false;
    if (end && dateObj > end) return false;
    return true;
  }, [datePreset, startDate, endDate]);

  // Extract Option Lists Dynamically
  const uniqueAgents = React.useMemo(() => {
    const agentsMapLocal = new Map<string, string>(); // Email -> Name
    tickets.forEach(t => {
      const email = t.assignedAgentEmail || 'unassigned@nestgroup.com';
      const name = t.assignedAgentName || 'Unassigned';
      agentsMapLocal.set(email, name);
    });
    const result: { email: string; name: string }[] = [];
    agentsMapLocal.forEach((name: string, email: string) => {
      result.push({ email, name });
    });
    return result.sort((a: { email: string; name: string }, b: { email: string; name: string }) => a.name.localeCompare(b.name));
  }, [tickets]);


  const filterOptions = React.useMemo(() => {
    // Separate Others from the rest, put it last
    const withoutOthers = materialTypeChoices.filter((c: string) => c.trim().toLowerCase() !== 'others');
    const othersMatches = materialTypeChoices.filter((c: string) => c.trim().toLowerCase() === 'others');
    const othersEntry: string | undefined = othersMatches.length > 0 ? othersMatches[0] : undefined;
    const options: string[] = [...withoutOthers];
    if (othersEntry) options.push(othersEntry);
    // If the current selectedMaterial is a custom value not in the list, insert it before Others
    if (selectedMaterial !== 'All' && options.indexOf(selectedMaterial) === -1) {
      options.splice(options.length - (othersEntry ? 1 : 0), 0, selectedMaterial);
    }
    return options;
  }, [materialTypeChoices, selectedMaterial]);


  const uniqueDepartments = React.useMemo(() => {
    const deptsSet = new Set<string>();
    prs.forEach(p => {
      if (p.department) deptsSet.add(normalizeDepartment(p.department));
    });
    tickets.forEach(t => {
      if (t.requesterDepartment) deptsSet.add(normalizeDepartment(t.requesterDepartment));
    });
    const result: string[] = [];
    deptsSet.forEach((dept: string) => {
      result.push(dept);
    });
    return result.sort();
  }, [prs, tickets]);

  // Filtered Datasets
  const filteredTickets = React.useMemo(() => {
    return tickets.filter(t => {
      const ticketDate = t.rawCreated ? new Date(t.rawCreated) : parseDateString(t.created);
      if (!isWithinDateRange(ticketDate)) return false;

      if (selectedAgent !== 'All') {
        const agentEmail = t.assignedAgentEmail || 'unassigned@nestgroup.com';
        const agentName = t.assignedAgentName || 'Unassigned';
        if (agentEmail !== selectedAgent && agentName !== selectedAgent) return false;
      }

      if (selectedDepartment !== 'All') {
        const dept = t.requesterDepartment || '';
        if (normalizeDepartment(dept).toLowerCase() !== selectedDepartment.toLowerCase()) return false;
      }

      return true;
    });
  }, [tickets, selectedAgent, selectedDepartment, isWithinDateRange]);

  const filteredPrs = React.useMemo(() => {
    return prs.filter(p => {
      const statusLower = (p.status || '').toLowerCase();
      if (statusLower !== 'purchase initiated' && statusLower !== 'closed') return false;

      const prDate = parseDateString(p.created);
      if (!isWithinDateRange(prDate)) return false;

      if (selectedMaterial !== 'All') {
        const classified = getClassification(p.materialType, materialTypeChoices);
        const isDefaultChoice = materialTypeChoices
          .map(c => c.trim().toLowerCase())
          .filter(c => c !== 'others')
          .indexOf(selectedMaterial.toLowerCase()) !== -1;

        if (isDefaultChoice || selectedMaterial === 'Others') {
          if (classified !== selectedMaterial) return false;
        } else {
          if ((p.materialType || '').toLowerCase() !== selectedMaterial.toLowerCase()) return false;
        }
      }

      if (selectedDepartment !== 'All') {
        const dept = p.department || '';
        if (normalizeDepartment(dept).toLowerCase() !== selectedDepartment.toLowerCase()) return false;
      }

      return true;
    });
  }, [prs, selectedMaterial, selectedDepartment, isWithinDateRange, materialTypeChoices]);

  const uniqueLogUsers = React.useMemo(() => {
    const usersSet = new Set<string>();
    logs.forEach(l => {
      if (l.user) {
        usersSet.add(l.user.trim());
      }
    });
    const result: string[] = [];
    usersSet.forEach(u => result.push(u));
    return result.sort();
  }, [logs]);

  const uniqueLogRoles = React.useMemo(() => {
    const rolesSet = new Set<string>();
    logs.forEach(l => {
      if (l.role) {
        rolesSet.add(l.role.trim());
      }
    });
    const result: string[] = [];
    rolesSet.forEach(r => result.push(r));
    return result.sort();
  }, [logs]);

  const isLogWithinDateRange = React.useCallback((dateObj: Date | null): boolean => {
    if (!dateObj) return true;

    let start: Date | null = null;
    let end: Date | null = null;

    if (auditDatePreset === 'Today') {
      start = new Date();
      start.setHours(0, 0, 0, 0);
      end = new Date();
      end.setHours(23, 59, 59, 999);
    } else if (auditDatePreset === 'ThisMonth') {
      const now = new Date();
      start = new Date(now.getFullYear(), now.getMonth(), 1);
      end = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999);
    } else if (auditDatePreset === 'Last30Days') {
      start = new Date();
      start.setDate(start.getDate() - 30);
      start.setHours(0, 0, 0, 0);
      end = new Date();
      end.setHours(23, 59, 59, 999);
    } else if (auditDatePreset === 'ThisYear') {
      const now = new Date();
      start = new Date(now.getFullYear(), 0, 1);
      end = new Date(now.getFullYear(), 11, 31, 23, 59, 59, 999);
    } else if (auditDatePreset === 'Custom') {
      if (auditStartDate) {
        start = new Date(auditStartDate);
        start.setHours(0, 0, 0, 0);
      }
      if (auditEndDate) {
        end = new Date(auditEndDate);
        end.setHours(23, 59, 59, 999);
      }
    }

    if (start && dateObj < start) return false;
    if (end && dateObj > end) return false;
    return true;
  }, [auditDatePreset, auditStartDate, auditEndDate]);

  const filteredLogs = React.useMemo(() => {
    return logs.filter(l => {
      // 1. User Filter
      if (auditUserFilter !== 'All' && l.user !== auditUserFilter) {
        return false;
      }
      // 2. Role Filter
      if (auditRoleFilter !== 'All' && l.role !== auditRoleFilter) {
        return false;
      }
      // 3. Date Filter
      const logDate = l.timestamp ? new Date(l.timestamp) : null;
      if (!isLogWithinDateRange(logDate)) {
        return false;
      }
      return true;
    });
  }, [logs, auditUserFilter, auditRoleFilter, isLogWithinDateRange]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [auditUserFilter, auditRoleFilter, auditDatePreset, auditStartDate, auditEndDate]);

  // Calculations
  const totalTickets = filteredTickets.length;
  const resolvedCount = filteredTickets.filter(t => t.status === 'Resolved' || t.status === 'Closed').length;
  const inProgressCount = filteredTickets.filter(t => t.status === 'In Progress').length;


  // Dynamic Material Classification aggregation
  const materialMap: { [type: string]: number } = {};
  filteredPrs.forEach(p => {
    let type = getClassification(p.materialType, materialTypeChoices);
    const isDefaultChoice = materialTypeChoices
      .map(c => c.trim().toLowerCase())
      .filter(c => c !== 'others')
      .indexOf(selectedMaterial.toLowerCase()) !== -1;

    if (selectedMaterial === 'Others' || (selectedMaterial !== 'All' && !isDefaultChoice)) {
      type = p.materialType || 'Others';
    }
    materialMap[type] = (materialMap[type] || 0) + 1;
  });

  const totalPrs = filteredPrs.length;
  const materialBreakdown = Object.keys(materialMap).map((type, idx) => {
    const count = materialMap[type];
    const percent = totalPrs > 0 ? (count / totalPrs) * 100 : 0;

    // Aesthetic colors
    const colors = ['#4f46e5', '#10b981', '#f59e0b', '#ec4899', '#8b5cf6', '#64748b'];
    const color = colors[idx % colors.length];

    // Badge styling icons
    let icon = '📦';
    const lowerType = type.toLowerCase();
    if (lowerType.indexOf('laptop') !== -1 || lowerType.indexOf('hardware') !== -1) icon = '💻';
    else if (lowerType.indexOf('access') !== -1 || lowerType.indexOf('cable') !== -1) icon = '🔌';
    else if (lowerType.indexOf('soft') !== -1 || lowerType.indexOf('license') !== -1) icon = '💿';

    return {
      type,
      count,
      percent,
      color,
      icon
    };
  }).sort((a, b) => b.count - a.count);

  // Dynamic Budget vs Actuals calculations
  const totalBudget = yearlyBudget; // Consider total budget for all time
  const filteredPrSpend = React.useMemo(() => {
    return filteredPrs.reduce((sum, p) => {
      const amt = p.quoteAmount !== null && p.quoteAmount !== undefined ? Number(p.quoteAmount) : Number(p.totalValue || 0);
      return sum + CurrencyHelper.getINRAmount(amt, p.currency);
    }, 0);
  }, [filteredPrs]);

  const displaySpend = (selectedDepartment !== 'All' || selectedMaterial !== 'All') ? filteredPrSpend : actualSpend;
  const displayBalance = (selectedDepartment !== 'All' || selectedMaterial !== 'All') ? (totalBudget - filteredPrSpend) : balance;
  const displayBudget = displaySpend > totalBudget ? displaySpend * 1.25 : totalBudget;
  const budgetHeight = Math.round((totalBudget / displayBudget) * 50);
  const actualHeight = Math.round((displaySpend / displayBudget) * 50);

  // Material Classification SVG slice offsets
  let cumulativeMaterialPercent = 0;
  const materialSlices = materialBreakdown.map(item => {
    const strokeDasharray = `${item.percent} ${100 - item.percent}`;
    const strokeDashoffset = 100 - cumulativeMaterialPercent + 25; // Shift to 12 o'clock
    cumulativeMaterialPercent += item.percent;
    return {
      ...item,
      strokeDasharray,
      strokeDashoffset
    };
  });

  // Group by agent
  const agentMap: { [email: string]: { name: string; total: number; resolved: number } } = {};
  filteredTickets.forEach(t => {
    const name = t.assignedAgentName || 'Unassigned';
    const email = t.assignedAgentEmail || 'unassigned@nestgroup.com';
    if (!agentMap[email]) {
      agentMap[email] = { name, total: 0, resolved: 0 };
    }
    agentMap[email].total += 1;
    if (t.status === 'Resolved' || t.status === 'Closed') {
      agentMap[email].resolved += 1;
    }
  });

  const agentsBreakdown = Object.keys(agentMap).map((email, idx) => {
    const info = agentMap[email];
    const percent = totalTickets > 0 ? (info.total / totalTickets) * 100 : 0;

    // Aesthetic colors
    const colors = ['#4f46e5', '#10b981', '#f59e0b', '#f43f5e', '#8b5cf6', '#64748b'];
    const color = colors[idx % colors.length];

    return {
      email,
      name: info.name,
      total: info.total,
      resolved: info.resolved,
      color,
      percent,
      completionRate: info.total > 0 ? Math.round((info.resolved / info.total) * 100) : 0
    };
  }).sort((a, b) => b.total - a.total);

  // SVG pie chart rendering elements (circular stroke offsets)
  let cumulativePercent = 0;
  const slices = agentsBreakdown.map(agent => {
    const strokeDasharray = `${agent.percent} ${100 - agent.percent}`;
    const strokeDashoffset = 100 - cumulativePercent + 25; // Shift to 12 o'clock
    cumulativePercent += agent.percent;
    return {
      ...agent,
      strokeDasharray,
      strokeDashoffset
    };
  });

  // Download Performance CSV
  const downloadPerformanceReport = (): void => {
    if (filteredTickets.length === 0) {
      alert("No data available to download.");
      return;
    }
    let csv = "Ticket ID,Title,Category,Subcategory,Status,Priority,Created Date,Assigned Agent,Assigned Agent Email\n";
    filteredTickets.forEach(t => {
      csv += `"${t.ticketIdDisplay}","${t.title.replace(/"/g, '""')}","${t.category}","${t.subcategory}","${t.status}","${t.priority}","${t.created}","${t.assignedAgentName || 'Unassigned'}","${t.assignedAgentEmail || ''}"\n`;
    });

    try {
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `IT_HelpDesk_Performance_Report_${new Date().toISOString().split('T')[0]}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      const spService = new SPService(context);
      spService.logUserAction("Downloaded Performance Report as CSV").catch(e => console.error("Error logging action:", e));
    } catch (e) {
      console.error("Error generating CSV download:", e);
      alert("Failed to download CSV: " + (e as Error).message);
    }
  };


  // Download Purchase CSV (Real data from SharePoint PR list)
  const downloadPurchaseReport = (): void => {
    if (filteredPrs.length === 0) {
      alert("No purchase request data available to download.");
      return;
    }
    let csv = "Purchase Request ID,Material Type,Division,Department,Business Unit,Total Amount,Currency,Status,Requested Date,Required By,Created Date,Last Updated\n";
    filteredPrs.forEach(p => {
      csv += `"${p.prNumber}","${(p.materialType || '').replace(/"/g, '""')}","${p.division}","${p.department}","${p.businessUnit}",${p.totalValue},"${p.currency}","${p.status}","${p.requestedDate}","${p.requiredBy || ''}","${p.created}","${p.updated}"\n`;
    });

    try {
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `IT_HelpDesk_Purchase_Report_${new Date().toISOString().split('T')[0]}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      const spService = new SPService(context);
      spService.logUserAction("Downloaded Purchase Report as CSV").catch(e => console.error("Error logging action:", e));
    } catch (e) {
      console.error("Error generating CSV download:", e);
      alert("Failed to download CSV: " + (e as Error).message);
    }
  };

  // SLA Calculations and Data Helpers
  const slaTicketsData = React.useMemo(() => {
    return tickets.map(t => {
      const evalData = SlaHelper.evaluateTicketSla(t, slaDetails);
      return {
        ...t,
        ...evalData
      };
    });
  }, [tickets, slaDetails]);

  const totalSlaTickets = slaTicketsData.filter(t => t.hasSla).length;
  const responseBreachedCount = slaTicketsData.filter(t => t.hasSla && t.responseBreached).length;
  const resolutionBreachedCount = slaTicketsData.filter(t => t.hasSla && t.resolutionBreached).length;
  const breachedSlaCount = slaTicketsData.filter(t => t.hasSla && t.isSlaBreached).length;
  const metSlaCount = totalSlaTickets - breachedSlaCount;
  const totalSlaComplianceRate = totalSlaTickets > 0 ? Math.round((metSlaCount / totalSlaTickets) * 100) : 100;

  const agentSlaBreakdown = React.useMemo(() => {
    const map: { [email: string]: { name: string; email: string; total: number; responseBreaches: number; resolutionBreaches: number; totalBreached: number } } = {};

    slaTicketsData.forEach(t => {
      if (!t.hasSla) return;
      const email = t.assignedAgentEmail || 'unassigned@nestgroup.com';
      const name = t.assignedAgentName || 'Unassigned';
      if (!map[email]) {
        map[email] = { name, email, total: 0, responseBreaches: 0, resolutionBreaches: 0, totalBreached: 0 };
      }
      map[email].total += 1;
      if (t.responseBreached) map[email].responseBreaches += 1;
      if (t.resolutionBreached) map[email].resolutionBreaches += 1;
      if (t.isSlaBreached) map[email].totalBreached += 1;
    });

    return Object.keys(map).map(email => {
      const info = map[email];
      const met = info.total - info.totalBreached;
      const complianceRate = info.total > 0 ? Math.round((met / info.total) * 100) : 100;
      return {
        ...info,
        met,
        complianceRate
      };
    }).sort((a, b) => b.total - a.total);
  }, [slaTicketsData]);

  const filteredAgentSlaBreakdown = React.useMemo(() => {
    if (selectedSlaAgent === 'All') return agentSlaBreakdown;
    return agentSlaBreakdown.filter(a => a.email === selectedSlaAgent);
  }, [agentSlaBreakdown, selectedSlaAgent]);

  const downloadTotalSlaReport = (): void => {
    if (slaTicketsData.length === 0) {
      alert("No SLA data available to download.");
      return;
    }
    let csv = "Ticket ID,Title,Status,Priority,Assigned Agent,Assigned Agent Email,Created Date,Response Target (Mins),Actual Response (Mins),Response SLA,Resolution Target (Mins),Actual Resolution (Mins),Resolution SLA,Overall SLA\n";
    slaTicketsData.forEach(t => {
      const respSla = t.responseBreached ? "Breached" : (t.actualResponseMinute !== undefined ? "Met" : "Pending");
      const resolSla = t.resolutionBreached ? "Breached" : (t.actualResolutionMinutes !== undefined ? "Met" : "Pending");
      const overallSla = t.isSlaBreached ? "Breached" : "Met";

      csv += `"${t.ticketIdDisplay}","${t.title.replace(/"/g, '""')}","${t.status}","${t.priority}","${t.assignedAgentName || 'Unassigned'}","${t.assignedAgentEmail || ''}","${t.created}",${t.responseTargetMins || 0},${t.actualResponseMinute !== undefined ? t.actualResponseMinute : 'N/A'},"${respSla}",${t.resolutionTargetMins || 0},${t.actualResolutionMinutes !== undefined ? t.actualResolutionMinutes : 'N/A'},"${resolSla}","${overallSla}"\n`;
    });

    try {
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `IT_HelpDesk_Total_SLA_Report_${new Date().toISOString().split('T')[0]}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      const spService = new SPService(context);
      spService.logUserAction("Downloaded Total SLA Report as CSV").catch(e => console.error("Error logging action:", e));
    } catch (e) {
      console.error("Error generating CSV download:", e);
      alert("Failed to download CSV: " + (e as Error).message);
    }
  };

  const downloadAgentSlaReport = (): void => {
    const dataToExport = selectedSlaAgent === 'All'
      ? agentSlaBreakdown
      : agentSlaBreakdown.filter(a => a.email === selectedSlaAgent);

    if (dataToExport.length === 0) {
      alert("No agent SLA data available to download.");
      return;
    }
    let csv = "Agent Name,Agent Email,Total Tickets,Response Breaches,Resolution Breaches,Total Breached Tickets,Met SLA Count,Compliance Rate (%)\n";
    dataToExport.forEach(a => {
      csv += `"${a.name.replace(/"/g, '""')}","${a.email}",${a.total},${a.responseBreaches},${a.resolutionBreaches},${a.totalBreached},${a.met},"${a.complianceRate}%"\n`;
    });

    try {
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `Agent_Performance_Report_${new Date().toISOString().split('T')[0]}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      const spService = new SPService(context);
      spService.logUserAction("Downloaded Agent Performance Report as CSV").catch(e => console.error("Error logging action:", e));
    } catch (e) {
      console.error("Error generating CSV download:", e);
      alert("Failed to download CSV: " + (e as Error).message);
    }
  };

  // Pagination
  const indexOfLastLog = currentPage * logsPerPage;
  const indexOfFirstLog = indexOfLastLog - logsPerPage;
  const currentLogs = filteredLogs.slice(indexOfFirstLog, indexOfLastLog);
  const totalPages = Math.ceil(filteredLogs.length / logsPerPage);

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
        <p style={{ marginTop: '12px', color: '#64748b', fontSize: '14px', fontWeight: 500 }}>Loading reports metrics...</p>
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
      <h1 className={styles.pageHeader}>
        <span>Reports</span>
        {user.role === UserRole.SuperAdmin && (
          <button
            onClick={downloadTotalSlaReport}
            className={styles.primaryButton}
            style={{ fontSize: '14px', fontWeight: 600, padding: '8px 16px', textTransform: 'none' }}
          >
            📥 Total consolidated report
          </button>
        )}
      </h1>

      {/* Performance Reports Section */}
      {user.role === UserRole.SuperAdmin && (
        <div style={{ marginBottom: '40px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h2 style={{ fontSize: '1.25rem', fontWeight: 600, color: '#1e293b' }}>Ticket Summary</h2>
            <button className={styles.primaryButton} onClick={downloadPerformanceReport}>
              Total Ticket Summary Report
            </button>
          </div>
          <div className={styles.grid}>
            <div className={styles.card}>
              <h3>Total Tickets</h3>
              <div className={styles.value}>{totalTickets}</div>
              <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>Tickets logged to date</p>
            </div>
            <div className={styles.card}>
              <h3>Resolved</h3>
              <div className={styles.value} style={{ color: '#22c55e' }}>{resolvedCount}</div>
              <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>Closed successfully</p>
            </div>
            <div className={styles.card}>
              <h3>In Progress</h3>
              <div className={styles.value} style={{ color: '#f97316' }}>{inProgressCount}</div>
              <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>Awaiting resolution</p>
            </div>
          </div>

          {/* SLA Reports Sub-section */}
          <div style={{ marginTop: '30px', paddingTop: '24px', borderTop: '1.5px dashed #cbd5e1' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '12px' }}>
              <div>
                <h3 style={{ fontSize: '1.1rem', fontWeight: 600, color: '#1e293b', margin: 0 }}>SLA Compliance & Target Performance</h3>
                <p style={{ fontSize: '13px', color: '#64748b', margin: '2px 0 0 0' }}>Track response and resolution targets and breaches across all agents.</p>
              </div>
              {/* Download button moved to Agent-wise list filter header */}
            </div>

            {/* SLA Stats Grid */}
            <div className={styles.grid} style={{ marginBottom: '24px' }}>
              <div className={styles.card} style={{ border: '1.5px solid #0f172a', boxShadow: '3px 3px 0px #0f172a' }}>
                <h3>SLA Compliance Rate</h3>
                <div className={styles.value} style={{ color: totalSlaComplianceRate >= 80 ? '#22c55e' : totalSlaComplianceRate >= 50 ? '#f59e0b' : '#ef4444' }}>
                  {totalSlaComplianceRate}%
                </div>
                <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>{metSlaCount} of {totalSlaTickets} tickets met all SLA targets</p>
              </div>
              <div className={styles.card} style={{ border: '1.5px solid #0f172a', boxShadow: '3px 3px 0px #0f172a' }}>
                <h3>Response SLA Breaches</h3>
                <div className={styles.value} style={{ color: responseBreachedCount > 0 ? '#ef4444' : '#22c55e' }}>{responseBreachedCount}</div>
                <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>Tickets with response time breach</p>
              </div>
              <div className={styles.card} style={{ border: '1.5px solid #0f172a', boxShadow: '3px 3px 0px #0f172a' }}>
                <h3>Resolution SLA Breaches</h3>
                <div className={styles.value} style={{ color: resolutionBreachedCount > 0 ? '#ef4444' : '#22c55e' }}>{resolutionBreachedCount}</div>
                <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>Tickets with resolution time breach</p>
              </div>
              <div
                className={styles.card}
                style={{ position: 'relative', overflow: 'hidden', border: '1.5px solid #0f172a', boxShadow: '3px 3px 0px #0f172a', padding: '16px' }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', width: '100%', marginBottom: '8px' }}>
                  <h3 style={{ margin: 0, fontSize: '12px' }}>Agent Performance</h3>
                  <button
                    onClick={() => setIsModalOpen(true)}
                    style={{
                      background: 'none',
                      border: 'none',
                      color: '#2563eb',
                      fontSize: '11px',
                      fontWeight: 700,
                      cursor: 'pointer',
                      padding: '2px 6px',
                      borderRadius: '4px'
                    }}
                    title="View detailed agent analytics and scorecards"
                  >
                    Maximize ↗
                  </button>
                </div>

                <div style={{ width: '80px', height: '80px', margin: '10px auto', position: 'relative' }}>
                  <svg viewBox="0 0 36 36" style={{ transform: 'rotate(-90deg)', width: '100%', height: '100%' }}>
                    {slices.length === 0 ? (
                      <circle cx="18" cy="18" r="15.915" fill="#f3f4f6" />
                    ) : (
                      slices.map((slice: any, i: number) => {
                        const isSelected = selectedAgent === slice.email;
                        const isDimmed = selectedAgent !== 'All' && !isSelected;
                        return (
                          <circle
                            key={i}
                            cx="18"
                            cy="18"
                            r="15.915"
                            fill="transparent"
                            stroke={slice.color}
                            strokeWidth={isSelected ? "5.5" : "4"}
                            strokeDasharray={slice.strokeDasharray}
                            strokeDashoffset={slice.strokeDashoffset}
                            style={{
                              cursor: 'pointer',
                              opacity: isDimmed ? 0.35 : 1,
                              transition: 'all 0.2s ease'
                            }}
                            onClick={(e: React.MouseEvent<SVGCircleElement>) => {
                              e.stopPropagation();
                              setSelectedAgent(isSelected ? 'All' : slice.email);
                            }}
                          >
                            <title>{`Click to filter: ${slice.name} (${slice.total} tickets)`}</title>
                          </circle>
                        );
                      })
                    )}
                  </svg>
                </div>

                <div style={{ display: 'flex', flexDirection: 'column', gap: '3px', fontSize: '10px', width: '100%', marginTop: '6px' }}>
                  {agentsBreakdown.slice(0, 2).map((agent, idx) => {
                    const isSelected = selectedAgent === agent.email;
                    return (
                      <div
                        key={idx}
                        onClick={(e) => {
                          e.stopPropagation();
                          setSelectedAgent(isSelected ? 'All' : agent.email);
                        }}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '4px',
                          cursor: 'pointer',
                          opacity: selectedAgent !== 'All' && !isSelected ? 0.4 : 1,
                          fontWeight: isSelected ? 700 : 500,
                          color: isSelected ? '#2563eb' : '#475569'
                        }}
                      >
                        <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: agent.color }} />
                        <span style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', flex: 1, textAlign: 'left' }}>{agent.name}</span>
                        <span>{agent.total}</span>
                      </div>
                    );
                  })}
                  {agentsBreakdown.length > 2 && (
                    <div style={{ fontSize: '9px', color: '#64748b', textAlign: 'center', marginTop: '2px' }}>
                      +{agentsBreakdown.length - 2} more agents
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Agent-wise SLA table */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px', flexWrap: 'wrap', gap: '12px', marginTop: '20px' }}>
              <h4 style={{ fontSize: '0.95rem', fontWeight: 600, color: '#334155', margin: 0 }}>Agent-wise SLA Performance</h4>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                {/* Agent Filter */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <label style={{ fontSize: '12px', fontWeight: 600, color: '#475569' }}>Filter Agent:</label>
                  <select
                    value={selectedSlaAgent}
                    onChange={(e) => setSelectedSlaAgent(e.target.value)}
                    style={{
                      padding: '6px 10px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff'
                    }}
                  >
                    <option value="All">All Agents</option>
                    {agentSlaBreakdown.map((ag, i) => (
                      <option key={i} value={ag.email}>{ag.name}</option>
                    ))}
                  </select>
                </div>
                {/* Download Performance Report Button */}
                <button
                  onClick={downloadAgentSlaReport}
                  className={styles.primaryButton}
                  style={{
                    padding: '6px 12px',
                    fontSize: '12px',
                    fontWeight: 600,
                    backgroundColor: '#10b981',
                    border: '1.5px solid #0f172a',
                    borderRadius: '6px',
                    color: '#ffffff',
                    cursor: 'pointer',
                    boxShadow: '1.5px 1.5px 0px #0f172a',
                    transition: 'all 0.15s ease'
                  }}
                >
                  📥 Agent Performance Report
                </button>
              </div>
            </div>
            <div style={{ overflowX: 'auto', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '3px 3px 0px #0f172a', backgroundColor: '#ffffff', marginBottom: '20px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', textAlign: 'left' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1.5px solid #0f172a' }}>
                    <th style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 700 }}>Agent Name</th>
                    <th style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 700, textAlign: 'center' }}>Total Tickets</th>
                    <th style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 700, textAlign: 'center' }}>Response Breaches</th>
                    <th style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 700, textAlign: 'center' }}>Resolution Breaches</th>
                    <th style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 700, textAlign: 'center' }}>Compliance Rate</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredAgentSlaBreakdown.length === 0 ? (
                    <tr>
                      <td colSpan={5} style={{ textAlign: 'center', padding: '16px', color: '#64748b', fontStyle: 'italic' }}>
                        No SLA-tracked tickets assigned to agents.
                      </td>
                    </tr>
                  ) : (
                    filteredAgentSlaBreakdown.map((agent, i) => (
                      <tr key={i} style={{ borderBottom: i < agentSlaBreakdown.length - 1 ? '1px solid #f1f5f9' : 'none', backgroundColor: i % 2 === 0 ? '#ffffff' : '#f8fafc' }}>
                        <td style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 600 }}>
                          <div>{agent.name}</div>
                          <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 400 }}>{agent.email}</div>
                        </td>
                        <td style={{ padding: '12px 16px', color: '#334155', textAlign: 'center', fontWeight: 600 }}>{agent.total}</td>
                        <td style={{ padding: '12px 16px', color: agent.responseBreaches > 0 ? '#ef4444' : '#22c55e', textAlign: 'center', fontWeight: 700 }}>{agent.responseBreaches}</td>
                        <td style={{ padding: '12px 16px', color: agent.resolutionBreaches > 0 ? '#ef4444' : '#22c55e', textAlign: 'center', fontWeight: 700 }}>{agent.resolutionBreaches}</td>
                        <td style={{ padding: '12px 16px', textAlign: 'center' }}>
                          <span style={{
                            backgroundColor: agent.complianceRate >= 80 ? '#dcfce7' : agent.complianceRate >= 50 ? '#fef9c3' : '#fee2e2',
                            color: agent.complianceRate >= 80 ? '#15803d' : agent.complianceRate >= 50 ? '#854d0e' : '#b91c1c',
                            padding: '4px 10px',
                            borderRadius: '9999px',
                            fontWeight: 700,
                            fontSize: '11px'
                          }}>
                            {agent.complianceRate}%
                          </span>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Purchase Reports Section */}
      {user.role === UserRole.PurchaseAdmin && (
        <div style={{ marginBottom: '40px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h2 style={{ fontSize: '1.25rem', fontWeight: 600, color: '#1e293b' }}>Purchase Reports</h2>
            <button className={styles.primaryButton} onClick={downloadPurchaseReport}>
              Download Report
            </button>
          </div>
          <div className={styles.grid}>
            <div className={styles.card}>
              <h3>Total Purchase Amount</h3>
              <div className={styles.value}>₹{actualSpend.toLocaleString('en-IN')}</div>
              <p style={{ fontSize: '12px', color: '#64748b', marginTop: '4px' }}>YTD approved expenditure</p>
            </div>
            <div
              className={styles.card}
              style={{ position: 'relative', overflow: 'hidden', border: '1px solid #cbd5e1', padding: '16px' }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', width: '100%', marginBottom: '8px' }}>
                <h3 style={{ margin: 0, fontSize: '12px' }}>Material Classification</h3>
                <button
                  onClick={() => { setIsPurchaseModalOpen(true); setActivePurchaseTab('materials'); }}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#2563eb',
                    fontSize: '11px',
                    fontWeight: 700,
                    cursor: 'pointer',
                    padding: '2px 6px',
                    borderRadius: '4px'
                  }}
                  title="View detailed material procurement metrics"
                >
                  Maximize ↗
                </button>
              </div>

              <div style={{ width: '100%', height: '16px', backgroundColor: '#e2e8f0', borderRadius: '4px', marginTop: '16px', overflow: 'hidden', display: 'flex' }}>
                {totalPrs === 0 ? (
                  <div style={{ width: '100%', height: '100%', backgroundColor: '#cbd5e1' }} title="No data available" />
                ) : (
                  materialBreakdown.map((item, idx) => {
                    const isSelected = selectedMaterial === item.type;
                    const isDimmed = selectedMaterial !== 'All' && selectedMaterial !== 'Others' && !isSelected;
                    return (
                      <div
                        key={idx}
                        onClick={(e) => {
                          e.stopPropagation();
                          setSelectedMaterial(isSelected ? 'All' : item.type);
                        }}
                        style={{
                          width: `${item.percent}%`,
                          height: '100%',
                          backgroundColor: item.color,
                          cursor: 'pointer',
                          opacity: isDimmed ? 0.35 : 1,
                          transition: 'all 0.2s',
                          transform: isSelected ? 'scaleY(1.25)' : 'none'
                        }}
                        title={`Click to filter: ${item.type} (${item.count} items)`}
                      />
                    );
                  })
                )}
              </div>

              <div style={{
                display: 'flex',
                flexDirection: 'column',
                gap: '6px',
                fontSize: '11px',
                color: '#64748b',
                marginTop: '14px',
                width: '100%',
                maxHeight: '90px',
                overflowY: 'auto',
                paddingRight: '6px'
              }}>
                {totalPrs === 0 ? (
                  <span>No requests logged</span>
                ) : (
                  materialBreakdown.map((item, idx) => {
                    const isSelected = selectedMaterial === item.type;
                    return (
                      <div
                        key={idx}
                        onClick={(e) => {
                          e.stopPropagation();
                          setSelectedMaterial(isSelected ? 'All' : item.type);
                        }}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'space-between',
                          cursor: 'pointer',
                          opacity: selectedMaterial !== 'All' && selectedMaterial !== 'Others' && !isSelected ? 0.4 : 1,
                          fontWeight: isSelected ? 700 : 500,
                          color: isSelected ? '#2563eb' : '#334155',
                          padding: '3px 6px',
                          borderRadius: '4px',
                          backgroundColor: isSelected ? '#eff6ff' : 'transparent'
                        }}
                      >
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                          <span>{item.icon}</span>
                          <span style={{ fontWeight: 600 }}>{item.type}</span>
                        </span>
                        <span>{item.count} items ({Math.round(item.percent)}%)</span>
                      </div>
                    );
                  })
                )}
              </div>
            </div>
            <div
              className={styles.card}
              style={{ position: 'relative', overflow: 'hidden', border: '1px solid #cbd5e1', padding: '16px' }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', width: '100%', marginBottom: '8px' }}>
                <h3 style={{ margin: 0, fontSize: '12px' }}>Budget vs Actuals</h3>
                <button
                  onClick={() => { setIsPurchaseModalOpen(true); setActivePurchaseTab('budget'); }}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#2563eb',
                    fontSize: '11px',
                    fontWeight: 700,
                    cursor: 'pointer',
                    padding: '2px 6px',
                    borderRadius: '4px'
                  }}
                  title="View detailed budget and expenditure metrics"
                >
                  Maximize ↗
                </button>
              </div>

              <div style={{ width: '100%', height: '50px', borderLeft: '2px solid #cbd5e1', borderBottom: '2px solid #cbd5e1', position: 'relative', marginTop: '6px' }}>
                <div
                  style={{
                    position: 'absolute',
                    bottom: 0,
                    left: '25%',
                    width: '18px',
                    height: `${budgetHeight}px`,
                    backgroundColor: '#4f46e5',
                    borderRadius: '2px 2px 0 0',
                    transition: 'height 0.3s ease',
                    cursor: 'pointer'
                  }}
                  title={`Budget: ₹${totalBudget.toLocaleString('en-IN')}`}
                />
                <div
                  style={{
                    position: 'absolute',
                    bottom: 0,
                    left: '55%',
                    width: '18px',
                    height: `${actualHeight}px`,
                    backgroundColor: '#10b981',
                    borderRadius: '2px 2px 0 0',
                    transition: 'height 0.3s ease',
                    cursor: 'pointer',
                    opacity: selectedDepartment !== 'All' ? 1 : 0.85
                  }}
                  title={`Actual YTD Spend: ₹${displaySpend.toLocaleString('en-IN')}`}
                />
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '9px', color: '#64748b', marginTop: '6px', width: '100%' }}>
                <span style={{ fontWeight: 600 }}>Budget: ₹{(totalBudget / 100000).toFixed(2)}L</span>
                <span style={{ fontWeight: 600, color: '#10b981' }}>Spend: ₹{(displaySpend / 100000).toFixed(2)}L</span>
              </div>

              <div style={{ display: 'flex', gap: '3px', flexWrap: 'wrap', justifyContent: 'center', marginTop: '8px', fontSize: '9px', width: '100%' }}>
                {uniqueDepartments.slice(0, 4).map((dept: string, i: number) => {
                  const isSelected = selectedDepartment === dept;
                  return (
                    <span
                      key={i}
                      onClick={(e) => {
                        e.stopPropagation();
                        setSelectedDepartment(isSelected ? 'All' : dept);
                      }}
                      style={{
                        padding: '1px 5px',
                        borderRadius: '3px',
                        border: isSelected ? '1px solid #2563eb' : '1px solid #cbd5e1',
                        backgroundColor: isSelected ? '#eff6ff' : '#f8fafc',
                        color: isSelected ? '#2563eb' : '#64748b',
                        fontWeight: isSelected ? 700 : 500,
                        cursor: 'pointer',
                        transition: 'all 0.2s'
                      }}
                    >
                      {dept}
                    </span>
                  );
                })}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Audit Logs Section */}
      {user.role === UserRole.SuperAdmin && (
        <div style={{ marginTop: '40px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h2 style={{ fontSize: '1.25rem', fontWeight: 600, color: '#1e293b' }}>Audit Logs</h2>
            <button className={styles.primaryButton} onClick={downloadAuditLogs} disabled={filteredLogs.length === 0}>
              Download Logs
            </button>
          </div>

          {isLogsLoading ? (
            <div style={{ padding: '24px', textAlign: 'center', color: '#64748b' }}>Loading audit logs...</div>
          ) : logs.length === 0 ? (
            <div style={{ padding: '24px', textAlign: 'center', color: '#64748b', fontStyle: 'italic', backgroundColor: '#f8fafc', border: '1px dashed #cbd5e1', borderRadius: '8px' }}>No audit logs recorded.</div>
          ) : (
            <div>
              {/* Custom Filters for Audit Logs */}
              <div style={{
                display: 'flex',
                gap: '16px',
                backgroundColor: '#f8fafc',
                padding: '16px',
                borderRadius: '12px',
                border: '2px solid #0f172a',
                boxShadow: '4px 4px 0px #0f172a',
                marginBottom: '24px',
                alignItems: 'flex-end',
                flexWrap: 'wrap'
              }}>
                {/* User Filter */}
                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', flex: '1 1 200px' }}>
                  <label style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Filter User</label>
                  <select
                    value={auditUserFilter}
                    onChange={(e) => setAuditUserFilter(e.target.value)}
                    style={{
                      width: '100%',
                      padding: '8px 12px',
                      border: '2px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '13px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff',
                      outline: 'none'
                    }}
                  >
                    <option value="All">All Users</option>
                    {uniqueLogUsers.map((u: string, i: number) => (
                      <option key={i} value={u}>{u}</option>
                    ))}
                  </select>
                </div>

                {/* Role Filter */}
                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', flex: '1 1 200px' }}>
                  <label style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Filter Role</label>
                  <select
                    value={auditRoleFilter}
                    onChange={(e) => setAuditRoleFilter(e.target.value)}
                    style={{
                      width: '100%',
                      padding: '8px 12px',
                      border: '2px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '13px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff',
                      outline: 'none'
                    }}
                  >
                    <option value="All">All Roles</option>
                    {uniqueLogRoles.map((r: string, i: number) => (
                      <option key={i} value={r}>{r}</option>
                    ))}
                  </select>
                </div>

                {/* Date Preset Filter */}
                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', flex: '1 1 180px' }}>
                  <label style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Date Range</label>
                  <select
                    value={auditDatePreset}
                    onChange={(e) => setAuditDatePreset(e.target.value)}
                    style={{
                      width: '100%',
                      padding: '8px 12px',
                      border: '2px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '13px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff',
                      outline: 'none'
                    }}
                  >
                    <option value="All">All Time</option>
                    <option value="Today">Today</option>
                    <option value="Last30Days">Last 30 Days</option>
                    <option value="ThisMonth">This Month</option>
                    <option value="ThisYear">This Year</option>
                    <option value="Custom">Custom Range</option>
                  </select>
                </div>

                {/* Custom Dates if Preset is Custom */}
                {auditDatePreset === 'Custom' && (
                  <>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', flex: '1 1 150px' }}>
                      <label style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Start Date</label>
                      <input
                        type="date"
                        value={auditStartDate}
                        onChange={(e) => setAuditStartDate(e.target.value)}
                        style={{
                          width: '100%',
                          padding: '7px 12px',
                          border: '2px solid #0f172a',
                          borderRadius: '6px',
                          fontSize: '13px',
                          fontWeight: 600,
                          backgroundColor: '#ffffff',
                          outline: 'none'
                        }}
                      />
                    </div>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', flex: '1 1 150px' }}>
                      <label style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase', letterSpacing: '0.05em' }}>End Date</label>
                      <input
                        type="date"
                        value={auditEndDate}
                        onChange={(e) => setAuditEndDate(e.target.value)}
                        style={{
                          width: '100%',
                          padding: '7px 12px',
                          border: '2px solid #0f172a',
                          borderRadius: '6px',
                          fontSize: '13px',
                          fontWeight: 600,
                          backgroundColor: '#ffffff',
                          outline: 'none'
                        }}
                      />
                    </div>
                  </>
                )}

                {/* Clear Filters Button */}
                {(auditUserFilter !== 'All' || auditRoleFilter !== 'All' || auditDatePreset !== 'All') && (
                  <button
                    type="button"
                    onClick={() => {
                      setAuditUserFilter('All');
                      setAuditRoleFilter('All');
                      setAuditDatePreset('All');
                      setAuditStartDate('');
                      setAuditEndDate('');
                    }}
                    style={{
                      padding: '8px 16px',
                      fontSize: '13px',
                      fontWeight: 700,
                      backgroundColor: '#f1f5f9',
                      border: '2px solid #0f172a',
                      borderRadius: '6px',
                      color: '#334155',
                      cursor: 'pointer',
                      boxShadow: '2px 2px 0px #0f172a',
                      transition: 'all 0.15s ease',
                      alignSelf: 'flex-end',
                      height: '38px',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center'
                    }}
                  >
                    Clear
                  </button>
                )}
              </div>

              <div className={styles.tableContainer} style={{ maxHeight: '400px', overflowX: 'auto', overflowY: 'auto', border: '1px solid #e2e8f0', borderRadius: '8px' }}>
                <table className={styles.table} style={{ width: '100%', minWidth: '800px', borderCollapse: 'collapse', fontSize: '14px' }}>
                  <thead style={{ position: 'sticky', top: 0, backgroundColor: '#ffffff', zIndex: 1, boxShadow: '0 1px 0 #e2e8f0' }}>
                    <tr style={{ textAlign: 'left', backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                      <th style={{ padding: '12px 16px', color: '#475569', fontWeight: 600 }}>Timestamp</th>
                      <th style={{ padding: '12px 16px', color: '#475569', fontWeight: 600 }}>User</th>
                      <th style={{ padding: '12px 16px', color: '#475569', fontWeight: 600 }}>Role</th>
                      <th style={{ padding: '12px 16px', color: '#475569', fontWeight: 600 }}>Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredLogs.length === 0 ? (
                      <tr>
                        <td colSpan={4} style={{ textAlign: 'center', padding: '24px', color: '#64748b', fontStyle: 'italic' }}>
                          No audit logs match your filter criteria.
                        </td>
                      </tr>
                    ) : (
                      currentLogs.map((log, index) => (
                        <tr key={log.id || index} style={{ borderBottom: '1px solid #f1f5f9', backgroundColor: index % 2 === 0 ? '#ffffff' : '#f8fafc' }}>
                          <td style={{ padding: '12px 16px', color: '#334155', whiteSpace: 'nowrap' }}>{log.timestamp}</td>
                          <td style={{ padding: '12px 16px', color: '#334155', fontWeight: 500 }}>{log.user}</td>
                          <td style={{ padding: '12px 16px', color: '#475569' }}>
                            <span style={{
                              backgroundColor: log.role === 'Super Admin' || log.role === 'SuperAdmin' ? '#fee2e2' : log.role === 'Service Desk Agent' || log.role === 'ServiceDeskAgent' ? '#e0f2fe' : log.role === 'Purchase Admin' || log.role === 'PurchaseAdmin' || log.role === 'Admin Head' || log.role === 'AdminHead' || log.role === 'Purchase Manager' || log.role === 'PurchaseManager' ? '#fef9c3' : log.role === 'Purchase Person' || log.role === 'PurchasePerson' ? '#dcfce7' : '#f1f5f9',
                              color: log.role === 'Super Admin' || log.role === 'SuperAdmin' ? '#991b1b' : log.role === 'Service Desk Agent' || log.role === 'ServiceDeskAgent' ? '#0369a1' : log.role === 'Purchase Admin' || log.role === 'PurchaseAdmin' || log.role === 'Admin Head' || log.role === 'AdminHead' || log.role === 'Purchase Manager' || log.role === 'PurchaseManager' ? '#854d0e' : log.role === 'Purchase Person' || log.role === 'PurchasePerson' ? '#15803d' : '#475569',
                              padding: '3px 8px',
                              borderRadius: '9999px',
                              fontWeight: 700,
                              fontSize: '11px'
                            }}>
                              {log.role}
                            </span>
                          </td>
                          <td style={{ padding: '12px 16px', color: '#0f172a', fontWeight: 500 }}>{log.action}</td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

              {/* Pagination Controls */}
              {totalPages > 1 && (
                <div style={{ display: 'flex', justifyContent: 'flex-end', alignItems: 'center', gap: '8px', marginTop: '16px' }}>
                  <button
                    className={styles.button}
                    disabled={currentPage === 1}
                    onClick={() => setCurrentPage(prev => Math.max(prev - 1, 1))}
                    style={{
                      padding: '6px 12px',
                      fontSize: '13px',
                      border: '1.5px solid #cbd5e1',
                      borderRadius: '6px',
                      backgroundColor: currentPage === 1 ? '#f1f5f9' : '#ffffff',
                      color: currentPage === 1 ? '#94a3b8' : '#334155',
                      cursor: currentPage === 1 ? 'not-allowed' : 'pointer',
                      fontWeight: 600
                    }}
                  >
                    Previous
                  </button>
                  <span style={{ fontSize: '13px', color: '#64748b', fontWeight: 600 }}>
                    Page {currentPage} of {totalPages}
                  </span>
                  <button
                    className={styles.button}
                    disabled={currentPage === totalPages}
                    onClick={() => setCurrentPage(prev => Math.min(prev + 1, totalPages))}
                    style={{
                      padding: '6px 12px',
                      fontSize: '13px',
                      border: '1.5px solid #cbd5e1',
                      borderRadius: '6px',
                      backgroundColor: currentPage === totalPages ? '#f1f5f9' : '#ffffff',
                      color: currentPage === totalPages ? '#94a3b8' : '#334155',
                      cursor: currentPage === totalPages ? 'not-allowed' : 'pointer',
                      fontWeight: 600
                    }}
                  >
                    Next
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* Interactive Pie Chart Modal */}
      {user.role === UserRole.SuperAdmin && isModalOpen && (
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
          zIndex: 9999,
          backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '600px',
            padding: '24px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            position: 'relative'
          }}>
            <button
              onClick={() => setIsModalOpen(false)}
              style={{
                position: 'absolute',
                top: '16px',
                right: '16px',
                background: 'none',
                border: 'none',
                fontSize: '24px',
                cursor: 'pointer',
                color: '#64748b'
              }}
            >
              &times;
            </button>
            <h2 style={{ fontSize: '1.5rem', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
              Agent Workload & Performance
            </h2>
            <p style={{ fontSize: '14px', color: '#64748b', marginBottom: '20px' }}>
              Visualizing organization-wide tickets assigned per agent and their completion rates.
            </p>

            {/* Modal-specific Filters */}
            <div style={{
              display: 'flex',
              gap: '12px',
              backgroundColor: '#f8fafc',
              padding: '12px 16px',
              borderRadius: '8px',
              border: '1.5px solid #0f172a',
              marginBottom: '20px',
              alignItems: 'center',
              flexWrap: 'wrap'
            }}>
              {/* Date Filter */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '150px' }}>
                <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Date Range Filter</label>
                <select
                  value={datePreset}
                  onChange={(e) => setDatePreset(e.target.value)}
                  style={{
                    padding: '6px 10px',
                    border: '1.5px solid #0f172a',
                    borderRadius: '6px',
                    fontSize: '12px',
                    fontWeight: 600,
                    backgroundColor: '#ffffff'
                  }}
                >
                  <option value="AllTime">All Time</option>
                  <option value="Today">Today</option>
                  <option value="Last30Days">Last 30 Days</option>
                  <option value="ThisMonth">This Month</option>
                  <option value="ThisYear">This Year</option>
                  <option value="Custom">Custom Range</option>
                </select>
              </div>

              {/* Agent Filter */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '150px' }}>
                <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Filter Agent</label>
                <select
                  value={selectedAgent}
                  onChange={(e) => setSelectedAgent(e.target.value)}
                  style={{
                    padding: '6px 10px',
                    border: '1.5px solid #0f172a',
                    borderRadius: '6px',
                    fontSize: '12px',
                    fontWeight: 600,
                    backgroundColor: '#ffffff'
                  }}
                >
                  <option value="All">All Agents</option>
                  {uniqueAgents.map((ag: { email: string; name: string }, i: number) => (
                    <option key={i} value={ag.email}>{ag.name}</option>
                  ))}
                </select>
              </div>

            </div>

            {/* Custom Dates inside Modal if Custom is selected */}
            {datePreset === 'Custom' && (
              <div style={{
                display: 'flex',
                gap: '12px',
                backgroundColor: '#f8fafc',
                padding: '12px 16px',
                borderRadius: '8px',
                border: '1.5px solid #0f172a',
                borderTop: 'none',
                marginTop: '-20px',
                marginBottom: '20px',
                alignItems: 'center',
                flexWrap: 'wrap'
              }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1 }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569' }}>Start Date</label>
                  <input
                    type="date"
                    value={startDate}
                    onChange={(e) => setStartDate(e.target.value)}
                    style={{
                      padding: '5px 8px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px'
                    }}
                  />
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1 }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569' }}>End Date</label>
                  <input
                    type="date"
                    value={endDate}
                    onChange={(e) => setEndDate(e.target.value)}
                    style={{
                      padding: '5px 8px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px'
                    }}
                  />
                </div>
              </div>
            )}<div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-around', gap: '24px', marginBottom: '24px' }}>
              {/* Left Side: SVG Donut Chart */}
              <div style={{ width: '180px', height: '180px', position: 'relative' }}>
                <svg viewBox="0 0 42 42" style={{ transform: 'rotate(-90deg)', width: '100%', height: '100%' }}>
                  {slices.length === 0 ? (
                    <circle cx="21" cy="21" r="15.915" fill="#f3f4f6" />
                  ) : (
                    slices.map((slice: any, i: number) => {
                      const isSelected = selectedAgent === slice.email;
                      const isDimmed = selectedAgent !== 'All' && !isSelected;
                      return (
                        <circle
                          key={i}
                          cx="21"
                          cy="21"
                          r="15.915"
                          fill="transparent"
                          stroke={slice.color}
                          strokeWidth={isSelected ? "6.5" : "5"}
                          strokeDasharray={slice.strokeDasharray}
                          strokeDashoffset={slice.strokeDashoffset}
                          style={{
                            cursor: 'pointer',
                            opacity: isDimmed ? 0.35 : 1,
                            transition: 'all 0.2s ease',
                            transform: isSelected ? 'scale(1.03)' : 'none',
                            transformOrigin: 'center'
                          }}
                          onClick={() => setSelectedAgent(isSelected ? 'All' : slice.email)}
                        >
                          <title>{`Click to filter: ${slice.name}`}</title>
                        </circle>
                      );
                    })
                  )}
                  {/* Center hole for donut display */}
                  <circle cx="21" cy="21" r="12" fill="#ffffff" />
                </svg>
                <div style={{
                  position: 'absolute',
                  top: '50%',
                  left: '50%',
                  transform: 'translate(-50%, -50%)',
                  textAlign: 'center'
                }}>
                  <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>{totalTickets}</div>
                  <div style={{ fontSize: '10px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Tickets</div>
                </div>
              </div>

              {/* Right Side: Colors legend */}
              <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: '10px' }}>
                {slices.map((slice, i) => {
                  const isSelected = selectedAgent === slice.email;
                  return (
                    <div
                      key={i}
                      onClick={() => setSelectedAgent(isSelected ? 'All' : slice.email)}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px',
                        fontSize: '13px',
                        cursor: 'pointer',
                        opacity: selectedAgent !== 'All' && !isSelected ? 0.4 : 1,
                        backgroundColor: isSelected ? '#eff6ff' : 'transparent',
                        padding: '4px 8px',
                        borderRadius: '6px',
                        transition: 'all 0.2s'
                      }}
                    >
                      <div style={{ width: '12px', height: '12px', borderRadius: '3px', backgroundColor: slice.color }} />
                      <span style={{ fontWeight: 600, color: isSelected ? '#2563eb' : '#334155', flex: 1 }}>{slice.name}</span>
                      <span style={{ color: '#64748b' }}>
                        {slice.total} tickets ({Math.round(slice.percent)}%)
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Performance Breakdown Table */}
            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: '#334155', marginBottom: '10px' }}>
              Detailed Agent Performance Score
            </h3>
            <div style={{ overflowX: 'auto', border: '1px solid #e2e8f0', borderRadius: '8px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', textAlign: 'left' }}>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600 }}>Agent</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600, textAlign: 'center' }}>Total Assigned</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600, textAlign: 'center' }}>Completed</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600, textAlign: 'center' }}>Completion Rate</th>
                  </tr>
                </thead>
                <tbody>
                  {agentsBreakdown.map((agent, i) => {
                    const isSelected = selectedAgent === agent.email;
                    return (
                      <tr
                        key={i}
                        style={{
                          borderBottom: i < agentsBreakdown.length - 1 ? '1px solid #e2e8f0' : 'none',
                          backgroundColor: isSelected ? '#f1f5f9' : 'transparent',
                          cursor: 'pointer'
                        }}
                        onClick={() => setSelectedAgent(isSelected ? 'All' : agent.email)}
                      >
                        <td style={{ padding: '8px 12px', color: isSelected ? '#2563eb' : '#0f172a', fontWeight: isSelected ? 700 : 500 }}>{agent.name}</td>
                        <td style={{ padding: '8px 12px', color: '#334155', textAlign: 'center' }}>{agent.total}</td>
                        <td style={{ padding: '8px 12px', color: '#334155', textAlign: 'center' }}>{agent.resolved}</td>
                        <td style={{ padding: '8px 12px', textAlign: 'center' }}>
                          <span style={{
                            backgroundColor: agent.completionRate >= 80 ? '#dcfce7' : agent.completionRate >= 50 ? '#fef9c3' : '#fee2e2',
                            color: agent.completionRate >= 80 ? '#15803d' : agent.completionRate >= 50 ? '#854d0e' : '#b91c1c',
                            padding: '3px 8px',
                            borderRadius: '9999px',
                            fontWeight: 700,
                            fontSize: '11px'
                          }}>
                            {agent.completionRate}%
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <button
              className={styles.primaryButton}
              onClick={() => setIsModalOpen(false)}
              style={{ width: '100%', marginTop: '20px' }}
            >
              Close Visualization
            </button>
          </div>
        </div>
      )}

      {/* Interactive Purchase Analytics Modal */}
      {user.role === UserRole.PurchaseAdmin && isPurchaseModalOpen && (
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
          zIndex: 9999,
          backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '650px',
            maxWidth: '95%',
            padding: '24px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            position: 'relative',
            maxHeight: '90vh',
            overflowY: 'auto'
          }}>
            <button
              onClick={() => setIsPurchaseModalOpen(false)}
              style={{
                position: 'absolute',
                top: '16px',
                right: '16px',
                background: 'none',
                border: 'none',
                fontSize: '24px',
                cursor: 'pointer',
                color: '#64748b'
              }}
            >
              &times;
            </button>
            <h2 style={{ fontSize: '1.5rem', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
              📊 Purchase Request Analytics
            </h2>
            <p style={{ fontSize: '14px', color: '#64748b', marginBottom: '20px' }}>
              Visualizing YTD expenditure, material type breakdown, and individual procurement approvals.
            </p>

            {/* Modal-specific Filters */}
            <div style={{
              display: 'flex',
              gap: '12px',
              backgroundColor: '#f8fafc',
              padding: '12px 16px',
              borderRadius: '8px',
              border: '1.5px solid #0f172a',
              marginBottom: '20px',
              alignItems: 'center',
              flexWrap: 'wrap'
            }}>
              {/* Date Filter */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '150px' }}>
                <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Date Range Filter</label>
                <select
                  value={datePreset}
                  onChange={(e) => setDatePreset(e.target.value)}
                  style={{
                    padding: '6px 10px',
                    border: '1.5px solid #0f172a',
                    borderRadius: '6px',
                    fontSize: '12px',
                    fontWeight: 600,
                    backgroundColor: '#ffffff'
                  }}
                >
                  <option value="AllTime">All Time</option>
                  <option value="Today">Today</option>
                  <option value="Last30Days">Last 30 Days</option>
                  <option value="ThisMonth">This Month</option>
                  <option value="ThisYear">This Year</option>
                  <option value="Custom">Custom Range</option>
                </select>
              </div>

              {activePurchaseTab === 'materials' ? (
                /* Material Filter */
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '150px' }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Filter Material</label>
                  <select
                    value={selectedMaterial}
                    onChange={(e) => setSelectedMaterial(e.target.value)}
                    style={{
                      padding: '6px 10px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff'
                    }}
                  >
                    <option value="All">All Materials</option>
                    {filterOptions.map((mat: string, i: number) => (
                      <option key={i} value={mat}>{mat}</option>
                    ))}
                  </select>
                </div>
              ) : (
                /* Department Filter */
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '150px' }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Filter Department</label>
                  <select
                    value={selectedDepartment}
                    onChange={(e) => setSelectedDepartment(e.target.value)}
                    style={{
                      padding: '6px 10px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px',
                      fontWeight: 600,
                      backgroundColor: '#ffffff'
                    }}
                  >
                    <option value="All">All Departments</option>
                    {uniqueDepartments.map((dept: string, i: number) => (
                      <option key={i} value={dept}>{dept}</option>
                    ))}
                  </select>
                </div>
              )}
            </div>

            {/* Custom Dates inside Modal if Custom is selected */}
            {datePreset === 'Custom' && (
              <div style={{
                display: 'flex',
                gap: '12px',
                backgroundColor: '#f8fafc',
                padding: '12px 16px',
                borderRadius: '8px',
                border: '1.5px solid #0f172a',
                borderTop: 'none',
                marginTop: '-20px',
                marginBottom: '20px',
                alignItems: 'center',
                flexWrap: 'wrap'
              }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1 }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569' }}>Start Date</label>
                  <input
                    type="date"
                    value={startDate}
                    onChange={(e) => setStartDate(e.target.value)}
                    style={{
                      padding: '5px 8px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px'
                    }}
                  />
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1 }}>
                  <label style={{ fontSize: '10px', fontWeight: 700, color: '#475569' }}>End Date</label>
                  <input
                    type="date"
                    value={endDate}
                    onChange={(e) => setEndDate(e.target.value)}
                    style={{
                      padding: '5px 8px',
                      border: '1.5px solid #0f172a',
                      borderRadius: '6px',
                      fontSize: '12px'
                    }}
                  />
                </div>
              </div>
            )}

            {/* Modal Tabs */}
            <div style={{ display: 'flex', gap: '8px', borderBottom: '1px solid #e2e8f0', paddingBottom: '12px', marginBottom: '20px' }}>
              <button
                onClick={() => setActivePurchaseTab('materials')}
                style={{
                  padding: '8px 16px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: activePurchaseTab === 'materials' ? '#0f172a' : '#f1f5f9',
                  color: activePurchaseTab === 'materials' ? '#ffffff' : '#475569',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontSize: '13px',
                  transition: 'all 0.2s'
                }}
              >
                📦 Material Classification
              </button>
              <button
                onClick={() => setActivePurchaseTab('budget')}
                style={{
                  padding: '8px 16px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: activePurchaseTab === 'budget' ? '#0f172a' : '#f1f5f9',
                  color: activePurchaseTab === 'budget' ? '#ffffff' : '#475569',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontSize: '13px',
                  transition: 'all 0.2s'
                }}
              >
                📊 Budget vs Actuals
              </button>
            </div>

            {activePurchaseTab === 'materials' && (
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-around', gap: '24px', marginBottom: '24px', flexWrap: 'wrap' }}>
                {/* Left Side: SVG Donut Chart */}
                <div style={{ width: '180px', height: '180px', position: 'relative', margin: '0 auto' }}>
                  <svg viewBox="0 0 42 42" style={{ transform: 'rotate(-90deg)', width: '100%', height: '100%' }}>
                    {materialSlices.length === 0 ? (
                      <circle cx="21" cy="21" r="15.915" fill="#f3f4f6" />
                    ) : (
                      materialSlices.map((slice: any, i: number) => {
                        const isSelected = selectedMaterial === slice.type;
                        const isDimmed = selectedMaterial !== 'All' && selectedMaterial !== 'Others' && !isSelected;
                        return (
                          <circle
                            key={i}
                            cx="21"
                            cy="21"
                            r="15.915"
                            fill="transparent"
                            stroke={slice.color}
                            strokeWidth={isSelected ? "6.5" : "5"}
                            strokeDasharray={slice.strokeDasharray}
                            strokeDashoffset={slice.strokeDashoffset}
                            style={{
                              cursor: 'pointer',
                              opacity: isDimmed ? 0.35 : 1,
                              transition: 'all 0.2s ease',
                              transform: isSelected ? 'scale(1.03)' : 'none',
                              transformOrigin: 'center'
                            }}
                            onClick={() => setSelectedMaterial(isSelected ? 'All' : slice.type)}
                          >
                            <title>{`Click to filter: ${slice.type}`}</title>
                          </circle>
                        );
                      })
                    )}
                    <circle cx="21" cy="21" r="12" fill="#ffffff" />
                  </svg>
                  <div style={{
                    position: 'absolute',
                    top: '50%',
                    left: '50%',
                    transform: 'translate(-50%, -50%)',
                    textAlign: 'center'
                  }}>
                    <div style={{ fontSize: '22px', fontWeight: 800, color: '#0f172a' }}>{totalPrs}</div>
                    <div style={{ fontSize: '9px', color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Requests</div>
                  </div>
                </div>

                {/* Right Side: Colors legend */}
                <div style={{ flex: 1, minWidth: '220px', display: 'flex', flexDirection: 'column', gap: '10px', maxHeight: '200px', overflowY: 'auto', paddingRight: '8px' }}>
                  {materialSlices.map((slice, i) => {
                    const isSelected = selectedMaterial === slice.type;
                    return (
                      <div
                        key={i}
                        onClick={() => setSelectedMaterial(isSelected ? 'All' : slice.type)}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          fontSize: '13px',
                          cursor: 'pointer',
                          opacity: selectedMaterial !== 'All' && selectedMaterial !== 'Others' && !isSelected ? 0.4 : 1,
                          backgroundColor: isSelected ? '#eff6ff' : 'transparent',
                          padding: '4px 8px',
                          borderRadius: '6px',
                          transition: 'all 0.2s'
                        }}
                      >
                        <div style={{ width: '12px', height: '12px', borderRadius: '3px', backgroundColor: slice.color }} />
                        <span style={{ fontWeight: 600, color: isSelected ? '#2563eb' : '#334155', flex: 1 }}>
                          {slice.icon} {slice.type}
                        </span>
                        <span style={{ color: '#64748b' }}>
                          {slice.count} items ({Math.round(slice.percent)}%)
                        </span>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {activePurchaseTab === 'budget' && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '20px', marginBottom: '24px' }}>
                <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap' }}>
                  <div style={{ flex: 1, minWidth: '130px', padding: '16px', backgroundColor: '#f8fafc', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '3px 3px 0px #0f172a' }}>
                    <div style={{ fontSize: '12px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', marginBottom: '4px' }}>Total Budget</div>
                    <div style={{ fontSize: '20px', fontWeight: 800, color: '#4f46e5' }}>₹{totalBudget.toLocaleString('en-IN')}</div>
                  </div>
                  <div style={{ flex: 1, minWidth: '130px', padding: '16px', backgroundColor: '#f8fafc', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '3px 3px 0px #0f172a' }}>
                    <div style={{ fontSize: '12px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', marginBottom: '4px' }}>Actual Spend</div>
                    <div style={{ fontSize: '20px', fontWeight: 800, color: '#10b981' }}>₹{displaySpend.toLocaleString('en-IN')}</div>
                  </div>
                  <div style={{ flex: 1, minWidth: '130px', padding: '16px', backgroundColor: '#f8fafc', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '3px 3px 0px #0f172a' }}>
                    <div style={{ fontSize: '12px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', marginBottom: '4px' }}>Balance</div>
                    <div style={{ fontSize: '20px', fontWeight: 800, color: displayBalance < 0 ? '#ef4444' : '#22c55e' }}>
                      ₹{displayBalance.toLocaleString('en-IN')}
                    </div>
                  </div>
                </div>

                <div style={{ padding: '18px', border: '1.5px solid #e2e8f0', borderRadius: '12px', backgroundColor: '#ffffff' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                    <span style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Budget Utilization Rate</span>
                    <span style={{ fontSize: '14px', fontWeight: 800, color: '#4f46e5' }}>
                      {totalBudget > 0 ? Math.round((displaySpend / totalBudget) * 100) : 0}%
                    </span>
                  </div>
                  <div style={{ width: '100%', height: '12px', backgroundColor: '#e2e8f0', borderRadius: '6px', overflow: 'hidden' }}>
                    <div
                      style={{
                        width: `${Math.min(100, totalBudget > 0 ? (displaySpend / totalBudget) * 100 : 0)}%`,
                        height: '100%',
                        backgroundColor: displaySpend > totalBudget ? '#ef4444' : '#4f46e5',
                        borderRadius: '6px',
                        transition: 'width 0.4s ease'
                      }}
                    />
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '11px', color: '#64748b', marginTop: '6px' }}>
                    <span>0%</span>
                    <span>100% (Limit)</span>
                  </div>
                </div>
              </div>
            )}

            {/* Procurement Status Tracking */}
            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: '#334155', marginBottom: '10px' }}>
              Procurement & Spend Detail List
            </h3>
            <div style={{ overflowX: 'auto', maxHeight: '350px', overflowY: 'auto', border: '1px solid #e2e8f0', borderRadius: '8px', marginBottom: '12px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', textAlign: 'left' }}>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600 }}>PR Number</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600 }}>Material Type</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600, textAlign: 'center' }}>Total Spend</th>
                    <th style={{ padding: '8px 12px', color: '#475569', fontWeight: 600, textAlign: 'center' }}>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredPrs.length === 0 ? (
                    <tr>
                      <td colSpan={4} style={{ textAlign: 'center', padding: '12px', color: '#64748b' }}>No procurement logs found</td>
                    </tr>
                  ) : (
                    filteredPrs.map((pr, i) => {
                      const classifiedType = getClassification(pr.materialType, materialTypeChoices);
                      const isSelected = selectedMaterial === classifiedType;
                      return (
                        <tr
                          key={i}
                          style={{
                            borderBottom: i < filteredPrs.length - 1 ? '1px solid #e2e8f0' : 'none',
                            backgroundColor: isSelected ? '#f1f5f9' : 'transparent',
                            cursor: 'pointer'
                          }}
                          onClick={() => setSelectedMaterial(isSelected ? 'All' : classifiedType)}
                        >
                          <td style={{ padding: '8px 12px', color: isSelected ? '#2563eb' : '#0f172a', fontWeight: isSelected ? 700 : 500 }}>{pr.prNumber}</td>
                          <td style={{ padding: '8px 12px', color: '#334155' }}>{pr.materialType || 'General'}</td>
                          <td style={{ padding: '8px 12px', color: '#334155', textAlign: 'center', fontWeight: 600 }}>
                            ₹{Number(pr.quoteAmount !== null && pr.quoteAmount !== undefined ? pr.quoteAmount : pr.totalValue || 0).toLocaleString('en-IN')}
                          </td>
                          <td style={{ padding: '8px 12px', textAlign: 'center' }}>
                            <span style={{
                              backgroundColor: (pr.status || '').toLowerCase() === 'purchase initiated' || (pr.status || '').toLowerCase() === 'closed' || (pr.status || '').toLowerCase() === 'completed' ? '#dcfce7' : (pr.status || '').toLowerCase().indexOf('rejected') !== -1 ? '#fee2e2' : '#fef9c3',
                              color: (pr.status || '').toLowerCase() === 'purchase initiated' || (pr.status || '').toLowerCase() === 'closed' || (pr.status || '').toLowerCase() === 'completed' ? '#15803d' : (pr.status || '').toLowerCase().indexOf('rejected') !== -1 ? '#b91c1c' : '#854d0e',
                              padding: '3px 8px',
                              borderRadius: '9999px',
                              fontWeight: 700,
                              fontSize: '11px',
                              textTransform: 'capitalize'
                            }}>
                              {pr.status}
                            </span>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            <button
              className={styles.primaryButton}
              onClick={() => setIsPurchaseModalOpen(false)}
              style={{ width: '100%', marginTop: '16px' }}
            >
              Close Visualization
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
