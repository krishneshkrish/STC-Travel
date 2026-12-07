import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ExpenseService, IExpensePayload, IExpenseItem, ExpenseCategoryKey } from '../../services/ExpenseService';
import { SPService } from '../../services/SPService';
import { LocationAutocomplete } from './LocationAutocomplete';
import {
  PrimaryButton,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  TextField
} from '@fluentui/react';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

export { ExpenseCategoryKey, IExpenseItem, IExpensePayload } from '../../services/ExpenseService';

export interface IAttachedFile {
  file: File;
  name: string;
  size: number;
  type: string;
  dataUrl?: string;
  invoiceNumber?: string;
}

interface IToast {
  id: number;
  message: string;
  type: 'success' | 'error' | 'info';
}

const CATEGORY_OPTIONS: IDropdownOption[] = [
  { key: 'travel', text: 'Travelling Expenses' },
  { key: 'local', text: 'Local Conveyance' },
  { key: 'accommodation', text: 'Accommodation' },
  { key: 'perdiem', text: 'Food / Per Diem' },
  { key: 'other', text: 'Other Expenses' }
];

const TRAVEL_MODES: IDropdownOption[] = [
  { key: 'Flight', text: 'Flight' },
  { key: 'Train', text: 'Train' },
  { key: 'Bus', text: 'Bus' },
  { key: 'Cab', text: 'Cab' }
];

const LOCAL_MODES: IDropdownOption[] = [
  { key: 'Cab', text: 'Cab' },
  { key: 'Auto', text: 'Auto' },
  { key: 'Metro', text: 'Metro' },
  { key: 'Bus', text: 'Bus' }
];

const PERDIEM_TYPES: IDropdownOption[] = [
  { key: 'Food', text: 'Food' },
  { key: 'Per Diem', text: 'Per Diem' }
];

const OTHER_TYPES: IDropdownOption[] = [
  { key: 'Event Ticket', text: 'Event Ticket' },
  { key: 'Laundry', text: 'Laundry' },
  { key: 'Customer Meeting', text: 'Customer Meeting' },
  { key: 'Parking', text: 'Parking' },
  { key: 'Other', text: 'Other' }
];

export const ExpenseModule: React.FC<IExpenseModuleProps> = ({ user, context, onNavigate }) => {
  // Read linked trip details from sessionStorage
  const [linkedTrip, setLinkedTrip] = React.useState<{
    id: string;
    ref: string;
    destination: string;
    purpose: string;
    currency: string;
    advance: number;
  }>(() => {
    const rawRef = sessionStorage.getItem('active_expense_travel_ref') || '';
    const rawId = sessionStorage.getItem('active_expense_travel_id') || '';
    // Must be in Request # format (e.g. TR-26-27/xxxx), not numeric item ID (like 6) and not TRV-001
    let cleanRef = '';
    if (rawRef && rawRef !== 'N/A' && !/^\d+$/.test(rawRef.trim()) && rawRef.trim() !== 'TRV-001') {
      cleanRef = rawRef.trim();
    } else if (rawId && !/^\d+$/.test(rawId.trim()) && rawId.trim() !== 'TRV-001') {
      cleanRef = rawId.trim();
    }
    return {
      id: cleanRef || '',
      ref: cleanRef || 'N/A',
      destination: sessionStorage.getItem('active_expense_travel_destination') || 'N/A',
      purpose: sessionStorage.getItem('active_expense_travel_purpose') || 'N/A',
      currency: sessionStorage.getItem('active_expense_travel_currency') || 'INR',
      advance: parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0') || 0
    };
  });

  // Sequential Claim Reference fetched live from SharePoint 'Expense' list (CLM-YYYY-####)
  const [claimRef, setClaimRef] = React.useState<string>(() => `CLM-${new Date().getFullYear()}-....`);

  // Left panel: Bill Upload
  const [attachedFiles, setAttachedFiles] = React.useState<IAttachedFile[]>([]);
  const [isDragOver, setIsDragOver] = React.useState<boolean>(false);
  const fileInputRef = React.useRef<HTMLInputElement | null>(null);

  // Right panel: Category & dynamic form states
  const [selectedCategory, setSelectedCategory] = React.useState<ExpenseCategoryKey>('travel');

  // Travelling Expenses Fields
  const [travelDate, setTravelDate] = React.useState<string>('');
  const [travelOrigin, setTravelOrigin] = React.useState<string>('');
  const [travelDestination, setTravelDestination] = React.useState<string>(() => {
    return sessionStorage.getItem('active_expense_travel_destination') || '';
  });
  const [travelMode, setTravelMode] = React.useState<string>('Flight');

  // Local Conveyance Fields
  const [localDate, setLocalDate] = React.useState<string>('');
  const [localFrom, setLocalFrom] = React.useState<string>('');
  const [localTo, setLocalTo] = React.useState<string>('');
  const [localMode, setLocalMode] = React.useState<string>('Cab');

  // Accommodation Fields
  const [checkIn, setCheckIn] = React.useState<string>('');
  const [checkOut, setCheckOut] = React.useState<string>('');
  const [hotel, setHotel] = React.useState<string>('');
  const [invoice, setInvoice] = React.useState<string>('');

  // Food / Per Diem Fields
  const [perdiemStart, setPerdiemStart] = React.useState<string>('');
  const [perdiemEnd, setPerdiemEnd] = React.useState<string>('');
  const [perdiemType, setPerdiemType] = React.useState<string>('Food');

  // Other Expenses Fields
  const [otherDate, setOtherDate] = React.useState<string>('');
  const [otherType, setOtherType] = React.useState<string>('Customer Meeting');
  const [otherDesc, setOtherDesc] = React.useState<string>('');

  // Common amount field
  const [amount, setAmount] = React.useState<string>('');

  // Summary list of expenses
  const [expenses, setExpenses] = React.useState<IExpenseItem[]>([]);

  // Advance deduction (defaults to linked travel request advance)
  const [advanceDeducted, setAdvanceDeducted] = React.useState<number>(() => {
    const storedAdvance = parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0');
    return isNaN(storedAdvance) ? 0 : storedAdvance;
  });
  const [isEditingAdvance, setIsEditingAdvance] = React.useState<boolean>(false);
  const [advanceInputVal, setAdvanceInputVal] = React.useState<string>(() => {
    const storedAdvance = parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0');
    return isNaN(storedAdvance) ? '0' : String(storedAdvance);
  });

  // Validation & Error states
  const [formError, setFormError] = React.useState<string | null>(null);
  const [submitError, setSubmitError] = React.useState<string | null>(null);

  // Submission state & confirmation
  const [isSubmitted, setIsSubmitted] = React.useState<boolean>(false);
  const [isSubmittingClaim, setIsSubmittingClaim] = React.useState<boolean>(false);
  const [isApprovingFinance, setIsApprovingFinance] = React.useState<boolean>(false);
  const [submittedPayload, setSubmittedPayload] = React.useState<IExpensePayload | null>(null);

  // Toast notifications matching TravelModule
  const [toasts, setToasts] = React.useState<IToast[]>([]);

  const addToast = (message: string, type: 'success' | 'error' | 'info' = 'success'): void => {
    const id = Date.now() + Math.floor(Math.random() * 1000);
    setToasts(prev => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, type === 'error' ? 9000 : 5000);
  };

  // Re-sync with sessionStorage and load any existing expense claim
  React.useEffect(() => {
    const curId = sessionStorage.getItem('active_expense_travel_id') || '';
    const curRef = sessionStorage.getItem('active_expense_travel_ref') || 'N/A';
    const curDest = sessionStorage.getItem('active_expense_travel_destination') || 'N/A';
    const curPurp = sessionStorage.getItem('active_expense_travel_purpose') || 'N/A';
    const curCurr = sessionStorage.getItem('active_expense_travel_currency') || 'INR';
    const curAdv = parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0') || 0;

    setLinkedTrip({
      id: curId,
      ref: curRef,
      destination: curDest,
      purpose: curPurp,
      currency: curCurr,
      advance: curAdv
    });

    if (!travelDestination && curDest !== 'N/A') {
      setTravelDestination(curDest);
    }

    // Only open a prior claim in review mode when explicitly navigated via ExpenseClaimsHub ("Review Claim")
    const mode = sessionStorage.getItem('active_expense_mode');
    const reviewClaimRef = sessionStorage.getItem('active_expense_claim_ref') || undefined;
    if (mode === 'review') {
      const existing = ExpenseService.getExpenseClaim(curId, curRef, reviewClaimRef);
      if (existing) {
        setSubmittedPayload(existing);
        setIsSubmitted(true);
        if (existing.financials?.advanceDeducted !== undefined) {
          setAdvanceDeducted(existing.financials.advanceDeducted);
          setAdvanceInputVal(String(existing.financials.advanceDeducted));
        }
      }
    }

    // Fetch next unique CLM-YYYY-#### reference from SharePoint 'Expense' list
    if (context && context.spHttpClient) {
      const spSvc = new SPService(context);
      spSvc.getNextClaimReference()
        .then(nextRef => setClaimRef(nextRef))
        .catch(err => console.warn('[ExpenseModule] Could not pre-fetch next Claim Reference from SharePoint:', err));
    }
  }, []);

  // Sync real-time claim status updates
  React.useEffect(() => {
    const handleClaimUpdate = (e: any): void => {
      const updated = e.detail as IExpensePayload;
      if (updated && submittedPayload && (updated.claimReference === submittedPayload.claimReference || (updated.linkedTravel && updated.linkedTravel.travelId === submittedPayload.linkedTravel.travelId))) {
        setSubmittedPayload(updated);
      }
    };
    if (typeof window !== 'undefined') {
      window.addEventListener('nest_expense_claim_updated', handleClaimUpdate);
    }
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('nest_expense_claim_updated', handleClaimUpdate);
      }
    };
  }, [submittedPayload]);

  // Format file size
  const formatFileSize = (bytes: number): string => {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1048576) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / 1048576).toFixed(2)} MB`;
  };

  const readFileAsDataUrl = (file: File): Promise<string> => {
    return new Promise((resolve, reject) => {
      try {
        const reader = new FileReader();
        reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
        reader.onerror = () => reject(reader.error || new Error('Failed to read file'));
        reader.readAsDataURL(file);
      } catch (err) {
        reject(err);
      }
    });
  };

  // Handle file addition
  const handleAddFiles = (fileList: FileList | File[]): void => {
    const filesArray = Array.from(fileList);
    const validExtensions = ['.pdf', '.jpg', '.jpeg', '.png'];
    const maxSizeBytes = 15 * 1024 * 1024; // 15MB limit

    const newValidFiles: IAttachedFile[] = [];
    let errorMsg = '';

    filesArray.forEach((file: File) => {
      const ext = '.' + (file.name.split('.').pop() || '').toLowerCase();
      if (!validExtensions.includes(ext)) {
        errorMsg = `File "${file.name}" has an unsupported format. Only PDF, JPG, and PNG are allowed.`;
        return;
      }

      if (file.size > maxSizeBytes) {
        errorMsg = `File "${file.name}" exceeds the 15MB size limit.`;
        return;
      }

      const alreadyExists = attachedFiles.some(f => f.name === file.name && f.size === file.size);
      if (!alreadyExists && !newValidFiles.some(f => f.name === file.name && f.size === file.size)) {
        newValidFiles.push({
          file,
          name: file.name,
          size: file.size,
          type: file.type || ext
        });
      }
    });

    if (errorMsg) {
      addToast(errorMsg, 'error');
    }

    if (newValidFiles.length > 0) {
      setAttachedFiles(prev => [...prev, ...newValidFiles]);
      addToast(`Attached ${newValidFiles.length} file${newValidFiles.length > 1 ? 's' : ''}.`, 'info');
      setSubmitError(null);

      // Persist base64 dataUrl asynchronously so preview works in Travel Desk & Finance views
      newValidFiles.forEach(item => {
        readFileAsDataUrl(item.file)
          .then(dataUrl => {
            if (dataUrl) {
              setAttachedFiles(prev =>
                prev.map(existing =>
                  existing.name === item.name && existing.size === item.size && !existing.dataUrl
                    ? { ...existing, dataUrl }
                    : existing
                )
              );
            }
          })
          .catch(err => console.warn('[ExpenseModule] Failed to preload file dataUrl:', item.name, err));
      });
    }
  };

  const handleRemoveFile = (index: number): void => {
    setAttachedFiles(prev => prev.filter((_, i) => i !== index));
    addToast('File removed.', 'info');
  };

  // Drag and Drop handlers
  const handleDragOver = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(true);
  };

  const handleDragLeave = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
    if (e.dataTransfer && e.dataTransfer.files) {
      handleAddFiles(e.dataTransfer.files);
    }
  };

  // Reset category-specific fields
  const handleClearCategoryFields = (): void => {
    setFormError(null);
    setAmount('');
    if (selectedCategory === 'travel') {
      setTravelDate('');
      setTravelOrigin('');
      setTravelDestination(linkedTrip.destination !== 'N/A' ? linkedTrip.destination : '');
      setTravelMode('Flight');
    } else if (selectedCategory === 'local') {
      setLocalDate('');
      setLocalFrom('');
      setLocalTo('');
      setLocalMode('Cab');
    } else if (selectedCategory === 'accommodation') {
      setCheckIn('');
      setCheckOut('');
      setHotel('');
      setInvoice('');
    } else if (selectedCategory === 'perdiem') {
      setPerdiemStart('');
      setPerdiemEnd('');
      setPerdiemType('Food');
    } else {
      setOtherDate('');
      setOtherType('Customer Meeting');
      setOtherDesc('');
    }
    addToast('Current expense fields cleared.', 'info');
  };

  // Add Expense to list with strict validation matching TravelModule pattern
  const handleAddExpense = (): void => {
    setFormError(null);

    const parsedAmount = parseFloat(amount);
    if (isNaN(parsedAmount) || parsedAmount <= 0) {
      setFormError('Please enter a valid expense amount greater than 0.');
      return;
    }

    let details = '';
    let itemDate = '';
    const meta: Record<string, any> = { amount: parsedAmount };

    if (selectedCategory === 'travel') {
      if (!travelDate) {
        setFormError('Please select the Travel Date.');
        return;
      }
      if (!travelOrigin.trim()) {
        setFormError('Please enter the Origin.');
        return;
      }
      if (!travelDestination.trim()) {
        setFormError('Please enter the Destination.');
        return;
      }
      itemDate = travelDate;
      details = `${travelOrigin.trim()} → ${travelDestination.trim()} (${travelMode})`;
      meta.travelDate = travelDate;
      meta.origin = travelOrigin.trim();
      meta.destination = travelDestination.trim();
      meta.mode = travelMode;
    } else if (selectedCategory === 'local') {
      if (!localDate) {
        setFormError('Please select the Date.');
        return;
      }
      if (!localFrom.trim()) {
        setFormError('Please enter the Starting Point (From).');
        return;
      }
      if (!localTo.trim()) {
        setFormError('Please enter the Destination (To).');
        return;
      }
      itemDate = localDate;
      details = `${localFrom.trim()} → ${localTo.trim()} (${localMode})`;
      meta.localDate = localDate;
      meta.from = localFrom.trim();
      meta.to = localTo.trim();
      meta.mode = localMode;
    } else if (selectedCategory === 'accommodation') {
      if (!checkIn) {
        setFormError('Please select the Check-in Date.');
        return;
      }
      if (!checkOut) {
        setFormError('Please select the Check-out Date.');
        return;
      }
      if (new Date(checkOut) < new Date(checkIn)) {
        setFormError('Check-out Date cannot be earlier than Check-in Date.');
        return;
      }
      if (!hotel.trim()) {
        setFormError('Please enter the Hotel / Property name.');
        return;
      }
      if (!invoice.trim()) {
        setFormError('Please enter the Hotel Invoice Number.');
        return;
      }
      itemDate = checkIn;
      details = `${hotel.trim()} | Invoice: ${invoice.trim()}`;
      meta.checkIn = checkIn;
      meta.checkOut = checkOut;
      meta.hotel = hotel.trim();
      meta.invoice = invoice.trim();
    } else if (selectedCategory === 'perdiem') {
      if (!perdiemStart) {
        setFormError('Please select the Start Date.');
        return;
      }
      if (!perdiemEnd) {
        setFormError('Please select the End Date.');
        return;
      }
      if (new Date(perdiemEnd) < new Date(perdiemStart)) {
        setFormError('End Date cannot be earlier than Start Date.');
        return;
      }
      itemDate = perdiemStart;
      details = `${perdiemType} | ${perdiemStart} to ${perdiemEnd}`;
      meta.startDate = perdiemStart;
      meta.endDate = perdiemEnd;
      meta.type = perdiemType;
    } else {
      if (!otherDate) {
        setFormError('Please select the Date.');
        return;
      }
      if (!otherDesc.trim()) {
        setFormError('Please enter a Description for the expense.');
        return;
      }
      itemDate = otherDate;
      details = `${otherType} | ${otherDesc.trim()}`;
      meta.date = otherDate;
      meta.type = otherType;
      meta.description = otherDesc.trim();
    }

    const categoryLabel = CATEGORY_OPTIONS.find((opt: IDropdownOption) => opt.key === selectedCategory)?.text || selectedCategory;

    const newItem: IExpenseItem = {
      id: `exp-${Date.now()}-${Math.floor(Math.random() * 1000)}`,
      category: categoryLabel,
      categoryKey: selectedCategory,
      details,
      amount: parsedAmount,
      date: itemDate,
      meta
    };

    setExpenses(prev => [...prev, newItem]);
    setSubmitError(null);
    addToast('Expense added to claim.', 'success');

    // Reset amount and primary text fields
    setAmount('');
    if (selectedCategory === 'travel') {
      setTravelOrigin('');
    } else if (selectedCategory === 'local') {
      setLocalFrom('');
      setLocalTo('');
    } else if (selectedCategory === 'accommodation') {
      setHotel('');
      setInvoice('');
    } else if (selectedCategory === 'other') {
      setOtherDesc('');
    }
  };

  const handleRemoveExpense = (id: string): void => {
    setExpenses(prev => prev.filter(e => e.id !== id));
    addToast('Expense removed from claim.', 'info');
  };

  // Calculations: Total, Advance Deducted, and Net Payable
  const totalClaim = expenses.reduce((sum, item) => sum + item.amount, 0);
  const netPayable = Math.max(0, totalClaim - advanceDeducted);

  // Handle updating advance deduction
  const handleSaveAdvance = (): void => {
    const val = parseFloat(advanceInputVal);
    if (isNaN(val) || val < 0) {
      addToast('Please enter a valid advance deduction amount (0 or positive).', 'error');
      return;
    }
    setAdvanceDeducted(val);
    setIsEditingAdvance(false);
    addToast(`Advance deduction updated to ${linkedTrip.currency} ${val.toFixed(2)}.`, 'info');
  };

  // Approval Actions in ExpenseModule (persists status to SharePoint 'Expense' list first)
  const handleApproveAsTravelDesk = async (): Promise<void> => {
    if (!submittedPayload) return;
    if (!context || !context.spHttpClient) {
      addToast('SharePoint context is unavailable. Cannot update Expense status.', 'error');
      return;
    }
    try {
      const spService = new SPService(context);
      const spRes = await spService.updateExpenseClaimStatus(submittedPayload.id, 'Travel Approved', submittedPayload.claimReference);
      const updated = ExpenseService.approveByTravelDesk(
        submittedPayload.linkedTravel.travelId,
        submittedPayload.linkedTravel.travelReference,
        user.displayName || 'Travel Desk',
        user.email,
        undefined,
        submittedPayload.claimReference
      );
      if (updated) {
        updated.id = spRes.itemId;
        setSubmittedPayload(updated);
      }
      addToast(`Expense claim ${submittedPayload.claimReference} approved in SharePoint (Item #${spRes.itemId}, ${spRes.updatedField}='${spRes.appliedStatus}')!`, 'success');
    } catch (err: any) {
      console.error('[ExpenseModule] Travel Desk approval failed:', err);
      const msg = err?.message || 'SharePoint update error';
      setSubmitError(msg);
      addToast(`Approval failed: ${msg}`, 'error');
    }
  };

  const handleApproveAsFinance = async (): Promise<void> => {
    if (isApprovingFinance) return;
    if (!submittedPayload) return;
    if (!context || !context.spHttpClient) {
      addToast('SharePoint context is unavailable. Cannot update Expense status.', 'error');
      return;
    }
    setIsApprovingFinance(true);
    try {
      const spService = new SPService(context);
      // 1. Save status "Finance Approved" in SharePoint first
      const spRes = await spService.updateExpenseClaimStatus(submittedPayload.id, 'Finance Approved', submittedPayload.claimReference);
      if (!spRes || !spRes.ok) {
        throw new Error('SharePoint status update failed.');
      }

      const approverName = user.displayName || 'Finance Team';
      const approverEmail = user.email || '';
      const remarks = 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.';

      // 2. Only after save succeeds, call triggerExpenseClaimFlow
      const flowRes = await spService.triggerExpenseClaimFlow({
        travelNumber: String(submittedPayload.travelNumber || submittedPayload.linkedTravel?.travelReference || (linkedTrip && linkedTrip.ref) || ''),
        claimReference: String(submittedPayload.claimReference || ''),
        requestedBy: String(submittedPayload.requestedBy || submittedPayload.claimant?.name || 'Employee'),
        requesterEmail: String(submittedPayload.requesterEmail || submittedPayload.claimant?.email || user.email || ''),
        totalAmount: Number(submittedPayload.totalAmount || submittedPayload.financials?.totalClaim || totalClaim || 0),
        expenses: submittedPayload.expenses || expenses || []
      });

      const updated = ExpenseService.approveByFinance(
        submittedPayload.linkedTravel?.travelId || '',
        submittedPayload.linkedTravel?.travelReference || '',
        approverName,
        approverEmail,
        remarks,
        submittedPayload.claimReference
      );
      if (updated) {
        updated.id = spRes.itemId;
        setSubmittedPayload(updated);
      }

      if (flowRes.success) {
        addToast(`Expense claim ${submittedPayload.claimReference} approved & settled successfully!`, 'success');
      } else {
        addToast(flowRes.message || 'Claim settled in SharePoint, but the flow did not start.', 'error');
      }
    } catch (err: any) {
      console.error('[ExpenseModule] Finance approval failed:', err);
      const msg = err?.message || 'SharePoint update error';
      setSubmitError(msg);
      addToast(`Finance approval failed: ${msg}`, 'error');
    } finally {
      setIsApprovingFinance(false);
    }
  };

  const handleRejectClaim = async (stage: 'Travel' | 'Finance'): Promise<void> => {
    if (!submittedPayload) return;
    const reason = prompt("Enter rejection reason for this expense claim:", "Documentation incomplete or policy limit exceeded");
    if (reason === null) return;
    if (!context || !context.spHttpClient) {
      addToast('SharePoint context is unavailable. Cannot update Expense status.', 'error');
      return;
    }
    const targetStatus = stage === 'Travel' ? 'Rejected by Travel Desk' : 'Rejected by Finance';
    try {
      const spService = new SPService(context);
      const spRes = await spService.updateExpenseClaimStatus(submittedPayload.id, targetStatus, submittedPayload.claimReference);
      const updated = ExpenseService.rejectClaim(
        submittedPayload.linkedTravel.travelId,
        submittedPayload.linkedTravel.travelReference,
        user.displayName,
        stage,
        reason,
        submittedPayload.claimReference
      );
      if (updated) {
        updated.id = spRes.itemId;
        setSubmittedPayload(updated);
      }
      addToast(`Expense claim ${submittedPayload.claimReference} rejected in SharePoint (Item #${spRes.itemId}).`, 'info');
    } catch (err: any) {
      console.error('[ExpenseModule] Claim rejection failed:', err);
      const msg = err?.message || 'SharePoint update error';
      setSubmitError(msg);
      addToast(`Rejection failed: ${msg}`, 'error');
    }
  };

  // Single Function mapping: buildExpensePayload()
  // Payload shape conforms strictly to: claimReference, travelNumber, requesterEmail, requestedBy, totalAmount, expenses[]
  const buildExpensePayload = (filesOverride?: IAttachedFile[], claimRefOverride?: string): IExpensePayload => {
    const sourceFiles = filesOverride || attachedFiles;
    const selectedTravelNumber = (linkedTrip.ref && linkedTrip.ref !== 'N/A') ? linkedTrip.ref.trim() : '';
    return {
      claimReference: claimRefOverride || claimRef,
      travelNumber: selectedTravelNumber,
      requesterEmail: user.email || '',
      requestedBy: user.displayName || 'Employee',
      totalAmount: parseFloat(totalClaim.toFixed(2)),
      submissionDate: new Date().toISOString(),
      status: 'Submitted',
      claimant: {
        name: user.displayName || 'Employee',
        email: user.email || '',
        department: user.department || ''
      },
      linkedTravel: {
        travelId: selectedTravelNumber,
        travelReference: selectedTravelNumber,
        destination: linkedTrip.destination,
        purpose: linkedTrip.purpose,
        currency: linkedTrip.currency
      },
      expenses: expenses.map(e => ({
        id: e.id,
        category: e.category,
        categoryKey: e.categoryKey,
        details: e.details,
        amount: e.amount,
        date: e.date,
        meta: e.meta
      })),
      financials: {
        totalClaim: parseFloat(totalClaim.toFixed(2)),
        advanceDeducted: parseFloat(advanceDeducted.toFixed(2)),
        netPayable: parseFloat(netPayable.toFixed(2)),
        currency: linkedTrip.currency
      },
      attachments: sourceFiles.map(f => ({
        name: f.name,
        size: f.size,
        type: f.type,
        dataUrl: f.dataUrl,
        file: f.file
      }))
    };
  };

  // Clears form line items, files, and inputs so the next claim submission starts completely fresh
  const clearFormInputs = (): void => {
    setExpenses([]);
    setAttachedFiles([]);
    setFormError(null);
    setAmount('');
    setTravelDate('');
    setTravelOrigin('');
    setTravelDestination(linkedTrip.destination !== 'N/A' ? linkedTrip.destination : '');
    setTravelMode('Flight');
    setLocalDate('');
    setLocalFrom('');
    setLocalTo('');
    setLocalMode('Cab');
    setCheckIn('');
    setCheckOut('');
    setHotel('');
    setInvoice('');
    setPerdiemStart('');
    setPerdiemEnd('');
    setPerdiemType('Food');
    setOtherDate('');
    setOtherType('Customer Meeting');
    setOtherDesc('');
    try {
      if (linkedTrip.id) localStorage.removeItem(`nest_expense_draft_${linkedTrip.id}`);
      if (linkedTrip.ref && linkedTrip.ref !== 'N/A') localStorage.removeItem(`nest_expense_draft_${linkedTrip.ref}`);
    } catch {
      // ignore storage removal errors
    }
  };

  // Submit Claim: Validate -> Generate unique Claim Reference -> POST to SharePoint Expense list (require HTTP 201) -> Upload bills to ExpenseDocs -> Confirm & Clear Form
  const handleSubmitClaim = async (e?: React.FormEvent): Promise<void> => {
    if (e) e.preventDefault();
    if (isSubmittingClaim) return;
    setSubmitError(null);

    // Block submit if no approved trip is selected
    const selectedTravelNumber = (linkedTrip.ref && linkedTrip.ref !== 'N/A') ? linkedTrip.ref.trim() : '';
    if (!selectedTravelNumber || selectedTravelNumber === 'TRV-001') {
      const noTripMsg = 'Please select an approved Travel Request before submitting an expense claim.';
      setSubmitError(noTripMsg);
      addToast(noTripMsg, 'error');
      return;
    }

    if (expenses.length === 0) {
      setSubmitError('Please add at least one expense line item before submitting.');
      addToast('Please add at least one expense line item before submitting.', 'error');
      return;
    }

    if (attachedFiles.length === 0) {
      setSubmitError('Please attach at least one supporting bill or receipt document (PDF, JPG, or PNG).');
      addToast('Please attach at least one supporting bill / receipt document.', 'error');
      return;
    }

    if (!context || !context.spHttpClient) {
      const noSpMsg = 'SharePoint context (spHttpClient) is unavailable. Cannot submit expense claim without saving to SharePoint.';
      console.error('[ExpenseModule]', noSpMsg);
      setSubmitError(noSpMsg);
      addToast(noSpMsg, 'error');
      return;
    }

    setIsSubmittingClaim(true);
    try {
      // 1. Encode attachments
      const resolvedFiles = await Promise.all(
        attachedFiles.map(async f => {
          if (f.dataUrl) return f;
          try {
            const dataUrl = await readFileAsDataUrl(f.file);
            return { ...f, dataUrl };
          } catch (err) {
            console.warn('[ExpenseModule] Could not encode attachment file during submit:', f.name, err);
            return f;
          }
        })
      );

      const spService = new SPService(context);

      // 2. Generate unique Claim Reference (CLM-YYYY-####, highest existing + 1)
      const uniqueClaimRef = await spService.getNextClaimReference();
      setClaimRef(uniqueClaimRef);

      let payload = buildExpensePayload(resolvedFiles, uniqueClaimRef);
      console.log('=== NEST EXPENSE CLAIM SUBMISSION PAYLOAD ===', payload);

      // 3. POST new item to SharePoint 'Expense' list with ClaimStatus = "Submitted" and check HTTP 201
      const spRes = await spService.createExpenseClaimInSP(payload);
      if (spRes.statusCode !== 201 || !spRes.itemId) {
        throw new Error(`SharePoint did not confirm item creation (HTTP ${spRes.statusCode || 'unknown'}, itemId=${spRes.itemId || 'none'}).`);
      }

      const sharedTravelId = spRes.resolvedTravelId;
      payload.id = spRes.itemId;
      payload.claimReference = spRes.claimReference;
      payload.spListTitle = spRes.listTitle;
      payload.status = 'Submitted';
      if (sharedTravelId !== undefined && sharedTravelId !== '') {
        payload.linkedTravel.travelId = String(sharedTravelId);
      }

      // 4. Upload supporting bills to SharePoint ExpenseDocs
      let uploadedToExpenseDocs = false;
      let docsWarning = '';
      try {
        const lineInvoice =
          payload.expenses.find(e => e.meta && e.meta.invoice)?.meta?.invoice ||
          (payload.expenses.find(e => (e.meta as any)?.invoiceNumber)?.meta as any)?.invoiceNumber ||
          (expenses.find(e => e.meta && e.meta.invoice)?.meta?.invoice) ||
          invoice ||
          '';

        const filesWithMeta = resolvedFiles.map((f, idx) => ({
          ...f,
          invoiceNumber: (payload.expenses[idx]?.meta?.invoice) || lineInvoice || ''
        }));

        const docsRes = await spService.uploadFilesToExpenseDocs(
          filesWithMeta,
          payload.linkedTravel.travelId,
          payload.linkedTravel.travelReference || payload.travelNumber || selectedTravelNumber,
          payload.claimReference,
          sharedTravelId,
          payload.requesterEmail || user.email || '',
          lineInvoice,
          payload.id
        );
        if (docsRes.uploadedFiles && docsRes.uploadedFiles.length > 0) {
          payload = {
            ...payload,
            attachments: payload.attachments.map((att, idx) => {
              const uploaded = docsRes.uploadedFiles.find(u => u.name === att.name) || docsRes.uploadedFiles[idx];
              if (!uploaded) return att;
              return {
                ...att,
                serverRelativeUrl: uploaded.serverRelativeUrl,
                url: uploaded.url
              };
            })
          };
          uploadedToExpenseDocs = true;
        }
      } catch (docsErr: any) {
        console.error('[ExpenseModule] Failed to upload files to SharePoint ExpenseDocs:', docsErr);
        docsWarning = docsErr?.message || 'Check ExpenseDocs permissions';
      }

      // 5. Persist confirmed claim state locally, clear the form for a fresh next claim, and advance Claim Reference
      ExpenseService.saveExpenseClaim(payload);
      setSubmittedPayload(payload);
      setIsSubmitted(true);
      clearFormInputs();

      spService.getNextClaimReference()
        .then(next => setClaimRef(next))
        .catch(() => { /* ignore post-submit prefetch error */ });

      if (uploadedToExpenseDocs) {
        addToast(
          `Claim ${payload.claimReference} created in SharePoint '${spRes.listTitle}' (Item ID #${spRes.itemId}, list total: ${spRes.listItemCount}) and bills uploaded to ExpenseDocs!`,
          'success'
        );
      } else if (docsWarning) {
        addToast(
          `Claim ${payload.claimReference} saved (Item ID #${spRes.itemId}, list total: ${spRes.listItemCount}), but ExpenseDocs upload failed: ${docsWarning}`,
          'error'
        );
      } else {
        addToast(
          `Claim ${payload.claimReference} created in SharePoint '${spRes.listTitle}' (Item ID #${spRes.itemId}, list total: ${spRes.listItemCount})!`,
          'success'
        );
      }
    } catch (err: any) {
      const errorMessage = err?.message || String(err) || 'Failed to create Expense item in SharePoint.';
      console.error('[ExpenseModule] Expense claim submission error (non-2xx / failed):', err);
      setSubmitError(errorMessage);
      addToast(`Submit failed: ${errorMessage}`, 'error');
    } finally {
      setIsSubmittingClaim(false);
    }
  };

  const handleSaveDraft = (): void => {
    const draftData = {
      claimRef,
      expenses,
      advanceDeducted,
      linkedTrip,
      updatedAt: new Date().toISOString()
    };
    try {
      localStorage.setItem(`nest_expense_draft_${linkedTrip.id}`, JSON.stringify(draftData));
      if (linkedTrip.ref && linkedTrip.ref !== 'N/A') {
        localStorage.setItem(`nest_expense_draft_${linkedTrip.ref}`, JSON.stringify(draftData));
      }
      addToast('Claim draft saved successfully.', 'success');
    } catch {
      addToast('Draft saved in current session.', 'info');
    }
  };

  // If user navigates away or wants to start fresh
  const handleResetForm = (): void => {
    clearFormInputs();
    setIsSubmitted(false);
    setSubmittedPayload(null);
    setSubmitError(null);
  };

  return (
    <div style={{ padding: '0 4px', maxWidth: '1440px', margin: '0 auto' }}>
      {/* Toast Notification Container matching TravelModule */}
      <div className={styles.toastContainer}>
        {toasts.map(t => (
          <div
            key={t.id}
            className={`${styles.toast} ${t.type === 'success' ? styles.toastSuccess : t.type === 'error' ? styles.toastError : ''}`}
          >
            <span>{t.type === 'success' ? '✅' : t.type === 'error' ? '⚠️' : 'ℹ️'}</span>
            <span>{t.message}</span>
          </div>
        ))}
      </div>

      {/* HEADER SECTION */}
      <div className={styles.pageHeader}>
        <div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <span style={{ fontSize: '26px' }}>💳</span>
            <div>
              <h2 style={{ margin: 0, fontSize: '22px', fontWeight: 800, color: '#0f172a' }}>
                Travel Claim Submission
              </h2>
              <div style={{ fontSize: '13px', color: '#64748b', fontWeight: 500, marginTop: '2px' }}>
                Employee Expense Reimbursement Management • NeST Group
              </div>
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
          {onNavigate && (
            <DefaultButton
              text="← Back to Travel Requests"
              onClick={() => {
                sessionStorage.removeItem('active_expense_travel_id');
                sessionStorage.removeItem('active_expense_mode');
                sessionStorage.removeItem('active_expense_claim_ref');
                onNavigate('Travel Requests');
              }}
              styles={{
                root: {
                  borderRadius: '6px',
                  borderColor: '#cbd5e1',
                  fontWeight: 600,
                  fontSize: '13px'
                }
              }}
            />
          )}
          {expenses.length > 0 && !isSubmitted && (
            <DefaultButton
              text="Reset Claim"
              onClick={handleResetForm}
              styles={{
                root: {
                  borderRadius: '6px',
                  borderColor: '#e2e8f0',
                  color: '#b91c1c',
                  fontWeight: 600,
                  fontSize: '13px'
                }
              }}
            />
          )}
        </div>
      </div>

      {/* READ-ONLY LINKED TRIP BANNER AT TOP */}
      {(!linkedTrip.ref || linkedTrip.ref === 'N/A') ? (
        <div
          style={{
            backgroundColor: '#fffbeb',
            borderRadius: '10px',
            border: '1.5px solid #fcd34d',
            padding: '16px 20px',
            marginBottom: '20px',
            boxShadow: '0 1px 3px rgba(0,0,0,0.04)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '12px'
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <span style={{ fontSize: '26px' }}>⚠️</span>
            <div>
              <div style={{ fontSize: '15px', fontWeight: 800, color: '#92400e' }}>
                No Approved Travel Request Selected
              </div>
              <div style={{ fontSize: '13px', color: '#b45309', marginTop: '2px' }}>
                An approved Travel Request (format <strong>TR-26-27/xxxx</strong>) must be selected before submitting an expense claim.
              </div>
            </div>
          </div>
          {onNavigate && (
            <PrimaryButton
              text="Select from Travel Requests →"
              onClick={() => onNavigate('Travel Requests')}
              styles={{
                root: {
                  backgroundColor: '#d97706',
                  borderColor: '#d97706',
                  fontWeight: 700,
                  fontSize: '13px',
                  borderRadius: '6px'
                }
              }}
            />
          )}
        </div>
      ) : (
      <div
        style={{
          backgroundColor: '#f0fdf4',
          borderRadius: '10px',
          border: '1.5px solid #86efac',
          padding: '16px 20px',
          marginBottom: '20px',
          boxShadow: '0 1px 3px rgba(0,0,0,0.04)'
        }}
      >
        <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', alignItems: 'center', gap: '12px', marginBottom: '12px', borderBottom: '1px solid #bbf7d0', paddingBottom: '10px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <span style={{ fontSize: '18px' }}>✈️</span>
            <div>
              <span style={{ fontSize: '11px', fontWeight: 700, color: '#166534', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
                Verified Linked Requisition
              </span>
              <div style={{ fontSize: '16px', fontWeight: 800, color: '#14532d' }}>
                Travel Request #{linkedTrip.ref}
              </div>
            </div>
          </div>

          <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
            <span
              style={{
                backgroundColor: '#dcfce7',
                color: '#15803d',
                padding: '4px 10px',
                borderRadius: '9999px',
                fontSize: '11px',
                fontWeight: 700,
                border: '1px solid #86efac'
              }}
            >
              ✨ MD Approved Verified
            </span>
            <span
              style={{
                backgroundColor: '#e0f2fe',
                color: '#0369a1',
                padding: '4px 10px',
                borderRadius: '9999px',
                fontSize: '11px',
                fontWeight: 700,
                border: '1px solid #bae6fd'
              }}
            >
              💱 Currency: {linkedTrip.currency}
            </span>
          </div>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '12px', fontSize: '13px', color: '#166534' }}>
          <div>
            <span style={{ color: '#4b7a5e', fontWeight: 500 }}>Destination:</span>{' '}
            <strong style={{ color: '#14532d' }}>{linkedTrip.destination}</strong>
          </div>
          <div>
            <span style={{ color: '#4b7a5e', fontWeight: 500 }}>Purpose:</span>{' '}
            <strong style={{ color: '#14532d' }}>{linkedTrip.purpose}</strong>
          </div>
          <div>
            <span style={{ color: '#4b7a5e', fontWeight: 500 }}>Travel Advance Disbursed:</span>{' '}
            <strong style={{ color: '#14532d' }}>
              {linkedTrip.currency} {advanceDeducted.toFixed(2)}
            </strong>
          </div>
        </div>

        <div style={{ marginTop: '10px', fontSize: '11px', color: '#15803d', display: 'flex', alignItems: 'center', gap: '6px' }}>
          <span>ℹ️</span>
          <span>
            Expense items and bills compiled below are tied to this travel approval and will be audited by the Finance Team against company travel policy.
          </span>
        </div>
      </div>
      )}

      {/* POST-SUBMISSION / CLAIM REVIEW SECTION */}
      {isSubmitted && submittedPayload && (
        <div
          style={{
            backgroundColor: '#ffffff',
            borderRadius: '12px',
            border: `2px solid ${
              ExpenseService.isFinanceApproved(submittedPayload.status)
                ? '#16a34a'
                : ExpenseService.isPendingFinanceApproval(submittedPayload.status)
                ? '#2563eb'
                : ExpenseService.isRejected(submittedPayload.status)
                ? '#dc2626'
                : '#d97706'
            }`,
            padding: '24px',
            marginBottom: '24px',
            boxShadow: '0 4px 14px rgba(0, 0, 0, 0.08)'
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '14px', flexWrap: 'wrap', gap: '12px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
              <span style={{ fontSize: '36px' }}>
                {ExpenseService.isFinanceApproved(submittedPayload.status) ? '✅' : ExpenseService.isPendingFinanceApproval(submittedPayload.status) ? '✈️' : ExpenseService.isRejected(submittedPayload.status) ? '✕' : '📋'}
              </span>
              <div>
                <h3 style={{ margin: 0, fontSize: '20px', fontWeight: 800, color: '#0f172a' }}>
                  Claim {submittedPayload.claimReference}
                </h3>
                <p style={{ margin: '4px 0 0 0', fontSize: '13px', color: '#4b5563' }}>
                  Linked to Travel Request #{submittedPayload.linkedTravel.travelReference} ({submittedPayload.linkedTravel.destination})
                </p>
              </div>
            </div>

            <span
              style={{
                fontSize: '12px',
                fontWeight: 700,
                padding: '4px 12px',
                borderRadius: '12px',
                backgroundColor: ExpenseService.isFinanceApproved(submittedPayload.status)
                  ? '#dcfce7'
                  : ExpenseService.isPendingFinanceApproval(submittedPayload.status)
                  ? '#dbeafe'
                  : ExpenseService.isRejected(submittedPayload.status)
                  ? '#fee2e2'
                  : '#fef3c7',
                color: ExpenseService.isFinanceApproved(submittedPayload.status)
                  ? '#166534'
                  : ExpenseService.isPendingFinanceApproval(submittedPayload.status)
                  ? '#1e40af'
                  : ExpenseService.isRejected(submittedPayload.status)
                  ? '#991b1b'
                  : '#92400e',
                border: `1px solid ${
                  ExpenseService.isFinanceApproved(submittedPayload.status)
                    ? '#86efac'
                    : ExpenseService.isPendingFinanceApproval(submittedPayload.status)
                    ? '#bfdbfe'
                    : ExpenseService.isRejected(submittedPayload.status)
                    ? '#fecaca'
                    : '#fde68a'
                }`
              }}
            >
              {submittedPayload.status}
            </span>
          </div>

          {/* Workflow Pipeline */}
          <div style={{ backgroundColor: '#f8fafc', borderRadius: '8px', padding: '14px', marginBottom: '16px', border: '1px solid #e2e8f0' }}>
            <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '10px', letterSpacing: '0.4px' }}>
              Approval Workflow Status
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '10px' }}>
              <div style={{ backgroundColor: '#ffffff', borderRadius: '6px', padding: '10px', border: '1px solid #bbf7d0' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 700, color: '#166534' }}>
                  <span>✓</span>
                  <span>1. Submitted</span>
                </div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '3px' }}>
                  {submittedPayload.claimant?.name} ({new Date(submittedPayload.submissionDate).toLocaleDateString()})
                </div>
              </div>

              <div
                style={{
                  backgroundColor: '#ffffff',
                  borderRadius: '6px',
                  padding: '10px',
                  border: `1px solid ${submittedPayload.travelApproval ? '#bbf7d0' : '#fde68a'}`
                }}
              >
                <div
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontSize: '12px',
                    fontWeight: 700,
                    color: submittedPayload.travelApproval ? '#166534' : '#b45309'
                  }}
                >
                  <span>{submittedPayload.travelApproval ? '✓' : '⏳'}</span>
                  <span>2. Travel Desk Review</span>
                </div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '3px' }}>
                  {submittedPayload.travelApproval
                    ? `Approved by ${submittedPayload.travelApproval.approvedBy} (${new Date(submittedPayload.travelApproval.approvedAt).toLocaleDateString()})`
                    : 'Pending Travel Desk Approval'}
                </div>
              </div>

              <div
                style={{
                  backgroundColor: '#ffffff',
                  borderRadius: '6px',
                  padding: '10px',
                  border: `1px solid ${submittedPayload.financeApproval ? '#bbf7d0' : submittedPayload.travelApproval ? '#bfdbfe' : '#e2e8f0'}`
                }}
              >
                <div
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontSize: '12px',
                    fontWeight: 700,
                    color: submittedPayload.financeApproval
                      ? '#166534'
                      : submittedPayload.travelApproval
                      ? '#1e40af'
                      : '#94a3b8'
                  }}
                >
                  <span>{submittedPayload.financeApproval ? '✓' : submittedPayload.travelApproval ? '⏳' : '🔒'}</span>
                  <span>3. Finance Settlement</span>
                </div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '3px' }}>
                  {submittedPayload.financeApproval
                    ? `Settled by ${submittedPayload.financeApproval.approvedBy} (${new Date(submittedPayload.financeApproval.approvedAt).toLocaleDateString()})`
                    : submittedPayload.travelApproval
                    ? 'Pending Finance Team Reimbursement Settlement'
                    : 'Awaiting Travel Desk approval first'}
                </div>
              </div>
            </div>

            {submittedPayload.rejection && (
              <div style={{ marginTop: '10px', padding: '8px 12px', backgroundColor: '#fee2e2', borderRadius: '6px', color: '#991b1b', fontSize: '12px', fontWeight: 600 }}>
                ✕ Rejected by {submittedPayload.rejection.rejectedBy}: "{submittedPayload.rejection.reason}"
              </div>
            )}
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '14px', backgroundColor: '#f0fdf4', padding: '16px', borderRadius: '8px', border: '1px solid #bbf7d0', marginBottom: '16px' }}>
            <div>
              <div style={{ fontSize: '11px', color: '#166534', fontWeight: 600, textTransform: 'uppercase' }}>Claim Reference</div>
              <div style={{ fontSize: '16px', fontWeight: 800, color: '#14532d' }}>{submittedPayload.claimReference}</div>
              {submittedPayload.id && (
                <div style={{ fontSize: '11px', color: '#15803d', fontWeight: 700, marginTop: '2px' }}>
                  SharePoint Item ID: #{submittedPayload.id}
                </div>
              )}
            </div>
            <div>
              <div style={{ fontSize: '11px', color: '#166534', fontWeight: 600, textTransform: 'uppercase' }}>Total Items</div>
              <div style={{ fontSize: '16px', fontWeight: 800, color: '#14532d' }}>{submittedPayload.expenses.length} Line Items</div>
            </div>
            <div>
              <div style={{ fontSize: '11px', color: '#166534', fontWeight: 600, textTransform: 'uppercase' }}>Total Claim</div>
              <div style={{ fontSize: '16px', fontWeight: 800, color: '#14532d' }}>
                {submittedPayload.financials.currency} {submittedPayload.financials.totalClaim.toFixed(2)}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', color: '#166534', fontWeight: 600, textTransform: 'uppercase' }}>Advance Deducted</div>
              <div style={{ fontSize: '16px', fontWeight: 800, color: '#14532d' }}>
                - {submittedPayload.financials.currency} {submittedPayload.financials.advanceDeducted.toFixed(2)}
              </div>
            </div>
            <div>
              <div style={{ fontSize: '11px', color: '#047857', fontWeight: 700, textTransform: 'uppercase' }}>Net Payable</div>
              <div style={{ fontSize: '18px', fontWeight: 900, color: '#059669' }}>
                {submittedPayload.financials.currency} {submittedPayload.financials.netPayable.toFixed(2)}
              </div>
            </div>
          </div>

          {/* Action Buttons: Travel Person / Finance Team / General */}
          <div style={{ display: 'flex', gap: '10px', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap' }}>
            <div style={{ display: 'flex', gap: '8px' }}>
              {/* Travel Person Approval Button */}
              {(user.role === UserRole.TravelPerson || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingTravelApproval(submittedPayload.status) && (
                <>
                  <PrimaryButton
                    text="✓ Approve Expense"
                    onClick={handleApproveAsTravelDesk}
                    styles={{
                      root: {
                        backgroundColor: '#0284c7',
                        borderColor: '#0284c7',
                        borderRadius: '6px',
                        fontWeight: 700,
                        fontSize: '13px'
                      }
                    }}
                  />
                  <DefaultButton
                    text="✕ Reject"
                    onClick={() => handleRejectClaim('Travel')}
                    styles={{
                      root: {
                        borderColor: '#fca5a5',
                        color: '#991b1b',
                        backgroundColor: '#fff',
                        borderRadius: '6px',
                        fontWeight: 600
                      }
                    }}
                  />
                </>
              )}

              {/* Finance Team Approval Button */}
              {(user.role === UserRole.FinanceTeam || user.role === UserRole.SuperAdmin) && ExpenseService.isPendingFinanceApproval(submittedPayload.status) && (
                <>
                  <PrimaryButton
                    text={isApprovingFinance ? "Processing..." : "✓ Approve & Settle (Finance)"}
                    onClick={handleApproveAsFinance}
                    disabled={isApprovingFinance}
                    styles={{
                      root: {
                        backgroundColor: '#059669',
                        borderColor: '#059669',
                        borderRadius: '6px',
                        fontWeight: 700,
                        fontSize: '13px',
                        opacity: isApprovingFinance ? 0.7 : 1,
                        cursor: isApprovingFinance ? 'not-allowed' : 'pointer'
                      }
                    }}
                  />
                  <DefaultButton
                    text="✕ Reject"
                    onClick={() => handleRejectClaim('Finance')}
                    styles={{
                      root: {
                        borderColor: '#fca5a5',
                        color: '#991b1b',
                        backgroundColor: '#fff',
                        borderRadius: '6px',
                        fontWeight: 600
                      }
                    }}
                  />
                </>
              )}
            </div>

            <div style={{ display: 'flex', gap: '10px' }}>
              <DefaultButton
                text="Submit Another Claim"
                onClick={handleResetForm}
                styles={{ root: { borderRadius: '6px', fontWeight: 600 } }}
              />
              {onNavigate && (
                <PrimaryButton
                  text="Return to Travel Requests"
                  onClick={() => onNavigate('Travel Requests')}
                  styles={{ root: { backgroundColor: '#166534', borderRadius: '6px', fontWeight: 700 } }}
                />
              )}
            </div>
          </div>
        </div>
      )}

      {/* TWO PANEL LAYOUT: BILL UPLOAD (LEFT) + CLAIM DETAILS & SUMMARY (RIGHT) */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'minmax(320px, 360px) 1fr',
          gap: '20px',
          alignItems: 'start'
        }}
      >
        {/* LEFT PANEL: ATTACH BILLS & SUPPORTING DOCUMENTS */}
        <section
          style={{
            backgroundColor: '#ffffff',
            border: '1px solid #e2e8f0',
            borderRadius: '12px',
            padding: '20px',
            boxShadow: '0 2px 8px rgba(20,40,70,0.05)',
            display: 'flex',
            flexDirection: 'column',
            gap: '16px'
          }}
        >
          <div>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700, color: '#0f172a' }}>
              Attach Bills / Supporting Documents
            </h3>
            <p style={{ margin: '4px 0 0 0', fontSize: '12px', color: '#64748b', lineHeight: 1.4 }}>
              Upload bills for the selected claim. Multiple files can be attached.
            </p>
          </div>

          {/* DROPZONE AREA */}
          <div
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            style={{
              height: '240px',
              border: isDragOver ? '2px dashed #2563eb' : '2px dashed #94a3b8',
              borderRadius: '12px',
              backgroundColor: isDragOver ? '#eff6ff' : '#f8fbfe',
              display: 'flex',
              flexDirection: 'column',
              alignItems: 'center',
              justifyContent: 'center',
              textAlign: 'center',
              cursor: 'pointer',
              padding: '16px',
              transition: 'all 0.2s ease'
            }}
          >
            <div style={{ fontSize: '42px', marginBottom: '8px' }}>📎</div>
            <strong style={{ fontSize: '15px', color: '#1e3a8a', display: 'block' }}>
              Drag & Drop bills here
            </strong>
            <small style={{ color: '#64748b', marginTop: '6px', fontSize: '12px', display: 'block' }}>
              or click to browse files
            </small>
            <small style={{ color: '#94a3b8', marginTop: '4px', fontSize: '11px', display: 'block' }}>
              PDF, JPG, JPEG, PNG — multiple files supported
            </small>
          </div>

          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept=".pdf,.jpg,.jpeg,.png"
            style={{ display: 'none' }}
            onChange={e => {
              if (e.target.files) {
                handleAddFiles(e.target.files);
                e.target.value = '';
              }
            }}
          />

          {/* ATTACHED FILES LIST */}
          <div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
              <span style={{ fontSize: '12px', fontWeight: 700, color: '#334155', textTransform: 'uppercase' }}>
                Attached Files ({attachedFiles.length})
              </span>
              {attachedFiles.length > 0 && (
                <button
                  type="button"
                  onClick={() => setAttachedFiles([])}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#b91c1c',
                    fontSize: '11px',
                    fontWeight: 600,
                    cursor: 'pointer'
                  }}
                >
                  Clear All
                </button>
              )}
            </div>

            {attachedFiles.length === 0 ? (
              <div
                style={{
                  padding: '14px',
                  backgroundColor: '#f8fafc',
                  borderRadius: '8px',
                  border: '1px dashed #cbd5e1',
                  textAlign: 'center',
                  fontSize: '12px',
                  color: '#94a3b8'
                }}
              >
                No bills attached yet. Attached receipts will be submitted with your claim.
              </div>
            ) : (
              <div style={{ maxHeight: '220px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {attachedFiles.map((f, idx) => {
                  const isPdf = f.name.toLowerCase().endsWith('.pdf');
                  return (
                    <div
                      key={`${f.name}-${idx}`}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        padding: '8px 12px',
                        backgroundColor: '#f8fafc',
                        border: '1px solid #e2e8f0',
                        borderRadius: '8px',
                        fontSize: '12px'
                      }}
                    >
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', overflow: 'hidden' }}>
                        <span>{isPdf ? '📄' : '🖼️'}</span>
                        <div style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '190px' }}>
                          <div style={{ fontWeight: 600, color: '#1e293b' }} title={f.name}>
                            {f.name}
                          </div>
                          <div style={{ fontSize: '10px', color: '#64748b' }}>
                            {formatFileSize(f.size)}
                          </div>
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => handleRemoveFile(idx)}
                        style={{
                          border: 'none',
                          background: 'none',
                          color: '#b91c1c',
                          fontSize: '11px',
                          fontWeight: 700,
                          cursor: 'pointer',
                          padding: '4px 6px'
                        }}
                        title="Remove file"
                      >
                        ✕
                      </button>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* CLAIM REFERENCE FOOTER */}
          <div style={{ marginTop: 'auto', padding: '14px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
            <div style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>
              Claim Reference
            </div>
            <strong style={{ fontSize: '15px', color: '#0f172a', display: 'block', marginTop: '2px' }}>
              {claimRef}
            </strong>
            <div style={{ fontSize: '11px', color: '#64748b', marginTop: '6px' }}>
              Claimant: <strong>{user.displayName}</strong>
            </div>
          </div>
        </section>

        {/* RIGHT PANEL: EXPENSE DETAILS & CLAIM SUMMARY */}
        <section
          style={{
            backgroundColor: '#ffffff',
            border: '1px solid #e2e8f0',
            borderRadius: '12px',
            padding: '24px',
            boxShadow: '0 2px 8px rgba(20,40,70,0.05)',
            display: 'flex',
            flexDirection: 'column',
            gap: '20px'
          }}
        >
          {/* FORM HEAD */}
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', borderBottom: '1px solid #f1f5f9', paddingBottom: '14px' }}>
            <div>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
                Expense Details
              </h3>
              <div style={{ fontSize: '12px', color: '#64748b', marginTop: '2px' }}>
                Select a category and enter the corresponding expense details.
              </div>
            </div>
            <span
              style={{
                backgroundColor: '#e7f3ff',
                color: '#175b8c',
                padding: '4px 12px',
                borderRadius: '9999px',
                fontSize: '12px',
                fontWeight: 700
              }}
            >
              Draft Claim
            </span>
          </div>

          {/* TOP ROW: EMPLOYEE / CLAIMANT & CATEGORY SELECTOR */}
          <div
            style={{
              display: 'grid',
              gridTemplateColumns: '1fr 1fr',
              gap: '16px'
            }}
          >
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                Employee / Claimant
              </label>
              <TextField
                readOnly
                value={`${user.displayName} (${user.email || 'Verified'})`}
                styles={{
                  fieldGroup: {
                    borderRadius: '7px',
                    borderColor: '#cbd5e1',
                    backgroundColor: '#f8fafc',
                    height: '38px'
                  },
                  field: { fontSize: '13px', color: '#0f172a', fontWeight: 600 }
                }}
              />
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                Expense Category
              </label>
              <Dropdown
                selectedKey={selectedCategory}
                options={CATEGORY_OPTIONS}
                onChange={(_, option) => {
                  if (option) {
                    setSelectedCategory(option.key as ExpenseCategoryKey);
                    setFormError(null);
                  }
                }}
                styles={{
                  title: {
                    borderRadius: '7px',
                    borderColor: '#cbd5e1',
                    height: '38px',
                    lineHeight: '36px',
                    fontSize: '13px',
                    fontWeight: 600
                  }
                }}
              />
            </div>
          </div>

          {/* DYNAMIC CATEGORY FIELDS CONTAINER */}
          <div
            style={{
              backgroundColor: '#f8fafc',
              border: '1px solid #e2e8f0',
              borderRadius: '10px',
              padding: '18px'
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '14px', borderBottom: '1px solid #e2e8f0', paddingBottom: '8px' }}>
              <span style={{ fontSize: '16px' }}>
                {selectedCategory === 'travel' && '✈️'}
                {selectedCategory === 'local' && '🚕'}
                {selectedCategory === 'accommodation' && '🏨'}
                {selectedCategory === 'perdiem' && '🍽️'}
                {selectedCategory === 'other' && '📑'}
              </span>
              <div style={{ fontWeight: 700, fontSize: '14px', color: '#0f172a' }}>
                {CATEGORY_OPTIONS.find((opt: IDropdownOption) => opt.key === selectedCategory)?.text}
              </div>
            </div>

            {/* ERROR ALERT BOX MATCHING TRAVELMODULE PATTERN */}
            {formError && (
              <div
                style={{
                  backgroundColor: '#fef2f2',
                  border: '1px solid #f87171',
                  color: '#991b1b',
                  padding: '10px 14px',
                  borderRadius: '6px',
                  fontSize: '13px',
                  marginBottom: '14px',
                  fontWeight: 600
                }}
              >
                ⚠️ {formError}
              </div>
            )}

            {/* DYNAMIC FIELDS: CATEGORY 1 - TRAVELLING EXPENSES */}
            {selectedCategory === 'travel' && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Date *
                  </label>
                  <input
                    type="date"
                    value={travelDate}
                    onChange={e => setTravelDate(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Origin *
                  </label>
                  <LocationAutocomplete
                    value={travelOrigin}
                    onChange={setTravelOrigin}
                    placeholder="e.g. Trivandrum"
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Destination *
                  </label>
                  <LocationAutocomplete
                    value={travelDestination}
                    onChange={setTravelDestination}
                    placeholder="e.g. Bangalore"
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Mode of Transport *
                  </label>
                  <Dropdown
                    selectedKey={travelMode}
                    options={TRAVEL_MODES}
                    onChange={(_, opt) => opt && setTravelMode(opt.key as string)}
                    styles={{
                      title: { borderRadius: '8px', height: '38px', lineHeight: '36px', fontSize: '13px' }
                    }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Amount ({linkedTrip.currency}) *
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px', fontWeight: 600 }}
                  />
                </div>
              </div>
            )}

            {/* DYNAMIC FIELDS: CATEGORY 2 - LOCAL CONVEYANCE */}
            {selectedCategory === 'local' && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Date *
                  </label>
                  <input
                    type="date"
                    value={localDate}
                    onChange={e => setLocalDate(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    From (Starting Point) *
                  </label>
                  <input
                    type="text"
                    placeholder="Starting point"
                    value={localFrom}
                    onChange={e => setLocalFrom(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    To (Destination) *
                  </label>
                  <input
                    type="text"
                    placeholder="Destination"
                    value={localTo}
                    onChange={e => setLocalTo(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Mode of Transport *
                  </label>
                  <Dropdown
                    selectedKey={localMode}
                    options={LOCAL_MODES}
                    onChange={(_, opt) => opt && setLocalMode(opt.key as string)}
                    styles={{
                      title: { borderRadius: '8px', height: '38px', lineHeight: '36px', fontSize: '13px' }
                    }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Amount ({linkedTrip.currency}) *
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px', fontWeight: 600 }}
                  />
                </div>
              </div>
            )}

            {/* DYNAMIC FIELDS: CATEGORY 3 - ACCOMMODATION */}
            {selectedCategory === 'accommodation' && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Check-in Date *
                  </label>
                  <input
                    type="date"
                    value={checkIn}
                    onChange={e => setCheckIn(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Check-out Date *
                  </label>
                  <input
                    type="date"
                    value={checkOut}
                    onChange={e => setCheckOut(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Hotel / Property *
                  </label>
                  <input
                    type="text"
                    placeholder="Hotel name"
                    value={hotel}
                    onChange={e => setHotel(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Invoice Number *
                  </label>
                  <input
                    type="text"
                    placeholder="Hotel invoice number"
                    value={invoice}
                    onChange={e => setInvoice(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Amount ({linkedTrip.currency}) *
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px', fontWeight: 600 }}
                  />
                </div>
              </div>
            )}

            {/* DYNAMIC FIELDS: CATEGORY 4 - FOOD / PER DIEM */}
            {selectedCategory === 'perdiem' && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Start Date *
                  </label>
                  <input
                    type="date"
                    value={perdiemStart}
                    onChange={e => setPerdiemStart(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    End Date *
                  </label>
                  <input
                    type="date"
                    value={perdiemEnd}
                    onChange={e => setPerdiemEnd(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Type *
                  </label>
                  <Dropdown
                    selectedKey={perdiemType}
                    options={PERDIEM_TYPES}
                    onChange={(_, opt) => opt && setPerdiemType(opt.key as string)}
                    styles={{
                      title: { borderRadius: '8px', height: '38px', lineHeight: '36px', fontSize: '13px' }
                    }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Amount ({linkedTrip.currency}) *
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px', fontWeight: 600 }}
                  />
                </div>
              </div>
            )}

            {/* DYNAMIC FIELDS: CATEGORY 5 - OTHER EXPENSES */}
            {selectedCategory === 'other' && (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Date *
                  </label>
                  <input
                    type="date"
                    value={otherDate}
                    onChange={e => setOtherDate(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Expense Type *
                  </label>
                  <Dropdown
                    selectedKey={otherType}
                    options={OTHER_TYPES}
                    onChange={(_, opt) => opt && setOtherType(opt.key as string)}
                    styles={{
                      title: { borderRadius: '8px', height: '38px', lineHeight: '36px', fontSize: '13px' }
                    }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Description *
                  </label>
                  <input
                    type="text"
                    placeholder="Enter details"
                    value={otherDesc}
                    onChange={e => setOtherDesc(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px' }}
                  />
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Amount ({linkedTrip.currency}) *
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className={styles.input}
                    style={{ height: '38px', margin: 0, fontSize: '13px', fontWeight: 600 }}
                  />
                </div>
              </div>
            )}

            {/* BUTTONS: CLEAR & ADD EXPENSE */}
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '16px' }}>
              <DefaultButton
                text="Clear"
                onClick={handleClearCategoryFields}
                styles={{
                  root: {
                    borderRadius: '7px',
                    backgroundColor: '#eef2f6',
                    borderColor: '#cbd5e1',
                    color: '#344054',
                    fontWeight: 600,
                    height: '38px',
                    padding: '0 18px'
                  }
                }}
              />
              <PrimaryButton
                text="+ Add Expense"
                onClick={handleAddExpense}
                styles={{
                  root: {
                    borderRadius: '7px',
                    backgroundColor: '#1769aa',
                    borderColor: '#1769aa',
                    fontWeight: 700,
                    height: '38px',
                    padding: '0 18px'
                  }
                }}
              />
            </div>
          </div>

          {/* CLAIM SUMMARY SECTION */}
          <div style={{ marginTop: '10px', borderTop: '1px solid #e2e8f0', paddingTop: '18px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
              <h4 style={{ margin: 0, fontSize: '16px', fontWeight: 700, color: '#0f172a' }}>
                Claim Summary
              </h4>
              <span style={{ fontSize: '12px', color: '#64748b', fontWeight: 600 }}>
                {expenses.length} item{expenses.length === 1 ? '' : 's'} added
              </span>
            </div>

            {/* SUMMARY TABLE */}
            <div style={{ border: '1px solid #e2e8f0', borderRadius: '8px', overflow: 'hidden' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                    <th style={{ padding: '10px 14px', textAlign: 'left', fontWeight: 700, color: '#475467', width: '22%' }}>
                      Category
                    </th>
                    <th style={{ padding: '10px 14px', textAlign: 'left', fontWeight: 700, color: '#475467' }}>
                      Details
                    </th>
                    <th style={{ padding: '10px 14px', textAlign: 'right', fontWeight: 700, color: '#475467', width: '20%' }}>
                      Amount ({linkedTrip.currency})
                    </th>
                    <th style={{ padding: '10px 14px', textAlign: 'center', fontWeight: 700, color: '#475467', width: '10%' }}>
                      Action
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {expenses.length === 0 ? (
                    <tr>
                      <td colSpan={4} style={{ textAlign: 'center', color: '#98a2b3', padding: '24px 14px' }}>
                        No expenses added yet. Select a category and add line items above.
                      </td>
                    </tr>
                  ) : (
                    expenses.map((item, idx) => (
                      <tr
                        key={item.id}
                        style={{
                          borderBottom: idx === expenses.length - 1 ? 'none' : '1px solid #edf0f4',
                          backgroundColor: idx % 2 === 0 ? '#ffffff' : '#fcfdfd'
                        }}
                      >
                        <td style={{ padding: '10px 14px', fontWeight: 600, color: '#1e293b' }}>
                          <span
                            style={{
                              display: 'inline-block',
                              padding: '2px 8px',
                              borderRadius: '4px',
                              fontSize: '11px',
                              fontWeight: 700,
                              backgroundColor:
                                item.categoryKey === 'travel'
                                  ? '#eff6ff'
                                  : item.categoryKey === 'local'
                                  ? '#fef3c7'
                                  : item.categoryKey === 'accommodation'
                                  ? '#f3e8ff'
                                  : item.categoryKey === 'perdiem'
                                  ? '#ecfdf5'
                                  : '#f1f5f9',
                              color:
                                item.categoryKey === 'travel'
                                  ? '#1e40af'
                                  : item.categoryKey === 'local'
                                  ? '#92400e'
                                  : item.categoryKey === 'accommodation'
                                  ? '#6b21a8'
                                  : item.categoryKey === 'perdiem'
                                  ? '#065f46'
                                  : '#334155'
                            }}
                          >
                            {item.category}
                          </span>
                        </td>
                        <td style={{ padding: '10px 14px', color: '#334155' }}>
                          {item.details}
                        </td>
                        <td style={{ padding: '10px 14px', textAlign: 'right', fontWeight: 700, color: '#0f172a' }}>
                          {linkedTrip.currency} {item.amount.toFixed(2)}
                        </td>
                        <td style={{ padding: '10px 14px', textAlign: 'center' }}>
                          <button
                            type="button"
                            onClick={() => handleRemoveExpense(item.id)}
                            style={{
                              border: 'none',
                              background: 'none',
                              color: '#b42318',
                              cursor: 'pointer',
                              fontWeight: 600,
                              fontSize: '11px',
                              padding: '2px 6px',
                              borderRadius: '4px'
                            }}
                            title="Remove line item"
                          >
                            Remove
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            {/* FINANCIAL TOTALS: TOTAL, ADVANCE DEDUCTED, NET PAYABLE */}
            <div
              style={{
                marginTop: '16px',
                backgroundColor: '#f8fafc',
                border: '1px solid #e2e8f0',
                borderRadius: '8px',
                padding: '16px 20px',
                display: 'flex',
                flexDirection: 'column',
                gap: '10px'
              }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '14px', color: '#475569' }}>
                <span>Total Claim:</span>
                <strong style={{ fontSize: '15px', color: '#0f172a' }}>
                  {linkedTrip.currency} {totalClaim.toFixed(2)}
                </strong>
              </div>

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '14px', color: '#475569' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span>Advance Deducted:</span>
                  {!isEditingAdvance ? (
                    <button
                      type="button"
                      onClick={() => setIsEditingAdvance(true)}
                      style={{
                        background: 'none',
                        border: 'none',
                        color: '#2563eb',
                        fontSize: '11px',
                        cursor: 'pointer',
                        textDecoration: 'underline',
                        padding: 0
                      }}
                      title="Adjust advance amount if needed"
                    >
                      (Edit)
                    </button>
                  ) : (
                    <span style={{ display: 'inline-flex', gap: '4px', alignItems: 'center' }}>
                      <input
                        type="number"
                        step="0.01"
                        value={advanceInputVal}
                        onChange={e => setAdvanceInputVal(e.target.value)}
                        style={{ width: '90px', height: '24px', fontSize: '12px', padding: '2px 6px', borderRadius: '4px', border: '1px solid #94a3b8' }}
                      />
                      <button
                        type="button"
                        onClick={handleSaveAdvance}
                        style={{ background: '#2563eb', color: '#fff', border: 'none', borderRadius: '3px', fontSize: '10px', padding: '3px 6px', cursor: 'pointer' }}
                      >
                        Set
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setAdvanceInputVal(String(advanceDeducted));
                          setIsEditingAdvance(false);
                        }}
                        style={{ background: '#e2e8f0', color: '#334155', border: 'none', borderRadius: '3px', fontSize: '10px', padding: '3px 6px', cursor: 'pointer' }}
                      >
                        ✕
                      </button>
                    </span>
                  )}
                </div>
                <strong style={{ fontSize: '15px', color: '#b45309' }}>
                  - {linkedTrip.currency} {advanceDeducted.toFixed(2)}
                </strong>
              </div>
            </div>
          </div>

          {/* SUBMIT ERROR ALERT */}
          {submitError && (
            <div
              style={{
                backgroundColor: '#fef2f2',
                border: '1px solid #f87171',
                color: '#991b1b',
                padding: '12px 16px',
                borderRadius: '8px',
                fontSize: '13px',
                fontWeight: 600,
                whiteSpace: 'pre-wrap'
              }}
            >
              ⚠️ {submitError}
            </div>
          )}

          {/* BOTTOM ACTIONS: SAVE DRAFT & SUBMIT CLAIM */}
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px', marginTop: '10px' }}>
            <DefaultButton
              text="Save Draft"
              onClick={handleSaveDraft}
              styles={{
                root: {
                  borderRadius: '7px',
                  backgroundColor: '#eef2f6',
                  borderColor: '#cbd5e1',
                  color: '#344054',
                  fontWeight: 600,
                  height: '42px',
                  padding: '0 20px',
                  fontSize: '14px'
                }
              }}
            />
            <PrimaryButton
              text={isSubmittingClaim ? 'Submitting & Uploading Bills...' : 'Submit Claim'}
              disabled={isSubmittingClaim}
              onClick={() => handleSubmitClaim()}
              styles={{
                root: {
                  borderRadius: '7px',
                  backgroundColor: '#1769aa',
                  borderColor: '#1769aa',
                  fontWeight: 700,
                  height: '42px',
                  padding: '0 24px',
                  fontSize: '14px',
                  boxShadow: '0 2px 4px rgba(23, 105, 170, 0.25)'
                }
              }}
            />
          </div>
        </section>
      </div>
    </div>
  );
};
