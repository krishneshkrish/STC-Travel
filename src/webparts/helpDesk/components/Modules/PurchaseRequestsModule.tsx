import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { Endpoints } from '../../constants/endpoints';
import { SPService } from '../../services/SPService';
import { UserRole } from '../../services/RoleHelper';
import { CurrencyHelper } from '../../services/CurrencyHelper';

export interface IPurchaseRequest {
  id: string;
  prNumber: string;
  materialType: string;
  requestedDate: string;
  division: string;
  department: string;
  businessUnit: string;
  totalValue: number;
  currency: string;
  purpose: string;
  status: string;
  created: string;
  updated: string;
  authorEmail?: string;
  requestType?: string;
  requiredBy?: string;
  requiredByRaw?: string;
  quoteAmount?: number;
  isEditable?: string;
}

export interface IPurchaseRequestsModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

export const PurchaseRequestsModule: React.FC<IPurchaseRequestsModuleProps> = ({ user, context }) => {
  const isAuthorizedToSelectRequestType = user.role === UserRole.PurchasePerson;
  const [viewState, setViewState] = React.useState<'list' | 'create' | 'detail' | 'generate-po' | 'edit'>('list');
  const [selectedPR, setSelectedPR] = React.useState<IPurchaseRequest | null>(null);

  // Data states
  const [prs, setPrs] = React.useState<IPurchaseRequest[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  // Timeline transactions states
  const [prTransactions, setPrTransactions] = React.useState<any[]>([]);
  const [isLoadingTransactions, setIsLoadingTransactions] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isSubmittingComment, setIsSubmittingComment] = React.useState<boolean>(false);
  const [prConversations, setPrConversations] = React.useState<any[]>([]);
  const [isLoadingConversations, setIsLoadingConversations] = React.useState<boolean>(false);
  const [prAttachments, setPrAttachments] = React.useState<any[]>([]);
  const [isLoadingAttachments, setIsLoadingAttachments] = React.useState<boolean>(false);

  // PO PDF preview modal state
  const [poPreviewFile, setPoPreviewFile] = React.useState<{ Name: string; ServerRelativeUrl: string } | null>(null);
  const [isFetchingPOPreview, setIsFetchingPOPreview] = React.useState<boolean>(false);
  const [fetchPOError, setFetchPOError] = React.useState<string | null>(null);
  const [poFetchDebugInfo, setPoFetchDebugInfo] = React.useState<string>('');
  const [showPOPreviewModal, setShowPOPreviewModal] = React.useState<boolean>(false);
  const [isFlowRunning, setIsFlowRunning] = React.useState<boolean>(false);
  const [flowSuccess, setFlowSuccess] = React.useState<boolean>(false);

  const fetchTransactions = React.useCallback(async (prId: number, prNumber: string, prMaterialType: string): Promise<void> => {
    setIsLoadingTransactions(true);
    try {
      const spService = new SPService(context);
      const data = await spService.getPurchaseTransactions(prId, prNumber, prMaterialType);
      setPrTransactions(data);
    } catch (e) {
      console.error("Error loading purchase transactions:", e);
    } finally {
      setIsLoadingTransactions(false);
    }
  }, [context]);

  const fetchConversations = React.useCallback(async (prId: number): Promise<void> => {
    setIsLoadingConversations(true);
    try {
      const spService = new SPService(context);
      const data = await spService.getPRConversations(prId);
      setPrConversations(data);
    } catch (e) {
      console.error("Error loading purchase conversations:", e);
    } finally {
      setIsLoadingConversations(false);
    }
  }, [context]);

  const handleAddComment = async (): Promise<void> => {
    if (!newComment.trim() || !selectedPR) return;
    setIsSubmittingComment(true);
    try {
      const spService = new SPService(context);
      await spService.addPRConversationComment(Number(selectedPR.id), newComment.trim());
      await spService.logUserAction(`Added comment to PR ID: ${selectedPR.id}`);
      setNewComment('');

      // Refresh conversations
      await fetchConversations(Number(selectedPR.id));
    } catch (err) {
      console.error("Error saving comment:", err);
      alert("Failed to save comment: " + (err as Error).message);
    } finally {
      setIsSubmittingComment(false);
    }
  };

  React.useEffect(() => {
    if (viewState === 'detail' && selectedPR) {
      const prId = Number(selectedPR.id);
      fetchTransactions(prId, selectedPR.prNumber || '', selectedPR.materialType).catch(console.error);
      fetchConversations(prId).catch(console.error);

      setIsLoadingAttachments(true);
      const spService = new SPService(context);
      spService.getPurchaseRequestAttachments(prId)
        .then(files => {
          setPrAttachments(files || []);
          setIsLoadingAttachments(false);
        })
        .catch(err => {
          console.error("Error loading PR attachments:", err);
          setIsLoadingAttachments(false);
        });
    }
  }, [viewState, selectedPR, fetchTransactions, fetchConversations, context]);

  // Form states
  const [materialType, setMaterialType] = React.useState('');
  const [otherMaterialType, setOtherMaterialType] = React.useState('');
  const [requiredBy, setRequiredBy] = React.useState('');
  const [division, setDivision] = React.useState('');
  const [department, setDepartment] = React.useState('');
  const [businessUnit, setBusinessUnit] = React.useState('');
  const [totalValue, setTotalValue] = React.useState('');
  const [currency, setCurrency] = React.useState('INR');
  const [purpose, setPurpose] = React.useState('');
  const [requestType, setRequestType] = React.useState('');
  const [materialTypeChoices, setMaterialTypeChoices] = React.useState<string[]>([]);
  const [requestTypeChoices, setRequestTypeChoices] = React.useState<string[]>([]);
  const [divisionChoices, setDivisionChoices] = React.useState<string[]>([]);
  const [departmentChoices, setDepartmentChoices] = React.useState<string[]>([]);
  const [businessUnitChoices, setBusinessUnitChoices] = React.useState<string[]>([]);
  const [gstChoices, setGstChoices] = React.useState<string[]>(['18', '12', '5']);
  const [isSubmitting, setIsSubmitting] = React.useState(false);
  const [submitError, setSubmitError] = React.useState<string | null>(null);
  const [selectedFile, setSelectedFile] = React.useState<File | null>(null);
  const [quoteAmount, setQuoteAmount] = React.useState<string>('');

  React.useEffect(() => {
    const fetchChoices = async (): Promise<void> => {
      try {
        const spService = new SPService(context);

        // Fetch Material Type choices
        const matChoices = await spService.getMaterialTypeChoices();
        setMaterialTypeChoices(matChoices);
        if (matChoices.length > 0) {
          setMaterialType(matChoices[0]);
        }

        // Fetch Request Type choices
        const choices = await spService.getRequestTypeChoices();
        setRequestTypeChoices(choices);
        if (isAuthorizedToSelectRequestType) {
          let defaultChoice = choices[0] || '';
          for (let i = 0; i < choices.length; i++) {
            if (choices[i].toLowerCase().indexOf('non') !== -1) {
              defaultChoice = choices[i];
              break;
            }
          }
          setRequestType(defaultChoice);
        } else {
          setRequestType('IT');
        }

        // Fetch Division choices
        const divChoices = await spService.getDivisionChoices();
        const divIdx = divChoices.indexOf('STC_TVM');
        if (divIdx > -1) {
          divChoices.splice(divIdx, 1);
          divChoices.unshift('STC_TVM');
        }
        setDivisionChoices(divChoices);
        if (divChoices.length > 0) {
          setDivision(divChoices[0]);
        }

        // Fetch Department choices
        const deptChoices = await spService.getDepartmentChoices();
        const deptIdx = deptChoices.indexOf('IT');
        if (deptIdx > -1) {
          deptChoices.splice(deptIdx, 1);
          deptChoices.unshift('IT');
        }
        setDepartmentChoices(deptChoices);
        if (deptChoices.length > 0) {
          setDepartment(deptChoices[0]);
        }

        // Fetch Business Unit choices
        const buChoices = await spService.getBusinessUnitChoices();
        const buIdx = buChoices.indexOf('TVM');
        if (buIdx > -1) {
          buChoices.splice(buIdx, 1);
          buChoices.unshift('TVM');
        }
        setBusinessUnitChoices(buChoices);
        if (buChoices.length > 0) {
          setBusinessUnit(buChoices[0]);
        }

        // Fetch GST Slabs choices
        try {
          const slabs = await spService.getGstSlabs();
          if (slabs && slabs.length > 0) {
            setGstChoices(slabs.map(s => String(s.GstPercent)));
          }
        } catch (gstErr) {
          console.warn("Failed to load dynamic GST Slabs, using defaults:", gstErr);
        }
      } catch (e) {
        console.error("Failed to load dropdown choices:", e);
      }
    };
    fetchChoices().catch(console.error);
  }, [context]);

  // Filter and Search states
  const [searchQuery, setSearchQuery] = React.useState('');
  const [statusFilter, setStatusFilter] = React.useState('All');
  const [sortOrder, setSortOrder] = React.useState('Newest');
  const [adminFilterTab, setAdminFilterTab] = React.useState<'all' | 'my-prs'>('all');
  const [isGeneratingPO, setIsGeneratingPO] = React.useState(false);
  const isSavingPORef = React.useRef(false);

  // PO Form States
  const [poVendor, setPoVendor] = React.useState('');
  const [poRef, setPoRef] = React.useState('');
  const [poQuoteRef, setPoQuoteRef] = React.useState('');
  const [poDate, setPoDate] = React.useState('');
  const [poVendorCode, setPoVendorCode] = React.useState('');
  const [poAttn, setPoAttn] = React.useState('');
  const [poPurchaseType, setPoPurchaseType] = React.useState('');
  const [poDeliverySchedule, setPoDeliverySchedule] = React.useState('');
  const [poTermsOfPayment, setPoTermsOfPayment] = React.useState('');
  const [poFreightForwarded, setPoFreightForwarded] = React.useState('');
  const [poInsurance, setPoInsurance] = React.useState('');
  const [poGstNo, setPoGstNo] = React.useState('');
  const [poGstPercent, setPoGstPercent] = React.useState('18');

  // PO_IT Form States (Extra fields)
  const [poInternalRef, setPoInternalRef] = React.useState('');
  const [poAddress, setPoAddress] = React.useState('');
  const [poLicence, setPoLicence] = React.useState('');
  const [poBanker, setPoBanker] = React.useState('');
  const [poImportLicence, setPoImportLicence] = React.useState('');
  const [poInspection, setPoInspection] = React.useState('');
  const [poProduct, setPoProduct] = React.useState('');

  interface IPOItem {
    slNo: number;
    partNo: string;
    modelNo: string;
    description: string;
    unit: string;
    orderQuantity: any;
    unitRate: any;
    amount: number;
    product?: string; // For IT PO
    currency?: string; // Selected currency for line item
    initialUnitRate?: string; // Initial unit rate when form/item was loaded
    rateWhenCurrencyChanged?: string; // Rate present when currency was switched
    rateModified?: boolean; // True if rate was modified after switching to non-USD
  }

  const [poItems, setPoItems] = React.useState<IPOItem[]>([
    { slNo: 1, partNo: '', modelNo: '', description: '', unit: 'Nos', orderQuantity: '1', unitRate: '0', amount: 0, product: '', currency: 'USD', initialUnitRate: '0', rateWhenCurrencyChanged: '0', rateModified: true }
  ]);
  const [isPOSaved, setIsPOSaved] = React.useState(false);

  // Schema discovery log (optional, kept for diagnostics)
  React.useEffect(() => {
    const fetchSchema = async (): Promise<void> => {
      try {
        const siteUrl = Endpoints.SiteUrl;
        const listTitle = Endpoints.Lists.PurchaseRequests;
        const fieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`;

        console.log(`🔍 [SCHEMA DISCOVERY] Fetching fields for list '${listTitle}' at: ${fieldsUrl}`);

        const response = await context.spHttpClient.get(
          fieldsUrl,
          SPHttpClient.configurations.v1
        );

        if (response.ok) {
          const data = await response.json();
          console.log(`📋 [SCHEMA DISCOVERY] Fields for '${listTitle}':`);
          console.table((data.value || []).map((f: { Title: string; InternalName: string; TypeAsString: string }) => ({
            Title: f.Title,
            InternalName: f.InternalName,
            Type: f.TypeAsString
          })));
        }

        // Fetch fields for Purchase Transactions
        const spService = new SPService(context);
        const txListTitle = await spService.getPurchaseTransactionsListTitle();
        const txFieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${txListTitle}')/fields?$filter=Hidden eq false`;
        console.log(`🔍 [SCHEMA DISCOVERY] Fetching fields for list '${txListTitle}' at: ${txFieldsUrl}`);
        const txResponse = await context.spHttpClient.get(txFieldsUrl, SPHttpClient.configurations.v1);
        if (txResponse.ok) {
          const txData = await txResponse.json();
          console.log(`📋 [SCHEMA DISCOVERY] Fields for '${txListTitle}':`);
          console.table((txData.value || []).map((f: any) => ({
            Title: f.Title,
            InternalName: f.InternalName,
            Type: f.TypeAsString,
            LookupList: f.LookupList,
          })));
        }
        // Fetch fields for Purchase Order
        const poListTitle = await spService.getPurchaseOrderListTitle();
        const poFieldsUrl = `${siteUrl}/_api/web/lists/getByTitle('${poListTitle}')/fields?$filter=Hidden eq false`;
        console.log(`🔍 [SCHEMA DISCOVERY] Fetching fields for list '${poListTitle}' at: ${poFieldsUrl}`);
        const poResponse = await context.spHttpClient.get(poFieldsUrl, SPHttpClient.configurations.v1);
        if (poResponse.ok) {
          const poData = await poResponse.json();
          console.log(`📋 [SCHEMA DISCOVERY] Fields for '${poListTitle}':`);
          console.table((poData.value || []).map((f: any) => ({
            Title: f.Title,
            InternalName: f.InternalName,
            Type: f.TypeAsString
          })));
        }
      } catch (e) {
        console.error("❌ [SCHEMA DISCOVERY] Error during schema discovery:", e);
      }
    };

    if (context) {
      fetchSchema().catch(console.error);
    }
  }, [context]);

  const fetchPRs = React.useCallback(async (silent: boolean = false): Promise<void> => {
    if (!silent) setIsLoading(true);
    try {
      const spService = new SPService(context);
      const fetched = await spService.getPurchaseRequests();
      setPrs(fetched);
      setSelectedPR(prev => {
        if (!prev) return null;
        const matched = fetched.find(p => String(p.id) === String(prev.id));
        return matched ? matched : prev;
      });
    } catch (error) {
      console.error("Error fetching purchase requests:", error);
    } finally {
      if (!silent) setIsLoading(false);
    }
  }, [context]);

  React.useEffect(() => {
    if (viewState === 'list') {
      fetchPRs().catch(console.error);
    }
  }, [viewState, fetchPRs]);

  // Background polling so Super Admin / Purchase Admin / Purchase Person see employee PR edits
  React.useEffect(() => {
    if (viewState !== 'list' && viewState !== 'detail') return;
    const intervalId = setInterval(() => {
      fetchPRs(true).catch(console.error);
    }, 10000);
    return () => clearInterval(intervalId);
  }, [viewState, fetchPRs]);

  const getPRDisplayId = (pr: IPurchaseRequest): string => {
    return pr ? (pr.prNumber || pr.id) : 'PR-XXX';
  };

  const resetForm = (): void => {
    setMaterialType(materialTypeChoices[0] || '');
    setOtherMaterialType('');
    setRequiredBy('');
    setDivision(divisionChoices[0] || '');
    setDepartment(departmentChoices[0] || '');
    setBusinessUnit(businessUnitChoices[0] || '');
    setTotalValue('');
    setCurrency('INR');
    setPurpose('');
    if (isAuthorizedToSelectRequestType) {
      let defaultChoice = requestTypeChoices[0] || '';
      for (let i = 0; i < requestTypeChoices.length; i++) {
        if (requestTypeChoices[i].toLowerCase().indexOf('non') !== -1) {
          defaultChoice = requestTypeChoices[i];
          break;
        }
      }
      setRequestType(defaultChoice);
    } else {
      setRequestType('IT');
    }
    setSubmitError(null);
    setSelectedFile(null);
    setQuoteAmount('');
  };

  const isPrEditable = (pr: IPurchaseRequest): boolean => {
    if (!pr) return false;
    const isEditableFlag = pr.isEditable?.toLowerCase() !== 'no';
    const statusLower = (pr.status || '').toLowerCase().trim();
    
    // Only allow editing if the request has not reached or passed any approval status.
    // The initial editable statuses before approval are: "", "created", "submitted", and "request submitted".
    const allowedStatuses = ['', 'created', 'submitted', 'request submitted'];
    const isStatusAllowed = allowedStatuses.indexOf(statusLower) > -1;
    
    // New rule: only the user who created the PR can edit it.
    const isCreator = !!(pr.authorEmail && user.email && pr.authorEmail.toLowerCase().trim() === user.email.toLowerCase().trim());
    
    return isEditableFlag && isStatusAllowed && isCreator;
  };

  const handleEditClick = (pr: IPurchaseRequest): void => {
    setSelectedPR(pr);

    // Set material type
    if (materialTypeChoices.indexOf(pr.materialType) > -1) {
      setMaterialType(pr.materialType);
      setOtherMaterialType('');
    } else {
      setMaterialType('Others');
      setOtherMaterialType(pr.materialType);
    }

    // Set date (using raw or parsing)
    if (pr.requiredByRaw) {
      setRequiredBy(pr.requiredByRaw.slice(0, 10));
    } else if (pr.requiredBy) {
      const parsedDate = new Date(pr.requiredBy);
      if (!isNaN(parsedDate.getTime())) {
        const tzOffset = parsedDate.getTimezoneOffset() * 60000;
        setRequiredBy(new Date(parsedDate.getTime() - tzOffset).toISOString().slice(0, 10));
      } else {
        setRequiredBy('');
      }
    } else {
      setRequiredBy('');
    }

    setDivision(pr.division || '');
    setDepartment(pr.department || '');
    setBusinessUnit(pr.businessUnit || '');
    setTotalValue(pr.totalValue ? String(pr.totalValue) : '');
    setCurrency(pr.currency || 'USD');
    setPurpose(pr.purpose || '');
    setRequestType(pr.requestType || 'IT');
    setQuoteAmount(pr.quoteAmount !== undefined && pr.quoteAmount !== null ? String(pr.quoteAmount) : '');
    setSelectedFile(null); // Reset upload quote field
    setSubmitError(null);
    setViewState('edit');
  };

  const handleUpdatePR = async (): Promise<void> => {
    if (!selectedPR) return;
    setSubmitError(null);

    const finalMaterialType = materialType === 'Others' ? otherMaterialType.trim() : materialType;

    // Validation: Estimated Value is mandatory
    if (!totalValue) {
      setSubmitError('Estimated Value is a mandatory field.');
      return;
    }

    // Quote attachment and value validation
    if (selectedFile && !quoteAmount) {
      setSubmitError('Quote Amount is mandatory when a quote attachment is uploaded.');
      return;
    }
    if (quoteAmount) {
      const parsedQuoteAmount = parseFloat(quoteAmount);
      if (isNaN(parsedQuoteAmount) || parsedQuoteAmount <= 0) {
        setSubmitError('Please enter a valid Quote Amount (numeric, greater than zero).');
        return;
      }
    }

    const prRequestType = isAuthorizedToSelectRequestType ? requestType : (selectedPR.requestType || 'IT');

    setIsSubmitting(true);
    try {
      const spService = new SPService(context);
      const prId = Number(selectedPR.id);

      const isITRequest = prRequestType === 'IT';
      const parsedQuote = quoteAmount ? Math.round(parseFloat(quoteAmount) * 100) / 100 : undefined;
      const parsedTotal = totalValue ? Math.round(parseFloat(totalValue) * 100) / 100 : 0;
      const finalQuoteAmount = parsedQuote !== undefined ? parsedQuote : (isITRequest ? undefined : parsedTotal);

      await spService.updatePurchaseRequest(prId, {
        materialType: finalMaterialType,
        division,
        department,
        businessUnit,
        totalValue: parsedTotal,
        currency,
        purpose,
        requestType: prRequestType,
        requiredBy: requiredBy ? new Date(requiredBy).toISOString() : undefined,
        quoteAmount: finalQuoteAmount
      }, selectedFile || undefined);

      await spService.logUserAction(`Updated Purchase Request ID: ${prId} (Material: ${finalMaterialType})`);

      // Refresh PR list immediately and notify dashboards
      await fetchPRs(true);
      if (typeof window !== 'undefined' && window.dispatchEvent) {
        window.dispatchEvent(new CustomEvent('nest_pr_updated', { detail: { id: prId } }));
      }

      // Reset form
      resetForm();
      setSelectedPR(null);
      setViewState('list');
      alert('Purchase Request successfully updated!');
    } catch (error) {
      setSubmitError((error as Error).message || 'An error occurred while updating the purchase request.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const handleSubmitPR = async (): Promise<void> => {
    setSubmitError(null);

    const finalMaterialType = materialType === 'Others' ? otherMaterialType.trim() : materialType;

    // Validation: Estimated Value is mandatory
    if (!totalValue) {
      setSubmitError('Estimated Value is a mandatory field.');
      return;
    }

    // Quote attachment and value validation
    if (selectedFile && !quoteAmount) {
      setSubmitError('Quote Amount is mandatory when a quote attachment is uploaded.');
      return;
    }
    if (quoteAmount) {
      const parsedQuoteAmount = parseFloat(quoteAmount);
      if (isNaN(parsedQuoteAmount) || parsedQuoteAmount <= 0) {
        setSubmitError('Please enter a valid Quote Amount (numeric, greater than zero).');
        return;
      }
    }

    const prRequestType = isAuthorizedToSelectRequestType ? requestType : 'IT';

    setIsSubmitting(true);
    try {
      const spService = new SPService(context);

      const isITRequest = prRequestType === 'IT';
      const parsedQuote = quoteAmount ? Math.round(parseFloat(quoteAmount) * 100) / 100 : undefined;
      const parsedTotal = totalValue ? Math.round(parseFloat(totalValue) * 100) / 100 : 0;
      const finalQuoteAmount = parsedQuote !== undefined ? parsedQuote : (isITRequest ? undefined : parsedTotal);

      await spService.createPurchaseRequest({
        materialType: finalMaterialType,
        requestedDate: new Date().toISOString(),
        division,
        department,
        businessUnit,
        totalValue: parsedTotal,
        currency,
        purpose,
        requestType: prRequestType,
        requiredBy: requiredBy ? new Date(requiredBy).toISOString() : undefined,
        quoteAmount: finalQuoteAmount
      }, selectedFile || undefined);
      await spService.logUserAction(`Submitted Purchase Request for Material: ${materialType} (Value: ${currency} ${Number(totalValue).toLocaleString()})`);


      // Reset form
      resetForm();

      setViewState('list');
      alert('Purchase Request successfully created!');
    } catch (error) {
      setSubmitError((error as Error).message || 'An error occurred while submitting the purchase request.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const getINRAmount = (value: number, currency: string): number => {
    return CurrencyHelper.getINRAmount(value, currency);
  };

  const canGeneratePO = React.useMemo(() => {
    if (!selectedPR || user.role !== UserRole.PurchasePerson) {
      return false;
    }

    const requestTypeLower = (selectedPR.requestType || '').trim().toLowerCase();
    const isIT = requestTypeLower === 'it';
    const isNonIT = requestTypeLower.indexOf('non') !== -1;
    const statusLower = (selectedPR.status || '').trim().toLowerCase();

    // 1. If IT, only after Business Head Approved status
    if (isIT) {
      return statusLower === 'business head approved';
    }

    // 2. If Non-IT
    if (isNonIT) {
      const valInINR = getINRAmount(Number(selectedPR.totalValue || 0), selectedPR.currency || 'INR');
      if (valInINR < 100000) {
        // Less than 1 lakh: after finance approved status
        return statusLower === 'finance approved';
      } else {
        // Greater than 1 lakh: after Business Head approval
        return statusLower === 'business head approved';
      }
    }

    return false;
  }, [selectedPR, user]);

  const getAbsoluteAttachmentUrl = (relativeUrl: string): string => {
    if (!relativeUrl) return '';
    if (relativeUrl.indexOf('http://') === 0 || relativeUrl.indexOf('https://') === 0) return relativeUrl;
    try {
      const url = new URL(Endpoints.SiteUrl);
      return `${url.origin}${relativeUrl}`;
    } catch {
      return relativeUrl;
    }
  };

  const fetchAndPreviewPO = async (prNumber: string, prId?: number, poll: boolean = false): Promise<void> => {
    if (user.role !== UserRole.PurchasePerson) return;
    setIsFetchingPOPreview(true);
    setFetchPOError(null);
    setPoFetchDebugInfo('');
    setShowPOPreviewModal(true);
    setPoPreviewFile(null);

    const spService = new SPService(context);
    const maxAttempts = poll ? 8 : 2;
    let attempts = 0;

    const checkFile = async (): Promise<boolean> => {
      try {
        const result = await spService.getLatestPOFile(prNumber, prId);
        setPoFetchDebugInfo(result.debugLog || '');
        if (result.file) {
          setPoPreviewFile(result.file);
          setIsFetchingPOPreview(false);
          return true;
        }
      } catch (e) {
        console.error("Error fetching PO PDF:", e);
        setPoFetchDebugInfo(prev => prev + `\nException in checkFile: ${e instanceof Error ? e.message : String(e)}`);
      }
      return false;
    };

    const found = await checkFile();
    if (found) return;

    if (maxAttempts > 1) {
      const interval = setInterval(async () => {
        attempts++;
        const isFound = await checkFile();
        if (isFound || attempts >= maxAttempts - 1) {
          clearInterval(interval);
          if (!isFound) {
            setIsFetchingPOPreview(false);
            setFetchPOError("The PO PDF is still being generated. You can click 'Retry' or check the Documents/PO folder directly.");
          }
        }
      }, 2500);
    } else {
      setIsFetchingPOPreview(false);
      setFetchPOError("PO PDF file not found.");
    }
  };

  const renderPOPreviewModal = (): React.ReactElement => {
    if (!showPOPreviewModal) return <></>;

    return (
      <div style={{
        position: 'fixed',
        top: 0,
        left: 0,
        width: '100vw',
        height: '100vh',
        backgroundColor: 'rgba(15, 23, 42, 0.65)',
        backdropFilter: 'blur(8px)',
        display: 'flex',
        justifyContent: 'center',
        alignItems: 'center',
        zIndex: 10000,
        padding: '20px',
        boxSizing: 'border-box'
      }}>
        <style>{`
          @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
          }
          @keyframes modalFadeIn {
            from { opacity: 0; transform: scale(0.95); }
            to { opacity: 1; transform: scale(1); }
          }
        `}</style>
        <div style={{
          backgroundColor: '#ffffff',
          borderRadius: '16px',
          width: '90%',
          maxWidth: '950px',
          height: '90%',
          display: 'flex',
          flexDirection: 'column',
          boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)',
          overflow: 'hidden',
          position: 'relative',
          animation: 'modalFadeIn 0.3s ease-out'
        }}>
          {/* Modal Header */}
          <div style={{
            padding: '20px 24px',
            borderBottom: '1px solid #f1f5f9',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            backgroundColor: '#f8fafc'
          }}>
            <div>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>Purchase Order (PO) PDF Preview</h3>
              {poPreviewFile && (
                <span style={{ fontSize: '13px', color: '#64748b', marginTop: '2px', display: 'inline-block' }}>
                  File: {poPreviewFile.Name}
                </span>
              )}
            </div>
            <button
              onClick={() => {
                setShowPOPreviewModal(false);
                setPoPreviewFile(null);
                setFetchPOError(null);
              }}
              style={{
                background: 'transparent',
                border: 'none',
                fontSize: '20px',
                cursor: 'pointer',
                color: '#64748b',
                padding: '4px 8px',
                borderRadius: '4px',
                transition: 'all 0.2s'
              }}
              onMouseEnter={(e) => { e.currentTarget.style.backgroundColor = '#e2e8f0'; e.currentTarget.style.color = '#0f172a'; }}
              onMouseLeave={(e) => { e.currentTarget.style.backgroundColor = 'transparent'; e.currentTarget.style.color = '#64748b'; }}
            >
              ✕
            </button>
          </div>

          {/* Modal Body */}
          <div style={{ flex: 1, padding: '24px', position: 'relative', display: 'flex', flexDirection: 'column', backgroundColor: '#f1f5f9' }}>
            {isFetchingPOPreview ? (
              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', flex: 1, gap: '16px' }}>
                <div style={{
                  width: '50px',
                  height: '50px',
                  border: '4px solid #e2e8f0',
                  borderTop: '4px solid #3b82f6',
                  borderRadius: '50%',
                  animation: 'spin 1s linear infinite'
                }}></div>
                <div style={{ fontSize: '16px', fontWeight: 600, color: '#334155', textAlign: 'center' }}>
                  Fetching the generated PO PDF...
                </div>
                <div style={{ fontSize: '14px', color: '#64748b', textAlign: 'center', maxWidth: '400px' }}>
                  We are searching the Documents/PO library. This might take a moment if the Power Automate flow is generating the file.
                </div>
              </div>
            ) : fetchPOError ? (
              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', flex: 1, gap: '16px', padding: '20px' }}>
                <span style={{ fontSize: '48px' }}>⚠️</span>
                <div style={{ fontSize: '16px', fontWeight: 600, color: '#991b1b', textAlign: 'center' }}>
                  PO Preview Failed
                </div>
                <div style={{ fontSize: '14px', color: '#475569', textAlign: 'center', maxWidth: '500px' }}>
                  {fetchPOError}
                </div>
                {poFetchDebugInfo && (
                  <div style={{ marginTop: '12px', width: '100%', maxWidth: '600px', textAlign: 'left' }}>
                    <div style={{ fontSize: '12px', fontWeight: 600, color: '#475569', marginBottom: '4px' }}>Diagnostics Log:</div>
                    <pre style={{
                      backgroundColor: '#f8fafc',
                      border: '1px solid #cbd5e1',
                      borderRadius: '6px',
                      padding: '12px',
                      fontSize: '11px',
                      fontFamily: 'monospace',
                      maxHeight: '140px',
                      overflowY: 'auto',
                      whiteSpace: 'pre-wrap',
                      wordBreak: 'break-all',
                      color: '#334155',
                      margin: 0
                    }}>
                      {poFetchDebugInfo}
                    </pre>
                  </div>
                )}
                <div style={{ display: 'flex', gap: '12px', marginTop: '8px' }}>
                  <button
                    onClick={() => {
                      const prNum = selectedPR ? (selectedPR.prNumber || String(selectedPR.id)) : '';
                      const prId = selectedPR ? Number(selectedPR.id) : undefined;
                      if (prNum) fetchAndPreviewPO(prNum, prId, true);
                    }}
                    style={{
                      padding: '8px 16px',
                      backgroundColor: '#3b82f6',
                      color: '#fff',
                      border: 'none',
                      borderRadius: '6px',
                      fontWeight: 600,
                      cursor: 'pointer'
                    }}
                  >
                    🔄 Retry Fetching
                  </button>
                  <button
                    onClick={() => {
                      setShowPOPreviewModal(false);
                      setPoPreviewFile(null);
                      setFetchPOError(null);
                    }}
                    style={{
                      padding: '8px 16px',
                      backgroundColor: '#e2e8f0',
                      color: '#334155',
                      border: 'none',
                      borderRadius: '6px',
                      fontWeight: 600,
                      cursor: 'pointer'
                    }}
                  >
                    Close
                  </button>
                </div>
              </div>
            ) : poPreviewFile ? (
              (() => {
                const nameLower = poPreviewFile.Name.toLowerCase();
                const isWordDoc = nameLower.indexOf('.docx') === nameLower.length - 5 || nameLower.indexOf('.doc') === nameLower.length - 4;
                const iframeSrc = isWordDoc
                  ? `${Endpoints.SiteUrl}/_layouts/15/Doc.aspx?sourcedoc=${encodeURIComponent(poPreviewFile.ServerRelativeUrl)}&action=embedview`
                  : `${getAbsoluteAttachmentUrl(poPreviewFile.ServerRelativeUrl)}#toolbar=0&navpanes=0`;

                return (
                  <div style={{ display: 'flex', flexDirection: 'column', flex: 1, gap: '16px', height: '100%' }}>
                    <div style={{ flex: 1, backgroundColor: '#fff', borderRadius: '8px', border: '1px solid #cbd5e1', overflow: 'hidden', height: '100%' }}>
                      <iframe
                        src={iframeSrc}
                        width="100%"
                        height="100%"
                        style={{ border: 'none' }}
                      />
                    </div>

                    {/* Actions */}
                    <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px' }}>
                      <a
                        href={`${Endpoints.SiteUrl}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(poPreviewFile.ServerRelativeUrl)}`}
                        target="_blank"
                        rel="noopener noreferrer"
                        style={{
                          padding: '10px 20px',
                          backgroundColor: '#10b981',
                          color: '#fff',
                          borderRadius: '6px',
                          fontWeight: 600,
                          textDecoration: 'none',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          boxShadow: '0 2px 4px rgba(16, 185, 129, 0.2)'
                        }}
                      >
                        📥 Download PO
                      </a>
                      <button
                        onClick={() => window.open(getAbsoluteAttachmentUrl(poPreviewFile.ServerRelativeUrl), '_blank')}
                        style={{
                          padding: '10px 20px',
                          backgroundColor: '#3b82f6',
                          color: '#fff',
                          border: 'none',
                          borderRadius: '6px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px'
                        }}
                      >
                        ↗️ Open in New Tab
                      </button>
                      <button
                        onClick={() => {
                          setShowPOPreviewModal(false);
                          setPoPreviewFile(null);
                        }}
                        style={{
                          padding: '10px 20px',
                          backgroundColor: '#e2e8f0',
                          color: '#334155',
                          border: 'none',
                          borderRadius: '6px',
                          fontWeight: 600,
                          cursor: 'pointer'
                        }}
                      >
                        Close
                      </button>
                    </div>
                  </div>
                );
              })()) : null}
          </div>
        </div>
      </div>
    );
  };

  const handleDownloadPR = async (): Promise<void> => {
    if (!selectedPR) return;

    try {
      const spService = new SPService(context);
      const prId = Number(selectedPR.id) || Number((selectedPR as any).Id);

      const listTitle = await spService.getPurchaseOrderListTitle(selectedPR.requestType);
      const fieldMap = await spService.getPOFieldMap(listTitle);
      const isIT = (selectedPR.requestType && selectedPR.requestType.toLowerCase() === 'it') || (listTitle && (listTitle.toLowerCase().replace(/[^a-z0-9]/g, '') === 'poit' || listTitle.toLowerCase().indexOf('poit') !== -1 || listTitle.toLowerCase().indexOf('po it') !== -1 || listTitle.toLowerCase().indexOf('po_it') !== -1));

      const existingItems = await spService.getPurchaseOrderItems(prId, selectedPR.requestType);

      let itemsToPrint: any[] = [];
      if (existingItems && existingItems.length > 0) {
        itemsToPrint = existingItems.map((item: any, idx: number) => {
          if (isIT) {
            return {
              slNo: item[fieldMap.slNo] ? Number(item[fieldMap.slNo]) : (idx + 1),
              modelNo: 'N/A',
              productName: item[fieldMap.productName] ? String(item[fieldMap.productName]) : (item[fieldMap.description] ? String(item[fieldMap.description]) : ''),
              unit: 'Nos',
              quantity: item[fieldMap.orderQuantity] ? Number(item[fieldMap.orderQuantity]) : 0,
              unitPrice: item[fieldMap.unitRate] ? Number(item[fieldMap.unitRate]) : 0,
              amount: item[fieldMap.amount] ? Number(item[fieldMap.amount]) : 0
            };
          } else {
            return {
              slNo: item[fieldMap.slNo] ? Number(item[fieldMap.slNo]) : (idx + 1),
              modelNo: item[fieldMap.modelNo] ? String(item[fieldMap.modelNo]) : '',
              productName: item[fieldMap.description] ? String(item[fieldMap.description]) : '',
              unit: item[fieldMap.unit] ? String(item[fieldMap.unit]) : 'Nos',
              quantity: item[fieldMap.orderQuantity] ? Number(item[fieldMap.orderQuantity]) : 0,
              unitPrice: item[fieldMap.unitRate] ? Number(item[fieldMap.unitRate]) : 0,
              amount: item[fieldMap.amount] ? Number(item[fieldMap.amount]) : 0
            };
          }
        });
      } else {
        itemsToPrint = [
          {
            slNo: 1,
            modelNo: 'N/A',
            productName: selectedPR.purpose || 'Purchase Requisition Item',
            unit: 'Nos',
            quantity: 1,
            unitPrice: selectedPR.quoteAmount || selectedPR.totalValue || 0,
            amount: selectedPR.quoteAmount || selectedPR.totalValue || 0
          }
        ];
      }

      const printWindow = window.open('', '_blank');
      if (!printWindow) {
        alert("Please allow popups to download the PDF");
        return;
      }

      const materialHeader = isIT ? 'COMPUTER RELATED ITEMS' : 'NON COMPUTER RELATED ITEMS';

      // Format requested date
      const prDate = selectedPR.requestedDate || '';

      let rowsHtml = '';
      const totalRowsToPrint = Math.max(5, itemsToPrint.length);
      for (let i = 0; i < totalRowsToPrint; i++) {
        const item = itemsToPrint[i];
        if (item) {
          rowsHtml += `
            <tr style="height: 40px;">
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">${i + 1}</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">${item.modelNo || 'N/A'}</td>
              <td style="border: 1px solid black; padding: 12px 10px;">${item.productName || ''}</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">${item.unit || 'Nos'}</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">${item.quantity || ''}</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: right;">${Number(item.unitPrice || 0).toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">Immediate</td>
            </tr>
          `;
        } else {
          rowsHtml += `
            <tr style="height: 40px;">
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: center;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px; text-align: right;">&nbsp;</td>
              <td style="border: 1px solid black; padding: 12px 10px;">&nbsp;</td>
            </tr>
          `;
        }
      }

      const htmlContent = `
        <html>
          <head>
            <title>Purchase Requisition - ${selectedPR.prNumber || selectedPR.id}</title>
            <style>
              body {
                font-family: Arial, sans-serif;
                margin: 20px;
                color: black;
                display: flex;
                flex-direction: column;
                align-items: center;
                background-color: #fafafa;
              }
              .pr-container {
                width: 100%;
                max-width: 650px;
                border-collapse: collapse;
                border: 2px solid black;
                background-color: white;
                box-shadow: 0 4px 8px rgba(0,0,0,0.05);
              }
              .pr-container td, .pr-container th {
                padding: 12px 10px;
              }
              .text-center {
                text-align: center;
              }
              .text-bold {
                font-weight: bold;
              }
              @media print {
                body {
                  margin: 0;
                  background-color: white;
                }
                .pr-container {
                  box-shadow: none;
                  max-width: 100%;
                }
                .no-print { display: none !important; }
              }
            </style>
          </head>
          <body>
            <div class="no-print" style="text-align: right; width: 100%; max-width: 650px; margin-bottom: 20px;">
              <button onclick="window.print();" style="padding: 10px 20px; font-size: 14px; background-color: #0078d4; color: white; border: none; border-radius: 4px; cursor: pointer; font-weight: bold; box-shadow: 0 2px 4px rgba(0,120,212,0.3);">
                Print / Save as PDF
              </button>
            </div>
            
            <table class="pr-container">
              <!-- Top Logo & Address Block -->
              <tr>
                <td colspan="4" style="width: 60%; border-bottom: 2px solid black; border-right: 2px solid black; padding: 15px; vertical-align: middle;">
                  <h2 style="margin: 0; font-family: Arial, sans-serif; letter-spacing: 2px; color: #111;">PURCHASE REQUISITION</h2>
                </td>
                <td colspan="3" style="width: 40%; font-size: 11px; line-height: 1.4; border-bottom: 2px solid black; vertical-align: top; padding: 10px;">
                  <strong>A-3, Periyar Technopark Campus,</strong><br/>
                  Campus, Karyavattom,<br/>
                  Trivandrum - 695 581<br/>
                  Tel: 91-471-2785800
                </td>
              </tr>

              <!-- Requisition Information Block -->
              <tr>
                <td colspan="4" style="width: 50%; border-bottom: 1px solid black; border-right: 2px solid black; height: 10px;">
                  <!-- Spacing -->
                </td>
                <td style="width: 16.6%; text-align: center; font-size: 11px; font-weight: bold; border-bottom: 1px solid black; border-right: 1px solid black; padding: 4px;">Department</td>
                <td style="width: 16.6%; text-align: center; font-size: 11px; font-weight: bold; border-bottom: 1px solid black; border-right: 1px solid black; padding: 4px;">Project Code</td>
                <td style="width: 16.8%; text-align: center; font-size: 11px; font-weight: bold; border-bottom: 1px solid black; padding: 4px;">P.R. No.</td>
              </tr>
              <tr>
                <!-- Left side stacked text -->
                <td colspan="4" rowspan="3" style="width: 50%; border-bottom: 2px solid black; border-right: 2px solid black; text-align: center; vertical-align: middle; padding: 0;">
                  <div style="font-weight: bold; padding: 6px; border-bottom: 1px solid black; font-size: 12px; letter-spacing: 1px;">PURCHASE</div>
                  <div style="font-weight: bold; padding: 6px; border-bottom: 1px solid black; font-size: 12px; letter-spacing: 1px;">REQUISITION</div>
                  <div style="font-weight: bold; padding: 12px 6px; font-size: 14px; letter-spacing: 0.5px;">${materialHeader}</div>
                </td>
                <!-- Right side columns values -->
                <td rowspan="3" style="border-bottom: 2px solid black; border-right: 1px solid black; text-align: center; font-weight: bold; font-size: 13px; padding: 10px 4px; vertical-align: middle;">${selectedPR.department || 'Admin'}</td>
                <td rowspan="3" style="border-bottom: 2px solid black; border-right: 1px solid black; text-align: center; font-size: 13px; padding: 10px 4px; vertical-align: middle;">&nbsp;</td>
                <td rowspan="3" style="border-bottom: 2px solid black; text-align: center; font-weight: bold; font-size: 13px; padding: 10px 4px; vertical-align: middle;">${selectedPR.prNumber || selectedPR.id}</td>
              </tr>
              <tr></tr>
              <tr></tr>

              <!-- Date and Terms -->
              <tr>
                <td colspan="4" style="text-align: right; font-weight: bold; padding: 8px; border-right: 2px solid black; font-size: 12px;">PR Date:</td>
                <td colspan="3" style="text-align: center; font-weight: bold; font-size: 12px;">${prDate}</td>
              </tr>
              
              <!-- Type of Purchase -->
              <tr>
                <td colspan="7" style="border-top: 2px solid black; border-bottom: 2px solid black; padding: 12px 15px; font-weight: bold; font-size: 12px; line-height: 20px;">
                  TYPE OF PURCHASE : <span style="font-weight: normal; margin-left: 10px; border: 1px solid black; padding: 4px 15px; text-transform: uppercase;">${selectedPR.materialType || ''}</span>
                </td>
              </tr>

              <!-- Line Items Table Header -->
              <tr>
                <td style="width: 5%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Sl. No.</td>
                <td style="width: 15%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Model No.</td>
                <td style="width: 38%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Description Of Material</td>
                <td style="width: 8%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Unit</td>
                <td style="width: 8%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Qty</td>
                <td style="width: 13%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Price/Unit</td>
                <td style="width: 13%; text-align: center; font-weight: bold; border: 1px solid black; padding: 8px; font-size: 11px;">Delivery</td>
              </tr>

              <!-- Rows -->
              ${rowsHtml}

              <!-- Justification Block -->
              <tr>
                <td colspan="7" style="border-top: 2px solid black; padding: 15px; font-size: 12px; line-height: 1.5;">
                  <strong>Justification for the preferred make:</strong> ${selectedPR.purpose || ''}
                </td>
              </tr>

              <!-- Approvals Signatures Block -->
              <tr>
                <td colspan="7" style="border-top: 2px solid black; padding: 0;">
                  <table style="width: 100%; border-collapse: collapse; border: none; margin: 0;">
                    <tr>
                      <td style="width: 15%; border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 11px;">&nbsp;</td>
                      <td style="width: 42.5%; border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 11px;">Requested By</td>
                      <td style="width: 42.5%; border: none; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 11px;">Approved By</td>
                    </tr>
                    <tr style="border-top: 1px solid black;">
                      <td style="border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 11px; background-color: #fafafa;">Name</td>
                      <td style="border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 12px;">&nbsp;</td>
                      <td style="border: none; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 12px;">&nbsp;</td>
                    </tr>
                    <tr style="border-top: 1px solid black; height: 80px;">
                      <td style="border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; font-weight: bold; font-size: 11px; background-color: #fafafa; vertical-align: middle;">Signature</td>
                      <td style="border: none; border-right: 1px solid black; padding: 12px 8px; text-align: center; vertical-align: middle;">&nbsp;</td>
                      <td style="border: none; padding: 12px 8px; text-align: center; vertical-align: middle;">&nbsp;</td>
                    </tr>
                  </table>
                </td>
              </tr>
            </table>
            
            <script>
              window.onload = function() {
                setTimeout(function() {
                  window.print();
                }, 500);
              }
            </script>
          </body>
        </html>
      `;

      printWindow.document.open();
      printWindow.document.write(htmlContent);
      printWindow.document.close();

      setTimeout(() => {
        printWindow.print();
      }, 500);
    } catch (e) {
      console.error("Failed to generate PR PDF:", e);
      alert("An error occurred while preparing the PDF: " + (e as Error).message);
    }
  };

  const handleOpenPOForm = async (): Promise<void> => {
    if (!selectedPR || user.role !== UserRole.PurchasePerson) return;

    const isIT = selectedPR.requestType?.toLowerCase() === 'it';
    const prNum = selectedPR.prNumber || `PR-${selectedPR.id}`;
    let loadedVendor = '';
    let loadedPoRef = prNum;
    let loadedQuoteRef = '';
    const now = new Date();
    const tzOffset = now.getTimezoneOffset() * 60000;
    let loadedPoDate = (new Date(now.getTime() - tzOffset)).toISOString().slice(0, 16);
    let loadedVendorCode = '';
    let loadedAttn = '';
    let loadedPurchaseType = selectedPR.requestType || '';
    let loadedDeliverySchedule = '';
    let loadedTermsOfPayment = '';
    let loadedFreightForwarded = '';
    let loadedInsurance = '';
    let loadedGstNo = '';

    // IT Specific fields
    let loadedInternalRef = '';
    let loadedAddress = '';
    let loadedLicence = '';
    let loadedBanker = '';
    let loadedImportLicence = '';
    let loadedInspection = '';
    let loadedProduct = '';
    let loadedGstPercent = '18';

    const isUsdPR = Boolean(selectedPR && (selectedPR.currency || '').toUpperCase() === 'USD');
    const defaultRate = (selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null && selectedPR.quoteAmount > 0)
      ? String(selectedPR.quoteAmount)
      : ((selectedPR.totalValue && selectedPR.totalValue > 0) ? String(selectedPR.totalValue) : '');
    const defaultAmt = Number(defaultRate) || 0;

    let loadedItems: IPOItem[] = isIT ? [
      { slNo: 1, partNo: '', modelNo: '', product: '', description: '', unit: '', orderQuantity: '', unitRate: defaultRate, amount: defaultAmt, currency: isUsdPR ? 'USD' : (selectedPR.currency || 'INR'), initialUnitRate: defaultRate, rateWhenCurrencyChanged: defaultRate, rateModified: true }
    ] : [
      { slNo: 1, partNo: '', modelNo: '', description: '', unit: '', orderQuantity: '', unitRate: defaultRate, amount: defaultAmt, currency: isUsdPR ? 'USD' : (selectedPR.currency || 'INR'), initialUnitRate: defaultRate, rateWhenCurrencyChanged: defaultRate, rateModified: true }
    ];

    try {
      const spService = new SPService(context);
      const prId = Number(selectedPR.id) || Number((selectedPR as any).Id);
      const existingItems = await spService.getPurchaseOrderItems(prId, selectedPR.requestType);

      if (existingItems && existingItems.length > 0) {
        const listTitle = await spService.getPurchaseOrderListTitle(selectedPR.requestType);
        const fieldMap = await spService.getPOFieldMap(listTitle);

        // Populate header fields from the first item
        const first = existingItems[0];

        if (first[fieldMap.vendor]) loadedVendor = String(first[fieldMap.vendor]);
        if (first[fieldMap.poReference]) loadedPoRef = String(first[fieldMap.poReference]);
        if (first[fieldMap.quotationReference]) loadedQuoteRef = String(first[fieldMap.quotationReference]);

        if (first[fieldMap.poDate]) {
          try {
            const d = new Date(first[fieldMap.poDate]);
            if (!isNaN(d.getTime())) {
              loadedPoDate = (new Date(d.getTime() - tzOffset)).toISOString().slice(0, 16);
            }
          } catch (e) { }
        }

        if (first[fieldMap.vendorCode]) loadedVendorCode = String(first[fieldMap.vendorCode]);
        if (first[fieldMap.deliverySchedule]) loadedDeliverySchedule = String(first[fieldMap.deliverySchedule]);
        if (first[fieldMap.termsOfPayment]) loadedTermsOfPayment = String(first[fieldMap.termsOfPayment]);
        if (first[fieldMap.insurance]) loadedInsurance = String(first[fieldMap.insurance]);

        if (isIT) {
          if (first[fieldMap.internalRef]) loadedInternalRef = String(first[fieldMap.internalRef]);
          if (first[fieldMap.address]) loadedAddress = String(first[fieldMap.address]);
          if (first[fieldMap.licence]) loadedLicence = String(first[fieldMap.licence]);
          if (first[fieldMap.banker]) loadedBanker = String(first[fieldMap.banker]);
          if (first[fieldMap.importLicence]) loadedImportLicence = String(first[fieldMap.importLicence]);
          if (first[fieldMap.inspection]) loadedInspection = String(first[fieldMap.inspection]);
          if (first[fieldMap.productHeader]) loadedProduct = String(first[fieldMap.productHeader]);
          if (first[fieldMap.gstNo]) loadedGstNo = String(first[fieldMap.gstNo]);
        } else {
          if (first[fieldMap.attn]) loadedAttn = String(first[fieldMap.attn]);
          if (first[fieldMap.purchaseType]) loadedPurchaseType = String(first[fieldMap.purchaseType]);
          if (first[fieldMap.freightForwarded]) loadedFreightForwarded = String(first[fieldMap.freightForwarded]);
          if (first[fieldMap.gstNo]) loadedGstNo = String(first[fieldMap.gstNo]);
        }

        if (fieldMap.gstPercent && first[fieldMap.gstPercent]) {
          loadedGstPercent = String(first[fieldMap.gstPercent]);
        }

        // Populate line items
        loadedItems = existingItems.map((item: any, idx: number) => {
          const rateVal = item[fieldMap.unitRate] ? String(item[fieldMap.unitRate]) : '0';
          if (isIT) {
            return {
              slNo: item[fieldMap.slNo] ? Number(item[fieldMap.slNo]) : (idx + 1),
              partNo: '',
              modelNo: '',
              product: item[fieldMap.productName] ? String(item[fieldMap.productName]) : '',
              description: item[fieldMap.description] ? String(item[fieldMap.description]) : '',
              unit: 'Nos',
              orderQuantity: item[fieldMap.orderQuantity] ? String(item[fieldMap.orderQuantity]) : '0',
              unitRate: rateVal,
              amount: item[fieldMap.amount] ? Number(item[fieldMap.amount]) : 0,
              currency: isUsdPR ? 'USD' : (selectedPR.currency || 'INR'),
              initialUnitRate: rateVal,
              rateWhenCurrencyChanged: rateVal,
              rateModified: true
            };
          } else {
            return {
              slNo: item[fieldMap.slNo] ? Number(item[fieldMap.slNo]) : (idx + 1),
              partNo: item[fieldMap.partNo] ? String(item[fieldMap.partNo]) : '',
              modelNo: item[fieldMap.modelNo] ? String(item[fieldMap.modelNo]) : '',
              description: item[fieldMap.description] ? String(item[fieldMap.description]) : '',
              unit: item[fieldMap.unit] ? String(item[fieldMap.unit]) : 'Nos',
              orderQuantity: item[fieldMap.orderQuantity] ? String(item[fieldMap.orderQuantity]) : '0',
              unitRate: rateVal,
              amount: item[fieldMap.amount] ? Number(item[fieldMap.amount]) : 0,
              currency: isUsdPR ? 'USD' : (selectedPR.currency || 'INR'),
              initialUnitRate: rateVal,
              rateWhenCurrencyChanged: rateVal,
              rateModified: true
            };
          }
        });
      }
    } catch (e) {
      console.warn("Error fetching existing PO details:", e);
    }

    setPoVendor(loadedVendor);
    setPoRef(loadedPoRef);
    setPoQuoteRef(loadedQuoteRef);
    setPoDate(loadedPoDate);
    setPoVendorCode(loadedVendorCode);
    setPoAttn(loadedAttn);
    setPoPurchaseType(loadedPurchaseType);
    setPoDeliverySchedule(loadedDeliverySchedule);
    setPoTermsOfPayment(loadedTermsOfPayment);
    setPoFreightForwarded(loadedFreightForwarded);
    setPoInsurance(loadedInsurance);
    setPoGstNo(loadedGstNo);
    setPoGstPercent(loadedGstPercent);
    setPoItems(loadedItems);

    // IT Specific fields
    setPoInternalRef(loadedInternalRef);
    setPoAddress(loadedAddress);
    setPoLicence(loadedLicence);
    setPoBanker(loadedBanker);
    setPoImportLicence(loadedImportLicence);
    setPoInspection(loadedInspection);
    setPoProduct(loadedProduct);

    setIsPOSaved(false);
    setFlowSuccess(false);
    setIsFlowRunning(false);
    setViewState('generate-po');
  };

  const isItemRateUnchangedAfterCurrencyChange = (item: IPOItem): boolean => {
    if (!selectedPR || (selectedPR.currency || '').toUpperCase() !== 'USD') return false;
    const curr = (item.currency || 'USD').toUpperCase();
    if (curr === 'USD') return false;
    if (!item.rateModified) return true;
    const currentVal = String(item.unitRate ?? '').trim();
    const initVal = String(item.initialUnitRate ?? '').trim();
    const changedVal = String(item.rateWhenCurrencyChanged ?? '').trim();
    if (currentVal === initVal || currentVal === changedVal) {
      return true;
    }
    return false;
  };

  const handleItemCurrencyChange = (index: number, newCurrency: string): void => {
    setPoItems(prev => {
      return prev.map((item, idx) => {
        const oldCurr = item.currency || 'USD';
        const isChanging = oldCurr !== newCurrency;
        return {
          ...item,
          currency: newCurrency,
          rateWhenCurrencyChanged: (isChanging && newCurrency !== 'USD') ? String(item.unitRate ?? '') : item.rateWhenCurrencyChanged,
          rateModified: newCurrency === 'USD' ? true : (isChanging ? false : item.rateModified)
        };
      });
    });
  };

  const handleItemChange = (index: number, field: keyof IPOItem, value: any): void => {
    setPoItems(prev => {
      const updated = [...prev];
      const item = { ...updated[index] };

      if (field === 'orderQuantity') {
        item.orderQuantity = value;
        const q = Number(value);
        const r = Number(item.unitRate);
        item.amount = (isNaN(q) ? 0 : q) * (isNaN(r) ? 0 : r);
      } else if (field === 'unitRate') {
        item.unitRate = value;
        const q = Number(item.orderQuantity);
        const r = Number(value);
        item.amount = (isNaN(q) ? 0 : q) * (isNaN(r) ? 0 : r);

        const isUsd = selectedPR && (selectedPR.currency || '').toUpperCase() === 'USD';
        if (isUsd && item.currency && item.currency !== 'USD') {
          const valStr = String(value ?? '').trim();
          const initStr = String(item.initialUnitRate ?? '').trim();
          const changedStr = String(item.rateWhenCurrencyChanged ?? '').trim();
          if (valStr !== '' && valStr !== initStr && valStr !== changedStr) {
            item.rateModified = true;
          } else {
            item.rateModified = false;
          }
        }
      } else {
        (item as any)[field] = value;
      }

      updated[index] = item;
      return updated;
    });
  };

  const handleAddItem = (): void => {
    const isIT = selectedPR && selectedPR.requestType?.toLowerCase() === 'it';
    const isUsd = selectedPR && (selectedPR.currency || '').toUpperCase() === 'USD';
    const currentCurrency = poItems.length > 0 && poItems[0].currency ? poItems[0].currency : (isUsd ? 'USD' : (selectedPR?.currency || 'INR'));
    setPoItems(prev => [
      ...prev,
      {
        slNo: prev.length + 1,
        partNo: '',
        modelNo: '',
        product: isIT ? '' : undefined,
        description: '',
        unit: '',
        orderQuantity: '',
        unitRate: '',
        amount: 0,
        currency: currentCurrency,
        initialUnitRate: '',
        rateWhenCurrencyChanged: '',
        rateModified: currentCurrency === 'USD'
      }
    ]);
  };

  const handleRemoveItem = (index: number): void => {
    setPoItems(prev => {
      const updated = prev.filter((_, i) => i !== index);
      return updated.map((item, idx) => ({
        ...item,
        slNo: idx + 1
      }));
    });
  };

  const handleSavePO = async (): Promise<void> => {
    if (!selectedPR || user.role !== UserRole.PurchasePerson) return;
    if (isSavingPORef.current) return;

    const isIT = selectedPR.requestType?.toLowerCase() === 'it';

    // Line items validation
    for (const item of poItems) {
      if (isIT) {
        if (!item.product?.trim() || !item.description.trim()) {
          alert(`Please fill in Product and Description for item Sl No: ${item.slNo}.`);
          return;
        }
      } else {
        if (!item.description.trim() || !item.unit.trim()) {
          alert(`Please fill in Description and Unit for item Sl No: ${item.slNo}.`);
          return;
        }
      }
      const q = Number(item.orderQuantity);
      const r = Number(item.unitRate);
      if (isNaN(q) || q <= 0 || isNaN(r) || r < 0) {
        alert(`Please specify a valid Quantity and Unit Rate for item Sl No: ${item.slNo}.`);
        return;
      }
    }

    // Currency switch validation: Warn if user switched from USD to another currency (INR/EUR) but did not change the unit price
    const isUsd = selectedPR && (selectedPR.currency || '').toUpperCase() === 'USD';
    if (isUsd) {
      for (const item of poItems) {
        if (isItemRateUnchangedAfterCurrencyChange(item)) {
          alert(`Warning: The currency for item (Sl No: ${item.slNo}) has been changed to ${item.currency || 'INR'}, but the Unit Price (${item.unitRate || 0}) was not changed. Please update the unit price in ${item.currency || 'INR'} before generating or saving the PO.`);
          return;
        }
      }
    }

    // Validate PO Total against PR Quote Amount
    const totalAmount = poItems.reduce((sum, item) => sum + (item.amount || 0), 0);
    const gstPercentNum = Number(poGstPercent) || 0;
    const totalAmountWithGst = totalAmount * (1 + gstPercentNum / 100);
    const limitAmount = (selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null && selectedPR.quoteAmount > 0)
      ? selectedPR.quoteAmount
      : (selectedPR.totalValue || 0);

    const poCurrency = poItems.length > 0 && poItems[0].currency ? poItems[0].currency : (isUsd ? 'USD' : (selectedPR.currency || 'INR'));
    let effectiveLimitAmount = limitAmount;
    if (isUsd && poCurrency !== 'USD') {
      if (poCurrency === 'INR') {
        effectiveLimitAmount = CurrencyHelper.getINRAmount(limitAmount, 'USD');
      } else if (poCurrency === 'EUR') {
        const inr = CurrencyHelper.getINRAmount(limitAmount, 'USD');
        effectiveLimitAmount = inr / CurrencyHelper.getEURRate();
      }
    }

    if (totalAmountWithGst > effectiveLimitAmount) {
      alert(`Validation Error: The PO Grand Total Amount (${poCurrency} ${totalAmountWithGst.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}) exceeds the Approved Quote Amount (${poCurrency} ${effectiveLimitAmount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}). Please edit the amounts to be less than or equal to the Quote Amount before generating the PO.`);
      return;
    }

    isSavingPORef.current = true;
    setIsGeneratingPO(true);
    try {
      const spService = new SPService(context);
      const prId = Number(selectedPR.id) || Number((selectedPR as any).Id);

      let poDetails: any;
      if (isIT) {
        poDetails = {
          vendor: poVendor.trim(),
          poReference: poRef,
          quotationReference: poQuoteRef.trim(),
          poDate: poDate ? new Date(poDate).toISOString() : new Date().toISOString(),
          vendorCode: poVendorCode.trim(),
          gstNo: poGstNo.trim(),
          internalRef: poInternalRef.trim(),
          address: poAddress.trim(),
          deliverySchedule: poDeliverySchedule.trim(),
          termsOfPayment: poTermsOfPayment.trim(),
          licence: poLicence.trim(),
          banker: poBanker.trim(),
          insurance: poInsurance.trim(),
          importLicence: poImportLicence.trim(),
          inspection: poInspection.trim(),
          product: poProduct.trim(),
          gstPercent: poGstPercent,
          prId: prId,
          purchaseType: 'IT'
        };
      } else {
        poDetails = {
          vendor: poVendor.trim(),
          poReference: poRef,
          quotationReference: poQuoteRef.trim(),
          poDate: poDate ? new Date(poDate).toISOString() : new Date().toISOString(),
          vendorCode: poVendorCode.trim(),
          attn: poAttn.trim(),
          purchaseType: poPurchaseType,
          deliverySchedule: poDeliverySchedule.trim(),
          termsOfPayment: poTermsOfPayment.trim(),
          freightForwarded: poFreightForwarded.trim(),
          insurance: poInsurance.trim(),
          gstNo: poGstNo.trim(),
          gstPercent: poGstPercent,
          prId: prId
        };
      }

      // 1. Save all PO rows in SharePoint list
      await spService.deletePurchaseOrderItems(prId, selectedPR.requestType);
      await spService.createPurchaseOrder(poDetails, poItems, selectedPR.requestType);

      // 2. Save PO Amount Details in the new list
      const gstPercentNum = Number(poGstPercent) || 0;
      const gstAmountVal = totalAmount * gstPercentNum / 100;
      const grandTotalVal = totalAmount + gstAmountVal;
      await spService.savePOAmountDetails(prId, totalAmount, gstPercentNum, gstAmountVal, grandTotalVal);

      // 3. Update Purchase Request Status to 'Purchase initiated'
      await spService.updatePurchaseRequestStatus(prId, 'Purchase initiated');

      // 4. Log User Action
      await spService.logUserAction(`Generated PO ${poRef} for PR: ${selectedPR.prNumber || selectedPR.id || (selectedPR as any).Id}`);

      // Mark PO as saved in UI
      setIsPOSaved(true);
      fetchPRs().catch(console.error);

      // 5. Add a 2-second delay before triggering flow
      await new Promise(resolve => setTimeout(resolve, 2000));

      // 6. Trigger Power Automate Flow
      setIsFlowRunning(true);
      setFlowSuccess(false);
      try {
        const flowUrl = "https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/21/workflows/f08f1ad514aa4713b28aa70efc30f4b7/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=3g2KROBYBhMAyRT-fmxLdOSzB4i0uq-SMov2SwW2cx0";
        const payload = {
          PRId: prId,
          TotalAmount: totalAmount,
          GSTPercent: gstPercentNum,
          GSTAmount: gstAmountVal,
          GrandTotal: grandTotalVal
        };

        const response = await window.fetch(flowUrl, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json'
          },
          body: JSON.stringify(payload)
        });

        if (response.ok) {
          let responseData: any = null;
          try {
            responseData = await response.json();
          } catch (jsonErr) {
            console.warn("Response was not JSON:", jsonErr);
          }

          if (responseData && responseData.Status === 'Success') {
            setFlowSuccess(true);
            alert(`PO saved and Power Automate flow completed successfully! You can now click "View PO" to view the generated document.`);
          } else {
            const statusStr = responseData ? (responseData.Status || JSON.stringify(responseData)) : 'Unknown';
            alert(`PO saved, but the flow returned a non-success status: ${statusStr}. The "View PO" button will remain disabled.`);
          }
        } else {
          const txt = await response.text();
          console.error("Failed to trigger flow:", txt);
          alert(`PO saved successfully, but the Power Automate flow execution failed: ${response.status} - ${txt}`);
        }
      } catch (flowError) {
        console.error("Error triggering flow:", flowError);
        alert(`PO saved successfully, but error running Power Automate flow: ${(flowError as Error).message}`);
      } finally {
        setIsFlowRunning(false);
      }
    } catch (error) {
      console.error("Error generating PO:", error);
      alert("Failed to generate PO: " + (error as Error).message);
    } finally {
      setIsGeneratingPO(false);
      isSavingPORef.current = false;
    }
  };

  const baseRolePRs = React.useMemo(() => {
    let result = [...prs];
    if (user.role === UserRole.SuperAdmin || user.role === UserRole.PurchaseAdmin || user.role === UserRole.PurchasePerson) {
      if (adminFilterTab === 'my-prs') {
        result = result.filter(p => !!p.authorEmail && !!user.email && p.authorEmail.toLowerCase() === user.email.toLowerCase());
      }
    } else {
      result = result.filter(p => !!p.authorEmail && !!user.email && p.authorEmail.toLowerCase() === user.email.toLowerCase());
    }
    return result;
  }, [prs, user, adminFilterTab]);

  const filteredPRs = React.useMemo(() => {
    let result = [...baseRolePRs];

    if (searchQuery.trim()) {
      const q = searchQuery.trim().toLowerCase();
      result = result.filter(
        p =>
          (p.materialType && p.materialType.toLowerCase().indexOf(q) !== -1) ||
          (p.id && String(p.id).toLowerCase().indexOf(q) !== -1) ||
          (p.prNumber && p.prNumber.toLowerCase().indexOf(q) !== -1) ||
          (p.status && p.status.toLowerCase().indexOf(q) !== -1) ||
          (p.businessUnit && p.businessUnit.toLowerCase().indexOf(q) !== -1)
      );
    }

    if (statusFilter !== 'All') {
      result = result.filter(p => p.status && p.status.toLowerCase() === statusFilter.toLowerCase());
    }

    if (sortOrder === 'Newest') {
      result.sort((a, b) => Number(b.id) - Number(a.id));
    } else if (sortOrder === 'Oldest') {
      result.sort((a, b) => Number(a.id) - Number(b.id));
    }

    return result;
  }, [baseRolePRs, searchQuery, statusFilter, sortOrder]);

  const stats = React.useMemo(() => {
    const total = baseRolePRs.length;
    const inProgress = baseRolePRs.filter(p => {
      const s = (p.status || '').toLowerCase();
      return s !== 'completed' && s !== 'closed' && s.indexOf('rejected') === -1;
    }).length;
    const completed = baseRolePRs.filter(p => {
      const s = (p.status || '').toLowerCase();
      return s === 'completed' || s === 'closed';
    }).length;
    const rejected = baseRolePRs.filter(p => {
      const s = (p.status || '').toLowerCase();
      return s.indexOf('rejected') !== -1;
    }).length;

    return { total, inProgress, completed, rejected };
  }, [baseRolePRs]);

  const getStatusBadge = (status: string): React.ReactElement => {
    let badgeClass = styles.badge;
    const lowerStatus = (status || '').toLowerCase();

    if (lowerStatus === 'completed' || lowerStatus === 'closed') {
      badgeClass += ` ${styles.badgeOpen}`; // Green style
    } else if (lowerStatus.indexOf('rejected') !== -1) {
      badgeClass += ` ${styles.badgeHigh}`; // Red style
    } else {
      badgeClass += ` ${styles.badgeInProgress}`; // Yellow/Blue style
    }
    return <span className={badgeClass}>{status}</span>;
  };

  if (viewState === 'create' || viewState === 'edit') {
    const isEdit = viewState === 'edit';
    return (
      <div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
          <h1 className={styles.pageHeader} style={{ margin: 0 }}>{isEdit ? 'Edit Purchase Request' : 'Create Purchase Request'}</h1>
          <button className={styles.primaryButton} onClick={() => { resetForm(); setViewState('list'); setSelectedPR(null); }}>Back to List</button>
        </div>
        <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '24px' }}>
          <div className={styles.grid} style={{ width: '100%', marginBottom: '20px' }}>
            <div className={styles.formGroup}>
              <label>Type of Material</label>
              <select className={styles.input} value={materialType} onChange={(e) => setMaterialType(e.target.value)}>
                {materialTypeChoices.length === 0 ? (
                  <option value="">Loading material types...</option>
                ) : (
                  materialTypeChoices.map(c => (
                    <option key={c} value={c}>{c}</option>
                  ))
                )}
              </select>
            </div>

            {materialType === 'Others' && (
              <div className={styles.formGroup}>
                <label>Specify Material Type</label>
                <input
                  type="text"
                  className={styles.input}
                  value={otherMaterialType}
                  onChange={(e) => setOtherMaterialType(e.target.value)}
                  placeholder="Specify material type"
                />
              </div>
            )}

            <div className={styles.formGroup}>
              <label>Required By</label>
              <input type="date" className={styles.input} value={requiredBy} onChange={(e) => setRequiredBy(e.target.value)} />
            </div>
            <div className={styles.formGroup}>
              <label>Division</label>
              <select className={styles.input} value={division} onChange={(e) => setDivision(e.target.value)}>
                {divisionChoices.length === 0 ? (
                  <option value="">Loading divisions...</option>
                ) : (
                  divisionChoices.map(c => (
                    <option key={c} value={c}>{c}</option>
                  ))
                )}
              </select>
            </div>
            <div className={styles.formGroup}>
              <label>Department</label>
              <select className={styles.input} value={department} onChange={(e) => setDepartment(e.target.value)}>
                {departmentChoices.length === 0 ? (
                  <option value="">Loading departments...</option>
                ) : (
                  departmentChoices.map(c => (
                    <option key={c} value={c}>{c}</option>
                  ))
                )}
              </select>
            </div>
            <div className={styles.formGroup}>
              <label>Business Unit</label>
              <select className={styles.input} value={businessUnit} onChange={(e) => setBusinessUnit(e.target.value)}>
                {businessUnitChoices.length === 0 ? (
                  <option value="">Loading business units...</option>
                ) : (
                  businessUnitChoices.map(c => (
                    <option key={c} value={c}>{c}</option>
                  ))
                )}
              </select>
            </div>
            <div className={styles.formGroup}>
              <label>Estimated Value *</label>
              <input
                type="text"
                className={styles.input}
                value={totalValue}
                onChange={(e) => {
                  const val = e.target.value;
                  if (val === '' || /^[0-9]*\.?[0-9]*$/.test(val)) {
                    setTotalValue(val);
                  }
                }}
                placeholder="0.00"
              />
            </div>
            <div className={styles.formGroup}>
              <label>Currency</label>
              <select className={styles.input} value={currency} onChange={(e) => setCurrency(e.target.value)}>
                <option value="USD">USD</option>
                <option value="EUR">EUR</option>
                <option value="INR">INR</option>
              </select>
            </div>
            {isAuthorizedToSelectRequestType && (
              <div className={styles.formGroup}>
                <label>Request Type</label>
                <select className={styles.input} value={requestType} onChange={(e) => setRequestType(e.target.value)}>
                  {requestTypeChoices.length === 0 ? (
                    <option value="">Loading types...</option>
                  ) : (
                    requestTypeChoices.map(c => (
                      <option key={c} value={c}>{c}</option>
                    ))
                  )}
                </select>
              </div>
            )}

            {requestType && requestType.toLowerCase().indexOf('non') !== -1 && (
              <div className={styles.formGroup}>
                <label>Upload Quote</label>
                <input
                  type="file"
                  className={styles.input}
                  onChange={(e) => setSelectedFile(e.target.files && e.target.files.length > 0 ? e.target.files[0] : null)}
                />
              </div>
            )}

            {requestType && requestType.toLowerCase().indexOf('non') !== -1 && (
              <div className={styles.formGroup}>
                <label>Quote Amount</label>
                <input
                  type="text"
                  className={styles.input}
                  value={quoteAmount}
                  onChange={(e) => {
                    const val = e.target.value;
                    if (val === '' || /^[0-9]*\.?[0-9]*$/.test(val)) {
                      setQuoteAmount(val);
                    }
                  }}
                  placeholder="Enter quote amount (e.g. 50000)"
                />
              </div>
            )}
          </div>
          <div className={styles.formGroup} style={{ width: '100%', marginBottom: '20px' }}>
            <label>Purpose of Purchase / Business Justification</label>
            <textarea className={styles.input} rows={4} value={purpose} onChange={(e) => setPurpose(e.target.value)} placeholder="Please detail the reason for this purchase..." />
          </div>

          {submitError && (
            <div style={{ color: 'red', marginBottom: '15px', fontWeight: 500 }}>
              ⚠️ {submitError}
            </div>
          )}

          <button className={styles.primaryButton} onClick={isEdit ? handleUpdatePR : handleSubmitPR} disabled={isSubmitting}>
            {isSubmitting ? (isEdit ? 'Saving Changes...' : 'Submitting Request...') : (isEdit ? 'Save Changes' : 'Submit Request')}
          </button>
        </div>
      </div>
    );
  }

  if (viewState === 'generate-po' && selectedPR && user.role === UserRole.PurchasePerson) {
    const isUsdPR = Boolean(selectedPR && (selectedPR.currency || '').toUpperCase() === 'USD');
    const poCurrency = poItems.length > 0 && poItems[0].currency ? poItems[0].currency : (isUsdPR ? 'USD' : (selectedPR.currency || 'INR'));

    const baseTotalAmount = poItems.reduce((sum, item) => sum + (item.amount || 0), 0);
    const gstPercentNum = Number(poGstPercent) || 0;
    const totalAmount = baseTotalAmount * (1 + gstPercentNum / 100);
    const limitAmount = (selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null && selectedPR.quoteAmount > 0)
      ? selectedPR.quoteAmount
      : (selectedPR.totalValue || 0);

    let effectiveLimitAmount = limitAmount;
    if (isUsdPR && poCurrency !== 'USD') {
      if (poCurrency === 'INR') {
        effectiveLimitAmount = CurrencyHelper.getINRAmount(limitAmount, 'USD');
      } else if (poCurrency === 'EUR') {
        const inr = CurrencyHelper.getINRAmount(limitAmount, 'USD');
        effectiveLimitAmount = inr / CurrencyHelper.getEURRate();
      }
    }

    return (
      <>
        <div>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h1 className={styles.pageHeader} style={{ margin: 0 }}>Generate Purchase Order: {poRef}</h1>
            <button
              className={styles.primaryButton}
              onClick={() => {
                resetForm();
                setSelectedPR(null);
                setViewState('list');
              }}
              style={{ backgroundColor: '#64748b', borderColor: '#475569', color: '#fff', cursor: 'pointer' }}
            >
              Back to List
            </button>
          </div>

          {/* Master Details Card */}
          <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', marginBottom: '24px' }}>
            <h2 style={{ fontSize: '18px', margin: '0 0 20px 0', borderBottom: '2px solid #0078d4', paddingBottom: '8px', width: '100%', color: '#0078d4' }}>
              📋 Purchase Order Header Details
            </h2>

            <div style={{ width: '100%', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: '16px' }}>
              {selectedPR.requestType?.toLowerCase() === 'it' ? (
                <>
                  {/* IT-specific Header fields (14 fields total) */}
                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Vendor</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poVendor}
                      onChange={(e) => setPoVendor(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Vendor Name"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>PR Ref: number</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poRef}
                      disabled={true}
                      style={{ backgroundColor: '#f3f4f6', cursor: 'not-allowed' }}
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Quotation Ref: number</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poQuoteRef}
                      onChange={(e) => setPoQuoteRef(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Quote Ref Number"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>PO Date</label>
                    <input
                      type="datetime-local"
                      className={styles.input}
                      value={poDate}
                      onChange={(e) => setPoDate(e.target.value)}
                      disabled={isPOSaved}
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Vendor Code</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poVendorCode}
                      onChange={(e) => setPoVendorCode(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Vendor Code"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>GST No</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poGstNo}
                      onChange={(e) => setPoGstNo(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter GST Number"
                    />
                  </div>


                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Internal Ref</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poInternalRef}
                      onChange={(e) => setPoInternalRef(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Internal Reference"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Address</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poAddress}
                      onChange={(e) => setPoAddress(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Address"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Delivery Schedule</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poDeliverySchedule}
                      onChange={(e) => setPoDeliverySchedule(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Within 2 weeks"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Terms of Payment</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poTermsOfPayment}
                      onChange={(e) => setPoTermsOfPayment(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Net 30 days"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Licence</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poLicence}
                      onChange={(e) => setPoLicence(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Licence Info"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Banker</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poBanker}
                      onChange={(e) => setPoBanker(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Banker"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Insurance</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poInsurance}
                      onChange={(e) => setPoInsurance(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Covered / Not Applicable"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Import Licence</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poImportLicence}
                      onChange={(e) => setPoImportLicence(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Import Licence Info"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Inspection</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poInspection}
                      onChange={(e) => setPoInspection(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Inspection Info"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Product</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poProduct}
                      onChange={(e) => setPoProduct(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Product Type / Category"
                    />
                  </div>
                </>
              ) : (
                <>
                  {/* Standard Non-IT Header fields */}
                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Vendor</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poVendor}
                      onChange={(e) => setPoVendor(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Vendor Name"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>PR Ref: number</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poRef}
                      disabled={true}
                      style={{ backgroundColor: '#f3f4f6', cursor: 'not-allowed' }}
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Quotation Ref: number</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poQuoteRef}
                      onChange={(e) => setPoQuoteRef(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Quote Ref Number"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>PO Date</label>
                    <input
                      type="datetime-local"
                      className={styles.input}
                      value={poDate}
                      onChange={(e) => setPoDate(e.target.value)}
                      disabled={isPOSaved}
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Vendor Code</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poVendorCode}
                      onChange={(e) => setPoVendorCode(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Vendor Code"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>ATTN</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poAttn}
                      onChange={(e) => setPoAttn(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter Attention Person"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Purchase Type</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poPurchaseType}
                      disabled={true}
                      style={{ backgroundColor: '#f3f4f6', cursor: 'not-allowed' }}
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Delivery Schedule</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poDeliverySchedule}
                      onChange={(e) => setPoDeliverySchedule(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Within 2 weeks"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Terms of Payment</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poTermsOfPayment}
                      onChange={(e) => setPoTermsOfPayment(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Net 30 days"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Freight Forwarded</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poFreightForwarded}
                      onChange={(e) => setPoFreightForwarded(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Paid by Vendor / To Pay"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>Insurance</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poInsurance}
                      onChange={(e) => setPoInsurance(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="e.g. Covered / Not Applicable"
                    />
                  </div>

                  <div className={styles.formGroup}>
                    <label style={{ fontWeight: 600, display: 'block', marginBottom: '6px' }}>GST No</label>
                    <input
                      type="text"
                      className={styles.input}
                      value={poGstNo}
                      onChange={(e) => setPoGstNo(e.target.value)}
                      disabled={isPOSaved}
                      placeholder="Enter GST Number"
                    />
                  </div>

                </>
              )}
            </div>
          </div>

          {/* Tabular Line Items Card */}
          <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', marginBottom: '24px' }}>
            <h2 style={{ fontSize: '18px', margin: '0 0 20px 0', borderBottom: '2px solid #0078d4', paddingBottom: '8px', width: '100%', color: '#0078d4' }}>
              📦 Purchase Order Line Items
            </h2>

            <div style={{ overflowX: 'auto', width: '100%', marginBottom: '16px', border: '1px solid #e5e7eb', borderRadius: '6px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '14px' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f9fafb', borderBottom: '1px solid #e5e7eb' }}>
                    {selectedPR.requestType?.toLowerCase() === 'it' ? (
                      <>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '60px' }}>Sl No</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', minWidth: '150px' }}>Product name *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', minWidth: '250px' }}>Description of Product *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '100px' }}>Qty *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '150px' }}>Unit Price *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '150px' }}>Total amount</th>
                        {!isPOSaved && <th style={{ padding: '12px 8px', textAlign: 'center', width: '80px' }}>Action</th>}
                      </>
                    ) : (
                      <>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '60px' }}>Sl No</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', minWidth: '120px' }}>Part No</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', minWidth: '120px' }}>Model No</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', minWidth: '200px' }}>Description *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '90px' }}>Unit *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '100px' }}>Qty *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '120px' }}>Unit Rate *</th>
                        <th style={{ padding: '12px 8px', textAlign: 'left', width: '120px' }}>Amount</th>
                        {!isPOSaved && <th style={{ padding: '12px 8px', textAlign: 'center', width: '80px' }}>Action</th>}
                      </>
                    )}
                  </tr>
                </thead>
                <tbody>
                  {poItems.map((item, index) => (
                    <tr key={index} style={{ borderBottom: '1px solid #f3f4f6' }}>
                      {selectedPR.requestType?.toLowerCase() === 'it' ? (
                        <>
                          <td style={{ padding: '8px', verticalAlign: 'middle', fontWeight: 600 }}>{item.slNo}</td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '120px', boxSizing: 'border-box' }}
                              value={item.product || ''}
                              onChange={(e) => handleItemChange(index, 'product', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Product name"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '200px', boxSizing: 'border-box' }}
                              value={item.description}
                              onChange={(e) => handleItemChange(index, 'description', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Description of Product"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '60px', boxSizing: 'border-box' }}
                              value={item.orderQuantity}
                              onChange={(e) => handleItemChange(index, 'orderQuantity', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Qty"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <div style={{ display: 'flex', flexDirection: 'column', width: '100%' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '4px', width: '100%' }}>
                                {isUsdPR ? (
                                  <select
                                    value={item.currency || 'USD'}
                                    onChange={(e) => handleItemCurrencyChange(index, e.target.value)}
                                    disabled={isPOSaved}
                                    style={{
                                      padding: '4px 6px',
                                      fontSize: '12px',
                                      borderRadius: '4px',
                                      border: '1px solid #ccc',
                                      backgroundColor: '#fff',
                                      cursor: isPOSaved ? 'not-allowed' : 'pointer',
                                      fontWeight: 600,
                                      color: '#333'
                                    }}
                                  >
                                    <option value="USD">USD</option>
                                    <option value="INR">INR</option>
                                    <option value="EUR">EUR</option>
                                  </select>
                                ) : (
                                  <span style={{ fontSize: '12px', color: '#666' }}>{selectedPR.currency || 'INR'}</span>
                                )}
                                <input
                                  type="text"
                                  className={styles.input}
                                  style={{
                                    marginBottom: 0,
                                    padding: '6px 8px',
                                    fontSize: '13px',
                                    flex: 1,
                                    minWidth: '75px',
                                    boxSizing: 'border-box',
                                    borderColor: isItemRateUnchangedAfterCurrencyChange(item) ? '#ef4444' : undefined
                                  }}
                                  value={item.unitRate}
                                  onChange={(e) => handleItemChange(index, 'unitRate', e.target.value)}
                                  disabled={isPOSaved}
                                  placeholder="Price"
                                />
                              </div>
                              {isItemRateUnchangedAfterCurrencyChange(item) && (
                                <div style={{ color: '#ef4444', fontSize: '11px', marginTop: '2px', fontWeight: 600 }}>
                                  ⚠️ Please update unit price for {item.currency || 'INR'}
                                </div>
                              )}
                            </div>
                          </td>
                          <td style={{ padding: '8px', verticalAlign: 'middle', fontWeight: 600, color: '#333' }}>
                            {item.currency || poCurrency} {item.amount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </>
                      ) : (
                        <>
                          <td style={{ padding: '8px', verticalAlign: 'middle', fontWeight: 600 }}>{item.slNo}</td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '80px', boxSizing: 'border-box' }}
                              value={item.partNo}
                              onChange={(e) => handleItemChange(index, 'partNo', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Part No"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '80px', boxSizing: 'border-box' }}
                              value={item.modelNo}
                              onChange={(e) => handleItemChange(index, 'modelNo', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Model No"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '180px', boxSizing: 'border-box' }}
                              value={item.description}
                              onChange={(e) => handleItemChange(index, 'description', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Description"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '70px', boxSizing: 'border-box' }}
                              value={item.unit}
                              onChange={(e) => handleItemChange(index, 'unit', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="e.g. Nos"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <input
                              type="text"
                              className={styles.input}
                              style={{ marginBottom: 0, padding: '6px 8px', fontSize: '13px', width: '100%', minWidth: '60px', boxSizing: 'border-box' }}
                              value={item.orderQuantity}
                              onChange={(e) => handleItemChange(index, 'orderQuantity', e.target.value)}
                              disabled={isPOSaved}
                              placeholder="Qty"
                            />
                          </td>
                          <td style={{ padding: '8px' }}>
                            <div style={{ display: 'flex', flexDirection: 'column', width: '100%' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '4px', width: '100%' }}>
                                {isUsdPR ? (
                                  <select
                                    value={item.currency || 'USD'}
                                    onChange={(e) => handleItemCurrencyChange(index, e.target.value)}
                                    disabled={isPOSaved}
                                    style={{
                                      padding: '4px 6px',
                                      fontSize: '12px',
                                      borderRadius: '4px',
                                      border: '1px solid #ccc',
                                      backgroundColor: '#fff',
                                      cursor: isPOSaved ? 'not-allowed' : 'pointer',
                                      fontWeight: 600,
                                      color: '#333'
                                    }}
                                  >
                                    <option value="USD">USD</option>
                                    <option value="INR">INR</option>
                                    <option value="EUR">EUR</option>
                                  </select>
                                ) : (
                                  <span style={{ fontSize: '12px', color: '#666' }}>{selectedPR.currency || 'INR'}</span>
                                )}
                                <input
                                  type="text"
                                  className={styles.input}
                                  style={{
                                    marginBottom: 0,
                                    padding: '6px 8px',
                                    fontSize: '13px',
                                    flex: 1,
                                    minWidth: '75px',
                                    boxSizing: 'border-box',
                                    borderColor: isItemRateUnchangedAfterCurrencyChange(item) ? '#ef4444' : undefined
                                  }}
                                  value={item.unitRate}
                                  onChange={(e) => handleItemChange(index, 'unitRate', e.target.value)}
                                  disabled={isPOSaved}
                                  placeholder="Rate"
                                />
                              </div>
                              {isItemRateUnchangedAfterCurrencyChange(item) && (
                                <div style={{ color: '#ef4444', fontSize: '11px', marginTop: '2px', fontWeight: 600 }}>
                                  ⚠️ Please update unit price for {item.currency || 'INR'}
                                </div>
                              )}
                            </div>
                          </td>
                          <td style={{ padding: '8px', verticalAlign: 'middle', fontWeight: 600, color: '#333' }}>
                            {item.currency || poCurrency} {item.amount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </>
                      )}
                      {!isPOSaved && (
                        <td style={{ padding: '8px', textAlign: 'center' }}>
                          <button
                            onClick={() => handleRemoveItem(index)}
                            style={{
                              padding: '4px 8px',
                              backgroundColor: '#ef4444',
                              border: 'none',
                              color: '#fff',
                              borderRadius: '4px',
                              cursor: 'pointer',
                              fontSize: '12px'
                            }}
                            disabled={poItems.length === 1}
                          >
                            Remove
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {!isPOSaved && (
              <button
                onClick={handleAddItem}
                style={{
                  padding: '6px 12px',
                  backgroundColor: '#3b82f6',
                  border: 'none',
                  color: '#fff',
                  borderRadius: '4px',
                  fontWeight: 600,
                  cursor: 'pointer',
                  fontSize: '13px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '4px',
                  marginBottom: '16px'
                }}
              >
                ➕ Add Row (Add+)
              </button>
            )}

            <div style={{ width: '100%', display: 'flex', flexDirection: 'column', alignItems: 'flex-end', borderTop: '1px solid #e5e7eb', paddingTop: '16px' }}>
              <div style={{ width: '320px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: '16px', color: '#333', fontWeight: 500 }}>Total amount:</span>
                  <span style={{ fontSize: '16px', color: '#333', fontWeight: 500 }}>
                    {poCurrency} {baseTotalAmount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </span>
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <span style={{ fontSize: '16px', color: '#333', fontWeight: 500 }}>GST</span>
                    <select
                      value={poGstPercent}
                      onChange={(e) => setPoGstPercent(e.target.value)}
                      disabled={isPOSaved}
                      style={{
                        padding: '2px 6px',
                        fontSize: '14px',
                        borderRadius: '4px',
                        border: '1px solid #ccc',
                        backgroundColor: '#fff',
                        cursor: 'pointer'
                      }}
                    >
                      {gstChoices.map(choice => (
                        <option key={choice} value={choice}>{choice}%</option>
                      ))}
                    </select>
                    <span style={{ fontSize: '16px', color: '#333', fontWeight: 500 }}>:</span>
                  </div>
                  <span style={{ fontSize: '16px', color: '#333', fontWeight: 500 }}>
                    {poCurrency} {(baseTotalAmount * gstPercentNum / 100).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </span>
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #e5e7eb', paddingTop: '8px', marginTop: '4px' }}>
                  <span style={{ fontSize: '16px', color: '#333', fontWeight: 700 }}>Grand Total:</span>
                  <span style={{ color: totalAmount > effectiveLimitAmount ? '#ef4444' : '#0078d4', fontSize: '16px', fontWeight: 700 }}>
                    {poCurrency} {totalAmount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </span>
                </div>
              </div>

              {totalAmount > effectiveLimitAmount && (
                <p style={{ margin: '8px 0 0 0', color: '#ef4444', fontSize: '13px', fontWeight: 600 }}>
                  ⚠️ Warning: Total exceeds approved quote amount ({poCurrency} {effectiveLimitAmount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })})
                </p>
              )}
            </div>
          </div>

          {/* Footer Actions */}
          <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', marginTop: '20px' }}>
            {isPOSaved ? (
              <>
                <button
                  className={styles.primaryButton}
                  disabled={isFlowRunning || !flowSuccess}
                  onClick={() => {
                    fetchAndPreviewPO(selectedPR.prNumber || String(selectedPR.id), Number(selectedPR.id), false);
                  }}
                  style={{
                    backgroundColor: (isFlowRunning || !flowSuccess) ? '#cbd5e1' : '#2563eb',
                    borderColor: (isFlowRunning || !flowSuccess) ? '#cbd5e1' : '#1d4ed8',
                    color: (isFlowRunning || !flowSuccess) ? '#94a3b8' : '#fff',
                    fontWeight: 600,
                    cursor: (isFlowRunning || !flowSuccess) ? 'not-allowed' : 'pointer'
                  }}
                >
                  {isFlowRunning ? '⏳ Generating PO...' : '📄 View PO'}
                </button>

              </>
            ) : (
              <button
                className={styles.primaryButton}
                onClick={handleSavePO}
                disabled={isGeneratingPO}
                style={{ backgroundColor: '#10b981', borderColor: '#059669', color: '#fff', fontWeight: 600, cursor: 'pointer' }}
              >
                {isGeneratingPO ? 'Saving PO Details...' : '💾 Save & Generate PO'}
              </button>
            )}
          </div>
        </div>
        {renderPOPreviewModal()}
      </>
    );
  }

  if (viewState === 'detail' && selectedPR) {
    const displayId = getPRDisplayId(selectedPR);

    return (
      <>
        <div>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h1 className={styles.pageHeader} style={{ margin: 0 }}>Purchase Request: {displayId}</h1>
            <div style={{ display: 'flex', gap: '8px' }}>
              {canGeneratePO && (
                <button
                  className={styles.primaryButton}
                  onClick={handleOpenPOForm}
                  style={{
                    backgroundColor: '#10b981',
                    borderColor: '#059669',
                    color: '#fff',
                    fontWeight: 600,
                    boxShadow: '0 2px 4px rgba(16, 185, 129, 0.25)',
                    cursor: 'pointer'
                  }}
                >
                  📄 Generate PO
                </button>
              )}
              {user.role === UserRole.PurchasePerson && selectedPR.status && selectedPR.status.toLowerCase() === 'purchase initiated' && (
                <button
                  className={styles.primaryButton}
                  onClick={handleOpenPOForm}
                  style={{
                    backgroundColor: '#10b981',
                    borderColor: '#059669',
                    color: '#fff',
                    fontWeight: 600,
                    boxShadow: '0 2px 4px rgba(16, 185, 129, 0.25)',
                    cursor: 'pointer'
                  }}
                >
                  ✏️ Edit PO
                </button>
              )}
              {user.role === UserRole.PurchasePerson && selectedPR.status && (
                selectedPR.status.toLowerCase() === 'purchase initiated' ||
                selectedPR.status.toLowerCase() === 'closed' ||
                selectedPR.status.toLowerCase() === 'completed'
              ) && (
                <button
                  className={styles.primaryButton}
                  onClick={() => fetchAndPreviewPO(selectedPR.prNumber || String(selectedPR.id), Number(selectedPR.id), false)}
                  style={{
                    backgroundColor: '#3b82f6',
                    borderColor: '#2563eb',
                    color: '#fff',
                    fontWeight: 600,
                    boxShadow: '0 2px 4px rgba(59, 130, 246, 0.25)',
                    cursor: 'pointer'
                  }}
                >
                  👁️ View PO
                </button>
              )}
              {isPrEditable(selectedPR) && (
                <button
                  className={styles.primaryButton}
                  onClick={() => handleEditClick(selectedPR)}
                  style={{
                    backgroundColor: '#f59e0b',
                    borderColor: '#d97706',
                    color: '#fff',
                    fontWeight: 600,
                    boxShadow: '0 2px 4px rgba(245, 158, 11, 0.25)',
                    cursor: 'pointer'
                  }}
                >
                  ✏️ Edit PR
                </button>
              )}
              {user.role === UserRole.PurchasePerson && (
                <button
                  className={styles.primaryButton}
                  onClick={handleDownloadPR}
                  style={{
                    backgroundColor: '#6b7280',
                    borderColor: '#4b5563',
                    color: '#fff',
                    fontWeight: 600,
                    boxShadow: '0 2px 4px rgba(107, 114, 128, 0.25)',
                    cursor: 'pointer'
                  }}
                >
                  📥 Download PR
                </button>
              )}
              <button className={styles.primaryButton} onClick={() => { resetForm(); setViewState('list'); setSelectedPR(null); }}>Back to List</button>
            </div>
          </div>

          {/* Desktop Two-Column Layout */}
          <div style={{ display: 'flex', gap: '24px', width: '100%', alignItems: 'flex-start', flexWrap: 'wrap' }}>
            
            {/* Left Column (Main Details & Timeline & Conversations) */}
            <div style={{ flex: '3', minWidth: '350px', display: 'flex', flexDirection: 'column', gap: '24px' }}>
              
              {/* Card 1: Details */}
              <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', width: '100%', marginBottom: '20px' }}>
                  <h2 style={{ margin: 0, color: '#1a1a1a', fontSize: '22px', flex: 1, paddingRight: '20px' }}>{selectedPR.materialType}</h2>
                  <div style={{ display: 'flex', gap: '12px', alignItems: 'center', flexShrink: 0 }}>
                    {getStatusBadge(selectedPR.status)}
                  </div>
                </div>

                {/* Meta details grid */}
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(120px, 1fr))', gap: '16px', width: '100%', backgroundColor: '#f8f9fa', borderRadius: '6px', padding: '16px', marginBottom: '24px', boxSizing: 'border-box', border: '1px solid #e2e8f0' }}>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Estimated Value</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 600 }}>{selectedPR.currency} {Number(selectedPR.totalValue).toLocaleString()}</div>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Actual Quote Value</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 600 }}>
                      {selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null
                        ? `${selectedPR.currency} ${Number(selectedPR.quoteAmount).toLocaleString()}`
                        : 'N/A'}
                    </div>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Requested Date</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedPR.requestedDate}</div>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Required By</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedPR.requiredBy || 'N/A'}</div>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Created Date</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedPR.created}</div>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '4px' }}>Last Updated</div>
                    <div style={{ fontSize: '14px', color: '#333', fontWeight: 500 }}>{selectedPR.updated}</div>
                  </div>
                </div>

                {/* Purpose & Business Justification */}
                <div style={{ width: '100%', marginBottom: '24px' }}>
                  <h3 style={{ margin: '0 0 10px 0', color: '#1a1a1a', fontSize: '16px' }}>Purpose & Business Justification</h3>
                  <div style={{ backgroundColor: '#f8f9fa', padding: '16px', borderRadius: '6px', color: '#444', fontSize: '14px', lineHeight: '1.6', whiteSpace: 'pre-wrap', border: '1px solid #e8e8e8' }}>
                    {selectedPR.purpose}
                  </div>
                </div>

                {/* Attachments section */}
                <div style={{ width: '100%' }}>
                  <h3 style={{ margin: '0 0 10px 0', color: '#1a1a1a', fontSize: '16px' }}>Attachments</h3>
                  {isLoadingAttachments ? (
                    <div style={{ color: '#666', fontSize: '14px' }}>Loading attachments...</div>
                  ) : prAttachments && prAttachments.length > 0 ? (
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px' }}>
                      {prAttachments.map((file, idx) => (
                        <a
                          key={idx}
                          href={file.ServerRelativeUrl.indexOf('http') === 0 ? file.ServerRelativeUrl : window.location.origin + file.ServerRelativeUrl}
                          target="_blank"
                          rel="noopener noreferrer"
                          style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', padding: '10px 16px', backgroundColor: '#f3f2f1', borderRadius: '6px', textDecoration: 'none', color: '#0078d4', fontSize: '14px', fontWeight: 500, border: '1px solid #e0e0e0' }}
                        >
                          📎 {file.FileName || 'View Attached File'}
                        </a>
                      ))}
                    </div>
                  ) : (
                    <p style={{ color: '#888', fontSize: '14px', margin: 0 }}>No attachments.</p>
                  )}
                </div>
              </div>

              {/* Card 2: Status Timeline */}
              <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
                <h3 style={{ margin: '0 0 20px 0', color: '#1a1a1a', fontSize: '16px' }}>Status Timeline</h3>
                {isLoadingTransactions ? (
                  <div style={{ color: '#666', fontSize: '14px' }}>Loading status timeline...</div>
                ) : (
                  (() => {
                    const txs = [...prTransactions.filter(tx => tx.Status)];
                    const hasStatus = (statusName: string): boolean => {
                      const lowerName = statusName.toLowerCase();
                      for (let i = 0; i < txs.length; i++) {
                        const s = (txs[i].Status || '').toLowerCase();
                        if (s === lowerName || 
                            (lowerName === 'quote generated' && s === 'quote uploaded') ||
                            (lowerName === 'closed' && s === 'completed') ||
                            (lowerName === 'request submitted' && s === 'submitted')) {
                          return true;
                        }
                      }
                      return false;
                    };

                    const currentStatus = (selectedPR.status || (selectedPR as any).Status || '').toLowerCase();

                    if (txs.length === 0) {
                      txs.push({
                        Id: 'virtual-sub',
                        Status: 'Request submitted',
                        Created: selectedPR.created,
                        Author: { Title: selectedPR.authorEmail ? selectedPR.authorEmail.split('@')[0] : 'Requester' }
                      });
                    }

                    if (currentStatus === 'quote generated' || currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('quote generated')) {
                        let subTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if ((txs[i].Status || '').toLowerCase().indexOf('sub') !== -1) {
                            subTx = txs[i];
                            break;
                          }
                        }
                        const baseDate = subTx ? new Date(subTx.Created || subTx.created) : new Date(selectedPR.created || Date.now());
                        const uDate = selectedPR.updated || (selectedPR as any).Updated;
                        const quoteDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-quote-gen',
                          Status: 'Quote Generated',
                          Created: quoteDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('purchase initiated')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if ((txs[i].Status || '').toLowerCase().indexOf('quote') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) {
                          baseTx = txs[txs.length - 1];
                        }
                        const baseDate = baseTx ? new Date(baseTx.Created || baseTx.created) : new Date(selectedPR.created || Date.now());
                        const uDate = selectedPR.updated || (selectedPR as any).Updated;
                        const initDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 10 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-purchase-init',
                          Status: 'Purchase initiated',
                          Created: initDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('closed')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if ((txs[i].Status || '').toLowerCase().indexOf('initiated') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) {
                          baseTx = txs[txs.length - 1];
                        }
                        const baseDate = baseTx ? new Date(baseTx.Created || baseTx.created) : new Date(selectedPR.created || Date.now());
                        const uDate = selectedPR.updated || (selectedPR as any).Updated;
                        const closeDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 15 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-closed',
                          Status: 'Closed',
                          Created: closeDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus.indexOf('rejected') !== -1) {
                      if (!hasStatus('rejected')) {
                        const baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date(baseTx.Created || baseTx.created) : new Date(selectedPR.created || Date.now());
                        const uDate = selectedPR.updated || (selectedPR as any).Updated;
                        const rejectDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-rejected',
                          Status: selectedPR.status || (selectedPR as any).Status || 'Rejected',
                          Created: rejectDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    txs.sort((a, b) => new Date(a.Created || a.created).getTime() - new Date(b.Created || b.created).getTime());
                    const displayTxList = txs;

                    return (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0', width: '100%' }}>
                        {displayTxList.map((tx, idx, arr) => {
                          const isRejected = tx.Status && tx.Status.toLowerCase().indexOf('rejected') !== -1;
                          const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                          const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';

                          const dotColor = isRejected ? '#ef4444' : '#0078d4';
                          const glowColor = isRejected ? 'rgba(239,68,68,0.15)' : 'rgba(0,120,212,0.15)';
                          const nextIsRejected = arr[idx + 1]?.Status && arr[idx + 1].Status.toLowerCase().indexOf('rejected') !== -1;

                          return (
                            <div key={tx.Id || idx} style={{ display: 'flex', alignItems: 'flex-start', gap: '16px', position: 'relative', width: '100%' }}>
                              {idx < arr.length - 1 && (
                                <div style={{
                                  position: 'absolute',
                                  left: '9px',
                                  top: '22px',
                                  width: '2px',
                                  bottom: 0,
                                  backgroundColor: nextIsRejected ? '#ef4444' : '#0078d4'
                                }} />
                              )}
                              <div style={{
                                width: '20px',
                                height: '20px',
                                borderRadius: '50%',
                                backgroundColor: dotColor,
                                flexShrink: 0,
                                marginTop: '2px',
                                boxShadow: `0 0 0 3px ${glowColor}`
                              }} />
                              <div style={{ paddingBottom: '28px' }}>
                                <div style={{ fontWeight: 600, color: isRejected ? '#ef4444' : '#1a1a1a', fontSize: '14px' }}>{tx.Status}</div>
                                <div style={{ fontSize: '12px', color: '#666', marginTop: '2px' }}>
                                  {dateStr}
                                </div>
                                {(user.role === UserRole.SuperAdmin || user.role === UserRole.PurchaseAdmin) && tx.ApproverComments && (
                                  <div style={{ fontSize: '12px', color: '#64748b', marginTop: '4px', fontStyle: 'italic' }}>
                                    {tx.ApproverComments}
                                  </div>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    );
                  })()
                )}
              </div>

              {/* Card 3: Conversations */}
              <div className={styles.card} style={{ textAlign: 'left', alignItems: 'flex-start', padding: '28px', width: '100%', boxSizing: 'border-box' }}>
                <h3 style={{ margin: '0 0 20px 0', color: '#1a1a1a', fontSize: '16px' }}>Conversations</h3>
                {isLoadingConversations ? (
                  <div style={{ color: '#666', fontSize: '14px' }}>Loading conversations...</div>
                ) : prConversations.length === 0 ? (
                  <div style={{ color: '#888', fontSize: '14px', fontStyle: 'italic', padding: '10px', backgroundColor: '#f8f9fa', borderRadius: '6px' }}>No comments recorded for this request.</div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '12px', width: '100%', boxSizing: 'border-box' }}>
                    {prConversations.map((tx, idx) => {
                      const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                      const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
                      const commenter = tx.Author?.Title || tx.Author || 'System';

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
                          <div style={{ fontSize: '14px', color: '#333', lineHeight: '1.5', whiteSpace: 'pre-wrap' }}>
                            {tx.ApproverComments}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {/* Comment Input Tab/Box */}
                <div style={{ marginTop: '24px', paddingTop: '20px', borderTop: '1px solid #e2e8f0', width: '100%' }}>
                  <h4 style={{ margin: '0 0 12px 0', color: '#475569', fontSize: '14px', fontWeight: 600 }}>
                    Add a Message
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

            {/* Right Column (Sidebar Card: Purchase Request Information) */}
            <div style={{ flex: '1', minWidth: '300px', display: 'flex', flexDirection: 'column', gap: '24px' }}>
              
              {/* Purchase Request Information Card */}
              <div className={styles.card} style={{ width: '100%', padding: '20px', textAlign: 'left', alignItems: 'flex-start', border: '1.5px solid #0f172a', borderRadius: '12px', boxShadow: '4px 4px 0px rgba(15, 23, 42, 0.05)', backgroundColor: '#fff', boxSizing: 'border-box' }}>
                <h3 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#475569', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
                  Request Information
                </h3>
                
                {/* Requester Row */}
                <div style={{ marginBottom: '12px' }}>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Requester</div>
                  <div style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b' }}>
                    {selectedPR.authorEmail ? selectedPR.authorEmail.split('@')[0] : 'Unknown'}
                  </div>
                  {selectedPR.authorEmail && (
                    <div style={{ fontSize: '12px', color: '#64748b' }}>{selectedPR.authorEmail}</div>
                  )}
                </div>

                {/* Division Row */}
                <div style={{ marginBottom: '12px' }}>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Division</div>
                  <div style={{ fontSize: '14px', color: '#334155' }}>
                    {selectedPR.division || 'N/A'}
                  </div>
                </div>

                {/* Department Row */}
                <div style={{ marginBottom: '12px' }}>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Department</div>
                  <div style={{ fontSize: '14px', color: '#334155' }}>
                    {selectedPR.department || 'N/A'}
                  </div>
                </div>

                {/* Business Unit Row */}
                <div style={{ marginBottom: '12px' }}>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Business Unit</div>
                  <div style={{ fontSize: '14px', color: '#334155' }}>
                    {selectedPR.businessUnit || 'N/A'}
                  </div>
                </div>

                {/* Request Type Row */}
                <div>
                  <div style={{ fontSize: '11px', fontWeight: 600, color: '#888', textTransform: 'uppercase', marginBottom: '2px' }}>Request Type</div>
                  <div style={{ fontSize: '14px', color: '#334155', fontWeight: 600 }}>
                    {selectedPR.requestType || 'N/A'}
                  </div>
                </div>
              </div>

            </div>

          </div>
        </div>
        {renderPOPreviewModal()}
      </>
    );
  }

  return (
    <>
      <div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
          <h1 style={{ margin: 0, fontSize: '28px' }}>Purchase Requests</h1>
          <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
            <button
              className={styles.button}
              onClick={() => fetchPRs().catch(console.error)}
              disabled={isLoading}
              style={{ padding: '8px 14px', borderRadius: '6px', cursor: 'pointer' }}
            >
              🔄 Refresh
            </button>
            <button className={styles.primaryButton} onClick={() => setViewState('create')}>+ Create Request</button>
          </div>
        </div>

        {(user.role === UserRole.SuperAdmin || user.role === UserRole.PurchaseAdmin || user.role === UserRole.PurchasePerson) && (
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
              🌐 Total Purchase Requests ({prs.length})
            </button>
            <button
              onClick={() => setAdminFilterTab('my-prs')}
              style={{
                padding: '8px 16px',
                borderRadius: '20px',
                border: '1px solid #0078d4',
                backgroundColor: adminFilterTab === 'my-prs' ? '#0078d4' : '#fff',
                color: adminFilterTab === 'my-prs' ? '#fff' : '#0078d4',
                fontWeight: 600,
                cursor: 'pointer',
                transition: 'all 0.2s ease',
                boxShadow: adminFilterTab === 'my-prs' ? '0 2px 4px rgba(0, 120, 212, 0.25)' : 'none'
              }}
            >
              👤 Created by Me ({prs.filter(p => !!p.authorEmail && !!user.email && p.authorEmail.toLowerCase() === user.email.toLowerCase()).length})
            </button>
          </div>
        )}

        <div className={styles.grid} style={{ marginBottom: '24px' }}>
          <div className={styles.card}>
            <h3>Total Requests</h3>
            <div className={styles.value}>{isLoading ? '...' : stats.total}</div>
          </div>
          <div className={styles.card}>
            <h3>In Progress</h3>
            <div className={styles.value}>{isLoading ? '...' : stats.inProgress}</div>
          </div>
          <div className={styles.card}>
            <h3>Completed</h3>
            <div className={styles.value}>{isLoading ? '...' : stats.completed}</div>
          </div>
          <div className={styles.card}>
            <h3>Rejected</h3>
            <div className={styles.value}>{isLoading ? '...' : stats.rejected}</div>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '10px', marginBottom: '16px', flexWrap: 'wrap', alignItems: 'center' }}>
          <input
            type="text"
            className={styles.input}
            placeholder="Search PRs..."
            style={{ flex: 1, minWidth: '180px', marginBottom: 0, padding: '8px 12px', height: '38px' }}
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
          />
          <select
            className={styles.input}
            style={{ width: '200px', marginBottom: 0, padding: '8px', height: '38px' }}
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
          >
            <option value="All">All Statuses</option>
            <option value="Request submitted">Request submitted</option>
            <option value="Quote Generated">Quote Generated</option>
            <option value="Reporting Manager Approved">Reporting Manager Approved</option>
            <option value="Business Head Approved">Business Head Approved</option>
            <option value="Finance Approved">Finance Approved</option>
            <option value="Purchase initiated">Purchase initiated</option>
            <option value="Rejected">Rejected</option>
            <option value="Closed">Closed</option>
            <option value="Completed">Completed</option>
          </select>
          <select
            className={styles.input}
            style={{ width: '150px', marginBottom: 0, padding: '8px', height: '38px' }}
            value={sortOrder}
            onChange={(e) => setSortOrder(e.target.value)}
          >
            <option value="Newest">Newest First</option>
            <option value="Oldest">Oldest First</option>
          </select>
        </div>

        <div style={{ overflowX: 'auto', border: '1px solid #eee', borderRadius: '4px' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', whiteSpace: 'nowrap', fontSize: '14px' }}>
            <thead>
              <tr>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '120px' }}>PR ID</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', whiteSpace: 'normal', minWidth: '160px' }}>Material Type</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '120px' }}>Request Type</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '140px' }}>Status</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '120px' }}>Created Date</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '120px' }}>Last Updated</th>
                <th style={{ backgroundColor: '#fff', borderBottom: '1px solid #eee', padding: '12px 10px', textAlign: 'left', width: '80px' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {isLoading ? (
                <tr>
                  <td colSpan={7} style={{ textAlign: 'center', padding: '40px', color: '#666' }}>
                    Loading purchase requests...
                  </td>
                </tr>
              ) : filteredPRs.length === 0 ? (
                <tr>
                  <td colSpan={7} style={{ textAlign: 'center', padding: '20px', color: '#666' }}>
                    No purchase requests found.
                  </td>
                </tr>
              ) : (
                filteredPRs.map(pr => (
                  <tr key={pr.id} style={{ borderBottom: '1px solid #f0f0f0' }}>
                    <td style={{ verticalAlign: 'middle', fontWeight: 600, color: '#333', padding: '12px 10px' }}>
                      {getPRDisplayId(pr)}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px', whiteSpace: 'normal' }}>
                      {pr.materialType}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                      {pr.requestType || 'N/A'}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                      {getStatusBadge(pr.status)}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                      {pr.created}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                      {pr.updated}
                    </td>
                    <td style={{ verticalAlign: 'middle', padding: '12px 10px' }}>
                      <button
                        className={styles.actionLink}
                        onClick={() => {
                          setSelectedPR(pr);
                          setViewState('detail');
                        }}
                      >
                        View
                      </button>
                      {isPrEditable(pr) && (
                        <button
                          className={styles.actionLink}
                          style={{ marginLeft: '8px' }}
                          onClick={() => handleEditClick(pr)}
                        >
                          Edit
                        </button>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
      {renderPOPreviewModal()}
    </>
  );
};


