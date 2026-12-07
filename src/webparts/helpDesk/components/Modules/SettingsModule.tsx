import * as React from 'react';
import styles from '../wireframe.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPService, ISLADetail, ICategory, ISubCategory, ISeverityLevel, IMaterialType, IRoleConfig, IEmailDetail, IFAQ, IMasterItem } from '../../services/SPService';
import { CurrencyHelper } from '../../services/CurrencyHelper';

export interface ISettingsModuleProps {
  context: WebPartContext;
}

const formatMinutes = (minutesStr: string): string => {
  const mins = parseInt(minutesStr, 10);
  if (isNaN(mins)) {
    return minutesStr;
  }

  if (mins < 60) {
    return `${mins} ${mins === 1 ? 'Minute' : 'Minutes'}`;
  }

  if (mins < 1440) {
    const hours = mins / 60;
    const roundedHours = hours % 1 === 0 ? hours : Math.round(hours * 10) / 10;
    return `${roundedHours} ${roundedHours === 1 ? 'Hour' : 'Hours'}`;
  }

  const days = mins / 1440;
  const roundedDays = days % 1 === 0 ? days : Math.round(days * 10) / 10;
  return `${roundedDays} ${roundedDays === 1 ? 'Day' : 'Days'}`;
};

export const SettingsModule: React.FC<ISettingsModuleProps> = ({ context }) => {
  const [activeTab, setActiveTab] = React.useState('Role Configuration');
  const [viewState, setViewState] = React.useState<'list' | 'add' | 'edit'>('list');
  const [slaDetails, setSlaDetails] = React.useState<ISLADetail[]>([]);
  const [isLoadingSla, setIsLoadingSla] = React.useState(false);
  const [isSaving, setIsSaving] = React.useState(false);
  const [formError, setFormError] = React.useState<string | null>(null);
  const [fetchError, setFetchError] = React.useState<string | null>(null);

  // SLA Form state
  const [editingItem, setEditingItem] = React.useState<ISLADetail | null>(null);
  const [priority, setPriority] = React.useState('');
  const [description, setDescription] = React.useState('');
  const [responseTime, setResponseTime] = React.useState('');
  const [resolutionTime, setResolutionTime] = React.useState('');

  // Delete confirm state
  const [deleteConfirmId, setDeleteConfirmId] = React.useState<number | null>(null);
  const [isDeleting, setIsDeleting] = React.useState(false);

  // Category & Subcategory state
  const [categories, setCategories] = React.useState<ICategory[]>([]);
  const [subCategories, setSubCategories] = React.useState<ISubCategory[]>([]);
  const [isLoadingCats, setIsLoadingCats] = React.useState(false);

  // Category form states
  const [showAddCatModal, setShowAddCatModal] = React.useState(false);
  const [newCatTitle, setNewCatTitle] = React.useState('');
  const [isSavingCat, setIsSavingCat] = React.useState(false);
  const [catError, setCatError] = React.useState<string | null>(null);

  // Subcategory form states
  const [showAddSubModal, setShowAddSubModal] = React.useState(false);
  const [newSubTitle, setNewSubTitle] = React.useState('');
  const [selectedCatId, setSelectedCatId] = React.useState<number | ''>('');
  const [isSavingSub, setIsSavingSub] = React.useState(false);
  const [subError, setSubError] = React.useState<string | null>(null);

  // Edit Subcategory states
  const [editingSub, setEditingSub] = React.useState<ISubCategory | null>(null);
  const [editSubTitle, setEditSubTitle] = React.useState('');
  const [editCatId, setEditCatId] = React.useState<number | ''>('');
  const [isUpdatingSub, setIsUpdatingSub] = React.useState(false);

  // Delete category / subcategory state
  const [deleteCatId, setDeleteCatId] = React.useState<number | null>(null);
  const [deleteSubId, setDeleteSubId] = React.useState<number | null>(null);
  const [isDeletingCatSub, setIsDeletingCatSub] = React.useState(false);

  // Severity Levels state
  const [severityLevels, setSeverityLevels] = React.useState<ISeverityLevel[]>([]);
  const [isLoadingSeverity, setIsLoadingSeverity] = React.useState(false);
  const [showAddSevModal, setShowAddSevModal] = React.useState(false);
  const [newSevTitle, setNewSevTitle] = React.useState('');
  const [isSavingSev, setIsSavingSev] = React.useState(false);
  const [sevError, setSevError] = React.useState<string | null>(null);
  const [deleteSevId, setDeleteSevId] = React.useState<number | null>(null);
  const [isDeletingSev, setIsDeletingSev] = React.useState(false);

  // Material Types state
  const [materialTypes, setMaterialTypes] = React.useState<IMaterialType[]>([]);
  const [isLoadingMaterial, setIsLoadingMaterial] = React.useState(false);
  const [showAddMatModal, setShowAddMatModal] = React.useState(false);
  const [newMatTitle, setNewMatTitle] = React.useState('');
  const [isSavingMat, setIsSavingMat] = React.useState(false);
  const [matError, setMatError] = React.useState<string | null>(null);
  const [deleteMatId, setDeleteMatId] = React.useState<number | null>(null);
  const [isDeletingMat, setIsDeletingMat] = React.useState(false);

  // Role & Email Configuration state
  const [rolesConfig, setRolesConfig] = React.useState<IRoleConfig[]>([]);
  const [emailDetails, setEmailDetails] = React.useState<IEmailDetail[]>([]);
  const [isLoadingRoles, setIsLoadingRoles] = React.useState(false);

  // Role form states
  const [showAddRoleModal, setShowAddRoleModal] = React.useState(false);
  const [newRoleTitle, setNewRoleTitle] = React.useState('');
  const [isSavingRole, setIsSavingRole] = React.useState(false);
  const [roleFormError, setRoleFormError] = React.useState<string | null>(null);

  // Email form states
  const [showAddEmailModal, setShowAddEmailModal] = React.useState(false);
  const [newEmailTitle, setNewEmailTitle] = React.useState('');
  const [selectedRoleId, setSelectedRoleId] = React.useState<number | ''>('');
  const [isSavingEmail, setIsSavingEmail] = React.useState(false);
  const [emailError, setEmailError] = React.useState<string | null>(null);

  // Edit Email states
  const [editingEmail, setEditingEmail] = React.useState<IEmailDetail | null>(null);
  const [editEmailTitle, setEditEmailTitle] = React.useState('');
  const [editRoleId, setEditRoleId] = React.useState<number | ''>('');
  const [isUpdatingEmail, setIsUpdatingEmail] = React.useState(false);

  // Delete role / email state
  const [deleteRoleId, setDeleteRoleId] = React.useState<number | null>(null);
  const [deleteEmailId, setDeleteEmailId] = React.useState<number | null>(null);
  const [isDeletingRoleEmail, setIsDeletingRoleEmail] = React.useState(false);

  // FAQ Configuration state
  const [faqs, setFaqs] = React.useState<IFAQ[]>([]);
  const [isLoadingFaqs, setIsLoadingFaqs] = React.useState(false);
  const [isSavingFaq, setIsSavingFaq] = React.useState(false);
  const [isDeletingFaq, setIsDeletingFaq] = React.useState(false);
  const [faqFormError, setFaqFormError] = React.useState<string | null>(null);

  // FAQ Checkbox configurations (Access Control)
  const [allowPublicArticles, setAllowPublicArticles] = React.useState(true);
  const [allowPrivateArticles, setAllowPrivateArticles] = React.useState(true);
  const [requireApprovalForNew, setRequireApprovalForNew] = React.useState(false);

  // FAQ Form states
  const [showAddFaqModal, setShowAddFaqModal] = React.useState(false);
  const [editingFaq, setEditingFaq] = React.useState<IFAQ | null>(null);
  const [faqQuestion, setFaqQuestion] = React.useState('');
  const [faqAnswer, setFaqAnswer] = React.useState('');
  const [faqCategory, setFaqCategory] = React.useState('Access');
  const [faqVisibility, setFaqVisibility] = React.useState<'Public' | 'Private'>('Public');
  const [faqStatus, setFaqStatus] = React.useState<'Active' | 'Inactive'>('Active');
  const [deleteFaqId, setDeleteFaqId] = React.useState<number | null>(null);

  // FAQ Search/Filter/Sort states
  const [searchFaqQuery, setSearchFaqQuery] = React.useState('');
  const [filterFaqCategory, setFilterFaqCategory] = React.useState('All');
  const [filterFaqVisibility, setFilterFaqVisibility] = React.useState('All');
  const [sortFaqOrder, setSortFaqOrder] = React.useState<'Newest' | 'Oldest' | 'Question A-Z' | 'Question Z-A'>('Newest');

  // Master Data Configuration states
  const [divisions, setDivisions] = React.useState<IMasterItem[]>([]);
  const [departments, setDepartments] = React.useState<IMasterItem[]>([]);
  const [businessUnits, setBusinessUnits] = React.useState<IMasterItem[]>([]);
  const [isLoadingMasterData, setIsLoadingMasterData] = React.useState(false);

  // Master data form/add states
  const [showAddMasterModal, setShowAddMasterModal] = React.useState(false);
  const [masterListType, setMasterListType] = React.useState<'Division' | 'Department' | 'Business Unit'>('Division');
  const [newMasterTitle, setNewMasterTitle] = React.useState('');
  const [isSavingMaster, setIsSavingMaster] = React.useState(false);
  const [masterFormError, setMasterFormError] = React.useState<string | null>(null);

  // Delete Master item states
  const [deleteMasterItem, setDeleteMasterItem] = React.useState<{ id: number; listType: 'Division' | 'Department' | 'Business Unit' } | null>(null);
  const [isDeletingMaster, setIsDeletingMaster] = React.useState(false);

  // Service Desk Agent Configuration states
  const [agents, setAgents] = React.useState<Array<{ Id: number; Email: string; DisplayName: string; IsActive: boolean }>>([]);
  const [isLoadingAgents, setIsLoadingAgents] = React.useState(false);
  const [showAddAgentModal, setShowAddAgentModal] = React.useState(false);
  const [newAgentEmail, setNewAgentEmail] = React.useState('');
  const [newAgentName, setNewAgentName] = React.useState('');
  const [isSavingAgent, setIsSavingAgent] = React.useState(false);
  const [agentFormError, setAgentFormError] = React.useState<string | null>(null);
  const [deleteAgentId, setDeleteAgentId] = React.useState<number | null>(null);
  const [isDeletingAgent, setIsDeletingAgent] = React.useState(false);

  // Currency Conversion state
  const [usdRate, setUsdRate] = React.useState<string>(() => String(CurrencyHelper.getUSDRate()));
  const [eurRate, setEurRate] = React.useState<string>(() => String(CurrencyHelper.getEURRate()));
  const [isSavingRates, setIsSavingRates] = React.useState(false);
  const [ratesError, setRatesError] = React.useState<string | null>(null);

  // GST Slab Configuration states
  const [gstSlabs, setGstSlabs] = React.useState<any[]>([]);
  const [isLoadingGst, setIsLoadingGst] = React.useState(false);
  const [showAddGstModal, setShowAddGstModal] = React.useState(false);
  const [newGstValue, setNewGstValue] = React.useState('');
  const [isSavingGst, setIsSavingGst] = React.useState(false);
  const [gstError, setGstError] = React.useState<string | null>(null);
  const [deleteGstId, setDeleteGstId] = React.useState<number | null>(null);
  const [isDeletingGst, setIsDeletingGst] = React.useState(false);

  const tabs = ['SLA Settings', 'Severity Levels', 'Purchase Material Configuration', 'Subcategories', 'FAQs', 'Role Configuration', 'Master Data Configuration', 'Service Desk Agent Configuration', 'Currency Conversion', 'GST Slab Configuration'];

  // Fetch Service Desk Agents
  const fetchAgents = React.useCallback(async (): Promise<void> => {
    setIsLoadingAgents(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getQueueAgents();
      setAgents(data);
    } catch (error) {
      console.error("Error loading queue agents:", error);
      setFetchError("Failed to load Service Desk Agents. Please verify that the 'Agent Assignment Queue' list exists.");
    } finally {
      setIsLoadingAgents(false);
    }
  }, [context]);

  // Fetch Master Data lists
  const fetchMasterData = React.useCallback(async (): Promise<void> => {
    setIsLoadingMasterData(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const [divData, depData, buData] = await Promise.all([
        spService.getMasterData('Division'),
        spService.getMasterData('Department'),
        spService.getMasterData('Business Unit')
      ]);
      setDivisions(divData);
      setDepartments(depData);
      setBusinessUnits(buData);
    } catch (error) {
      console.error("Error loading master data configurations:", error);
      setFetchError("Failed to load Division, Department, or Business Unit master data. Please verify that these SharePoint lists exist.");
    } finally {
      setIsLoadingMasterData(false);
    }
  }, [context]);

  // Fetch SLA details
  const fetchSlaDetails = React.useCallback(async (): Promise<void> => {
    setIsLoadingSla(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getSLADetails();
      setSlaDetails(data);
    } catch (error) {
      console.error("Error loading SLA Details:", error);
      setFetchError("Failed to load SLA Configuration details. Please verify that the 'SLA Details' SharePoint list exists.");
    } finally {
      setIsLoadingSla(false);
    }
  }, [context]);

  // Fetch Categories & Subcategories details
  const fetchCategoriesAndSubCategories = React.useCallback(async (): Promise<void> => {
    setIsLoadingCats(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const [cats, subs] = await Promise.all([
        spService.getCategories(),
        spService.getSubCategories()
      ]);
      setCategories(cats);
      setSubCategories(subs);
    } catch (error) {
      console.error("Error loading categories/subcategories:", error);
      setFetchError("Failed to load Categories or Subcategories details. Please verify that the 'Categories' and 'SubCategories' SharePoint lists exist.");
    } finally {
      setIsLoadingCats(false);
    }
  }, [context]);

  // Fetch Severity Levels
  const fetchSeverityLevels = React.useCallback(async (): Promise<void> => {
    setIsLoadingSeverity(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getSeverityLevels();
      setSeverityLevels(data);
    } catch (error) {
      console.error("Error loading Severity Levels:", error);
      setFetchError("Failed to load Severity Levels. Please verify that the 'Severity levels' SharePoint list exists.");
    } finally {
      setIsLoadingSeverity(false);
    }
  }, [context]);

  // Fetch Material Types
  const fetchMaterialTypes = React.useCallback(async (): Promise<void> => {
    setIsLoadingMaterial(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getMaterialTypes();
      setMaterialTypes(data);
    } catch (error) {
      console.error("Error loading Material Types:", error);
      setFetchError("Failed to load Material Types. Please verify that the 'Material Type' SharePoint list exists.");
    } finally {
      setIsLoadingMaterial(false);
    }
  }, [context]);

  // Fetch Roles & Emails details
  const fetchRolesAndEmails = React.useCallback(async (): Promise<void> => {
    setIsLoadingRoles(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const [rolesData, emailsData] = await Promise.all([
        spService.getRoleConfigurations(),
        spService.getEmailDetails()
      ]);
      setRolesConfig(rolesData);
      setEmailDetails(emailsData);
    } catch (error) {
      console.error("Error loading roles/emails configuration:", error);
      setFetchError("Failed to load Role Configurations or Email Details. Please verify that the 'Role Configuration' and 'Email Details' SharePoint lists exist.");
    } finally {
      setIsLoadingRoles(false);
    }
  }, [context]);

  // Fetch FAQs details
  const fetchFaqs = React.useCallback(async (): Promise<void> => {
    setIsLoadingFaqs(true);
    setFetchError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getFAQs();
      setFaqs(data);
    } catch (error) {
      console.error("Error loading FAQs:", error);
      setFetchError("Failed to load FAQs. Please verify that the 'FAQs' SharePoint list exists.");
    } finally {
      setIsLoadingFaqs(false);
    }
  }, [context]);

  // Save Currency Rates
  const handleSaveRates = async (): Promise<void> => {
    setRatesError(null);
    const usdVal = Number(usdRate);
    const eurVal = Number(eurRate);

    if (isNaN(usdVal) || usdVal <= 0) {
      setRatesError("Please enter a valid positive number for the USD conversion rate.");
      return;
    }
    if (isNaN(eurVal) || eurVal <= 0) {
      setRatesError("Please enter a valid positive number for the EUR conversion rate.");
      return;
    }

    setIsSavingRates(true);
    try {
      CurrencyHelper.setUSDRate(usdVal);
      CurrencyHelper.setEURRate(eurVal);
      
      const spService = new SPService(context);
      await spService.logUserAction(`Updated Currency Conversion Rates - USD: ${usdVal} INR, EUR: ${eurVal} INR`);
      
      alert("Currency conversion rates updated successfully!");
    } catch (error) {
      console.error("Error saving rates:", error);
      setRatesError("Failed to save currency conversion rates. Please try again.");
    } finally {
      setIsSavingRates(false);
    }
  };

  // Fetch GST Slabs
  const fetchGstSlabs = React.useCallback(async (): Promise<void> => {
    setIsLoadingGst(true);
    setGstError(null);
    try {
      const spService = new SPService(context);
      const data = await spService.getGstSlabs();
      setGstSlabs(data || []);
    } catch (error) {
      console.error("Error loading GST Slabs:", error);
      setGstError("Failed to load GST Slabs. Please verify that the 'GST_Slabs' SharePoint list exists.");
    } finally {
      setIsLoadingGst(false);
    }
  }, [context]);

  const handleAddGstSlab = async (): Promise<void> => {
    setGstError(null);
    if (!newGstValue.trim()) {
      setGstError("GST Slab value cannot be empty.");
      return;
    }
    const val = Number(newGstValue.trim());
    if (isNaN(val) || val < 0) {
      setGstError("GST Slab must be a valid non-negative number.");
      return;
    }
    setIsSavingGst(true);
    try {
      const spService = new SPService(context);
      await spService.addGstSlab(val);
      await spService.logUserAction(`Added GST Slab: ${val}%`);
      setShowAddGstModal(false);
      setNewGstValue('');
      await fetchGstSlabs();
    } catch (error) {
      console.error("Error adding GST slab:", error);
      setGstError("Failed to add GST slab. Please try again.");
    } finally {
      setIsSavingGst(false);
    }
  };

  const handleDeleteGstSlab = async (id: number): Promise<void> => {
    setGstError(null);
    setIsDeletingGst(true);
    try {
      const spService = new SPService(context);
      await spService.deleteGstSlab(id);
      await spService.logUserAction(`Deleted GST Slab ID: ${id}`);
      setDeleteGstId(null);
      await fetchGstSlabs();
    } catch (error) {
      console.error("Error deleting GST slab:", error);
      setGstError("Failed to delete GST slab. Please try again.");
    } finally {
      setIsDeletingGst(false);
    }
  };

  React.useEffect(() => {
    if (activeTab === 'SLA Settings' || activeTab === 'SLA Configuration') {
      fetchSlaDetails().catch(console.error);
      setViewState('list');
    } else if (activeTab === 'Subcategories') {
      fetchCategoriesAndSubCategories().catch(console.error);
    } else if (activeTab === 'Severity Levels') {
      fetchSeverityLevels().catch(console.error);
    } else if (activeTab === 'Purchase Material Configuration') {
      fetchMaterialTypes().catch(console.error);
    } else if (activeTab === 'Role Configuration') {
      fetchRolesAndEmails().catch(console.error);
    } else if (activeTab === 'FAQs') {
      fetchFaqs().catch(console.error);
    } else if (activeTab === 'Master Data Configuration') {
      fetchMasterData().catch(console.error);
    } else if (activeTab === 'Service Desk Agent Configuration') {
      fetchAgents().catch(console.error);
    } else if (activeTab === 'Currency Conversion') {
      setFetchError(null);
    } else if (activeTab === 'GST Slab Configuration') {
      setFetchError(null);
      fetchGstSlabs().catch(console.error);
    }
  }, [activeTab, fetchSlaDetails, fetchCategoriesAndSubCategories, fetchSeverityLevels, fetchMaterialTypes, fetchRolesAndEmails, fetchFaqs, fetchMasterData, fetchAgents, fetchGstSlabs]);

  // Purchase Material management operations
  const handleAddMaterialType = async (): Promise<void> => {
    setMatError(null);
    if (!newMatTitle.trim()) {
      setMatError("Material Type title cannot be empty.");
      return;
    }
    setIsSavingMat(true);
    try {
      const spService = new SPService(context);
      await spService.createMaterialType(newMatTitle.trim());
      spService.logUserAction(`Added Material Type: ${newMatTitle.trim()}`).catch(console.error);
      setShowAddMatModal(false);
      setNewMatTitle('');
      await fetchMaterialTypes();
    } catch (error) {
      console.error("Error adding material type:", error);
      setMatError("Failed to add material type. Please try again.");
    } finally {
      setIsSavingMat(false);
    }
  };

  const handleDeleteMaterialType = async (id: number): Promise<void> => {
    setIsDeletingMat(true);
    try {
      const spService = new SPService(context);
      const target = materialTypes.filter((m: IMaterialType) => m.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;
      await spService.deleteMaterialType(id);
      spService.logUserAction(`Deleted Material Type: ${title}`).catch(console.error);
      setDeleteMatId(null);
      await fetchMaterialTypes();
    } catch (error) {
      console.error("Error deleting material type:", error);
      alert("Failed to delete material type. Please try again.");
    } finally {
      setIsDeletingMat(false);
    }
  };

  // Severity Levels management operations
  const handleAddSeverityLevel = async (): Promise<void> => {
    setSevError(null);
    if (!newSevTitle.trim()) {
      setSevError("Severity title cannot be empty.");
      return;
    }
    setIsSavingSev(true);
    try {
      const spService = new SPService(context);
      await spService.createSeverityLevel(newSevTitle.trim());
      spService.logUserAction(`Added Severity Level: ${newSevTitle.trim()}`).catch(console.error);
      setShowAddSevModal(false);
      setNewSevTitle('');
      await fetchSeverityLevels();
    } catch (error) {
      console.error("Error adding severity level:", error);
      setSevError("Failed to add severity level. Please try again.");
    } finally {
      setIsSavingSev(false);
    }
  };

  const handleDeleteSeverityLevel = async (id: number): Promise<void> => {
    setIsDeletingSev(true);
    try {
      const spService = new SPService(context);
      const target = severityLevels.filter((s: any) => s.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;
      await spService.deleteSeverityLevel(id);
      spService.logUserAction(`Deleted Severity Level: ${title}`).catch(console.error);
      setDeleteSevId(null);
      await fetchSeverityLevels();
    } catch (error) {
      console.error("Error deleting severity level:", error);
      alert("Failed to delete severity level. Please try again.");
    } finally {
      setIsDeletingSev(false);
    }
  };

  // Categories management operations
  const handleAddCategory = async (): Promise<void> => {
    setCatError(null);
    if (!newCatTitle.trim()) {
      setCatError("Please enter a category title.");
      return;
    }
    setIsSavingCat(true);
    try {
      const spService = new SPService(context);
      await spService.createCategory(newCatTitle.trim());
      spService.logUserAction(`Created Category: ${newCatTitle.trim()}`).catch(console.error);
      setNewCatTitle('');
      setShowAddCatModal(false);
      await fetchCategoriesAndSubCategories();
    } catch (e) {
      console.error(e);
      setCatError("Failed to save category. Please try again.");
    } finally {
      setIsSavingCat(false);
    }
  };

  const handleDeleteCategory = async (id: number): Promise<void> => {
    setIsDeletingCatSub(true);
    try {
      const spService = new SPService(context);
      const target = categories.filter((c: any) => c.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;

      // 1. Find all child subcategories
      const childSubs = subCategories.filter(sub => sub.CategoryId === id);

      // 2. Delete all child subcategories first
      if (childSubs.length > 0) {
        await Promise.all(childSubs.map(sub => spService.deleteSubCategory(sub.Id)));
      }

      // 3. Delete the category itself
      await spService.deleteCategory(id);
      spService.logUserAction(`Deleted Category: ${title}`).catch(console.error);

      setDeleteCatId(null);
      await fetchCategoriesAndSubCategories();
    } catch (e) {
      console.error(e);
      alert("Failed to delete category and its subcategories: " + (e as Error).message);
    } finally {
      setIsDeletingCatSub(false);
    }
  };

  // Subcategories management operations
  const handleAddSubCategory = async (): Promise<void> => {
    setSubError(null);
    if (!newSubTitle.trim()) {
      setSubError("Please enter a subcategory title.");
      return;
    }
    if (!selectedCatId) {
      setSubError("Please select a parent category.");
      return;
    }
    setIsSavingSub(true);
    try {
      const spService = new SPService(context);
      await spService.createSubCategory(newSubTitle.trim(), selectedCatId);
      spService.logUserAction(`Created Subcategory: ${newSubTitle.trim()}`).catch(console.error);
      setNewSubTitle('');
      setSelectedCatId('');
      setShowAddSubModal(false);
      await fetchCategoriesAndSubCategories();
    } catch (e) {
      console.error(e);
      setSubError("Failed to save subcategory. Please try again.");
    } finally {
      setIsSavingSub(false);
    }
  };

  const handleEditSubClick = (sub: ISubCategory): void => {
    setEditingSub(sub);
    setEditSubTitle(sub.Title);
    setEditCatId(sub.CategoryId);
  };

  const handleUpdateSubCategory = async (): Promise<void> => {
    if (!editingSub) return;
    if (!editSubTitle.trim()) {
      alert("Please enter a subcategory title.");
      return;
    }
    if (!editCatId) {
      alert("Please select a parent category.");
      return;
    }
    setIsUpdatingSub(true);
    try {
      const spService = new SPService(context);
      await spService.updateSubCategory(editingSub.Id, editSubTitle.trim(), editCatId);
      spService.logUserAction(`Updated Subcategory from "${editingSub.Title}" to "${editSubTitle.trim()}"`).catch(console.error);
      setEditingSub(null);
      await fetchCategoriesAndSubCategories();
    } catch (e) {
      console.error(e);
      alert("Failed to update subcategory. Please try again.");
    } finally {
      setIsUpdatingSub(false);
    }
  };

  const handleDeleteSubCategory = async (id: number): Promise<void> => {
    setIsDeletingCatSub(true);
    try {
      const spService = new SPService(context);
      const target = subCategories.filter((s: any) => s.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;
      await spService.deleteSubCategory(id);
      spService.logUserAction(`Deleted Subcategory: ${title}`).catch(console.error);
      setDeleteSubId(null);
      await fetchCategoriesAndSubCategories();
    } catch (e) {
      console.error(e);
      alert("Failed to delete subcategory: " + (e as Error).message);
    } finally {
      setIsDeletingCatSub(false);
    }
  };

  // Roles management operations
  const handleAddRole = async (): Promise<void> => {
    setRoleFormError(null);
    if (!newRoleTitle.trim()) {
      setRoleFormError("Please enter a role name.");
      return;
    }
    setIsSavingRole(true);
    try {
      const spService = new SPService(context);
      await spService.createRoleConfiguration(newRoleTitle.trim());
      spService.logUserAction(`Created Role Configuration: ${newRoleTitle.trim()}`).catch(console.error);
      setNewRoleTitle('');
      setShowAddRoleModal(false);
      await fetchRolesAndEmails();
    } catch (e) {
      console.error(e);
      setRoleFormError("Failed to save role. Please try again.");
    } finally {
      setIsSavingRole(false);
    }
  };

  const handleDeleteRole = async (id: number): Promise<void> => {
    setIsDeletingRoleEmail(true);
    try {
      const spService = new SPService(context);
      const target = rolesConfig.filter((r: any) => r.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;

      const childEmails = emailDetails.filter(email => email.RoleId === id);
      if (childEmails.length > 0) {
        await Promise.all(childEmails.map(email => spService.deleteEmailDetail(email.Id)));
      }
      await spService.deleteRoleConfiguration(id);
      spService.logUserAction(`Deleted Role Configuration: ${title}`).catch(console.error);
      setDeleteRoleId(null);
      await fetchRolesAndEmails();
    } catch (e) {
      console.error(e);
      alert("Failed to delete role and its linked emails: " + (e as Error).message);
    } finally {
      setIsDeletingRoleEmail(false);
    }
  };

  // Emails management operations
  const handleAddEmail = async (): Promise<void> => {
    setEmailError(null);
    if (!newEmailTitle.trim()) {
      setEmailError("Please enter an email address.");
      return;
    }
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(newEmailTitle.trim())) {
      setEmailError("Please enter a valid email address.");
      return;
    }
    if (!selectedRoleId) {
      setEmailError("Please select a parent role.");
      return;
    }
    setIsSavingEmail(true);
    try {
      const spService = new SPService(context);
      await spService.createEmailDetail(newEmailTitle.trim(), selectedRoleId);
      spService.logUserAction(`Added Email config: ${newEmailTitle.trim()}`).catch(console.error);
      setNewEmailTitle('');
      setSelectedRoleId('');
      setShowAddEmailModal(false);
      await fetchRolesAndEmails();
    } catch (e) {
      console.error(e);
      setEmailError("Failed to save email. Please try again.");
    } finally {
      setIsSavingEmail(false);
    }
  };

  const handleEditEmailClick = (email: IEmailDetail): void => {
    setEditingEmail(email);
    setEditEmailTitle(email.Title);
    setEditRoleId(email.RoleId);
  };

  const handleUpdateEmail = async (): Promise<void> => {
    if (!editingEmail) return;
    if (!editEmailTitle.trim()) {
      alert("Please enter an email address.");
      return;
    }
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(editEmailTitle.trim())) {
      alert("Please enter a valid email address.");
      return;
    }
    if (!editRoleId) {
      alert("Please select a parent role.");
      return;
    }
    setIsUpdatingEmail(true);
    try {
      const spService = new SPService(context);
      await spService.updateEmailDetail(editingEmail.Id, editEmailTitle.trim(), editRoleId);
      spService.logUserAction(`Updated Email config from "${editingEmail.Title}" to "${editEmailTitle.trim()}"`).catch(console.error);
      setEditingEmail(null);
      await fetchRolesAndEmails();
    } catch (e) {
      console.error(e);
      alert("Failed to update email. Please try again.");
    } finally {
      setIsUpdatingEmail(false);
    }
  };

  const handleDeleteEmail = async (id: number): Promise<void> => {
    setIsDeletingRoleEmail(true);
    try {
      const spService = new SPService(context);
      const target = emailDetails.filter((e: any) => e.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;
      await spService.deleteEmailDetail(id);
      spService.logUserAction(`Deleted Email config: ${title}`).catch(console.error);
      setDeleteEmailId(null);
      await fetchRolesAndEmails();
    } catch (e) {
      console.error(e);
      alert("Failed to delete email: " + (e as Error).message);
    } finally {
      setIsDeletingRoleEmail(false);
    }
  };

  // FAQ memoized selector
  const filteredFaqs = React.useMemo(() => {
    let result = [...faqs];

    // Filter by Search Query
    if (searchFaqQuery.trim()) {
      const q = searchFaqQuery.trim().toLowerCase();
      result = result.filter(
        f =>
          (f.Title && f.Title.toLowerCase().indexOf(q) !== -1) ||
          (f.Answer && f.Answer.toLowerCase().indexOf(q) !== -1)
      );
    }

    // Filter by Category
    if (filterFaqCategory !== 'All') {
      result = result.filter(f => f.Category === filterFaqCategory);
    }

    // Filter by Visibility
    if (filterFaqVisibility !== 'All') {
      result = result.filter(f => f.Visibility === filterFaqVisibility);
    }

    // Sort Order
    if (sortFaqOrder === 'Newest') {
      result.sort((a, b) => b.Id - a.Id);
    } else if (sortFaqOrder === 'Oldest') {
      result.sort((a, b) => a.Id - b.Id);
    } else if (sortFaqOrder === 'Question A-Z') {
      result.sort((a, b) => a.Title.localeCompare(b.Title));
    } else if (sortFaqOrder === 'Question Z-A') {
      result.sort((a, b) => b.Title.localeCompare(a.Title));
    }

    return result;
  }, [faqs, searchFaqQuery, filterFaqCategory, filterFaqVisibility, sortFaqOrder]);

  // FAQ CRUD & Reorder operations
  const handleAddFaqClick = (): void => {
    setEditingFaq(null);
    setFaqQuestion('');
    setFaqAnswer('');
    setFaqCategory('Access');
    setFaqVisibility('Public');
    setFaqStatus('Active');
    setFaqFormError(null);
    setShowAddFaqModal(true);
  };

  const handleAddFaq = async (): Promise<void> => {
    setFaqFormError(null);
    if (!faqQuestion.trim()) {
      setFaqFormError("Please enter a question.");
      return;
    }
    if (!faqAnswer.trim()) {
      setFaqFormError("Please enter an answer.");
      return;
    }

    setIsSavingFaq(true);
    try {
      const spService = new SPService(context);
      // Determine the next order index
      const maxOrder = faqs.reduce((max, f) => (f.Order && f.Order > max ? f.Order : max), 0);
      const newOrder = maxOrder + 1;

      await spService.createFAQ({
        Title: faqQuestion.trim(),
        Answer: faqAnswer.trim(),
        Category: faqCategory,
        Visibility: faqVisibility,
        Status: faqStatus,
        Order: newOrder
      });
      spService.logUserAction(`Added FAQ: "${faqQuestion.trim()}"`).catch(console.error);

      setShowAddFaqModal(false);
      await fetchFaqs();
      alert("FAQ successfully created!");
    } catch (e) {
      console.error(e);
      setFaqFormError("Failed to save FAQ: " + (e as Error).message);
    } finally {
      setIsSavingFaq(false);
    }
  };

  const handleEditFaqClick = (faq: IFAQ): void => {
    setEditingFaq(faq);
    setFaqQuestion(faq.Title);
    setFaqAnswer(faq.Answer);
    setFaqCategory(faq.Category || 'Access');
    setFaqVisibility((faq.Visibility as 'Public' | 'Private') || 'Public');
    setFaqStatus((faq.Status as 'Active' | 'Inactive') || 'Active');
    setFaqFormError(null);
    setShowAddFaqModal(true);
  };

  const handleUpdateFaq = async (): Promise<void> => {
    if (!editingFaq) return;
    setFaqFormError(null);
    if (!faqQuestion.trim()) {
      setFaqFormError("Please enter a question.");
      return;
    }
    if (!faqAnswer.trim()) {
      setFaqFormError("Please enter an answer.");
      return;
    }

    setIsSavingFaq(true);
    try {
      const spService = new SPService(context);
      await spService.updateFAQ(editingFaq.Id, {
        Title: faqQuestion.trim(),
        Answer: faqAnswer.trim(),
        Category: faqCategory,
        Visibility: faqVisibility,
        Status: faqStatus
      });
      spService.logUserAction(`Updated FAQ: "${faqQuestion.trim()}"`).catch(console.error);

      setShowAddFaqModal(false);
      setEditingFaq(null);
      await fetchFaqs();
      alert("FAQ successfully updated!");
    } catch (e) {
      console.error(e);
      setFaqFormError("Failed to update FAQ: " + (e as Error).message);
    } finally {
      setIsSavingFaq(false);
    }
  };

  const handleDeleteFaq = async (id: number): Promise<void> => {
    setIsDeletingFaq(true);
    try {
      const spService = new SPService(context);
      const target = faqs.filter((f: any) => f.Id === id)[0];
      const title = target ? target.Title : `ID ${id}`;
      await spService.deleteFAQ(id);
      spService.logUserAction(`Deleted FAQ: "${title}"`).catch(console.error);
      setDeleteFaqId(null);
      await fetchFaqs();
      alert("FAQ successfully deleted!");
    } catch (e) {
      console.error(e);
      alert("Failed to delete FAQ: " + (e as Error).message);
    } finally {
      setIsDeletingFaq(false);
    }
  };

  const handleMoveFaq = async (index: number, direction: 'up' | 'down'): Promise<void> => {
    const targetIndex = direction === 'up' ? index - 1 : index + 1;
    if (targetIndex < 0 || targetIndex >= filteredFaqs.length) return;

    const currentFaq = filteredFaqs[index];
    const targetFaq = filteredFaqs[targetIndex];

    const currentOrder = currentFaq.Order || 0;
    const targetOrder = targetFaq.Order || 0;

    try {
      const spService = new SPService(context);
      // Swap order values in SharePoint
      await Promise.all([
        spService.updateFAQ(currentFaq.Id, { Order: targetOrder }),
        spService.updateFAQ(targetFaq.Id, { Order: currentOrder })
      ]);
      spService.logUserAction(`Reordered FAQs: moved "${currentFaq.Title}" ${direction}`).catch(console.error);
      await fetchFaqs();
    } catch (e) {
      console.error("Failed to reorder FAQs:", e);
      // Optimistic fallback for frontend presentation
      const updatedFaqs = [...faqs];
      const f1 = updatedFaqs.filter((f: IFAQ) => f.Id === currentFaq.Id)[0];
      const f2 = updatedFaqs.filter((f: IFAQ) => f.Id === targetFaq.Id)[0];
      if (f1 && f2) {
        f1.Order = targetOrder;
        f2.Order = currentOrder;
        setFaqs(updatedFaqs);
      }
    }
  };

  const resetForm = (): void => {
    setEditingItem(null);
    setPriority('');
    setDescription('');
    setResponseTime('');
    setResolutionTime('');
    setFormError(null);
    setViewState('list');
  };

  const handleEdit = (item: ISLADetail): void => {
    setEditingItem(item);
    setPriority(item.Priority);
    setDescription(item.Description);
    setResponseTime(item.ResponseTime);
    setResolutionTime(item.ResolutionTime);
    setFormError(null);
    setViewState('edit');
  };

  const handleSaveSla = async (): Promise<void> => {
    setFormError(null);
    const finalPriority = priority.trim();

    if (!finalPriority) {
      setFormError("Please enter a priority.");
      return;
    }
    if (!description.trim()) {
      setFormError("Please enter a description.");
      return;
    }
    if (!responseTime.trim()) {
      setFormError("Please enter response time.");
      return;
    }
    if (!resolutionTime.trim()) {
      setFormError("Please enter resolution time.");
      return;
    }

    setIsSaving(true);
    try {
      const spService = new SPService(context);
      const payload = {
        Priority: finalPriority,
        Description: description.trim(),
        ResponseTime: responseTime.trim(),
        ResolutionTime: resolutionTime.trim()
      };

      if (viewState === 'edit' && editingItem) {
        await spService.updateSLADetail(editingItem.Id, payload);
        spService.logUserAction(`Updated SLA Detail for Priority: "${finalPriority}"`).catch(console.error);
      } else {
        await spService.createSLADetail(payload);
        spService.logUserAction(`Created SLA Detail for Priority: "${finalPriority}"`).catch(console.error);
      }

      resetForm();
      await fetchSlaDetails();
      alert(`SLA Detail successfully ${viewState === 'edit' ? 'updated' : 'created'}!`);
    } catch (error) {
      console.error("Error saving SLA Detail:", error);
      setFormError((error as Error).message || "An error occurred while saving the SLA detail.");
    } finally {
      setIsSaving(false);
    }
  };

  const handleDeleteClick = (id: number): void => {
    setDeleteConfirmId(id);
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteConfirmId) return;
    setIsDeleting(true);
    try {
      const spService = new SPService(context);
      const target = slaDetails.filter((s: any) => s.Id === deleteConfirmId)[0];
      const priorityTitle = target ? target.Priority : `ID ${deleteConfirmId}`;
      await spService.deleteSLADetail(deleteConfirmId);
      spService.logUserAction(`Deleted SLA Detail for Priority: "${priorityTitle}"`).catch(console.error);
      setDeleteConfirmId(null);
      await fetchSlaDetails();
      alert("SLA Detail successfully removed!");
    } catch (error) {
      console.error("Error deleting SLA Detail:", error);
      alert("Failed to delete SLA Detail: " + ((error as Error).message || ""));
    } finally {
      setIsDeleting(false);
    }
  };

  const handleAddMasterData = async (): Promise<void> => {
    setMasterFormError(null);
    if (!newMasterTitle.trim()) {
      setMasterFormError(`Please enter a title for the ${masterListType}.`);
      return;
    }
    setIsSavingMaster(true);
    try {
      const spService = new SPService(context);
      await spService.addMasterData(masterListType, newMasterTitle.trim());
      spService.logUserAction(`Added Master Data (${masterListType}): ${newMasterTitle.trim()}`).catch(console.error);
      setNewMasterTitle('');
      setShowAddMasterModal(false);
      await fetchMasterData();
      alert(`${masterListType} successfully added!`);
    } catch (e) {
      console.error(e);
      setMasterFormError(`Failed to save ${masterListType}. Please verify that the list exists.`);
    } finally {
      setIsSavingMaster(false);
    }
  };

  const handleDeleteMasterData = async (id: number, listType: 'Division' | 'Department' | 'Business Unit'): Promise<void> => {
    setIsDeletingMaster(true);
    try {
      const spService = new SPService(context);
      let title = `ID ${id}`;
      if (listType === 'Division') {
        const item = divisions.filter((d: any) => d.Id === id)[0];
        if (item) title = item.Title;
      } else if (listType === 'Department') {
        const item = departments.filter((d: any) => d.Id === id)[0];
        if (item) title = item.Title;
      } else if (listType === 'Business Unit') {
        const item = businessUnits.filter((b: any) => b.Id === id)[0];
        if (item) title = item.Title;
      }

      await spService.deleteMasterData(listType, id);
      spService.logUserAction(`Deleted Master Data (${listType}): ${title}`).catch(console.error);
      setDeleteMasterItem(null);
      await fetchMasterData();
      alert(`${listType} entry successfully removed!`);
    } catch (e) {
      console.error(e);
      alert(`Failed to delete ${listType}: ` + (e as Error).message);
    } finally {
      setIsDeletingMaster(false);
    }
  };

  const handleAddAgent = async (): Promise<void> => {
    setAgentFormError(null);
    if (!newAgentEmail.trim() || !newAgentName.trim()) {
      setAgentFormError("Please enter both agent name and email address.");
      return;
    }
    setIsSavingAgent(true);
    try {
      const spService = new SPService(context);
      await spService.addQueueAgent(newAgentEmail.trim(), newAgentName.trim());
      spService.logUserAction(`Added Service Desk Agent: ${newAgentName.trim()} (${newAgentEmail.trim()})`).catch(console.error);
      setNewAgentName('');
      setNewAgentEmail('');
      setShowAddAgentModal(false);
      await fetchAgents();
      alert("Agent successfully added to queue!");
    } catch (e) {
      console.error(e);
      setAgentFormError("Failed to add agent. Please verify email and that the list exists.");
    } finally {
      setIsSavingAgent(false);
    }
  };

  const handleDeleteAgent = async (id: number): Promise<void> => {
    setIsDeletingAgent(true);
    try {
      const spService = new SPService(context);
      const target = agents.filter((a: any) => a.Id === id)[0];
      const name = target ? target.DisplayName || target.Email : `ID ${id}`;
      await spService.deleteQueueAgent(id);
      spService.logUserAction(`Deleted Service Desk Agent: ${name}`).catch(console.error);
      setDeleteAgentId(null);
      await fetchAgents();
      alert("Agent successfully removed!");
    } catch (e) {
      console.error(e);
      alert("Failed to delete agent: " + (e as Error).message);
    } finally {
      setIsDeletingAgent(false);
    }
  };

  const getPriorityBadgeClass = (priority: string): string => {
    let badgeClass = styles.badge;
    const p = priority ? priority.toLowerCase() : '';
    if (p.indexOf('critical') !== -1 || p.indexOf('high') !== -1) {
      badgeClass += ` ${styles.badgeHigh}`;
    } else if (p.indexOf('medium') !== -1) {
      badgeClass += ` ${styles.badgeMedium}`;
    } else {
      badgeClass += ` ${styles.badgeLow}`;
    }
    return badgeClass;
  };

  const renderSLAForm = (): React.ReactElement => {
    const isEdit = viewState === 'edit';
    return (
      <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '20px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a' }}>{isEdit ? '✏️ Edit SLA Detail' : '➕ Add New SLA Detail'}</h3>
          <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={resetForm}>Cancel</button>
        </div>

        {formError && (
          <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '14px', fontWeight: 500 }}>
            ⚠️ {formError}
          </div>
        )}

        <div className={styles.formGroup} style={{ width: '100%' }}>
          <label>Priority *</label>
          <input
            type="text"
            className={styles.input}
            placeholder="e.g. Critical, High, L1, etc."
            value={priority}
            onChange={(e) => setPriority(e.target.value)}
          />
        </div>

        <div className={styles.formGroup} style={{ width: '100%' }}>
          <label>Description *</label>
          <textarea
            className={styles.input}
            rows={4}
            placeholder="Describe the target SLA conditions..."
            value={description}
            onChange={(e) => setDescription(e.target.value)}
          />
        </div>

        <div style={{ display: 'flex', gap: '20px', width: '100%' }}>
          <div className={styles.formGroup} style={{ flex: 1 }}>
            <label>Response Time (in Minutes) *</label>
            <input
              type="text"
              className={styles.input}
              placeholder="e.g. 15"
              value={responseTime}
              onChange={(e) => setResponseTime(e.target.value)}
            />
          </div>
          <div className={styles.formGroup} style={{ flex: 1 }}>
            <label>Resolution Time (in Minutes) *</label>
            <input
              type="text"
              className={styles.input}
              placeholder="e.g. 240"
              value={resolutionTime}
              onChange={(e) => setResolutionTime(e.target.value)}
            />
          </div>
        </div>

        <div style={{ marginTop: '10px' }}>
          <button
            className={styles.button}
            onClick={handleSaveSla}
            disabled={isSaving}
          >
            {isSaving ? 'Saving...' : 'Save SLA Detail'}
          </button>
        </div>
      </div>
    );
  };

  return (
    <div>
      <h1 className={styles.pageHeader}>System Configuration</h1>

      <div style={{ display: 'flex', borderBottom: '1px solid #ccc', marginBottom: '20px' }}>
        {tabs.map(tab => (
          <div
            key={tab}
            style={{
              padding: '10px 20px',
              cursor: 'pointer',
              borderBottom: activeTab === tab ? '3px solid #2563eb' : 'none',
              fontWeight: activeTab === tab ? 'bold' : 'normal',
              color: activeTab === tab ? '#2563eb' : '#666'
            }}
            onClick={() => setActiveTab(tab)}
          >
            {tab}
          </div>
        ))}
      </div>

      <div className={styles.card} style={{ alignItems: 'flex-start', textAlign: 'left', padding: '24px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', width: '100%', marginBottom: '20px', alignItems: 'center', flexWrap: 'wrap', gap: '16px' }}>
          <h2 style={{ margin: 0, fontSize: '20px', fontWeight: 700 }}>{activeTab}</h2>
          {(activeTab === 'SLA Settings' || activeTab === 'SLA Configuration') && viewState === 'list' && !fetchError && (
            <button className={styles.button} style={{ whiteSpace: 'nowrap' }} onClick={() => setViewState('add')}>+ Add New</button>
          )}
          {activeTab === 'Subcategories' && !fetchError && (
            <div style={{ display: 'flex', gap: '12px', flexShrink: 0 }}>
              <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a', whiteSpace: 'nowrap' }} onClick={() => setShowAddCatModal(true)}>+ Add Category</button>
              <button className={styles.button} style={{ whiteSpace: 'nowrap' }} onClick={() => setShowAddSubModal(true)}>+ Add Subcategory</button>
            </div>
          )}
          {activeTab === 'Role Configuration' && !fetchError && (
            <div style={{ display: 'flex', gap: '12px', flexShrink: 0 }}>
              <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a', whiteSpace: 'nowrap' }} onClick={() => setShowAddRoleModal(true)}>+ Add Role</button>
              <button className={styles.button} style={{ whiteSpace: 'nowrap' }} onClick={() => setShowAddEmailModal(true)}>+ Add Email ID</button>
            </div>
          )}
        </div>

        {/* Delete Confirmation Modal Overlay */}
        {deleteConfirmId && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.4)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 1000
          }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0' }}>⚠️ Delete SLA Detail</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569' }}>Are you sure you want to remove this SLA configuration? This action cannot be undone.</p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteConfirmId(null)} disabled={isDeleting}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={confirmDelete} disabled={isDeleting}>
                  {isDeleting ? 'Removing...' : 'Confirm Remove'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* SLA Configuration Implementation */}
        {(activeTab === 'SLA Settings' || activeTab === 'SLA Configuration') && (
          <div style={{ width: '100%' }}>
            {viewState === 'list' ? (
              <>
                {isLoadingSla ? (
                  <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                    <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                    <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading SLA Details...</p>
                  </div>
                ) : fetchError ? (
                  <div style={{ padding: '20px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c' }}>
                    <h4 style={{ marginTop: 0, marginBottom: '8px' }}>⚠️ Error Loading Details</h4>
                    <p style={{ margin: 0, fontSize: '14px' }}>{fetchError}</p>
                    <button className={styles.button} style={{ marginTop: '15px' }} onClick={fetchSlaDetails}>Retry</button>
                  </div>
                ) : slaDetails.length === 0 ? (
                  <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', width: '100%' }}>
                    <p style={{ color: '#64748b', fontSize: '15px', margin: '0 0 15px 0' }}>No SLA Details configured yet.</p>
                    <button className={styles.button} onClick={() => setViewState('add')}>+ Add First SLA Detail</button>
                  </div>
                ) : (
                  <div className={styles.tableContainer} style={{ width: '100%', overflowX: 'auto' }}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th style={{ width: '150px' }}>Priority</th>
                          <th>Description</th>
                          <th style={{ width: '150px' }}>Response Time</th>
                          <th style={{ width: '150px' }}>Resolution Time</th>
                          <th style={{ width: '120px', textAlign: 'center' }}>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {slaDetails.map(item => (
                          <tr key={item.Id}>
                            <td>
                              <span className={getPriorityBadgeClass(item.Priority)}>{item.Priority}</span>
                            </td>
                            <td style={{ whiteSpace: 'pre-wrap' }}>{item.Description}</td>
                            <td>{formatMinutes(item.ResponseTime)}</td>
                            <td>{formatMinutes(item.ResolutionTime)}</td>
                            <td style={{ textAlign: 'center' }}>
                              <button
                                className={styles.actionLink}
                                style={{ marginRight: '12px', fontSize: '14px' }}
                                onClick={() => handleEdit(item)}
                              >
                                Edit
                              </button>
                              <button
                                className={styles.actionLink}
                                style={{ color: '#ef4444', fontSize: '14px' }}
                                onClick={() => handleDeleteClick(item.Id)}
                              >
                                Remove
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </>
            ) : (
              renderSLAForm()
            )}
          </div>
        )}

        {/* Subcategories Configuration Implementation */}
        {activeTab === 'Subcategories' && (
          <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            {isLoadingCats ? (
              <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading Categories & Subcategories...</p>
              </div>
            ) : fetchError ? (
              <div style={{ padding: '20px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c' }}>
                <h4 style={{ marginTop: 0, marginBottom: '8px' }}>⚠️ Error Loading Details</h4>
                <p style={{ margin: 0, fontSize: '14px' }}>{fetchError}</p>
                <button className={styles.button} style={{ marginTop: '15px' }} onClick={fetchCategoriesAndSubCategories}>Retry</button>
              </div>
            ) : categories.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', width: '100%' }}>
                <p style={{ color: '#64748b', fontSize: '15px', margin: '0 0 15px 0' }}>No Categories configured yet.</p>
                <button className={styles.button} onClick={() => setShowAddCatModal(true)}>+ Add First Category</button>
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '24px', width: '100%' }}>
                {categories.map(cat => {
                  const subs = subCategories.filter(s => s.CategoryId === cat.Id);
                  return (
                    <div key={cat.Id} className={styles.card} style={{ width: '100%', padding: '20px', boxSizing: 'border-box' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '10px', marginBottom: '16px' }}>
                        <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>{cat.Title}</h3>
                        <button
                          className={styles.actionLink}
                          style={{ color: '#ef4444', fontSize: '14px', cursor: 'pointer', border: 'none', background: 'none' }}
                          onClick={() => setDeleteCatId(cat.Id)}
                        >
                          🗑️ Delete Category
                        </button>
                      </div>

                      {subs.length === 0 ? (
                        <p style={{ color: '#64748b', fontSize: '14px', fontStyle: 'italic', margin: '8px 0' }}>No subcategories in this category.</p>
                      ) : (
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', width: '100%' }}>
                          {subs.map(sub => (
                            <div
                              key={sub.Id}
                              style={{
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                padding: '12px 16px',
                                backgroundColor: '#f8fafc',
                                border: '2px solid #0f172a',
                                borderRadius: '8px',
                                boxShadow: '2px 2px 0px #0f172a'
                              }}
                            >
                              <span style={{ fontSize: '14px', fontWeight: 600, color: '#334155' }}>{sub.Title}</span>
                              <div style={{ display: 'flex', gap: '10px' }}>
                                <button
                                  className={styles.actionLink}
                                  style={{ fontSize: '13px' }}
                                  onClick={() => handleEditSubClick(sub)}
                                >
                                  Edit
                                </button>
                                <button
                                  className={styles.actionLink}
                                  style={{ color: '#ef4444', fontSize: '13px' }}
                                  onClick={() => setDeleteSubId(sub.Id)}
                                >
                                  Delete
                                </button>
                              </div>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {/* Role Configuration Implementation */}
        {activeTab === 'Role Configuration' && (
          <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            {isLoadingRoles ? (
              <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading Roles & Email Details...</p>
              </div>
            ) : fetchError ? (
              <div style={{ padding: '20px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c' }}>
                <h4 style={{ marginTop: 0, marginBottom: '8px' }}>⚠️ Error Loading Details</h4>
                <p style={{ margin: 0, fontSize: '14px' }}>{fetchError}</p>
                <button className={styles.button} style={{ marginTop: '15px' }} onClick={fetchRolesAndEmails}>Retry</button>
              </div>
            ) : rolesConfig.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', width: '100%' }}>
                <p style={{ color: '#64748b', fontSize: '15px', margin: '0 0 15px 0' }}>No Roles configured yet.</p>
                <button className={styles.button} onClick={() => setShowAddRoleModal(true)}>+ Add First Role</button>
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '24px', width: '100%' }}>
                {rolesConfig.map(role => {
                  const emails = emailDetails.filter(e => e.RoleId === role.Id);
                  return (
                    <div key={role.Id} className={styles.card} style={{ width: '100%', padding: '20px', boxSizing: 'border-box' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '10px', marginBottom: '16px' }}>
                        <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>{role.Title}</h3>
                        <button
                          className={styles.actionLink}
                          style={{ color: '#ef4444', fontSize: '14px', cursor: 'pointer', border: 'none', background: 'none' }}
                          onClick={() => setDeleteRoleId(role.Id)}
                        >
                          🗑️ Delete Role
                        </button>
                      </div>

                      {emails.length === 0 ? (
                        <p style={{ color: '#64748b', fontSize: '14px', fontStyle: 'italic', margin: '8px 0' }}>No emails configured for this role.</p>
                      ) : (
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', width: '100%' }}>
                          {emails.map(email => (
                            <div
                              key={email.Id}
                              style={{
                                display: 'flex',
                                justifyContent: 'space-between',
                                alignItems: 'center',
                                padding: '12px 16px',
                                backgroundColor: '#f8fafc',
                                border: '2px solid #0f172a',
                                borderRadius: '8px',
                                boxShadow: '2px 2px 0px #0f172a'
                              }}
                            >
                              <span style={{ fontSize: '14px', fontWeight: 600, color: '#334155', wordBreak: 'break-all', paddingRight: '8px' }}>{email.Title}</span>
                              <div style={{ display: 'flex', gap: '10px', flexShrink: 0 }}>
                                <button
                                  className={styles.actionLink}
                                  style={{ fontSize: '13px' }}
                                  onClick={() => handleEditEmailClick(email)}
                                >
                                  Edit
                                </button>
                                <button
                                  className={styles.actionLink}
                                  style={{ color: '#ef4444', fontSize: '13px' }}
                                  onClick={() => setDeleteEmailId(email.Id)}
                                >
                                  Delete
                                </button>
                              </div>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {/* Severity Levels Implementation */}
        {activeTab === 'Severity Levels' && (
          <div style={{ width: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '20px' }}>
              <button
                className={styles.button}
                onClick={() => setShowAddSevModal(true)}
              >
                + Add Severity Level
              </button>
            </div>

            {isLoadingSeverity ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b' }}>
                <div style={{ margin: '0 auto 15px auto', width: '32px', height: '32px', border: '3px solid #e2e8f0', borderTopColor: '#0f172a', borderRadius: '50%', animation: 'spin 0.8s linear infinite' }}></div>
                Loading Severity Levels...
              </div>
            ) : severityLevels.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b', backgroundColor: '#f8fafc', borderRadius: '12px', border: '2px dashed #cbd5e1' }}>
                No severity levels defined. Click "+ Add Severity Level" to create one.
              </div>
            ) : (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '20px' }}>
                {severityLevels.map(sev => (
                  <div
                    key={sev.Id}
                    className={styles.card}
                    style={{
                      backgroundColor: '#ffffff',
                      border: '2.5px solid #0f172a',
                      borderRadius: '12px',
                      boxShadow: '4px 4px 0px #0f172a',
                      padding: '16px',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center'
                    }}
                  >
                    <span style={{ fontSize: '15px', fontWeight: 600, color: '#0f172a' }}>{sev.Title}</span>
                    <button
                      className={styles.actionLink}
                      style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer', fontWeight: 600 }}
                      onClick={() => setDeleteSevId(sev.Id)}
                    >
                      Delete
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Purchase Material Configuration Implementation */}
        {activeTab === 'Purchase Material Configuration' && (
          <div style={{ width: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '20px' }}>
              <button
                className={styles.button}
                onClick={() => setShowAddMatModal(true)}
              >
                + Add Material Type
              </button>
            </div>

            {isLoadingMaterial ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b' }}>
                <div style={{ margin: '0 auto 15px auto', width: '32px', height: '32px', border: '3px solid #e2e8f0', borderTopColor: '#0f172a', borderRadius: '50%', animation: 'spin 0.8s linear infinite' }} />
                Loading Material Types...
              </div>
            ) : materialTypes.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b', backgroundColor: '#f8fafc', borderRadius: '12px', border: '2px dashed #cbd5e1' }}>
                No material types defined. Click &quot;+ Add Material Type&quot; to create one.
              </div>
            ) : (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '20px' }}>
                {materialTypes.map(mat => (
                  <div
                    key={mat.Id}
                    className={styles.card}
                    style={{
                      backgroundColor: '#ffffff',
                      border: '2.5px solid #0f172a',
                      borderRadius: '12px',
                      boxShadow: '4px 4px 0px #0f172a',
                      padding: '16px',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center'
                    }}
                  >
                    <span style={{ fontSize: '15px', fontWeight: 600, color: '#0f172a' }}>{mat.Title}</span>
                    <button
                      className={styles.actionLink}
                      style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer', fontWeight: 600 }}
                      onClick={() => setDeleteMatId(mat.Id)}
                    >
                      Delete
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* FAQs Implementation */}
        {activeTab === 'FAQs' && (
          <div style={{ width: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px', flexWrap: 'wrap', gap: '12px', width: '100%' }}>
              <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>FAQs Access Control</h3>
              <button className={styles.button} onClick={handleAddFaqClick}>+ Add Article</button>
            </div>

            {/* Visibility Settings Box */}
            <div style={{ padding: '20px', border: '2px solid #0f172a', borderRadius: '12px', boxShadow: '4px 4px 0px #0f172a', backgroundColor: '#f8fafc', marginBottom: '24px', width: '100%', boxSizing: 'border-box' }}>
              <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 700, color: '#0f172a', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Visibility Settings</h4>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                <label style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '14px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input type="checkbox" checked={allowPublicArticles} onChange={(e) => setAllowPublicArticles(e.target.checked)} style={{ width: '16px', height: '16px', cursor: 'pointer' }} />
                  Allow public articles (visible to all users)
                </label>
                <label style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '14px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input type="checkbox" checked={allowPrivateArticles} onChange={(e) => setAllowPrivateArticles(e.target.checked)} style={{ width: '16px', height: '16px', cursor: 'pointer' }} />
                  Allow private articles (Agent & Admin only)
                </label>
                <label style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '14px', fontWeight: 600, color: '#334155', cursor: 'pointer' }}>
                  <input type="checkbox" checked={requireApprovalForNew} onChange={(e) => setRequireApprovalForNew(e.target.checked)} style={{ width: '16px', height: '16px', cursor: 'pointer' }} />
                  Require approval for new articles
                </label>
              </div>
            </div>

            {/* Search and Filters Bar */}
            <div style={{ display: 'flex', gap: '12px', marginBottom: '20px', flexWrap: 'wrap', alignItems: 'center', width: '100%' }}>
              <input
                type="text"
                className={styles.input}
                placeholder="Search FAQs..."
                value={searchFaqQuery}
                onChange={(e) => setSearchFaqQuery(e.target.value)}
                style={{ flex: 1, minWidth: '200px', marginBottom: 0 }}
              />
              <select
                className={styles.input}
                value={filterFaqCategory}
                onChange={(e) => setFilterFaqCategory(e.target.value)}
                style={{ width: '180px', marginBottom: 0 }}
              >
                <option value="All">All Categories</option>
                <option value="Access">Access</option>
                <option value="Network">Network</option>
                <option value="Security">Security</option>
              </select>
              <select
                className={styles.input}
                value={filterFaqVisibility}
                onChange={(e) => setFilterFaqVisibility(e.target.value)}
                style={{ width: '150px', marginBottom: 0 }}
              >
                <option value="All">All Visibilities</option>
                <option value="Public">Public</option>
                <option value="Private">Private</option>
              </select>
              <select
                className={styles.input}
                value={sortFaqOrder}
                onChange={(e) => setSortFaqOrder(e.target.value as any)}
                style={{ width: '150px', marginBottom: 0 }}
              >
                <option value="Newest">Newest First</option>
                <option value="Oldest">Oldest First</option>
                <option value="Question A-Z">Question A-Z</option>
                <option value="Question Z-A">Question Z-A</option>
              </select>
            </div>

            {isLoadingFaqs ? (
              <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading FAQs...</p>
              </div>
            ) : filteredFaqs.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', width: '100%' }}>
                <p style={{ color: '#64748b', fontSize: '15px', margin: '0 0 15px 0' }}>No articles found.</p>
                <button className={styles.button} onClick={handleAddFaqClick}>+ Add FAQ Article</button>
              </div>
            ) : (
              <div className={styles.tableContainer} style={{ width: '100%', overflowX: 'auto' }}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>Article Title</th>
                      <th style={{ width: '150px' }}>Category</th>
                      <th style={{ width: '120px' }}>Visibility</th>
                      <th style={{ width: '120px' }}>Status</th>
                      <th style={{ width: '100px', textAlign: 'center' }}>Reorder</th>
                      <th style={{ width: '120px', textAlign: 'center' }}>Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredFaqs.map((faq, idx) => (
                      <tr key={faq.Id}>
                        <td style={{ fontWeight: 600, color: '#1e293b' }}>
                          <div>{faq.Title}</div>
                          <div style={{ fontSize: '12px', fontWeight: 400, color: '#64748b', marginTop: '4px', whiteSpace: 'pre-wrap', maxHeight: '60px', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                            {faq.Answer}
                          </div>
                        </td>
                        <td>{faq.Category}</td>
                        <td>
                          <span
                            className={styles.badge}
                            style={{
                              backgroundColor: faq.Visibility === 'Public' ? '#dcfce7' : '#fee2e2',
                              color: faq.Visibility === 'Public' ? '#15803d' : '#b91c1c',
                              fontWeight: 600
                            }}
                          >
                            {faq.Visibility}
                          </span>
                        </td>
                        <td>
                          <span
                            className={styles.badge}
                            style={{
                              backgroundColor: faq.Status === 'Active' || faq.Status === 'Published' ? '#dbeafe' : '#f1f5f9',
                              color: faq.Status === 'Active' || faq.Status === 'Published' ? '#1d4ed8' : '#475569',
                              fontWeight: 600
                            }}
                          >
                            {faq.Status === 'Active' || faq.Status === 'Published' ? 'Published' : 'Draft'}
                          </span>
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <div style={{ display: 'flex', gap: '4px', justifyContent: 'center' }}>
                            <button
                              className={styles.actionLink}
                              style={{
                                padding: '4px 6px',
                                border: '1.5px solid #0f172a',
                                borderRadius: '4px',
                                backgroundColor: idx === 0 ? '#f1f5f9' : '#fff',
                                color: idx === 0 ? '#94a3b8' : '#0f172a',
                                cursor: idx === 0 ? 'not-allowed' : 'pointer',
                                fontSize: '11px',
                                textDecoration: 'none'
                              }}
                              disabled={idx === 0}
                              onClick={() => handleMoveFaq(idx, 'up')}
                            >
                              ▲
                            </button>
                            <button
                              className={styles.actionLink}
                              style={{
                                padding: '4px 6px',
                                border: '1.5px solid #0f172a',
                                borderRadius: '4px',
                                backgroundColor: idx === filteredFaqs.length - 1 ? '#f1f5f9' : '#fff',
                                color: idx === filteredFaqs.length - 1 ? '#94a3b8' : '#0f172a',
                                cursor: idx === filteredFaqs.length - 1 ? 'not-allowed' : 'pointer',
                                fontSize: '11px',
                                textDecoration: 'none'
                              }}
                              disabled={idx === filteredFaqs.length - 1}
                              onClick={() => handleMoveFaq(idx, 'down')}
                            >
                              ▼
                            </button>
                          </div>
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <button
                            className={styles.actionLink}
                            style={{ marginRight: '12px', fontSize: '14px', fontWeight: 600 }}
                            onClick={() => handleEditFaqClick(faq)}
                          >
                            Edit
                          </button>
                          <button
                            className={styles.actionLink}
                            style={{ color: '#ef4444', fontSize: '14px', fontWeight: 600 }}
                            onClick={() => setDeleteFaqId(faq.Id)}
                          >
                            Delete
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {activeTab === 'Master Data Configuration' && (
          <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            {isLoadingMasterData ? (
              <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading Master Data Configurations...</p>
              </div>
            ) : fetchError ? (
              <div style={{ padding: '20px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c' }}>
                <h4 style={{ marginTop: 0, marginBottom: '8px' }}>⚠️ Error Loading Details</h4>
                <p style={{ margin: 0, fontSize: '14px' }}>{fetchError}</p>
                <button className={styles.button} style={{ marginTop: '15px' }} onClick={fetchMasterData}>Retry</button>
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '24px', width: '100%' }}>

                {/* Division Section */}
                <div className={styles.card} style={{ width: '100%', padding: '20px', boxSizing: 'border-box' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '10px', marginBottom: '16px' }}>
                    <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Divisions</h3>
                    <button
                      className={styles.actionLink}
                      style={{ fontSize: '14px', cursor: 'pointer', border: 'none', background: 'none' }}
                      onClick={() => { setMasterListType('Division'); setNewMasterTitle(''); setMasterFormError(null); setShowAddMasterModal(true); }}
                    >
                      ➕ Add Division
                    </button>
                  </div>
                  {divisions.length === 0 ? (
                    <p style={{ color: '#64748b', fontSize: '14px', fontStyle: 'italic', margin: '8px 0' }}>No Divisions defined yet.</p>
                  ) : (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', width: '100%' }}>
                      {divisions.map(div => (
                        <div
                          key={div.Id}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            padding: '12px 16px',
                            backgroundColor: '#f8fafc',
                            border: '2px solid #0f172a',
                            borderRadius: '8px',
                            boxShadow: '2px 2px 0px #0f172a'
                          }}
                        >
                          <span style={{ fontSize: '14px', fontWeight: 600, color: '#334155', wordBreak: 'break-all', paddingRight: '8px' }}>{div.Title}</span>
                          <button
                            className={styles.actionLink}
                            style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer' }}
                            onClick={() => setDeleteMasterItem({ id: div.Id, listType: 'Division' })}
                          >
                            Delete
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                {/* Department Section */}
                <div className={styles.card} style={{ width: '100%', padding: '20px', boxSizing: 'border-box' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '10px', marginBottom: '16px' }}>
                    <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Departments</h3>
                    <button
                      className={styles.actionLink}
                      style={{ fontSize: '14px', cursor: 'pointer', border: 'none', background: 'none' }}
                      onClick={() => { setMasterListType('Department'); setNewMasterTitle(''); setMasterFormError(null); setShowAddMasterModal(true); }}
                    >
                      ➕ Add Department
                    </button>
                  </div>
                  {departments.length === 0 ? (
                    <p style={{ color: '#64748b', fontSize: '14px', fontStyle: 'italic', margin: '8px 0' }}>No Departments defined yet.</p>
                  ) : (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', width: '100%' }}>
                      {departments.map(dept => (
                        <div
                          key={dept.Id}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            padding: '12px 16px',
                            backgroundColor: '#f8fafc',
                            border: '2px solid #0f172a',
                            borderRadius: '8px',
                            boxShadow: '2px 2px 0px #0f172a'
                          }}
                        >
                          <span style={{ fontSize: '14px', fontWeight: 600, color: '#334155', wordBreak: 'break-all', paddingRight: '8px' }}>{dept.Title}</span>
                          <button
                            className={styles.actionLink}
                            style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer' }}
                            onClick={() => setDeleteMasterItem({ id: dept.Id, listType: 'Department' })}
                          >
                            Delete
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                {/* Business Unit Section */}
                <div className={styles.card} style={{ width: '100%', padding: '20px', boxSizing: 'border-box' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '10px', marginBottom: '16px' }}>
                    <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Business Units</h3>
                    <button
                      className={styles.actionLink}
                      style={{ fontSize: '14px', cursor: 'pointer', border: 'none', background: 'none' }}
                      onClick={() => { setMasterListType('Business Unit'); setNewMasterTitle(''); setMasterFormError(null); setShowAddMasterModal(true); }}
                    >
                      ➕ Add Business Unit
                    </button>
                  </div>
                  {businessUnits.length === 0 ? (
                    <p style={{ color: '#64748b', fontSize: '14px', fontStyle: 'italic', margin: '8px 0' }}>No Business Units defined yet.</p>
                  ) : (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', width: '100%' }}>
                      {businessUnits.map(bu => (
                        <div
                          key={bu.Id}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            padding: '12px 16px',
                            backgroundColor: '#f8fafc',
                            border: '2px solid #0f172a',
                            borderRadius: '8px',
                            boxShadow: '2px 2px 0px #0f172a'
                          }}
                        >
                          <span style={{ fontSize: '14px', fontWeight: 600, color: '#334155', wordBreak: 'break-all', paddingRight: '8px' }}>{bu.Title}</span>
                          <button
                            className={styles.actionLink}
                            style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer' }}
                            onClick={() => setDeleteMasterItem({ id: bu.Id, listType: 'Business Unit' })}
                          >
                            Delete
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

              </div>
            )}
          </div>
        )}

        {/* Service Desk Agent Configuration Implementation */}
        {activeTab === 'Service Desk Agent Configuration' && (
          <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '24px' }}>
            {isLoadingAgents ? (
              <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b', width: '100%' }}>
                <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
                <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading Service Desk Agents...</p>
              </div>
            ) : fetchError ? (
              <div style={{ padding: '20px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c' }}>
                <h4 style={{ marginTop: 0, marginBottom: '8px' }}>⚠️ Error Loading Agents</h4>
                <p style={{ margin: 0, fontSize: '14px' }}>{fetchError}</p>
                <button className={styles.button} style={{ marginTop: '15px' }} onClick={fetchAgents}>Retry</button>
              </div>
            ) : agents.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', width: '100%' }}>
                <p style={{ color: '#64748b', fontSize: '15px', margin: '0 0 15px 0' }}>No agents configured yet.</p>
                <button className={styles.button} onClick={() => { setNewAgentEmail(''); setNewAgentName(''); setAgentFormError(null); setShowAddAgentModal(true); }}>+ Add First Agent</button>
              </div>
            ) : (
              <div className={styles.card} style={{ width: '100%', padding: '24px', boxSizing: 'border-box' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '2.5px solid #0f172a', paddingBottom: '12px', marginBottom: '20px' }}>
                  <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Queue Agents List</h3>
                  <button
                    className={styles.button}
                    style={{ whiteSpace: 'nowrap' }}
                    onClick={() => { setNewAgentEmail(''); setNewAgentName(''); setAgentFormError(null); setShowAddAgentModal(true); }}
                  >
                    ➕ Add Agent
                  </button>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))', gap: '16px', width: '100%' }}>
                  {agents.map(agent => (
                    <div
                      key={agent.Id}
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        padding: '16px',
                        backgroundColor: '#f8fafc',
                        border: '2px solid #0f172a',
                        borderRadius: '8px',
                        boxShadow: '4px 4px 0px #0f172a'
                      }}
                    >
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', overflow: 'hidden', paddingRight: '8px' }}>
                        <span style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>{agent.DisplayName}</span>
                        <span style={{ fontSize: '13px', color: '#64748b', wordBreak: 'break-all' }}>{agent.Email}</span>
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', fontWeight: 600, color: agent.IsActive ? '#16a34a' : '#94a3b8', marginTop: '4px' }}>
                          <span style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: agent.IsActive ? '#16a34a' : '#94a3b8' }} />
                          {agent.IsActive ? 'Active in Queue' : 'Inactive'}
                        </span>
                      </div>
                      <button
                        className={styles.actionLink}
                        style={{ color: '#ef4444', fontSize: '13px', cursor: 'pointer', border: 'none', background: 'none', fontWeight: 600, flexShrink: 0 }}
                        onClick={() => setDeleteAgentId(agent.Id)}
                      >
                        🗑️ Remove
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Other Tabs Placeholders */}
        {activeTab !== 'Role Configuration' && activeTab !== 'SLA Configuration' && activeTab !== 'SLA Settings' && activeTab !== 'Subcategories' && activeTab !== 'Severity Levels' && activeTab !== 'Purchase Material Configuration' && activeTab !== 'FAQs' && activeTab !== 'Master Data Configuration' && activeTab !== 'Service Desk Agent Configuration' && activeTab !== 'Currency Conversion' && activeTab !== 'GST Slab Configuration' && (
          <p>Settings for {activeTab} will be configured here.</p>
        )}

        {/* Currency Conversion Implementation */}
        {activeTab === 'Currency Conversion' && (
          <div style={{ display: 'flex', gap: '32px', flexWrap: 'wrap', width: '100%' }}>
            {/* Currency Exchange Rates Card */}
            <div className={styles.card} style={{ flex: '1 1 400px', backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px' }}>
              <h3 style={{ margin: '0 0 12px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>Currency Exchange Rates</h3>
              <p style={{ fontSize: '14px', color: '#64748b', marginBottom: '20px' }}>
                Set up the exchange rates for converting USD and EUR to INR. These rates are used globally across the application.
              </p>
              
              {ratesError && (
                <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', marginBottom: '20px', fontSize: '14px' }}>
                  ⚠️ {ratesError}
                </div>
              )}

              <div className={styles.formGroup} style={{ marginBottom: '20px' }}>
                <label style={{ fontWeight: 600, display: 'block', marginBottom: '8px' }}>USD to INR Conversion Rate *</label>
                <div style={{ display: 'flex', alignItems: 'center' }}>
                  <span style={{ fontSize: '16px', fontWeight: 600, color: '#475569', marginRight: '10px' }}>1 USD =</span>
                  <input
                    type="number"
                    step="0.01"
                    className={styles.input}
                    placeholder="e.g. 83.50"
                    value={usdRate}
                    onChange={(e) => setUsdRate(e.target.value)}
                    style={{ flex: 1, marginBottom: 0 }}
                  />
                  <span style={{ fontSize: '16px', fontWeight: 600, color: '#475569', marginLeft: '10px' }}>INR</span>
                </div>
              </div>

              <div className={styles.formGroup} style={{ marginBottom: '24px' }}>
                <label style={{ fontWeight: 600, display: 'block', marginBottom: '8px' }}>EUR to INR Conversion Rate *</label>
                <div style={{ display: 'flex', alignItems: 'center' }}>
                  <span style={{ fontSize: '16px', fontWeight: 600, color: '#475569', marginRight: '10px' }}>1 EUR =</span>
                  <input
                    type="number"
                    step="0.01"
                    className={styles.input}
                    placeholder="e.g. 90.25"
                    value={eurRate}
                    onChange={(e) => setEurRate(e.target.value)}
                    style={{ flex: 1, marginBottom: 0 }}
                  />
                  <span style={{ fontSize: '16px', fontWeight: 600, color: '#475569', marginLeft: '10px' }}>INR</span>
                </div>
              </div>

              <button
                className={styles.button}
                onClick={handleSaveRates}
                disabled={isSavingRates}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  gap: '8px',
                  width: '100%'
                }}
              >
                {isSavingRates ? 'Saving Changes...' : '💾 Save Rates'}
              </button>
            </div>
          </div>
        )}

        {/* GST Slab Configuration Implementation */}
        {activeTab === 'GST Slab Configuration' && (
          <div style={{ width: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '20px' }}>
              <button
                className={styles.button}
                onClick={() => setShowAddGstModal(true)}
              >
                + Add GST Slab
              </button>
            </div>

            {gstError && (
              <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', marginBottom: '20px', fontSize: '14px' }}>
                ⚠️ {gstError}
              </div>
            )}

            {isLoadingGst ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b' }}>
                <div style={{ margin: '0 auto 15px auto', width: '32px', height: '32px', border: '3px solid #e2e8f0', borderTopColor: '#0f172a', borderRadius: '50%', animation: 'spin 0.8s linear infinite' }} />
                Loading GST Slabs...
              </div>
            ) : gstSlabs.length === 0 ? (
              <div style={{ textAlign: 'center', padding: '40px', color: '#64748b', backgroundColor: '#f8fafc', borderRadius: '12px', border: '2px dashed #cbd5e1' }}>
                No GST slabs configured. Click &quot;+ Add GST Slab&quot; to create one.
              </div>
            ) : (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '20px' }}>
                {gstSlabs.map(slab => (
                  <div
                    key={slab.Id}
                    className={styles.card}
                    style={{
                      backgroundColor: '#ffffff',
                      border: '2.5px solid #0f172a',
                      borderRadius: '12px',
                      boxShadow: '4px 4px 0px #0f172a',
                      padding: '16px',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center'
                    }}
                  >
                    <span style={{ fontSize: '15px', fontWeight: 600, color: '#0f172a' }}>{slab.GstPercent}%</span>
                    <button
                      className={styles.actionLink}
                      style={{ color: '#ef4444', fontSize: '13px', border: 'none', background: 'none', cursor: 'pointer', fontWeight: 600 }}
                      onClick={() => setDeleteGstId(slab.Id)}
                    >
                      Delete
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Add Category Modal */}
        {showAddCatModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Category</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddCatModal(false); setNewCatTitle(''); setCatError(null); }}>&times;</button>
              </div>
              {catError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {catError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '20px' }}>
                <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Category Title *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newCatTitle}
                  onChange={(e) => setNewCatTitle(e.target.value)}
                  placeholder="e.g. Hardware"
                  style={{ marginBottom: 0 }}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddCatModal(false); setNewCatTitle(''); setCatError(null); }} disabled={isSavingCat}>Cancel</button>
                <button className={styles.button} onClick={handleAddCategory} disabled={isSavingCat}>{isSavingCat ? 'Saving...' : 'Save Category'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Add Subcategory Modal */}
        {showAddSubModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Subcategory</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddSubModal(false); setNewSubTitle(''); setSelectedCatId(''); setSubError(null); }}>&times;</button>
              </div>
              {subError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {subError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Select Parent Category *</label>
                  <select
                    className={styles.input}
                    value={selectedCatId}
                    onChange={(e) => setSelectedCatId(Number(e.target.value))}
                    style={{ marginBottom: 0 }}
                  >
                    <option value="">Select a Category...</option>
                    {categories.map(c => (
                      <option key={c.Id} value={c.Id}>{c.Title}</option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Subcategory Title *</label>
                  <input
                    type="text"
                    className={styles.input}
                    value={newSubTitle}
                    onChange={(e) => setNewSubTitle(e.target.value)}
                    placeholder="e.g. Laptop Issues"
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddSubModal(false); setNewSubTitle(''); setSelectedCatId(''); setSubError(null); }} disabled={isSavingSub}>Cancel</button>
                <button className={styles.button} onClick={handleAddSubCategory} disabled={isSavingSub}>{isSavingSub ? 'Saving...' : 'Save Subcategory'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Edit Subcategory Modal */}
        {editingSub && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Edit Subcategory</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => setEditingSub(null)}>&times;</button>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Select Parent Category *</label>
                  <select
                    className={styles.input}
                    value={editCatId}
                    onChange={(e) => setEditCatId(Number(e.target.value))}
                    style={{ marginBottom: 0 }}
                  >
                    {categories.map(c => (
                      <option key={c.Id} value={c.Id}>{c.Title}</option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Subcategory Title *</label>
                  <input
                    type="text"
                    className={styles.input}
                    value={editSubTitle}
                    onChange={(e) => setEditSubTitle(e.target.value)}
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => setEditingSub(null)} disabled={isUpdatingSub}>Cancel</button>
                <button className={styles.button} onClick={handleUpdateSubCategory} disabled={isUpdatingSub}>{isUpdatingSub ? 'Updating...' : 'Update Subcategory'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Category Confirmation Modal */}
        {deleteCatId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Category</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Category?
                <strong style={{ color: '#ef4444', display: 'block', marginTop: '6px' }}>Note: This will also automatically delete all subcategories belonging to this category.</strong>
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteCatId(null)} disabled={isDeletingCatSub}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteCategory(deleteCatId)} disabled={isDeletingCatSub}>
                  {isDeletingCatSub ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Subcategory Confirmation Modal */}
        {deleteSubId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Subcategory</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Subcategory? This action cannot be undone.
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteSubId(null)} disabled={isDeletingCatSub}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteSubCategory(deleteSubId)} disabled={isDeletingCatSub}>
                  {isDeletingCatSub ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Add Severity Level Modal */}
        {showAddSevModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Severity Level</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddSevModal(false); setNewSevTitle(''); setSevError(null); }}>&times;</button>
              </div>
              {sevError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {sevError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '20px' }}>
                <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Severity Title *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newSevTitle}
                  onChange={(e) => setNewSevTitle(e.target.value)}
                  placeholder="e.g. Critical"
                  style={{ marginBottom: 0 }}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddSevModal(false); setNewSevTitle(''); setSevError(null); }} disabled={isSavingSev}>Cancel</button>
                <button className={styles.button} onClick={handleAddSeverityLevel} disabled={isSavingSev}>{isSavingSev ? 'Saving...' : 'Save Severity'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Severity Level Confirmation Modal */}
        {deleteSevId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Severity Level</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Severity Level? This action cannot be undone.
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteSevId(null)} disabled={isDeletingSev}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteSeverityLevel(deleteSevId)} disabled={isDeletingSev}>
                  {isDeletingSev ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Add Material Type Modal */}
        {showAddMatModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Material Type</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddMatModal(false); setNewMatTitle(''); setMatError(null); }}>&times;</button>
              </div>
              {matError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {matError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '20px' }}>
                <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Material Type Title *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newMatTitle}
                  onChange={(e) => setNewMatTitle(e.target.value)}
                  placeholder="e.g. Software"
                  style={{ marginBottom: 0 }}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddMatModal(false); setNewMatTitle(''); setMatError(null); }} disabled={isSavingMat}>Cancel</button>
                <button className={styles.button} onClick={handleAddMaterialType} disabled={isSavingMat}>{isSavingMat ? 'Saving...' : 'Save Material Type'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Material Type Confirmation Modal */}
        {deleteMatId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Material Type</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Material Type? This action cannot be undone.
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteMatId(null)} disabled={isDeletingMat}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteMaterialType(deleteMatId)} disabled={isDeletingMat}>
                  {isDeletingMat ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Add Role Modal */}
        {showAddRoleModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Role</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddRoleModal(false); setNewRoleTitle(''); setRoleFormError(null); }}>&times;</button>
              </div>
              {roleFormError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {roleFormError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '20px' }}>
                <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Role Name *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newRoleTitle}
                  onChange={(e) => setNewRoleTitle(e.target.value)}
                  placeholder="e.g. Finance Manager"
                  style={{ marginBottom: 0 }}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddRoleModal(false); setNewRoleTitle(''); setRoleFormError(null); }} disabled={isSavingRole}>Cancel</button>
                <button className={styles.button} onClick={handleAddRole} disabled={isSavingRole}>{isSavingRole ? 'Saving...' : 'Save Role'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Add Email Modal */}
        {showAddEmailModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add Email ID</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddEmailModal(false); setNewEmailTitle(''); setSelectedRoleId(''); setEmailError(null); }}>&times;</button>
              </div>
              {emailError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {emailError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Select Parent Role *</label>
                  <select
                    className={styles.input}
                    value={selectedRoleId}
                    onChange={(e) => setSelectedRoleId(Number(e.target.value))}
                    style={{ marginBottom: 0 }}
                  >
                    <option value="">Select a Role...</option>
                    {rolesConfig.map(r => (
                      <option key={r.Id} value={r.Id}>{r.Title}</option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Email Address *</label>
                  <input
                    type="email"
                    className={styles.input}
                    value={newEmailTitle}
                    onChange={(e) => setNewEmailTitle(e.target.value)}
                    placeholder="e.g. manager@company.com"
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddEmailModal(false); setNewEmailTitle(''); setSelectedRoleId(''); setEmailError(null); }} disabled={isSavingEmail}>Cancel</button>
                <button className={styles.button} onClick={handleAddEmail} disabled={isSavingEmail}>{isSavingEmail ? 'Saving...' : 'Save Email'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Edit Email Modal */}
        {editingEmail && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Edit Email ID</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => setEditingEmail(null)}>&times;</button>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Select Parent Role *</label>
                  <select
                    className={styles.input}
                    value={editRoleId}
                    onChange={(e) => setEditRoleId(Number(e.target.value))}
                    style={{ marginBottom: 0 }}
                  >
                    {rolesConfig.map(r => (
                      <option key={r.Id} value={r.Id}>{r.Title}</option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Email Address *</label>
                  <input
                    type="email"
                    className={styles.input}
                    value={editEmailTitle}
                    onChange={(e) => setEditEmailTitle(e.target.value)}
                    style={{ marginBottom: 0 }}
                  />
                </div>
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => setEditingEmail(null)} disabled={isUpdatingEmail}>Cancel</button>
                <button className={styles.button} onClick={handleUpdateEmail} disabled={isUpdatingEmail}>{isUpdatingEmail ? 'Updating...' : 'Update Email'}</button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Role Confirmation Modal */}
        {deleteRoleId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Role</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Role?
                <strong style={{ color: '#ef4444', display: 'block', marginTop: '6px' }}>Note: This will also automatically delete all configured emails belonging to this role.</strong>
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteRoleId(null)} disabled={isDeletingRoleEmail}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteRole(deleteRoleId)} disabled={isDeletingRoleEmail}>
                  {isDeletingRoleEmail ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Email Confirmation Modal */}
        {deleteEmailId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete Email ID</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this Email ID? This action cannot be undone.
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteEmailId(null)} disabled={isDeletingRoleEmail}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteEmail(deleteEmailId)} disabled={isDeletingRoleEmail}>
                  {isDeletingRoleEmail ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Add / Edit FAQ Modal */}
        {showAddFaqModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '550px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>
                  {editingFaq ? '✏️ Edit FAQ Article' : '➕ Add FAQ Article'}
                </h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddFaqModal(false); setEditingFaq(null); setFaqFormError(null); }}>&times;</button>
              </div>
              {faqFormError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {faqFormError}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Question / Article Title *</label>
                  <input
                    type="text"
                    className={styles.input}
                    value={faqQuestion}
                    onChange={(e) => setFaqQuestion(e.target.value)}
                    placeholder="e.g. How to connect to the corporate VPN?"
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Answer *</label>
                  <textarea
                    className={styles.input}
                    value={faqAnswer}
                    onChange={(e) => setFaqAnswer(e.target.value)}
                    placeholder="Provide a clear, detailed answer..."
                    rows={4}
                    style={{ marginBottom: 0 }}
                  />
                </div>
                <div style={{ display: 'flex', gap: '16px' }}>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
                    <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Category *</label>
                    <select
                      className={styles.input}
                      value={faqCategory}
                      onChange={(e) => setFaqCategory(e.target.value)}
                      style={{ marginBottom: 0 }}
                    >
                      <option value="Access">Access</option>
                      <option value="Network">Network</option>
                      <option value="Security">Security</option>
                    </select>
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
                    <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Visibility *</label>
                    <select
                      className={styles.input}
                      value={faqVisibility}
                      onChange={(e) => setFaqVisibility(e.target.value as any)}
                      style={{ marginBottom: 0 }}
                    >
                      <option value="Public">Public</option>
                      <option value="Private">Private</option>
                    </select>
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
                    <label style={{ fontSize: '13px', fontWeight: 600, color: '#334155' }}>Status *</label>
                    <select
                      className={styles.input}
                      value={faqStatus}
                      onChange={(e) => setFaqStatus(e.target.value as any)}
                      style={{ marginBottom: 0 }}
                    >
                      <option value="Active">Published (Active)</option>
                      <option value="Inactive">Draft (Inactive)</option>
                    </select>
                  </div>
                </div>
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddFaqModal(false); setEditingFaq(null); setFaqFormError(null); }} disabled={isSavingFaq}>Cancel</button>
                <button className={styles.button} onClick={editingFaq ? handleUpdateFaq : handleAddFaq} disabled={isSavingFaq}>
                  {isSavingFaq ? 'Saving...' : 'Save Article'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete FAQ Confirmation Modal */}
        {deleteFaqId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0', fontWeight: 700 }}>⚠️ Delete FAQ Article</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569', lineHeight: 1.5 }}>
                Are you sure you want to delete this FAQ article? This action cannot be undone.
              </p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteFaqId(null)} disabled={isDeletingFaq}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteFaq(deleteFaqId)} disabled={isDeletingFaq}>
                  {isDeletingFaq ? 'Deleting...' : 'Confirm Delete'}
                </button>
              </div>
            </div>
          </div>
        )}
        {/* Add Master Data Modal Overlay */}
        {showAddMasterModal && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.4)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 1000
          }}>
            <div className={styles.card} style={{ maxWidth: '450px', width: '90%', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ margin: '0 0 16px 0', fontSize: '20px', color: '#0f172a', fontWeight: 700 }}>Add New {masterListType}</h3>
              {masterFormError && (
                <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '6px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  {masterFormError}
                </div>
              )}
              <div className={styles.formGroup} style={{ width: '100%', marginBottom: '20px' }}>
                <label style={{ display: 'block', marginBottom: '8px', fontWeight: 600, color: '#475569' }}>Title *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newMasterTitle}
                  onChange={(e) => setNewMasterTitle(e.target.value)}
                  placeholder={`Enter ${masterListType} title`}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setShowAddMasterModal(false)} disabled={isSavingMaster}>Cancel</button>
                <button className={styles.button} onClick={handleAddMasterData} disabled={isSavingMaster}>
                  {isSavingMaster ? 'Saving...' : 'Save Entry'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Master Data Confirmation Modal Overlay */}
        {deleteMasterItem && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.4)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 1000
          }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0' }}>⚠️ Delete Master Entry</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569' }}>Are you sure you want to remove this entry from the <strong>{deleteMasterItem.listType}</strong> list? This action cannot be undone.</p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteMasterItem(null)} disabled={isDeletingMaster}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteMasterData(deleteMasterItem.id, deleteMasterItem.listType)} disabled={isDeletingMaster}>
                  {isDeletingMaster ? 'Removing...' : 'Confirm Remove'}
                </button>
              </div>
            </div>
          </div>
        )}
        {/* Add Agent Modal Overlay */}
        {showAddAgentModal && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.4)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 1000
          }}>
            <div className={styles.card} style={{ maxWidth: '450px', width: '90%', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ margin: '0 0 16px 0', fontSize: '20px', color: '#0f172a', fontWeight: 700 }}>Add New Service Desk Agent</h3>
              {agentFormError && (
                <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '6px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  {agentFormError}
                </div>
              )}
              <div className={styles.formGroup} style={{ width: '100%', marginBottom: '16px' }}>
                <label style={{ display: 'block', marginBottom: '8px', fontWeight: 600, color: '#475569' }}>Agent Name *</label>
                <input
                  type="text"
                  className={styles.input}
                  value={newAgentName}
                  onChange={(e) => setNewAgentName(e.target.value)}
                  placeholder="e.g. John Doe"
                />
              </div>
              <div className={styles.formGroup} style={{ width: '100%', marginBottom: '20px' }}>
                <label style={{ display: 'block', marginBottom: '8px', fontWeight: 600, color: '#475569' }}>Email Address *</label>
                <input
                  type="email"
                  className={styles.input}
                  value={newAgentEmail}
                  onChange={(e) => setNewAgentEmail(e.target.value)}
                  placeholder="e.g. john.doe@company.com"
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setShowAddAgentModal(false)} disabled={isSavingAgent}>Cancel</button>
                <button className={styles.button} onClick={handleAddAgent} disabled={isSavingAgent}>
                  {isSavingAgent ? 'Saving...' : 'Save Agent'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete Agent Confirmation Modal Overlay */}
        {deleteAgentId && (
          <div style={{
            position: 'fixed',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.4)',
            backdropFilter: 'blur(4px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 1000
          }}>
            <div className={styles.card} style={{ maxWidth: '400px', padding: '28px', backgroundColor: '#fff', border: '2.5px solid #0f172a', boxShadow: '8px 8px 0px #0f172a' }}>
              <h3 style={{ color: '#ef4444', margin: '0 0 12px 0' }}>⚠️ Remove Agent</h3>
              <p style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#475569' }}>Are you sure you want to remove this agent from the <strong>Agent Assignment Queue</strong>? They will no longer receive automatic ticket assignments.</p>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', width: '100%' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => setDeleteAgentId(null)} disabled={isDeletingAgent}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteAgent(deleteAgentId)} disabled={isDeletingAgent}>
                  {isDeletingAgent ? 'Removing...' : 'Confirm Remove'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Add GST Slab Modal */}
        {showAddGstModal && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ margin: 0, fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>+ Add GST Slab</h3>
                <button style={{ border: 'none', background: 'none', fontSize: '20px', cursor: 'pointer', color: '#64748b' }} onClick={() => { setShowAddGstModal(false); setNewGstValue(''); setGstError(null); }}>&times;</button>
              </div>
              {gstError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {gstError}
                </div>
              )}
              <div className={styles.formGroup}>
                <label style={{ display: 'block', fontSize: '14px', fontWeight: 600, color: '#475569', marginBottom: '8px' }}>GST Slab Percentage (%)</label>
                <input
                  type="number"
                  step="0.01"
                  className={styles.input}
                  placeholder="e.g. 18"
                  value={newGstValue}
                  onChange={(e) => setNewGstValue(e.target.value)}
                />
              </div>
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', marginTop: '24px' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a', boxShadow: '2px 2px 0px #0f172a' }} onClick={() => { setShowAddGstModal(false); setNewGstValue(''); setGstError(null); }} disabled={isSavingGst}>Cancel</button>
                <button className={styles.button} onClick={handleAddGstSlab} disabled={isSavingGst}>
                  {isSavingGst ? 'Saving...' : 'Add GST Slab'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Delete GST Slab Confirmation Modal */}
        {deleteGstId && (
          <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(15, 23, 42, 0.5)', backdropFilter: 'blur(4px)', display: 'flex', justifyContent: 'center', alignItems: 'center', zIndex: 1000 }}>
            <div className={styles.card} style={{ backgroundColor: '#ffffff', border: '2.5px solid #0f172a', borderRadius: '12px', boxShadow: '6px 6px 0px #0f172a', padding: '24px', width: '400px', maxWidth: '90%' }}>
              <h3 style={{ margin: '0 0 12px 0', fontSize: '18px', color: '#0f172a', fontWeight: 700 }}>Confirm Deletion</h3>
              <p style={{ fontSize: '14px', color: '#475569', marginBottom: '24px' }}>Are you sure you want to delete this GST Slab? This action cannot be undone.</p>
              {gstError && (
                <div style={{ padding: '10px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '16px' }}>
                  ⚠️ {gstError}
                </div>
              )}
              <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                <button className={styles.button} style={{ backgroundColor: '#64748b', borderColor: '#0f172a' }} onClick={() => { setDeleteGstId(null); setGstError(null); }} disabled={isDeletingGst}>Cancel</button>
                <button className={styles.button} style={{ backgroundColor: '#ef4444', borderColor: '#0f172a' }} onClick={() => handleDeleteGstSlab(deleteGstId)} disabled={isDeletingGst}>
                  {isDeletingGst ? 'Deleting...' : 'Delete'}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
