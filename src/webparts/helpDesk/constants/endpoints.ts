export const Endpoints = {
  // Base site URL where the lists are hosted
  SiteUrl: 'https://nestgroup.sharepoint.com/sites/ithelpdeskstc',
  PersonalSiteUrl: 'https://nestgroup-my.sharepoint.com/personal/ithelpdesk_stc_nestgroup_net',

  // List titles
  Lists: {
    Tickets: 'IT Tickets',
    PurchaseRequests: 'Purchase Request',
    FAQs: 'FAQ',
    TicketTransactions: 'Ticket Transactions',
    SLADetails: 'SLA Details',
    Categories: 'Categories',
    SubCategories: 'SubCategories',
    SeverityLevels: 'Severity levels',
    RoleConfiguration: 'Role Configuration',
    EmailDetails: 'Email Details',
    PurchaseTransactions: 'Purchase Transactions',
    MaterialType: 'Material Type',
    BudgetData: 'Budget Data',
    TravelRequests: 'TravelRequest',
    TravelTransactions: 'Travel Transactions',
    TravelConversations: 'Travel Conversations',
    ExpenseClaims: 'Expense',
    ExpenseDocs: 'ExpenseDocs',
    ProjectData: 'ProjectData'
  },

  // Power Automate HTTP Flow Endpoints
  Flows: {
    // Unused Power Automate HTTP triggers (commented out, not deleted)
    // TravelApproval: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/31/workflows/a9ea004311f149d591f6e0b8e0f5bc29/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=QVcc47RO9kZq9O7kO_jckGW7TSjprDdqwjnjNa6tx4s',
    // TravelMDApproved: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/01/workflows/5f5282841cb349248555bed80ee2f6a4/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=a7Bdk-FrfYH7ZP_FBOA3sFLyvw8RkT0t67hQbt_Ce0E',
    // ExpenseClaim: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/24/workflows/82939599c2f2451ca3d160772d7d241b/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=JQgSRwttuXwa4fCDReueD5M0QtvE7q7wHFnwXD2aMTU',
    // FinanceExpenseApproval: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/24/workflows/82939599c2f2451ca3d160772d7d241b/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=JQgSRwttuXwa4fCDReueD5M0QtvE7q7wHFnwXD2aMTU',
    // Paste the Power Automate HTTP trigger URL for HRMS employee/manager/team lookup here
    KekaLookup: ''
    // KekaEmployeeLookupFlow: 'PASTE_FLOW_URL_HERE'
  }
};
