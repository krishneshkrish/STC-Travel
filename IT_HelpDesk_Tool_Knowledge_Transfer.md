# NeST IT HelpDesk & Corporate Services Tool
## Comprehensive Technical Architecture, Operational Guide & Phase 2 Implementation Reference
**Knowledge Sharing & Developer Handover Document**

---

### Executive Overview & Document Metadata

| Metadata Field | Specification |
| :--- | :--- |
| **Project Name** | NeST Unified IT HelpDesk & Requisition Tool |
| **Platform** | Microsoft SharePoint Framework (SPFx v1.18.2 / React 17.0.1 / TypeScript 4.7.4) |
| **Target Organization** | NeST Group / NeST Digital |
| **Document Purpose** | Comprehensive Knowledge Transfer (KT), System Architecture, Operational Manual & Flow Integration Reference |
| **Author / Maintainer** | NeST Engineering & HelpDesk Development Team |
| **Current Release** | Phase 2.2 (IT Tickets, Procurement, Travel Requisitions, Expense Claims, Power Automate Flows) |
| **Repository** | `Aromal2224/IT-HelpDesk-Tool` (Branch: `Krishnesh_New`) |
| **Last Updated** | November 2026 |

---

## 1. System Objectives & Executive Summary

The **NeST IT HelpDesk & Corporate Services Tool** is a single-tenant enterprise intranet web part engineered inside Microsoft 365 SharePoint Online. It eliminates fragmented email threads and manual paperwork by consolidating four critical corporate business processes into one unified portal:

1. **IT Incident & Service Request Management**: End-to-end ticketing, automated SLA countdown timers, technician assignment, real-time coordination conversations, audit logs, and Customer Satisfaction (CSAT) ratings.
2. **Procurement & Purchase Requests (PR)**: Multi-item purchase requisitions, supplier quotation capture, multi-currency conversion (INR, USD, EUR), budget limits, GST calculation, and Purchase Order (PO) PDF generation.
3. **Corporate Travel Requisitions (Phase 2.1)**: Requisitioning domestic and international business travel, transport-specific dynamic categories (Flight, Train, Bus, Cab), automated profile synchronization from Keka HRMS, smart project master data auto-filling from SharePoint `ProjectData`, role-based approval tiers, Origin & Destination routing, IST-safe dynamic date validation, and printable requisition forms for Executive (MD) physical sign-off.
4. **Post-Travel Expense Claims (Phase 2.2)**: Financial claim settlement strictly gated to trips with `MD approved` status, supporting itemized receipts, advance reconciliations, direct write to SharePoint `Expense` list, automated metadata tagging in `ExpenseDocs` document library (`ExpenseID`, `TravelNumber`, `RequesterEmail`, `InvoiceNumber`), and automated Power Automate HTTP trigger execution for Finance Team approval.

```
                      +-------------------------------------------------+
                      |        NeST Enterprise HelpDesk Portal          |
                      |        (SPFx / React / TypeScript / CSS)        |
                      +-----------------------+-------------------------+
                                              |
      +-------------------+-------------------+-------------------+-------------------+
      |                   |                   |                   |                   |
      v                   v                   v                   v                   v
+------------+     +---------------+     +---------------+  +---------------+   +------------+
| IT Tickets |     |   Purchase    |     |    Travel     |  | Expense Claim |   | Dashboards |
|  & Support |     |   Requests    |     |  Requisitions |  |  (Live SP &   |   |  & Reports |
|            |     | (Admin/PO)    |     |  (Keka/Dates) |  | PowerAutomate)|   |            |
+------------+     +---------------+     +---------------+  +---------------+   +------------+
      |                   |                   |                   |                   |
      +-------------------+-------------------+-------------------+-------------------+
                                              |
                        +---------------------+---------------------+
                        |                                           |
                        v                                           v
       +-----------------------------------+     +-----------------------------------+
       |   Corporate Org SharePoint Site   |     |    HelpDesk Personal App Site     |
       |  (sites/ithelpdeskstc)            |     | (personal/ithelpdesk_stc...)      |
       |  - IT Tickets                     |     |  - TravelRequest                  |
       |  - Purchase Request               |     |  - ProjectData                    |
       |  - Expense (Claims)               |     |  - Travel Transactions            |
       |  - ExpenseDocs (Document Library) |     |  - Travel Conversations           |
       |  - Categories & SLA Details       |     +-----------------------------------+
       |  - Role Configuration             |                       |
       +-----------------------------------+                       |
                        |                                          |
                        +---------------------+--------------------+
                                              |
                                              v
                              +-------------------------------+
                              |    Keka HRMS REST APIs        |
                              |  (Employee, BU, Dept, Mgr)    |
                              +-------------------------------+
                                              |
                                              v
                              +-------------------------------+
                              |   Power Automate HTTP Flows   |
                              |  - Travel Approval Trigger    |
                              |  - Finance Expense Approval   |
                              +-------------------------------+
```

---

## 2. Technical Stack & Architectural Architecture

### 2.1 Technology Stack Details

- **Frontend Core**: React 17.0.1, TypeScript 4.7.4, Microsoft `@microsoft/sp-webpart-base` v1.18.2.
- **Styling**: SCSS CSS Modules (`wireframe.module.scss`) and modern CSS flexbox/grid layout. Zero reliance on bloated third-party CSS frameworks to maximize performance inside SharePoint Modern Pages.
- **Data Access & REST APIs**: SPFx `SPHttpClient` executing authenticated calls against SharePoint Online REST v1 APIs (`/_api/web/lists/getByTitle(...)`).
- **External Integration**: `KekaService` communicating with Keka HRMS API endpoints to automatically pull employee profile, designation, reporting manager, and department details without manual typing.
- **Power Automate Cloud Workflows**: Direct asynchronous HTTP POST triggers using `fetch` with standard JSON payloads, enabling seamless cross-system notifications and automated business flows.
- **Storage Resilience**: Double-layer storage model — primary storage in SharePoint Online Lists and Libraries, backed by automatic local storage fallback caching for development, offline handling, and rapid UI response.
- **Compilation & Bundle**: Gulp build pipeline (`gulp build`, `gulp bundle --ship`, `gulp package-solution --ship`) compiling to ES5-compliant JavaScript.

### 2.2 Dual-Site SharePoint Topology

To accommodate organizational permission boundaries and security policies, the application utilizes a dual-site collection architecture defined in [endpoints.ts](file:///c:/Users/sandra.george/Downloads/STCHelpdesk_extracted/src/webparts/helpDesk/constants/endpoints.ts):

1. **Organizational Site (`Endpoints.SiteUrl`)**:
   - `https://nestgroup.sharepoint.com/sites/ithelpdeskstc`
   - Houses enterprise-wide IT tickets, purchase requests, quotations, categories, role configurations, SLA rules, **Expense claims (`Expense`)**, and **uploaded expense invoices (`ExpenseDocs`)**.
2. **Dedicated App / Personal Site (`Endpoints.PersonalSiteUrl`)**:
   - `https://nestgroup-my.sharepoint.com/personal/ithelpdesk_stc_nestgroup_net`
   - Houses confidential HR/Travel requisition data: `TravelRequest`, `ProjectData`, and conversation journals.

---

## 3. Role-Based Access Control (RBAC) Matrix & Module Visibility

The system dynamically determines the logged-in user's role upon web part initialization by resolving their Azure AD email against the `Role Configuration` SharePoint list and Keka HRMS.

| Role Identifier | Display Title | Permissions & Scope |
| :--- | :--- | :--- |
| `EndUser` | General Employee | Submit IT tickets; Submit Travel Requisitions; View their own requests ("Raised by Me"); Provide CSAT ratings; Access FAQs; Submit Expense Claims for MD-approved trips. *Purchase module is hidden.* |
| `ITAgent` / `HelpDeskAgent` | IT Support Engineer | View assigned IT tickets; change ticket status (In Progress, Resolved); add technical comments; attach diagnosis artifacts. |
| `ITAdmin` | IT Systems Administrator | Complete oversight over IT ticketing; reassign tickets; configure SLAs and category hierarchies; view SLA breach alerts. |
| `PurchaseAdmin` | Admin Head / Procurement Head | View all Purchase Requests; validate supplier quotes; generate and print POs; **Admin Head self-management capabilities** (can approve their own travel requisitions); **Download official printable Travel Requisition Form** before MD approval. |
| `PurchasePerson` | Procurement Specialist | Upload supplier quotation documents; enter commercial pricing in PO worksheets; access 'Upload Quote' and 'Close Purchase' tabs. |
| `SuperAdmin` | Global Administrator | Unrestricted master access across all modules, settings, role mappings, and audit logs. |
| `TravelPerson` | Corporate Travel Desk | Dedicated role for travel operations. Receives requests once approved by Reporting Manager and MD; selects vendors; inputs booking reference notes; uploads booking ticket documents (Flight/Train/Bus PDFs); marks status `Tickets Booked`. *Purchase module is hidden.* |
| `ReportingManager` | Line Manager | Automatically resolved from Keka profile. Reviews direct subordinate travel requests and approves/rejects initial requisitions. |
| `MD` | Managing Director | Executive sign-off for corporate business travel. **Crucial Milestone**: Travel request status hitting `"MD approved"` is the mandatory prerequisite that unlocks the Expense Claims module. |
| `FinanceTeam` | Finance & Accounts | Review post-travel expense claims, audit physical/digital receipts in `ExpenseDocs`, settle advances, trigger Finance Expense Approval flow, and record reimbursement payouts. *Purchase module is hidden.* |

### 3.1 Role-Based Navigation Tab Visibility Rules

In [AppLayout.tsx](file:///c:/Users/sandra.george/Downloads/STCHelpdesk_extracted/src/webparts/helpDesk/components/AppLayout.tsx) and [HelpDesk.tsx](file:///c:/Users/sandra.george/Downloads/STCHelpdesk_extracted/src/webparts/helpDesk/components/HelpDesk.tsx):
- **Purchase Requests Tab**: Hidden for `EndUser`, `TravelPerson`, and `FinanceTeam` to declutter their navigation and prevent unauthorized access.
- **Upload Quote & Close Purchase Tabs**: Visible only to `PurchasePerson`.
- **Reports Tab**: Visible only to `PurchaseAdmin` and `SuperAdmin`.
- **Settings Tab**: Visible only to `ITAdmin` and `SuperAdmin`.

---

## 4. Phase 1 Core Modules: Review & Operational Workflow

### 4.1 IT Tickets Incident & Service Request Management

- **Submission Flow**: Requesters submit ticket with Title, Category, Sub-Category, Description, Priority/Severity (Critical, High, Medium, Low), and optional file attachments.
- **SLA Calculation Engine**:
  - Automatically queries the `SLA Details` list based on Category and Severity.
  - Dynamically computes `ResponseDueTime` and `ResolutionDueTime`.
  - Visual color-coded SLA timers display remaining hours/minutes and trigger visual flags when an SLA is breached.
- **Interactive Features**:
  - **Conversations / Live Thread**: 2-way messaging between employee and technician with author avatars and timestamps.
  - **Audit Transactions**: Automatically records every status transition (`New` -> `In Progress` -> `Resolved` -> `Closed`) into `Ticket Transactions`.
  - **Resolution & CSAT Feedback**: Upon resolution, the user receives a rating dialog (1 to 5 stars + feedback comments).
  - **Reporting**: One-click export to CSV for management KPI reporting.

### 4.2 Purchase Requests & Purchase Order (PO) Lifecycle

- **Multi-Item Line Worksheet**: Requesters itemize procurement needs with Description, Quantity, Unit Rate, and Currency.
- **Multi-Currency Commercials**:
  - Allows line items in `INR`, `USD`, or `EUR`.
  - Features smart currency validation: switching currencies immediately warns the user to update unit rates (`⚠️ Please update unit price for [Currency]`).
- **Quote Comparison & Vendor Limit Check**:
  - Procurement uploads quotes into the system.
  - Automatic calculation of Base Total, GST (0%, 5%, 12%, 18%, 28%), and Grand Total.
  - Real-time quote validation: If PO Grand Total exceeds the approved quote limit, a prominent warning alert is displayed.
- **PO Generation Flow**: Generates standardized Purchase Orders with corporate letterhead and triggers automated backend processing.

---

## 5. Phase 2 Upgrades: Travel Requisition Module (`TravelModule.tsx`)

The Travel Requisition module delivers an intuitive, full-featured requisition, approval, and booking system with rigorous validation.

```
                               TRAVEL REQUISITION WORKFLOW
                               
   [ Employee ]                      [ Reporting Manager ]              [ Admin Head ]
        |                                     |                               |
        |--- 1. Submit Requisition ---------->|                               |
        |    (Auto-filled Keka & ProjectData) |--- 2. Manager Approval ------>|
        |    (Origin + Live Date Checks)      |                               |--- 3. Review & Download Form
        |                                                                     |    (Printable PDF for Sign-off)
        |                                                                     |
        v                                                                     v
 [ Travel Desk ]                       [ Managing Director ]             [ Admin Head ]
        |                                     |                               |
        |                                     |<-- 4. MD Approval Sign-off ---|
        |                                     |
        |<-- 5. Status: "MD approved" --------|
        |    (Unlocks Expense Module!)
        |--- 6. Book Tickets (Attach PDF) ---> [ Status: "Tickets Booked" ] ---> [ Status: "Travel Completed" ]
```

### 5.1 End-to-End Travel Approval Lifecycle

1. **`Submitted`**:
   - Employee opens the Travel tab and clicks **"Create Travel Request"**.
   - Profile data (Name, Dept, Manager, Business Unit) auto-populates from Keka HRMS.
   - Project details auto-populate from SharePoint `ProjectData`.
   - Employee enters Origin, Destination, Departure Date, Return Date, Purpose, Transport Mode, Class, and Anticipated Cost.
   - System assigns unique requisition code (e.g. `TR-26-27/6165`).
2. **`Reporting Manager Approved`**:
   - The requester's Reporting Manager (or Admin Head) reviews the request details and business justification.
   - Once satisfied, clicks **"Approve as Manager"**.
3. **`Admin Head Review & Form Download`**:
   - Admin Head (`PurchaseAdmin` / `SuperAdmin`) reviews the requisition.
   - **Download Travel Form**: Available exclusively to Admin Head *before* MD approval. Generates an executive, printable A4 document with corporate header, travel itinerary, accommodation requirements, and physical signature blocks for the 4-tier approval hierarchy.
4. **`MD approved`**:
   - Executive sign-off is logged into the system.
   - **Crucial Milestone**: Triggers availability of the **Expense Claims Module**.
5. **`Tickets Booked`**:
   - The request appears in the **Travel Person** queue.
   - Travel Desk user inputs Vendor name, booking PNR/confirmation note, and attaches the booked ticket PDF.
   - The status updates to `Tickets Booked`, immediately notifying the traveler.
6. **`Travel Completed`**:
   - Once return date passes, the trip is marked completed, paving the way for final expense claim submission.

### 5.2 Dynamic Form Validations, Origin Field & Live Date Logic

- **Origin & Destination Pairing**:
  - The form includes a required **Origin \*** input (`e.g. Trivandrum, Bangalore, Kochi`) placed side by side with **Destination \***.
  - Stored cleanly in the travel record data structures.
- **Dynamic Live Date Logic (IST-Safe)**:
  - **Departure Date**: The `min` attribute is calculated dynamically at runtime using local calendar parts (`now.getFullYear()`, `now.getMonth() + 1`, `now.getDate()`) formatted as `yyyy-mm-dd`. This completely avoids `toISOString().split('T')[0]`, which shifts back to yesterday for early-morning users in the Indian Standard Time (IST UTC+05:30) timezone.
  - **Return Date**: The `min` attribute is dynamically bound to `departureDate || getTodayLocalDateStr()`, preventing users from choosing a return date prior to departure.
  - **Auto-Clearing Logic**: If a user updates Departure Date to a date after the currently selected Return Date, the Return Date is automatically cleared (`setReturnDate('')`).
  - **Double Validation on Submit**: Client-side submission checks strictly enforce:
    1. Departure Date must be today or later (`departureDate >= todayStr`).
    2. Return Date must be equal to or later than Departure Date (`returnDate >= departureDate`).
- **Transport Mode & Dynamic Class Hierarchy**:
  - `Train` -> Choices restricted to: `AC Sleeper`, `Sleeper`.
  - `Flight` -> Choices restricted to: `Economy`, `Business Class`.
  - `Bus` -> Choices: `AC Sleeper`, `Sleeper`, `Semi-Sleeper`.
  - `Cab` -> Choices: `Sedan`, `SUV`, `Hatchback`.
- **Trip Types & Currency**:
  - `Domestic`: Forex currency field is hidden and defaulted automatically to `INR`.
  - `International`: Forex dropdown dynamically appears, requiring selection of corporate currencies: `USD`, `EUR`, `GBP`, `AED`, `SGD`, `JPY`, or `AUD`.

### 5.3 Smart SharePoint `ProjectData` Master List Integration

1. **Dynamic Schema Discovery**: Queries `ProjectData` on the personal site and resolves columns regardless of casing or spacing (`Projectname`, `Projectcode`, `subproject`, `Department`, `DU`, `Buisinessunit`).
2. **Distinct Project Name Dropdown**: Aggregates unique project names. If multiple project codes exist, shows an informative count badge.
3. **Smart Variant Disambiguation**: If multiple variants exist for a project name, the Project Code field morphs into an interactive select dropdown (`[ProjectCode] - [Subproject] [[DeliveryUnit]]`).
4. **Instant Auto-Fill**: Auto-populates Project Code, Subproject, DU, Business Unit, and Department.

---

## 6. Phase 2 Upgrades: Expense Claims Module (`Expense` & `ExpenseDocs`)

### 6.1 Strict Architectural Dependency

> [!IMPORTANT]
> **Gating Constraint**: An Expense Claim cannot be initiated unless the associated Travel Request has reached the status **`MD approved`** (or subsequent statuses `Tickets Booked` / `Travel Completed`).

In [ExpenseModule.tsx](file:///c:/Users/sandra.george/Downloads/STCHelpdesk_extracted/src/webparts/helpDesk/components/Modules/ExpenseModule.tsx), if an end user attempts to access Expense Claims without an MD-approved trip, the submission is blocked and an instructive banner prompts them to select a valid MD-approved trip.

### 6.2 Claim Submission Architecture & SharePoint Storage

When an expense claim is submitted:
1. **Validation**: Enforces non-empty expense line items, positive amounts, and a selected MD-approved travel request with a valid Request # (format `TR-26-27/xxxx`).
2. **Claim Reference Generation**: Sequentially generated in the format **`CLM-YYYY-####`** (e.g. `CLM-2026-0004`) by inspecting the highest existing sequence in the SharePoint `Expense` list.
3. **Primary Record Storage (`Expense` List)**:
   - Site: `https://nestgroup.sharepoint.com/sites/ithelpdeskstc`
   - List Title: `Expense`
   - Fields Saved:
     - `Title` / `claimReference`: Unique Claim Reference (e.g. `CLM-2026-0004`).
     - `TravelNumber`: The Request # of the linked trip (e.g. `TR-26-27/6165`). *Never uses numeric SharePoint item IDs or hardcoded values.*
     - `requesterEmail`: Requester's Azure AD email.
     - `requestedBy`: Requester's display name.
     - `totalAmount`: Total claimed amount.
     - `advanceDeducted`: Advance taken during travel.
     - `netPayable`: Calculated reimbursable amount ($\text{Total Claim} - \text{Advance}$).
     - `expenses`: JSON stringified itemized line items.
     - `Status`: Initial status set to `Submitted`.

### 6.3 Document Library Metadata Tagging (`ExpenseDocs`)

When invoices and receipts (PDFs, images) are attached to an expense claim, they are uploaded directly to the SharePoint document library **`ExpenseDocs`** (`https://nestgroup.sharepoint.com/sites/ithelpdeskstc/ExpenseDocs`).

To ensure complete traceability in the SharePoint "All Documents" view, `SPService.uploadFilesToExpenseDocs()` enriches each uploaded file item with the following metadata:

| Column Name | Internal Name | Value Description | Example |
| :--- | :--- | :--- | :--- |
| **Expense ID** | `ExpenseID` | Unique Claim Reference of the claim (Text) | `CLM-2026-0004` |
| **Travel Number** | `TravelNumber` | The Request # of the associated travel requisition | `TR-26-27/6165` |
| **Requester Email**| `RequesterEmail`| Azure AD Email of the claimant | `sandra.george@nestgroup.net` |
| **Invoice Number** | `InvoiceNumber` | Invoice / Receipt number of the expense line item | `INV-88391` |

---

## 7. Power Automate Cloud Flows Integration

The application integrates with automated Microsoft Power Automate cloud workflows via direct HTTP triggers.

```
                          POWER AUTOMATE INTEGRATION FLOW
                          
   [ SPFx Frontend / SPService ]
                 |
                 |--- HTTP POST (application/json)
                 v
   +--------------------------------------------------------------------------+
   |             Power Automate Cloud Workflow HTTP Trigger                   |
   | (https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform)|
   +--------------------------------------------------------------------------+
                 |
                 +---> 1. Validate JSON Payload Schema
                 +---> 2. Trigger Email / Teams Approval Adaptive Cards
                 +---> 3. Update Backing SharePoint Lists
                 +---> 4. Return HTTP 200 OK {"message":"Workflow started successfully"}
```

### 7.1 Configured Flow Endpoints ([endpoints.ts](file:///c:/Users/sandra.george/Downloads/STCHelpdesk_extracted/src/webparts/helpDesk/constants/endpoints.ts))

```typescript
export const Endpoints = {
  SiteUrl: 'https://nestgroup.sharepoint.com/sites/ithelpdeskstc',
  PersonalSiteUrl: 'https://nestgroup-my.sharepoint.com/personal/ithelpdesk_stc_nestgroup_net',

  Lists: {
    Tickets: 'IT Tickets',
    PurchaseRequests: 'Purchase Request',
    TravelRequests: 'TravelRequest',
    ExpenseClaims: 'Expense',
    ExpenseDocs: 'ExpenseDocs',
    ProjectData: 'ProjectData',
    // ...
  },

  Flows: {
    // 1. Travel Approval Notification Flow
    TravelApproval: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/31/workflows/a9ea004311f149d591f6e0b8e0f5bc29/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=QVcc47RO9kZq9O7kO_jckGW7TSjprDdqwjnjNa6tx4s',

    // 2. Expense Claim Submission Flow (Optional/Placeholder)
    ExpenseClaim: '',

    // 3. Finance Expense Approval Flow
    FinanceExpenseApproval: 'https://4d4c66181f48eecebf24b6b734cf09.d8.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/24/workflows/82939599c2f2451ca3d160772d7d241b/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=JQgSRwttuXwa4fCDReueD5M0QtvE7q7wHFnwXD2aMTU'
  }
};
```

### 7.2 Finance Expense Approval Flow Details

- **Flow Endpoint**: `Endpoints.Flows.FinanceExpenseApproval`
- **Trigger Locations in UI**:
  Wired into **every Finance Team Approve action** across the entire application:
  1. **`HelpDesk.tsx` -> `handleApproveByFinance()`**: Triggered when Finance approves from the primary HelpDesk container or notifications.
  2. **`ExpenseModule.tsx` -> `handleApproveAsFinance()`**: Triggered when Finance audits and clicks **"Approve as Finance"** in the standalone Expense Claim module view.
  3. **`TravelModule.tsx` -> `handleDirectApproveExpenseByFinance()`**: Triggered across all 4 Finance claim approval buttons inside the Travel & Expense tabs.

#### Standardized JSON Payload Schema:

```json
{
  "id": 14,
  "claimReference": "CLM-2026-0004",
  "travelNumber": "TR-26-27/6165",
  "travelId": "TR-26-27/6165",
  "travelReference": "TR-26-27/6165",
  "requestedBy": "Sandra George",
  "employeeName": "Sandra George",
  "requesterEmail": "sandra.george@nestgroup.net",
  "employeeEmail": "sandra.george@nestgroup.net",
  "department": "Digital Engineering",
  "totalAmount": 12500,
  "advanceDeducted": 5000,
  "netPayable": 7500,
  "currency": "INR",
  "destination": "Bangalore",
  "purpose": "Client Technical Review",
  "expenses": [
    {
      "category": "Hotel",
      "amount": 7500,
      "date": "2026-11-20",
      "remarks": "Business Hotel Stay",
      "invoiceNumber": "INV-10928"
    },
    {
      "category": "Conveyance",
      "amount": 5000,
      "date": "2026-11-21",
      "remarks": "Airport Cab Transfers",
      "invoiceNumber": "CAB-4401"
    }
  ],
  "status": "Finance Approved",
  "approvalStatus": "Finance Approved",
  "stage": "Finance",
  "approvedBy": "Finance Lead",
  "approverEmail": "finance.approver@nestgroup.net",
  "approvedAt": "2026-11-18T11:45:00.000Z",
  "remarks": "Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team."
}
```

#### Flow Execution Response:
- **Success**: Returns `HTTP 200 OK` with response body `{"message":"Workflow started successfully"}`.
- **Handling**: Logged in browser console; UI updates SharePoint `Expense` list status to `Finance Approved`, records transaction audit entry, and displays an informative success toast.

---

## 8. SharePoint Data Architecture & List Reference

### Summary of Lists and Endpoints

| List / Library Title | Site Collection URL | Primary Purpose | Key Internal Column Names |
| :--- | :--- | :--- | :--- |
| **`IT Tickets`** | `sites/ithelpdeskstc` | Incident tickets & service requests | `Title`, `Category`, `SubCategory`, `Severity`, `Status`, `AssignedTo`, `ResponseDueTime`, `ResolutionDueTime`, `Requester` |
| **`Purchase Request`** | `sites/ithelpdeskstc` | Procurement requisitions | `Title`, `Department`, `BusinessUnit`, `TotalAmount`, `Currency`, `Status`, `RequiredBy`, `TypeOfMaterial` |
| **`Expense`** | `sites/ithelpdeskstc` | Post-travel financial claims | `Title`, `claimReference`, `TravelNumber`, `requesterEmail`, `requestedBy`, `totalAmount`, `advanceDeducted`, `netPayable`, `Status`, `expenses` |
| **`ExpenseDocs`** | `sites/ithelpdeskstc` | Document library for receipts/invoices | `FileRef`, `FileLeafRef`, `ExpenseID`, `TravelNumber`, `RequesterEmail`, `InvoiceNumber` |
| **`TravelRequest`** | `personal/ithelpdesk_stc...` | Corporate travel requisitions | `Title`, `RequestedBy`, `TripType`, `ModeofTransport`, `Class_x002f_Category`, `Origin`, `Destination`, `DepartureDate`, `ReturnDate`, `PurposeofTravel`, `ProjectCode`, `Projectname`, `subproject`, `Department`, `DU`, `Buisinessunit`, `Reportingmanager`, `AnticipatedTravelcost`, `Forexexchange`, `Vendor`, `Status`, `TravelAdvanceRequired` |
| **`ProjectData`** | `personal/ithelpdesk_stc...` | Project master list for auto-fill | `Title`, `Projectname`, `Projectcode`, `subproject`, `Department`, `DU`, `Buisinessunit` |
| **`Travel Transactions`** | `personal/ithelpdesk_stc...` | Audit trail of travel lifecycle | `Title`, `TravelId`, `Status`, `Comments`, `ActionBy`, `Created` |
| **`Travel Conversations`**| `personal/ithelpdesk_stc...` | Travel coordination chat thread | `Title`, `Comment`, `Author`, `Created` |
| **`Role Configuration`** | `sites/ithelpdeskstc` | Role mapping table | `Title` (User Email), `Role` (Admin, Agent, PurchaseAdmin, TravelPerson, etc.) |
| **`SLA Details`** | `sites/ithelpdeskstc` | SLA matrices | `Title`, `Severity`, `ResponseTimeHours`, `ResolutionTimeHours` |

---

## 9. Codebase Directory Structure & Component Inventory

```
STCHelpdesk_extracted/
├── config/                                 # SPFx build, bundle, and package configurations
├── src/
│   └── webparts/
│       └── helpDesk/
│           ├── components/
│           │   ├── AppLayout.tsx           # Primary shell, navigation tabs, role visibility gates
│           │   ├── HelpDesk.tsx            # Master container, tab routing, Finance approval handler
│           │   ├── wireframe.module.scss   # Enterprise design system, cards, tables, badges
│           │   ├── Dashboards/             # Executive, Admin, and End-User dashboard widgets
│           │   │   ├── AdminDashboard.tsx
│           │   │   ├── AgentDashboard.tsx
│           │   │   ├── EndUserDashboard.tsx
│           │   │   └── PurchaseManagerDashboard.tsx
│           │   └── Modules/
│           │       ├── TicketsModule.tsx   # IT Ticketing engine & conversation threads
│           │       ├── PurchaseRequestsModule.tsx # Procurement PO engine & multi-currency
│           │       ├── TravelModule.tsx    # Travel requisition, dynamic dates, Origin, project auto-fill
│           │       ├── ExpenseModule.tsx   # Expense claim submission, ExpenseDocs upload, approvals
│           │       ├── ReportsModule.tsx   # Management reporting & CSV export
│           │       └── SettingsModule.tsx  # SLA and category management
│           ├── constants/
│           │   └── endpoints.ts            # Site URLs, list names, and Power Automate flow endpoints
│           └── services/
│               ├── AuthService.ts          # Azure AD user context and profile extraction
│               ├── RoleHelper.ts           # UserRole enums and role resolution logic
│               ├── SPService.ts            # Master SharePoint REST client & Power Automate triggers
│               ├── KekaService.ts          # Keka HRMS API client (auto-fill profile & manager)
│               └── ExpenseService.ts       # Expense calculations, storage helpers, and status changes
├── IT_HelpDesk_Tool_Knowledge_Transfer.md  # Comprehensive technical architecture & handover documentation
├── build.cmd                               # Fast compilation script utilizing local Node 18 runtime
├── package.json                            # Project dependencies and SPFx scripts
└── tsconfig.json                           # TypeScript compiler configuration (ES5 target)
```

---

## 10. Developer Setup, Compilation & Deployment Guide

### 10.1 Environment Prerequisites
- **Node.js**: `v18.20.8` (Recommended: Node 18 LTS)
- **Package Manager**: npm v9+
- **SPFx Build Tools**: Gulp v4+, `@microsoft/sp-build-web` v1.18.2

### 10.2 Build & Verification Commands

```powershell
# 1. Install dependencies (outside node_modules)
npm install

# 2. TypeScript compilation check (0 errors)
npx tsc --noEmit

# 3. Development local build (with extended heap memory for SPFx)
$env:NODE_OPTIONS="--max_old_space_size=4096"
npx gulp build

# 4. Fast local build script
cmd.exe /c "build.cmd"

# 5. Local workbench debugging
npx gulp serve

# 6. Production packaging for SharePoint App Catalog
npx gulp bundle --ship
npx gulp package-solution --ship
```

*The generated `.sppkg` package will be located in `sharepoint/solution/i-thelp-desk.sppkg`, ready for deployment to the Microsoft 365 Tenant App Catalog.*

---

## 11. Frequently Asked Questions (FAQ) & Handover Notes

**Q1: Why is the Purchase Requests tab hidden for some users?**
*Answer*: Corporate compliance requires segregation of responsibilities. Employees (`EndUser`), Corporate Travel Desk (`TravelPerson`), and Accounts (`FinanceTeam`) do not participate in procurement requisitioning. Their navigation tabs are streamlined to display only what they need. Only `PurchaseAdmin`, `PurchasePerson`, and `SuperAdmin` can access procurement features.

**Q2: How does the system ensure Return Date cannot be before Departure Date?**
*Answer*: The system applies a 3-layer protection:
1. Departure date `min` is locked to today's local date (`yyyy-mm-dd`).
2. Return date `min` is dynamically locked to the selected Departure date.
3. If Departure date is moved past the selected Return date, Return date is cleared automatically.
4. Form submit validation re-verifies `departureDate >= today` and `returnDate >= departureDate`.

**Q3: How are uploaded receipts linked to an Expense Claim?**
*Answer*: When receipts are uploaded to the `ExpenseDocs` library, `SPService.uploadFilesToExpenseDocs()` directly writes metadata properties onto each document item:
- `ExpenseID`: `CLM-2026-0004`
- `TravelNumber`: `TR-26-27/6165`
- `RequesterEmail`: Claimant's email
- `InvoiceNumber`: Itemized invoice number
This ensures they appear directly linked in SharePoint library views and audit searches.

**Q4: What happens when the Finance Team approves an expense claim?**
*Answer*:
1. The status in the SharePoint `Expense` list is updated to `Finance Approved`.
2. A transaction audit entry is logged.
3. The Power Automate HTTP trigger (`Endpoints.Flows.FinanceExpenseApproval`) is invoked with full claim details, trip references, itemized line items, and approval metadata.
4. An informative success message is displayed to the user.

---
*Document prepared for NeST Group Engineering & Corporate HelpDesk Team.*
