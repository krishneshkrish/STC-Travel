# Keka-Primary Employee Directory Notes

## 1. How the Fallback Works
All Travel and Expense employee lookups go through `EmployeeDirectoryService`:
1. **Primary (`DIRECTORY_PRIMARY = 'keka'`)**: Calls `KekaDirectoryProvider` (with an 8-second timeout and 1 automatic retry on network error, `429`, or `5xx`).
2. **Circuit Breaker**: After **3 consecutive Keka failures**, Keka is skipped for **5 minutes** in the current browser session, then retried automatically.
3. **Graph Fallback (`GRAPH_FALLBACK_ENABLED = true`)**: If Keka fails, times out, returns `404` (not found), or omits a Graph-suppliable field (`displayName`, `email`, `department`, `reportingManager`), `EmployeeDirectoryService` calls `GraphDirectoryProvider`.
   - Keka values are never overwritten by Graph.
   - Graph never invents `du` or `businessUnit` — missing fields are recorded in `profile.missingFields` and highlighted in the UI.
   - `4xx` validation errors (`400`, `422`) do **not** fall back to Graph.
4. **In-Memory Cache**: Profiles, searches, and team lists are cached in memory for **10 minutes** (`CACHE_TTL_MS`). Nothing is stored in `localStorage`.

---

## 2. Config Flags (`src/webparts/helpDesk/constants/directoryConfig.ts`)
- `DIRECTORY_PRIMARY`: `'keka'` (set to `'graph'` to switch primary source back to Microsoft Graph).
- `GRAPH_FALLBACK_ENABLED`: `true` (set to `false` to disable Graph fallback).
- `KEKA_TIMEOUT_MS`: `8000`
- `CACHE_TTL_MS`: `600000` (10 minutes)
- `CIRCUIT_BREAKER_THRESHOLD`: `3`
- `CIRCUIT_BREAKER_COOLDOWN_MS`: `300000` (5 minutes)
- `FORCE_KEKA_FAILURE`: `false` (dev-only switch; can also be enabled in browser console via `localStorage.setItem('helpdesk_force_keka_failure', 'true')`).

---

## 3. Microsoft Graph Permissions Needed for Fallback
`config/package-solution.json` was **not** modified. In SharePoint Online API Access:
- **`User.Read`** (typically pre-consented): sufficient for `/me`, `/me/manager`, and `/me/directReports`.
- **`User.Read.All`** (requires **Tenant Admin approval** in SharePoint Admin Center > API Access): required for Graph fallback on On-Behalf lookups (`/users/{email}`, `/users/{email}/manager`, and `/users` search).

---

## 4. Manual Test Script (Using `FORCE_KEKA_FAILURE`)
1. **With Keka OK** (ensure `localStorage.removeItem('helpdesk_force_keka_failure')` and `node scripts/keka-dev-proxy.js` running with `.env`):
   - **Travel Current User Autofill**: Open `+ New Travel Request` -> verify label `"Auto-populated from Keka HRMS"`, editable fields filled, and Audit Trail shows `"Profile data source: Keka"`.
   - **On-Behalf Search**: Search an employee via `EmployeeDirectoryService.searchEmployees` -> verify `source === 'keka'`.
   - **Group Picker**: Open `+ Group Travel Request` -> verify team members load from Keka (or fallback if empty).
   - **Expense Claimant Header**: Open `Expenses` -> verify `"Auto-populated from Keka HRMS"`.
2. **With Keka Down** (run `localStorage.setItem('helpdesk_force_keka_failure', 'true')` and reload):
   - **Travel Current User Autofill**: Open `+ New Travel Request` -> verify non-blocking warning `"Keka is unavailable. Some details were filled from the company directory. Please check DU, BU and Reporting Manager."`, missing `DU`/`BU` highlighted in red and blocking Submit until filled, and Audit Trail shows `"Profile data source: Graph (fallback)"`.
   - **Expense Claimant Header**: Open `Expenses` -> verify the same Graph fallback notice appears.
