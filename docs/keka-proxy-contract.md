# Keka Directory Proxy Contract

SPFx runs in the browser, so Keka OAuth credentials (`client_id`, `client_secret`, `api_key`) must **never** be stored in SPFx code or `.sppkg` bundles. Instead, `KekaDirectoryProvider` calls a server-side proxy (`Endpoints.Flows.KekaLookup` in production, or `scripts/keka-dev-proxy.js` in local dev) that holds the credentials and exposes **only** the four operations below.

## Endpoint
`POST <KekaLookupUrl>`  
`Content-Type: application/json`

## Operations

### 1. Get Employee Profile (`action: "employee"`)
- **Request:**
  ```json
  { "action": "employee", "email": "user@helpdesk.local" }
  ```
- **Backing Keka API:**
  1. `POST https://login.keka.com/connect/token` (`grant_type=kekaapi`, `scope=kekaapi`, `client_id`, `client_secret`, `api_key`)
  2. `GET https://<tenant>.keka.com/api/v1/hris/employees?include=manager,department,location&employmentStatus=Working`
- **Response (`200 OK`):** Returns only the fields needed for `IEmployeeProfile`:
  ```json
  {
    "id": "emp-001",
    "employeeNumber": "EMP1024",
    "displayName": "Ananya Nair",
    "email": "ananya.nair@helpdesk.local",
    "jobTitle": "Senior Engineer",
    "department": "IT",
    "du": "DU-1",
    "businessUnit": "BU-1",
    "reportingManager": {
      "id": "emp-002",
      "name": "Suresh Menon",
      "email": "suresh.menon@helpdesk.local"
    }
  }
  ```
- **`404 Not Found`:** Employee does not exist in Keka (triggers Graph fallback).

### 2. Search Employees (`action: "search"`)
- **Request:**
  ```json
  { "action": "search", "query": "ananya" }
  ```
- **Response (`200 OK`):** Array of employee objects matching the `employee` shape above (max 15 items).

### 3. Get Team Members (`action: "team"`)
- **Request:**
  ```json
  { "action": "team", "managerEmail": "pm@helpdesk.local" }
  ```
- **Backing Keka API:** Keka HRIS reporting hierarchy (`manager_id` filter on `/hris/employees`) or PSA project resources.
- **Response (`200 OK`):** Array of employee objects matching the `employee` shape above.

## Error Semantics
- `400` / `422`: Validation error from caller — `EmployeeDirectoryService` does **not** fall back to Graph and surfaces the error.
- `404`: Not found — triggers Graph fallback.
- `429` / `5xx` / timeout: Retried once by `EmployeeDirectoryService`, then falls back to Graph and increments the circuit breaker.
