# CR-1 Notes: Manager-Raised Travel Requests Skip Reporting Manager

## 1. What Changed
When a **Reporting Manager** or **Project Manager** raises a Travel Request (for themselves or for a Group):
- The **Reporting Manager** approval step is skipped.
- Initial `Status` is computed via `getInitialTravelStatus({ raisedByRole, tripType, typeOfTravel })` in `src/webparts/helpDesk/constants/travelStatuses.ts`:
  - `Domestic` + `Business` &rarr; **`Pending Finance Review`** (Reporting Manager and HR skipped)
  - Any other combination (`International` or `Deputation`) &rarr; **`Pending HR Review`** (Reporting Manager skipped)
- `VisibleInTravelDesk` is set to `true` at creation.
- An `AuditTrail` entry is recorded at creation (e.g., `"Reporting Manager step skipped: request raised by a Project Manager (Group)"`).
- `StatusTimeline` reads `wasReportingManagerStepSkipped(audit)` from the audit trail and renders the Reporting Manager step as **Skipped** (no extra SharePoint column required).
- Both **Reporting Manager** and **Project Manager** have a `+ New Travel Request` (self) button, and the submit button label reflects the route (`Submit Request -> HR` or `Submit Request -> Finance`).
- **End User** and **Travel Desk (On-Behalf)** requests are unchanged and still start at `Pending Reporting Manager`.
- A self-approval guard in `ReportingManagerRules.ts` blocks a Reporting Manager from approving a request they raised themselves.

---

## 2. How to Roll Back
Open `src/webparts/helpDesk/constants/travelStatuses.ts` and change:
```ts
export const MANAGER_RAISED_SKIPS_RM_STEP = false;
```
When set to `false`, every newly created Travel Request (including manager-raised ones) starts at `Pending Reporting Manager` with `VisibleInTravelDesk = false`.

---

## 3. Power Automate Changes Required (Outside the Repo)
Previously, the Travel Power Automate flow assumed every newly created `TravelRequest` item started at `Status = Pending Reporting Manager`. With CR-1:
1. **"When an item is created" trigger** will now receive items whose initial `Status` is already `Pending HR Review` or `Pending Finance Review` (with `VisibleInTravelDesk = true`).
2. Update the creation/status-routing branches so that:
   - When created at `Pending HR Review`: notify **HR** (and Travel Desk FYI if applicable), **not** Reporting Manager.
   - When created at `Pending Finance Review`: notify **Finance Team** (and Travel Desk FYI if applicable), **not** Reporting Manager or HR.

---

## 4. Manual Test Script (CR-1)
1. **Reporting Manager (Self) — all 4 combinations:**
   - Switch dev role to `ReportingManager`, click `+ New Travel Request`.
   - For `Domestic + Business`, verify submit button says `Submit Request -> Finance`; submit and check `Status = Pending Finance Review`, `VisibleInTravelDesk = true`, creation audit entry says Reporting Manager step skipped, and `StatusTimeline` shows Reporting Manager as `Skipped`.
   - Repeat for `Domestic + Deputation`, `International + Business`, and `International + Deputation`: verify submit button says `Submit Request -> HR` and `Status = Pending HR Review`.
2. **Project Manager (Self & Group) — all 4 combinations:**
   - Switch dev role to `ProjectManager`.
   - Test both `+ New Travel Request` (Self) and `+ Group Travel Request` (Group) across `Domestic + Business` (`Pending Finance Review`) and the other 3 combinations (`Pending HR Review`).
   - Verify `VisibleInTravelDesk = true`, creation audit entry, and `StatusTimeline` showing Reporting Manager as `Skipped`.
3. **End User (Unchanged):**
   - Switch to `EndUser` (or test `getInitialTravelStatus` with `EndUser` / `TravelPerson`) and confirm requests still start at `Pending Reporting Manager` with `Submit Request -> Reporting Manager`.
