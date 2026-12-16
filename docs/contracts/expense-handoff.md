# Expense Claim Module — Handoff Note

This one-page note summarizes what the **Travel Request** team has built that the **Expense Claim** engineers can reuse, and clarifies ownership boundaries.

## Shared Files Available for Reuse
1. `src/webparts/helpDesk/services/AuditTrailHelper.ts`
   - Generic `IAuditEntry`, `parseAuditTrail(json)`, and `appendAuditEntry(json, entry)` helpers for reading/writing SharePoint `AuditTrail` JSON arrays.
2. `src/webparts/helpDesk/components/Modules/travel/StatusTimeline.tsx`
   - Vertical status timeline component with frozen props `{ status, tripType, typeOfTravel, audit, kind? }`. Pass `kind="expense"` and extend the expense branch when implementing Expense stages.
3. `src/webparts/helpDesk/components/Modules/travel/AuditTrailView.tsx`
   - Chronological audit trail viewer accepting `{ audit: IAuditEntry[] }`.
4. `src/webparts/helpDesk/services/RoleHelper.ts` & `src/webparts/helpDesk/services/auth.ts`
   - `UserRole.ReportingManager`, `UserRole.HR`, and `UserRole.ProjectManager` are already registered in `UserRole`, `determineRole`, and local dev role overrides.

## Ownership Boundary (Not Built Yet)
- The **Reporting Manager** Expense approval step (`Pending Reporting Manager` -> `Pending Purchase Admin`, BRD section 4.2 / workflow 3.2) and the **Project Manager** Group Expense Claims (`RaisedMode = 'Group'`) are **NOT built** in this phase.
- All Expense screens, statuses, bill grouping, Claim Form exports, and SharePoint `Expense` list logic belong to the Expense Claim engineering team.
