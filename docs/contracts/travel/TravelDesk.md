# Travel Request Contract — Travel Desk (Travel Person)

## Statuses Consumed & Produced
- **Creates** (On-Behalf): `Pending Reporting Manager` (`TRAVEL_STATUS.PendingReportingManager`)
- **Consumes**:
  - All requests where `VisibleInTravelDesk === true` (set upon Reporting Manager approval)
  - `Admin Approved` (`TRAVEL_STATUS.AdminApproved`) for MD finalization
  - `Approved` (`TRAVEL_STATUS.Approved`) for post-MD cancellation
- **Produces**:
  - `Approved` (`TRAVEL_STATUS.Approved`) from `Admin Approved`
  - `Cancelled` (`TRAVEL_STATUS.Cancelled`) from `Approved` (only before an Expense Claim is created)

## Button Labels (from BRD v1.1)
- `+ On-Behalf Travel Request`
- `Set status to MD Approval` (when status is `Admin Approved`)
- `Cancel Request` (when status is `Approved` and no Expense Claim exists)

## Service Signatures
```ts
createOnBehalfTravelRequest(input: ITravelRequestInput & { onBehalfEmployee: string; typeOfTravel: TypeOfTravel; totalCost?: number }, actor: IUserInfo): Promise<ITravelRequestExt>;
setStatusToMdApproval(id: number, actor: IUserInfo): Promise<void>;
cancelTravelAsTravelDesk(id: number, reason: string, actor: IUserInfo): Promise<void>;
```

## SharePoint Columns Read & Written
- **Reads**: All `TravelRequest` columns, `VisibleInTravelDesk`, `RaisedMode`, `OnBehalfEmployee`, `HRDocuments`, `AuditTrail`
- **Writes**:
  - On-Behalf Create: `RaisedMode = 'OnBehalf'`, `OnBehalfEmployee`, `VisibleInTravelDesk = false`, `Status = TRAVEL_STATUS.PendingReportingManager`, `AuditTrail`
  - MD Approval: `Status = TRAVEL_STATUS.Approved`, `AuditTrail`
  - Cancel: `Status = TRAVEL_STATUS.Cancelled`, `AuditTrail`

## Audit Entries to Append
- On-Behalf Create: `{ actorRole: 'Travel Person', action: 'On-Behalf Travel Request raised for <Employee>', toStatus: TRAVEL_STATUS.PendingReportingManager }`
- MD Approval: `{ actorRole: 'Travel Person', action: 'Set status to MD Approval', fromStatus: TRAVEL_STATUS.AdminApproved, toStatus: TRAVEL_STATUS.Approved }`
- Cancel: `{ actorRole: 'Travel Person', action: 'Travel Request cancelled by Travel Desk', fromStatus: TRAVEL_STATUS.Approved, toStatus: TRAVEL_STATUS.Cancelled, comment: reason }`

## Visibility Rules
- Sees requests where `VisibleInTravelDesk === true`, plus On-Behalf requests they created before Reporting Manager approval (confirm in Open Questions).

## Open Questions
- Should Travel Desk see On-Behalf requests they raised *before* Reporting Manager approval, or only after `VisibleInTravelDesk === true`?
- Who is the Reporting Manager for an On-Behalf request (the target employee's Reporting Manager)?
- Does Travel Desk receive a notification email when HR is skipped (`Domestic + Business`)?
