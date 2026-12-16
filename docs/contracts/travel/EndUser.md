# Travel Request Contract — End User

## Statuses Consumed & Produced
- **Creates**: `Pending Reporting Manager` (using `TRAVEL_STATUS.PendingReportingManager`)
- **Consumes**: All statuses for own requests (`Pending Reporting Manager`, `Pending HR Review`, `Pending Finance Review`, `Pending Purchase Admin`, `Admin Approved`, `Approved`, `Rejected`, `Cancelled`)
- **Produces**:
  - `Pending Reporting Manager` (on submit)
  - `Cancelled` (via `Cancel Request` before an Expense Claim is created)

## Button Labels (from BRD v1.1)
- `+ New Travel Request`
- `Submit Request -> Reporting Manager`
- `Cancel Request` (available throughout all pending stages and `Approved`, until an Expense Claim is created)
- `+ Add Expense` (available when status is `Approved`; navigates to Expense Claim form pre-linked to this trip)

## Service Signatures
```ts
createTravelRequestAsEndUser(input: ITravelRequestInput & { typeOfTravel: TypeOfTravel; totalCost?: number }): Promise<ITravelRequestExt>;
cancelTravelRequestAsEndUser(id: number, reason: string, actor: IUserInfo): Promise<void>;
```

## SharePoint Columns Read & Written
- **Reads**: All 24 existing `TravelRequest` columns + `TypeOfTravel`, `TotalCost`, `OriginalAnticipatedCost`, `OriginalAdvanceAmount`, `HRDocuments`, `AuditTrail`, `RaisedMode`, `OnBehalfEmployee`, `GroupEmployees`
- **Writes**:
  - On Create: 24 existing columns + `TypeOfTravel` (`Business` | `Deputation`), `TotalCost` (required if `TripType === 'International'`), `RaisedMode = 'Self'`, `VisibleInTravelDesk = false`, `Status = TRAVEL_STATUS.PendingReportingManager`, `AuditTrail`
  - On Cancel: `Status = TRAVEL_STATUS.Cancelled`, `AuditTrail`

## Audit Entries to Append
- Create: `{ actorRole: 'End User', action: 'Travel Request created', toStatus: TRAVEL_STATUS.PendingReportingManager }`
- Cancel: `{ actorRole: 'End User', action: 'Travel Request cancelled', fromStatus, toStatus: TRAVEL_STATUS.Cancelled, comment: reason }`

## Visibility Rules
- Sees requests where `Author/EMail` or `requestedBy` matches the logged-in user, or where the user is listed in `OnBehalfEmployee` or `GroupEmployees`.

## Open Questions
- Can a `Rejected` Travel Request be edited and resubmitted, or must the End User create a new request?
- Can multiple Expense Claims be linked to a single `Approved` Travel Request?
- Who receives email notifications when an End User cancels a request?
