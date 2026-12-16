# Travel Request Contract — Purchase Admin

## Statuses Consumed & Produced
- **Consumes**: `Pending Purchase Admin` (`TRAVEL_STATUS.PendingPurchaseAdmin`)
- **Produces**:
  - `Admin Approved` (`TRAVEL_STATUS.AdminApproved`) on Approve
  - `Rejected` (`TRAVEL_STATUS.Rejected`) on Reject

## Button Labels (from BRD v1.1)
- `Approve (Admin Approved)`
- `Reject`

## Service Signatures
```ts
approveTravelAsPurchaseAdmin(id: number, actor: IUserInfo, comment?: string): Promise<void>;
rejectTravelAsPurchaseAdmin(id: number, reason: string, actor: IUserInfo): Promise<void>;
```

## SharePoint Columns Read & Written
- **Reads**: All `TravelRequest` columns, `AnticipatedCost`, `AdvanceAmount`, `OriginalAnticipatedCost`, `OriginalAdvanceAmount`, `TotalCost`, `HRDocuments`, `AuditTrail`
- **Writes**: `Status`, `AuditTrail`

## Audit Entries to Append
- Approve: `{ actorRole: 'Admin Head', action: 'Purchase Admin approved (ready for Travel Desk MD Approval)', fromStatus: TRAVEL_STATUS.PendingPurchaseAdmin, toStatus: TRAVEL_STATUS.AdminApproved, comment }`
- Reject: `{ actorRole: 'Admin Head', action: 'Travel Request rejected by Purchase Admin', fromStatus: TRAVEL_STATUS.PendingPurchaseAdmin, toStatus: TRAVEL_STATUS.Rejected, comment: reason }`

## Visibility Rules
- Sees Travel Requests in `Pending Purchase Admin` (and historical requests for audit).

## Open Questions
- None beyond shared Travel status transitions.
