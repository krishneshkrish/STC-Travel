# Travel Request Contract — Finance Team

## Statuses Consumed & Produced
- **Consumes**: `Pending Finance Review` (`TRAVEL_STATUS.PendingFinanceReview`)
- **Produces**:
  - `Pending Purchase Admin` (`TRAVEL_STATUS.PendingPurchaseAdmin`) on Approve
  - `Rejected` (`TRAVEL_STATUS.Rejected`) on Reject

## Button Labels (from BRD v1.1)
- `Approve -> Purchase Admin`
- `Reject`

## Service Signatures
```ts
approveTravelAsFinance(id: number, actor: IUserInfo, comment?: string): Promise<void>;
rejectTravelAsFinance(id: number, reason: string, actor: IUserInfo): Promise<void>;
```

## SharePoint Columns Read & Written
- **Reads**: `AnticipatedCost`, `AdvanceAmount`, `OriginalAnticipatedCost`, `OriginalAdvanceAmount`, `TotalCost`, `TypeOfTravel`, `HRDocuments`, `AuditTrail`
- **Writes**: `Status`, `AuditTrail`

## Audit Entries to Append
- Approve: `{ actorRole: 'Finance Team', action: 'Finance verified cost, advance, and HR docs; forwarded to Purchase Admin', fromStatus: TRAVEL_STATUS.PendingFinanceReview, toStatus: TRAVEL_STATUS.PendingPurchaseAdmin, comment }`
- Reject: `{ actorRole: 'Finance Team', action: 'Travel Request rejected by Finance Team', fromStatus: TRAVEL_STATUS.PendingFinanceReview, toStatus: TRAVEL_STATUS.Rejected, comment: reason }`

## Visibility Rules
- Sees Travel Requests in `Pending Finance Review` (and historical requests for audit).

## Open Questions
- Should Finance see a visual badge when `HRDocuments` is empty because HR was skipped (`Domestic + Business`)?
