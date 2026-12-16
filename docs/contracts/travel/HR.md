# Travel Request Contract — HR

## Statuses Consumed & Produced
- **Consumes**: `Pending HR Review` (`TRAVEL_STATUS.PendingHRReview`)
- **Produces**:
  - `Pending Finance Review` (`TRAVEL_STATUS.PendingFinanceReview`) on Approve
  - `Rejected` (`TRAVEL_STATUS.Rejected`) on Reject

> Note: `Domestic + Business` requests skip `Pending HR Review` (`isHrRequired('Domestic', 'Business') === false`).

## Button Labels (from BRD v1.1)
- `Upload Doc & Forward to Finance` (or `Approve to Finance` — see Open Questions)
- `Reject`

## Service Signatures
```ts
uploadHrDocsAndApprove(id: number, files: File[], actor: IUserInfo, comment?: string): Promise<void>;
rejectTravelAsHr(id: number, reason: string, actor: IUserInfo): Promise<void>;
```

## SharePoint Columns Read & Written
- **Reads**: All `TravelRequest` columns, `TypeOfTravel`, `TotalCost`, `OriginalAnticipatedCost`, `OriginalAdvanceAmount`, `HRDocuments`, `AuditTrail`
- **Writes**: `HRDocuments` (list of uploaded supporting document filenames/links), `Status`, `AuditTrail`

## Audit Entries to Append
- Approve: `{ actorRole: 'HR', action: 'HR uploaded supporting documents and forwarded to Finance', fromStatus: TRAVEL_STATUS.PendingHRReview, toStatus: TRAVEL_STATUS.PendingFinanceReview, comment }`
- Reject: `{ actorRole: 'HR', action: 'Travel Request rejected by HR', fromStatus: TRAVEL_STATUS.PendingHRReview, toStatus: TRAVEL_STATUS.Rejected, comment: reason }`

## Visibility Rules
- Sees all Travel Requests in `Pending HR Review` (plus read-only audit visibility for completed/past HR-reviewed requests).

## Open Questions
- Exact HR approve button label (`Approve to Finance` vs `Upload Doc & Forward to Finance`).
- Whether `HRDocuments` are stored as `TravelRequest` list attachments or in a separate Document Library with links saved in `HRDocuments`.
