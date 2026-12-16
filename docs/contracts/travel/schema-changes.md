# SharePoint Schema Changes — `TravelRequest` List

This document covers **only** the `TravelRequest` SharePoint list columns required by the Travel Request revamp. Existing 24 columns (`field_1` through `field_24`) remain intact.

## New Columns to Provision on `TravelRequest`

| Internal / Display Name | Type | Required | Notes / Allowed Values |
| :--- | :--- | :--- | :--- |
| `TypeOfTravel` | Choice | Yes | `Business`, `Deputation` |
| `TotalCost` | Number | Conditional | Required when `TripType = International` |
| `OriginalAnticipatedCost` | Number | No | Copied once on Reporting Manager's first edit; never overwritten |
| `OriginalAdvanceAmount` | Number | No | Copied once on Reporting Manager's first edit; never overwritten |
| `HRDocuments` | Multiple lines of text (Plain) | No | JSON array or comma-separated list of HR supporting document names/links |
| `VisibleInTravelDesk` | Yes/No (Boolean) | No (default `No`) | Set to `true` upon Reporting Manager approval |
| `RaisedMode` | Choice | No (default `Self`) | `Self`, `OnBehalf`, `Group` |
| `OnBehalfEmployee` | Single line of text | No | Employee name/email when `RaisedMode = OnBehalf` |
| `GroupEmployees` | Multiple lines of text (Plain) | No | JSON array of `{ name, email, reportingManager?, reportingManagerEmail? }` |
| `AuditTrail` | Multiple lines of text (Plain) | No | JSON array of `IAuditEntry` objects |

## Updated Choice Values for `Status` (`field_23`)

Update the `Status` Choice column to include:
- `Pending Reporting Manager`
- `Pending HR Review`
- `Pending Finance Review`
- `Pending Purchase Admin`
- `Admin Approved`
- `Approved`
- `Rejected`
- `Cancelled`

## Graceful Fallback Policy
Services (`ReportingManagerService.ts`, `GroupTravelService.ts`) resolve SharePoint internal field names dynamically and fall back gracefully if any new column has not yet been provisioned in the target SharePoint list (e.g., omitting missing fields on write and defaulting missing fields on read).

## Core Travel Hand-Off Flow
```text
End User (Self) / Travel Desk (On-Behalf) / Project Manager (Group)
     |
     v
[Pending Reporting Manager] ---> Reporting Manager
     |
     +-- Domestic + Business ---------> [Pending Finance Review] + VisibleInTravelDesk = true
     |
     +-- International / Deputation --> [Pending HR Review]      + VisibleInTravelDesk = true
                                              |
                                              v
                                        [Pending Finance Review] -> [Pending Purchase Admin] -> [Admin Approved] -> [Approved]
```
