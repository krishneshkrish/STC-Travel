# Travel Request Manual Test Script (Reporting Manager & Project Manager)

Use the local dev role switcher in `localStorage` (`stc_dummy_role` or `stc_dev_role`) to switch roles during `npm run serve`.

## 1. Project Manager — Group Travel Request (Domestic + Business)
1. Set role to `ProjectManager` (`localStorage.setItem('stc_dummy_role', 'ProjectManager')`) and reload.
2. Open **Travel Requests** from the sidebar.
3. Verify the **+ Group Travel Request** button is visible.
4. Click **+ Group Travel Request**, select 2+ team employees, set:
   - **Trip Type**: `Domestic`
   - **Type of Travel**: `Business`
   - **Anticipated Travel Cost**: `24000`
   - **Travel Advance Required**: checked, **Advance Amount**: `5000`
5. Submit.
6. Verify:
   - Initial status is `Pending Reporting Manager`.
   - `RaisedMode = 'Group'` and `GroupEmployees` stores `{ name, email }[]`.
   - Opening the request Detail View shows `StatusTimeline` and `AuditTrailView` with `"Group Travel Request raised by ..."`, and **no** Approve/Reject buttons.

## 2. Project Manager — Group Travel Request (International + Deputation)
1. Click **+ Group Travel Request**, select team employees, set:
   - **Trip Type**: `International`
   - **Type of Travel**: `Deputation`
   - Verify **Total Cost** field appears and is required.
   - Enter **Anticipated Travel Cost** and **Total Cost**.
2. Submit and verify status is `Pending Reporting Manager`.

## 3. Reporting Manager — Queue, Cost Edit & HR-Skipped Approval (Domestic + Business)
1. Set role to `ReportingManager` (`localStorage.setItem('stc_dummy_role', 'ReportingManager')`) and reload.
2. Open **Travel Requests**. Verify the queue shows requests where `reportingManager` matches the logged-in user, with the status filter defaulting to `Pending Reporting Manager`.
3. Open the `Domestic + Business` request from Test 1.
4. Verify:
   - Requisition details are read-only.
   - **Anticipated Travel Cost** and **Travel Advance Cost (INR)** are editable.
   - Approve button label reads **`Approve -> Travel + Finance`**.
5. Change Anticipated Travel Cost from `24000` to `26000` and Travel Advance Cost from `5000` to `4000`.
6. Click **`Approve -> Travel + Finance`**.
7. Verify:
   - Status transitions to `Pending Finance Review`.
   - `VisibleInTravelDesk` is set to `true`.
   - `OriginalAnticipatedCost` is `24000` and `OriginalAdvanceAmount` is `5000`.
   - `StatusTimeline` shows **HR Skipped**.
   - `AuditTrailView` logs old -> new values and the status transition.
   - In the list view (switch filter to `All` or `Pending Finance Review`), `26000` is shown with `24000` struck through.

## 4. Reporting Manager — International / Deputation Approval (HR Route)
1. Open the `International + Deputation` request from Test 2 as `ReportingManager`.
2. Verify **Total Cost** is shown as read-only and is not editable by the Reporting Manager.
3. Verify Approve button label reads **`Approve -> Travel + HR`**.
4. Click **`Approve -> Travel + HR`**.
5. Verify status transitions to `Pending HR Review` and `VisibleInTravelDesk = true`.

## 5. Reporting Manager — Reject Flow
1. Open a request in `Pending Reporting Manager`.
2. Click **Reject**.
3. Verify a reason is required (`RM_REJECT_REQUIRES_REASON = true`), enter a reason, and confirm.
4. Verify status becomes `Rejected`, `StatusTimeline` shows `Rejected`, and `AuditTrailView` records the reason.
