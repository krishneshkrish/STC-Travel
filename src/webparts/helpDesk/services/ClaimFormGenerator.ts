import { IExpensePayload, IExpenseItem } from './ExpenseService';
import { ITravelRequest } from './TravelSPService';
import { IKekaEmployee } from './KekaService';

function escapeHtml(val?: string | number | null): string {
  const s = String(val === undefined || val === null ? '' : val);
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export class ClaimFormGenerator {
  public static formatFormDate(dStr?: string): string {
    if (!dStr) return '-';
    try {
      const d = new Date(dStr);
      if (!isNaN(d.getTime())) {
        const mNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const dayFormatted = ('0' + d.getDate()).slice(-2);
        return `${dayFormatted}-${mNames[d.getMonth()]}-${d.getFullYear()}`;
      }
    } catch {
      // fallback
    }
    return dStr || '-';
  }

  /**
   * Generates the official Helpdesk Expense Claim Form HTML using saved data only:
   * one line per entry with Expense Type, Merchant, Invoice Number, Date, Amount, and Bill File Name.
   */
  public static generateClaimFormHtml(
    claim: IExpensePayload,
    linkedTravel?: ITravelRequest | null,
    kekaProfile?: IKekaEmployee | null
  ): string {
    const claimRef = claim.claimReference || 'CLM';
    const claimantName = claim.claimant?.name || linkedTravel?.requestedBy || linkedTravel?.employeeName || 'Employee';
    const claimantEmail = claim.claimant?.email || claim.requesterEmail || '-';
    const subDate = this.formatFormDate(claim.submissionDate);
    const currency = (claim.financials?.currency || claim.linkedTravel?.currency || 'INR').toUpperCase();

    const employeeNumber = linkedTravel?.employeeId || kekaProfile?.employeeNumber || '-';
    const department = claim.claimant?.department || linkedTravel?.department || kekaProfile?.department || '-';
    const designation = linkedTravel?.designation || kekaProfile?.jobTitle || '-';
    const reportingManager = linkedTravel?.reportingManager || kekaProfile?.reportingManager?.name || '-';
    const businessUnit = linkedTravel?.businessUnit || linkedTravel?.du || kekaProfile?.businessUnit || '-';
    const travelId = claim.linkedTravel?.travelReference || claim.travelNumber || linkedTravel?.travelNumber || '-';
    const projectCode = linkedTravel?.projectCode || '-';
    const status = claim.status || '-';

    const items: IExpenseItem[] = Array.isArray(claim.expenses) ? claim.expenses : [];
    const computedSum = items.reduce((sum, item) => sum + (Number(item.amount) || 0), 0);
    const totalClaim = claim.financials?.totalClaim !== undefined ? Number(claim.financials.totalClaim) : computedSum;
    const advanceDrawn = claim.financials?.advanceDeducted !== undefined
      ? Number(claim.financials.advanceDeducted)
      : (linkedTravel?.advanceAmount ? Number(linkedTravel.advanceAmount) : 0);
    const netPayable = Math.max(0, totalClaim - advanceDrawn);

    const entryRowsHtml = items.length > 0
      ? items.map((item, idx) => {
          const meta = item.meta || {};
          const merchant = meta.merchant || meta.hotel || '-';
          const invoice = meta.invoice || '-';
          const dateRaw = meta.checkIn || meta.startDate || meta.travelDate || meta.localDate || item.date || '';
          const dateStr = dateRaw ? this.formatFormDate(dateRaw) : '-';
          const billName = meta.billFileName || '-';
          const amt = Number(item.amount || 0).toFixed(2);
          return `<tr>
            <td style="border: 1px solid #000; padding: 6px 8px; text-align: center;">${idx + 1}</td>
            <td style="border: 1px solid #000; padding: 6px 8px;">${escapeHtml(item.category || '-')}</td>
            <td style="border: 1px solid #000; padding: 6px 8px;">${escapeHtml(merchant)}</td>
            <td style="border: 1px solid #000; padding: 6px 8px; text-align: center;">${escapeHtml(invoice)}</td>
            <td style="border: 1px solid #000; padding: 6px 8px; text-align: center;">${escapeHtml(dateStr)}</td>
            <td style="border: 1px solid #000; padding: 6px 8px; text-align: right;">${escapeHtml(currency)} ${amt}</td>
            <td style="border: 1px solid #000; padding: 6px 8px; word-break: break-word;">${escapeHtml(billName)}</td>
          </tr>`;
        }).join('')
      : `<tr>
          <td colspan="7" style="border: 1px solid #000; padding: 10px; text-align: center; color: #64748b;">
            No saved expense entries found.
          </td>
        </tr>`;

    return `<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>Helpdesk Expense Claim Form - ${escapeHtml(claimRef)}</title>
    <style>
      * { box-sizing: border-box; }
      body {
        font-family: Arial, sans-serif;
        margin: 20px;
        color: #000;
        background-color: #f8fafc;
        display: flex;
        flex-direction: column;
        align-items: center;
      }
      .page-container {
        width: 100%;
        max-width: 900px;
        background-color: #fff;
        padding: 28px 34px;
        border: 1px solid #cbd5e1;
      }
      .section-banner {
        background-color: #f1f5f9;
        padding: 7px 12px;
        font-weight: bold;
        font-size: 13px;
        border: 1px solid #cbd5e1;
        margin-top: 16px;
        margin-bottom: 8px;
      }
      .meta-table {
        width: 100%;
        border-collapse: collapse;
        margin-bottom: 8px;
        font-size: 11.5px;
      }
      .meta-table td {
        padding: 4px 6px;
        vertical-align: middle;
      }
      .meta-label { color: #475569; }
      .meta-val { color: #000; font-weight: bold; }
      .grid-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 11px;
        margin-bottom: 12px;
      }
      .grid-table th {
        border: 1px solid #000;
        padding: 7px 8px;
        background-color: #f8fafc;
        font-weight: bold;
      }
      @media print {
        @page { size: A4 landscape; margin: 10mm; }
        body { margin: 0; padding: 0; background-color: #fff; }
        .page-container { border: none; padding: 0; max-width: 100%; }
        .no-print { display: none !important; }
      }
    </style>
  </head>
  <body>
    <div class="no-print" style="width: 100%; max-width: 900px; text-align: right; margin-bottom: 12px;">
      <button onclick="window.print();" style="padding: 9px 18px; font-size: 13px; background-color: #0f172a; color: #fff; border: none; border-radius: 6px; cursor: pointer; font-weight: bold;">
        Print / Save as PDF
      </button>
    </div>

    <div class="page-container">
      <div style="display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #0f172a; padding-bottom: 12px; margin-bottom: 14px;">
        <div>
          <h1 style="margin: 0 0 4px 0; font-size: 20px;">Helpdesk — Expense Claim Form</h1>
          <div style="font-size: 12px; color: #475569;">Claim Reference: <strong>${escapeHtml(claimRef)}</strong> • Submitted on ${escapeHtml(subDate)}</div>
        </div>
        <div style="text-align: right; font-size: 12px;">
          <div><strong>Status:</strong> ${escapeHtml(status)}</div>
          <div><strong>Linked Travel #:</strong> ${escapeHtml(travelId)}</div>
        </div>
      </div>

      <div class="section-banner">Employee &amp; Claim Details</div>
      <table class="meta-table">
        <tr>
          <td class="meta-label" style="width: 18%;">Employee Name</td>
          <td class="meta-val" style="width: 32%;">${escapeHtml(claimantName)}</td>
          <td class="meta-label" style="width: 18%;">Employee Email</td>
          <td class="meta-val" style="width: 32%;">${escapeHtml(claimantEmail)}</td>
        </tr>
        <tr>
          <td class="meta-label">Employee Number</td>
          <td class="meta-val">${escapeHtml(employeeNumber)}</td>
          <td class="meta-label">Department</td>
          <td class="meta-val">${escapeHtml(department)}</td>
        </tr>
        <tr>
          <td class="meta-label">Designation</td>
          <td class="meta-val">${escapeHtml(designation)}</td>
          <td class="meta-label">Business Unit</td>
          <td class="meta-val">${escapeHtml(businessUnit)}</td>
        </tr>
        <tr>
          <td class="meta-label">Reporting Manager</td>
          <td class="meta-val">${escapeHtml(reportingManager)}</td>
          <td class="meta-label">Project Code</td>
          <td class="meta-val">${escapeHtml(projectCode)}</td>
        </tr>
      </table>

      <div class="section-banner">Itemized Expense Entries</div>
      <table class="grid-table">
        <thead>
          <tr>
            <th style="width: 5%; text-align: center;">#</th>
            <th style="width: 17%; text-align: left;">Expense Type</th>
            <th style="width: 18%; text-align: left;">Merchant</th>
            <th style="width: 13%; text-align: center;">Invoice Number</th>
            <th style="width: 12%; text-align: center;">Date</th>
            <th style="width: 13%; text-align: right;">Amount</th>
            <th style="width: 22%; text-align: left;">Bill File Name</th>
          </tr>
        </thead>
        <tbody>
          ${entryRowsHtml}
        </tbody>
      </table>

      <div class="section-banner">Claim Summary</div>
      <table class="grid-table" style="max-width: 420px; margin-left: auto;">
        <tbody>
          <tr>
            <td style="border: 1px solid #000; padding: 6px 10px; font-weight: bold;">Total Claim</td>
            <td style="border: 1px solid #000; padding: 6px 10px; text-align: right; font-weight: bold;">${escapeHtml(currency)} ${totalClaim.toFixed(2)}</td>
          </tr>
          <tr>
            <td style="border: 1px solid #000; padding: 6px 10px;">Travel Advance Deducted</td>
            <td style="border: 1px solid #000; padding: 6px 10px; text-align: right;">${escapeHtml(currency)} ${advanceDrawn.toFixed(2)}</td>
          </tr>
          <tr style="background-color: #f0fdf4;">
            <td style="border: 1px solid #000; padding: 6px 10px; font-weight: bold; color: #166534;">Net Payable</td>
            <td style="border: 1px solid #000; padding: 6px 10px; text-align: right; font-weight: bold; color: #166534;">${escapeHtml(currency)} ${netPayable.toFixed(2)}</td>
          </tr>
        </tbody>
      </table>

      <div style="margin-top: 20px; font-size: 10.5px; color: #64748b; border-top: 1px solid #cbd5e1; padding-top: 8px;">
        * This is a computer-generated Helpdesk document based on saved SharePoint records and does not require a physical signature.
      </div>
    </div>
  </body>
</html>`;
  }

  public static downloadClaimForm(
    claim: IExpensePayload,
    linkedTravel?: ITravelRequest | null,
    kekaProfile?: IKekaEmployee | null
  ): void {
    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert('Please allow popups to download or print the Helpdesk Expense Claim Form.');
      return;
    }

    const htmlContent = this.generateClaimFormHtml(claim, linkedTravel, kekaProfile);
    printWindow.document.open();
    printWindow.document.write(htmlContent);
    printWindow.document.close();
  }
}
