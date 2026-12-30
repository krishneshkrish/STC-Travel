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

  private static cleanRealValue(val?: string | null): string {
    const trimmed = String(val || '').trim();
    if (!trimmed) return '';
    const lower = trimmed.toLowerCase();
    if (
      lower === 'reporting manager' ||
      lower === 'employee' ||
      lower === 'current user' ||
      lower === 'local end user' ||
      lower === 'general' ||
      lower === 'n/a' ||
      lower === 'na' ||
      lower === 'none' ||
      lower === 'not available' ||
      lower === 'unknown' ||
      lower === '-' ||
      lower === '\u2014'
    ) {
      return '';
    }
    return trimmed;
  }

  private static pickRealValue(...candidates: Array<string | undefined | null>): string {
    for (let i = 0; i < candidates.length; i++) {
      const cleaned = this.cleanRealValue(candidates[i]);
      if (cleaned) return cleaned;
    }
    return '';
  }

  /**
   * Generates the official Helpdesk Expense Claim Form HTML using saved data + Keka/Travel Request Employee Details:
   * one line per entry with Expense Type, Merchant, Invoice Number, Date, Amount, and Bill File Name.
   */
  public static generateClaimFormHtml(
    claim: IExpensePayload,
    linkedTravel?: ITravelRequest | null,
    kekaProfile?: IKekaEmployee | null
  ): string {
    const claimRef = claim.claimReference || 'CLM';
    const claimantName =
      this.pickRealValue(
        kekaProfile?.displayName,
        claim.claimant?.name,
        claim.requestedBy,
        linkedTravel?.requestedBy,
        linkedTravel?.employeeName
      ) || '-';
    const claimantEmail = this.pickRealValue(kekaProfile?.email, claim.claimant?.email, claim.requesterEmail, linkedTravel?.authorEmail) || '-';
    const subDate = this.formatFormDate(claim.submissionDate);
    const currency = (claim.financials?.currency || claim.linkedTravel?.currency || 'INR').toUpperCase();

    const employeeNumber = this.pickRealValue(kekaProfile?.employeeNumber, linkedTravel?.employeeId, kekaProfile?.id) || '-';
    const department = this.pickRealValue(kekaProfile?.department, linkedTravel?.department, claim.claimant?.department) || '-';
    const designation = this.pickRealValue(kekaProfile?.jobTitle, linkedTravel?.designation) || '-';
    const reportingManager = this.pickRealValue(kekaProfile?.reportingManager?.name, linkedTravel?.reportingManager) || '-';
    const businessUnit = this.pickRealValue(kekaProfile?.businessUnit, linkedTravel?.businessUnit, linkedTravel?.du) || '-';
    const location = this.pickRealValue(kekaProfile?.location, linkedTravel?.origin) || '-';
    const travelId = claim.linkedTravel?.travelReference || claim.travelNumber || linkedTravel?.travelNumber || '-';
    const projectCode = this.pickRealValue(linkedTravel?.projectCode) || '-';
    const status = claim.status || '-';

    const items: IExpenseItem[] = Array.isArray(claim.expenses) ? claim.expenses : [];
    const computedSum = items.reduce((sum, item) => sum + (Number(item.amount) || 0), 0);
    const totalClaim = claim.financials?.totalClaim !== undefined ? Number(claim.financials.totalClaim) : computedSum;
    const advanceDrawn = claim.financials?.advanceDeducted !== undefined
      ? Number(claim.financials.advanceDeducted)
      : (linkedTravel?.advanceAmount ? Number(linkedTravel.advanceAmount) : 0);

    const classify = (item: IExpenseItem): 'travel' | 'local' | 'accommodation' | 'food' | 'other' => {
      const k = String(item.categoryKey || '').toLowerCase();
      const c = String(item.category || '').toLowerCase();
      if (k === 'local' || c.indexOf('local') !== -1 || c.indexOf('conveyance') !== -1) return 'local';
      if (k === 'travel' || c.indexOf('travel') !== -1) return 'travel';
      if (k === 'accommodation' || c.indexOf('accommodation') !== -1 || c.indexOf('hotel') !== -1) return 'accommodation';
      if (k === 'perdiem' || c.indexOf('food') !== -1 || c.indexOf('per diem') !== -1) return 'food';
      return 'other';
    };

    const travelItems = items.filter(i => classify(i) === 'travel');
    const localItems = items.filter(i => classify(i) === 'local');
    const accomItems = items.filter(i => classify(i) === 'accommodation');
    const foodItems = items.filter(i => classify(i) === 'food');
    const otherItems = items.filter(i => classify(i) === 'other');

    const sumOf = (arr: IExpenseItem[]): number => arr.reduce((s, x) => s + (Number(x.amount) || 0), 0);
    const travelSum = sumOf(travelItems);
    const localSum = sumOf(localItems);
    const accomSum = sumOf(accomItems);
    const foodSum = sumOf(foodItems);
    const otherSum = sumOf(otherItems);

    const fmtAmt = (val: number): string => (val ? val.toFixed(2) : '0.00');

    const emptyRows = (cols: number, count: number = 2): string => {
      let out = '';
      for (let i = 0; i < count; i++) {
        out += '<tr>' + new Array(cols + 1).join('<td class="cell">&nbsp;</td>') + '</tr>';
      }
      return out;
    };

    const travelRowsHtml = travelItems.length > 0
      ? travelItems.map(it => {
          const m = it.meta || {};
          const d = this.formatFormDate(m.travelDate || it.date);
          const origin = m.origin || m.from || '-';
          const dest = m.destination || m.to || '-';
          const mode = [m.mode, m.travelClass || m.class].filter(Boolean).join(' ') || '-';
          return `<tr>
            <td class="cell">${escapeHtml(d)}</td>
            <td class="cell">${escapeHtml(origin)}</td>
            <td class="cell">${escapeHtml(dest)}</td>
            <td class="cell">${escapeHtml(mode)}</td>
            <td class="cell right">${escapeHtml(fmtAmt(Number(it.amount || 0)))}</td>
          </tr>`;
        }).join('')
      : emptyRows(5, 2);

    const localRowsHtml = localItems.length > 0
      ? localItems.map(it => {
          const m = it.meta || {};
          const d = this.formatFormDate(m.localDate || it.date);
          const start = m.origin || m.from || '-';
          const end = m.destination || m.to || '-';
          const by = m.mode || '-';
          return `<tr>
            <td class="cell">${escapeHtml(d)}</td>
            <td class="cell">${escapeHtml(start)}</td>
            <td class="cell">${escapeHtml(end)}</td>
            <td class="cell">${escapeHtml(by)}</td>
            <td class="cell right">${escapeHtml(fmtAmt(Number(it.amount || 0)))}</td>
          </tr>`;
        }).join('')
      : emptyRows(5, 2);

    const accomRowsHtml = accomItems.length > 0
      ? accomItems.map(it => {
          const m = it.meta || {};
          const checkIn = this.formatFormDate(m.checkIn || it.date);
          const checkOut = this.formatFormDate(m.checkOut);
          const hotel = m.hotel || m.merchant || m.location || '-';
          const inv = m.invoice || '-';
          return `<tr>
            <td class="cell">${escapeHtml(checkIn)}</td>
            <td class="cell">${escapeHtml(checkOut)}</td>
            <td class="cell">${escapeHtml(hotel)}</td>
            <td class="cell">${escapeHtml(inv)}</td>
            <td class="cell right">${escapeHtml(fmtAmt(Number(it.amount || 0)))}</td>
          </tr>`;
        }).join('')
      : emptyRows(5, 2);

    const foodRowsHtml = foodItems.length > 0
      ? foodItems.map(it => {
          const m = it.meta || {};
          const d = m.startDate && m.endDate
            ? `${this.formatFormDate(m.startDate)} to ${this.formatFormDate(m.endDate)}`
            : this.formatFormDate(m.billDate || it.date);
          const particulars = m.restaurant || m.merchant || it.details || '-';
          const fType = m.type || 'Per Diem';
          const eligible = String(fType).toLowerCase().indexOf('diem') !== -1
            ? fmtAmt(Number(it.amount || 0))
            : '-';
          return `<tr>
            <td class="cell">${escapeHtml(d)}</td>
            <td class="cell">${escapeHtml(particulars)}</td>
            <td class="cell">${escapeHtml(fType)}</td>
            <td class="cell right">${escapeHtml(eligible)}</td>
            <td class="cell right">${escapeHtml(fmtAmt(Number(it.amount || 0)))}</td>
          </tr>`;
        }).join('')
      : emptyRows(5, 2);

    const otherRowsHtml = otherItems.length > 0
      ? otherItems.map(it => {
          const m = it.meta || {};
          const d = this.formatFormDate(it.date);
          const oType = m.type || it.category || 'Other';
          const particulars = m.description || it.details || '-';
          const extra = m.invoice ? `Inv: ${m.invoice}` : '';
          return `<tr>
            <td class="cell">${escapeHtml(d)}</td>
            <td class="cell">${escapeHtml(oType)}</td>
            <td class="cell">${escapeHtml(particulars)}</td>
            <td class="cell">${escapeHtml(extra)}</td>
            <td class="cell right">${escapeHtml(fmtAmt(Number(it.amount || 0)))}</td>
          </tr>`;
        }).join('')
      : emptyRows(5, 2);

    // Pull approval names/dates from AuditTrail if present
    let auditArr: any[] = [];
    try {
      const rawAudit = (claim as any).auditTrail;
      if (typeof rawAudit === 'string' && rawAudit.trim()) {
        const parsed = JSON.parse(rawAudit);
        if (Array.isArray(parsed)) auditArr = parsed;
      } else if (Array.isArray(rawAudit)) {
        auditArr = rawAudit;
      }
    } catch {
      auditArr = [];
    }
    const findAuditLine = (roleMatch: string[], actionHint?: string): string => {
      const hit = auditArr.find(a => {
        const r = String(a?.actorRole || '').toLowerCase();
        const act = String(a?.action || '').toLowerCase();
        const roleOk = roleMatch.some(rm => r.indexOf(rm) !== -1);
        const actOk = !actionHint || act.indexOf(actionHint) !== -1;
        return roleOk && actOk && act.indexOf('reject') === -1;
      });
      if (!hit) return '';
      const nm = hit.actorName || hit.actorEmail || '';
      const dt = hit.timestamp ? this.formatFormDate(hit.timestamp) : '';
      return [nm, dt].filter(Boolean).join(' — ');
    };

    const rmLine = findAuditLine(['reporting manager']);
    const travelLine =
      findAuditLine(['travel']) ||
      (claim.travelApproval?.approvedBy
        ? `${claim.travelApproval.approvedBy}${claim.travelApproval.approvedAt ? ' — ' + this.formatFormDate(claim.travelApproval.approvedAt) : ''}`
        : '');
    const financeLine =
      findAuditLine(['finance team']) ||
      (claim.financeApproval?.approvedBy
        ? `${claim.financeApproval.approvedBy}${claim.financeApproval.approvedAt ? ' — ' + this.formatFormDate(claim.financeApproval.approvedAt) : ''}`
        : '');
    const finalLine = findAuditLine(['admin head', 'purchase admin', 'purchase person', 'finance manager']);

    return `<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>Expense Claim Form - ${escapeHtml(claimRef)}</title>
    <style>
      * { box-sizing: border-box; }
      body {
        font-family: Arial, Helvetica, sans-serif;
        margin: 0;
        padding: 20px;
        color: #111827;
        background-color: #f8fafc;
      }
      .page {
        width: 100%;
        max-width: 820px;
        margin: 0 auto 24px auto;
        background-color: #fff;
        padding: 30px 36px;
        border: 1px solid #cbd5e1;
      }
      .header-row {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 18px;
      }
      .doc-title {
        font-size: 20px;
        font-weight: 700;
        margin: 0 0 4px 0;
        color: #000;
      }
      .doc-sub {
        font-size: 11.5px;
        color: #374151;
        margin: 0;
      }
      .brand-box {
        display: flex;
        align-items: center;
        gap: 10px;
        text-align: left;
      }
      .brand-divider {
        width: 1.5px;
        height: 28px;
        background-color: #334155;
      }
      .section-bar {
        background-color: #f3f4f6;
        padding: 7px 12px;
        font-weight: 700;
        font-size: 12.5px;
        color: #111827;
        margin-top: 16px;
        margin-bottom: 10px;
      }
      .meta-grid {
        width: 100%;
        border-collapse: collapse;
        font-size: 11px;
        margin-bottom: 6px;
      }
      .meta-grid td {
        padding: 5px 8px;
        vertical-align: top;
        width: 25%;
      }
      .lbl {
        color: #6b7280;
        font-size: 10px;
        margin-bottom: 2px;
      }
      .val {
        color: #111827;
        font-weight: 700;
        font-size: 11px;
      }
      .tbl-title {
        font-size: 12px;
        font-weight: 700;
        color: #111827;
        margin: 14px 0 4px 0;
      }
      .form-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 10.5px;
        margin-bottom: 10px;
      }
      .form-table th {
        border: 1px solid #111827;
        padding: 6px 8px;
        text-align: left;
        font-weight: 700;
        background-color: #fff;
      }
      .form-table .cell {
        border: 1px solid #111827;
        padding: 6px 8px;
        min-height: 22px;
      }
      .right { text-align: right !important; }
      .center { text-align: center !important; }
      .sig-line {
        font-size: 11.5px;
        color: #111827;
        margin: 10px 0;
      }
      .footer-note {
        margin-top: 28px;
        font-size: 10.5px;
        color: #374151;
      }
      .page-break {
        page-break-before: always;
      }
      @media print {
        @page { size: A4 portrait; margin: 12mm; }
        body { background-color: #fff; padding: 0; }
        .page { border: none; padding: 0; margin: 0; max-width: 100%; }
        .no-print { display: none !important; }
      }
    </style>
  </head>
  <body>
    <div class="no-print" style="max-width: 820px; margin: 0 auto 12px auto; text-align: right;">
      <button onclick="window.print();" style="padding: 9px 18px; font-size: 13px; background-color: #0f172a; color: #fff; border: none; border-radius: 6px; cursor: pointer; font-weight: 700;">
        Print / Save as PDF
      </button>
    </div>

    <!-- PAGE 1 -->
    <div class="page">
      <div class="header-row">
        <div>
          <div class="doc-title">Expense Claim ID: ${escapeHtml(claimRef)}</div>
          <p class="doc-sub">Submitted by <strong>${escapeHtml(claimantName)}</strong> on <strong>${escapeHtml(subDate)}</strong></p>
        </div>
        <div class="brand-box">
          <div style="display:inline-flex;align-items:center;justify-content:center;width:36px;height:36px;border-radius:50%;border:2px solid #dc2626;color:#1e3a8a;font-weight:800;font-size:9px;">NeST</div>
          <div style="font-size:13px;font-weight:800;color:#1e293b;line-height:1.1;">NeST<br/><span style="color:#2563eb;font-weight:700;">DIGITAL</span></div>
          <div class="brand-divider"></div>
          <div style="font-size:10.5px;font-weight:700;color:#334155;line-height:1.15;">SMART<br/>TECHNOLOGY<br/>CENTER</div>
        </div>
      </div>

      <div class="section-bar">Employee Details</div>
      <table class="meta-grid">
        <tr>
          <td><div class="lbl">Employee Number</div><div class="val">${escapeHtml(employeeNumber)}</div></td>
          <td><div class="lbl">Employee Name</div><div class="val">${escapeHtml(claimantName)}</div></td>
          <td><div class="lbl">Designation</div><div class="val">${escapeHtml(designation)}</div></td>
          <td><div class="lbl">Business Unit</div><div class="val">${escapeHtml(businessUnit)}</div></td>
        </tr>
        <tr>
          <td><div class="lbl">Department</div><div class="val">${escapeHtml(department)}</div></td>
          <td><div class="lbl">Location</div><div class="val">${escapeHtml(location)}</div></td>
          <td><div class="lbl">Reporting Manager</div><div class="val">${escapeHtml(reportingManager)}</div></td>
          <td><div class="lbl">Email</div><div class="val">${escapeHtml(claimantEmail)}</div></td>
        </tr>
      </table>

      <div class="section-bar">Claim Details</div>
      <table class="meta-grid">
        <tr>
          <td><div class="lbl">Travel Id</div><div class="val">${escapeHtml(travelId)}</div></td>
          <td><div class="lbl">Claim Amount</div><div class="val">${escapeHtml(currency)} ${escapeHtml(totalClaim.toFixed(2))}</div></td>
          <td><div class="lbl">Submitted By</div><div class="val">${escapeHtml(claimantName)}</div></td>
          <td><div class="lbl">Submitted On</div><div class="val">${escapeHtml(subDate)}</div></td>
        </tr>
        <tr>
          <td><div class="lbl">Status</div><div class="val">${escapeHtml(status)}</div></td>
          <td><div class="lbl">Project Code</div><div class="val">${escapeHtml(projectCode)}</div></td>
          <td colspan="2"></td>
        </tr>
      </table>

      <div class="tbl-title">1. Travelling Expenses</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:16%;">Date</th>
            <th style="width:22%;">Origin</th>
            <th style="width:22%;">Destination</th>
            <th style="width:22%;">Mode Of Transport</th>
            <th style="width:18%;" class="right">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>${travelRowsHtml}</tbody>
      </table>

      <div class="tbl-title">2. Local Conveyance</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:16%;">Date</th>
            <th style="width:22%;">Starting Point</th>
            <th style="width:22%;">Ending Point</th>
            <th style="width:22%;">Travel By</th>
            <th style="width:18%;" class="right">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>${localRowsHtml}</tbody>
      </table>

      <div class="tbl-title">3. Accommodation</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:16%;">Check In Date</th>
            <th style="width:16%;">Check Out Date</th>
            <th style="width:30%;">Hotel Name</th>
            <th style="width:20%;">Invoice Number</th>
            <th style="width:18%;" class="right">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>${accomRowsHtml}</tbody>
      </table>

      <div class="tbl-title">4. Food</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:20%;">Date</th>
            <th style="width:28%;">Particulars</th>
            <th style="width:18%;">Type</th>
            <th style="width:16%;" class="right">Eligible Amount</th>
            <th style="width:18%;" class="right">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>${foodRowsHtml}</tbody>
      </table>

      <div class="tbl-title">5. Other Expenses</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:16%;">Date</th>
            <th style="width:20%;">Type</th>
            <th style="width:28%;">Particulars</th>
            <th style="width:18%;"></th>
            <th style="width:18%;" class="right">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>${otherRowsHtml}</tbody>
      </table>
    </div>

    <!-- PAGE 2 -->
    <div class="page page-break">
      <div class="tbl-title" style="font-size:13px;margin-top:0;margin-bottom:8px;">Claim Summary</div>
      <table class="form-table">
        <thead>
          <tr>
            <th style="width:12%;" class="center">Sl. No</th>
            <th style="width:58%;" class="center">Details</th>
            <th style="width:30%;" class="center">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>
          <tr><td class="cell center">1</td><td class="cell center">Travelling Expenses</td><td class="cell right">${escapeHtml(fmtAmt(travelSum))}</td></tr>
          <tr><td class="cell center">2</td><td class="cell center">Local Conveyance</td><td class="cell right">${escapeHtml(fmtAmt(localSum))}</td></tr>
          <tr><td class="cell center">3</td><td class="cell center">Accommodation</td><td class="cell right">${escapeHtml(fmtAmt(accomSum))}</td></tr>
          <tr><td class="cell center">4</td><td class="cell center">Per Diem / Food</td><td class="cell right">${escapeHtml(fmtAmt(foodSum))}</td></tr>
          <tr><td class="cell center">5</td><td class="cell center">Other Expenses</td><td class="cell right">${escapeHtml(fmtAmt(otherSum))}</td></tr>
        </tbody>
      </table>

      <table class="form-table" style="margin-top:18px;">
        <thead>
          <tr>
            <th style="width:12%;" class="center">Sl. No</th>
            <th style="width:58%;" class="center">Details</th>
            <th style="width:30%;" class="center">Amount (${escapeHtml(currency)})</th>
          </tr>
        </thead>
        <tbody>
          <tr><td class="cell center">1</td><td class="cell center"><strong>Total Claim</strong></td><td class="cell right"><strong>${escapeHtml(fmtAmt(totalClaim))}</strong></td></tr>
          <tr><td class="cell center">2</td><td class="cell center"><strong>Travel Advance Drawn</strong></td><td class="cell right"><strong>${escapeHtml(fmtAmt(advanceDrawn))}</strong></td></tr>
        </tbody>
      </table>

      <div style="margin-top:28px;">
        <div class="sig-line"><strong>Approved by:</strong> Reporting Manager ${rmLine ? `(${escapeHtml(rmLine)})` : '(Name) date'}</div>
        <div class="sig-line"><strong>Verified by:</strong> Travel Team ${travelLine ? `(${escapeHtml(travelLine)})` : '(Name and Date)'}</div>
        <div class="sig-line"><strong>Finance:</strong> Finance Executive ${financeLine ? `(${escapeHtml(financeLine)})` : '(Name and date)'}</div>
        <div class="sig-line"><strong>Final Approval/ Authorization:</strong> Admin Head and Finance Manager ${finalLine ? `(${escapeHtml(finalLine)})` : ''}</div>
      </div>

      <div class="footer-note">
        * This is a computer generated document and does not require signature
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
