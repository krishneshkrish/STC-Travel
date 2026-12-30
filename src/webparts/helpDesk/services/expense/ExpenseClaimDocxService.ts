/* eslint-disable @typescript-eslint/no-explicit-any */
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { saveAs } from 'file-saver';
import { IExpenseItem, IExpensePayload } from '../ExpenseService';
import { ITravelRequest } from '../TravelSPService';
import { IKekaEmployee } from '../KekaService';
import { EXPENSE_CLAIM_TEMPLATE_BASE64 } from '../../assets/forms/expenseFormTemplate';

const base64ToUint8Array = (base64: string): Uint8Array => {
  const binary = window.atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
};

const formatDate = (dStr?: string): string => {
  if (!dStr) return '';
  try {
    const d = new Date(dStr);
    if (!isNaN(d.getTime())) {
      const mNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      return `${('0' + d.getDate()).slice(-2)}-${mNames[d.getMonth()]}-${d.getFullYear()}`;
    }
  } catch {
    // ignore
  }
  return String(dStr || '').trim();
};

const cleanVal = (val?: string | null): string => {
  const t = String(val || '').trim();
  if (!t) return '';
  const l = t.toLowerCase();
  if (l === 'n/a' || l === 'na' || l === 'none' || l === '-' || l === 'unknown' || l === 'employee') {
    return '';
  }
  return t;
};

const pickVal = (...vals: Array<string | undefined | null>): string => {
  for (let i = 0; i < vals.length; i++) {
    const c = cleanVal(vals[i]);
    if (c) return c;
  }
  return '';
};

const classifyItem = (item: IExpenseItem): 'travel' | 'local' | 'accommodation' | 'food' | 'other' => {
  const k = String(item.categoryKey || '').toLowerCase();
  const c = String(item.category || '').toLowerCase();
  if (k === 'local' || c.indexOf('local') !== -1 || c.indexOf('conveyance') !== -1) return 'local';
  if (k === 'travel' || c.indexOf('travel') !== -1) return 'travel';
  if (k === 'accommodation' || c.indexOf('accommodation') !== -1 || c.indexOf('hotel') !== -1) return 'accommodation';
  if (k === 'perdiem' || c.indexOf('food') !== -1 || c.indexOf('per diem') !== -1) return 'food';
  return 'other';
};

export class ExpenseClaimDocxService {
  /**
   * Builds the docxtemplater payload strictly matching tags inside Expense-Claim-form_tagged.docx
   */
  public static buildClaimDocxData(
    claim: IExpensePayload,
    linkedTravel?: ITravelRequest | null,
    kekaProfile?: IKekaEmployee | null
  ): Record<string, any> {
    const items: IExpenseItem[] = Array.isArray(claim.expenses) ? claim.expenses : [];
    const currency = (claim.financials?.currency || claim.linkedTravel?.currency || 'INR').toUpperCase();

    const employeeName = pickVal(
      kekaProfile?.displayName,
      claim.claimant?.name,
      claim.requestedBy,
      linkedTravel?.requestedBy,
      linkedTravel?.employeeName
    );
    const employeeNumber = pickVal(
      kekaProfile?.employeeNumber,
      linkedTravel?.employeeId,
      kekaProfile?.id
    );
    const designation = pickVal(kekaProfile?.jobTitle, linkedTravel?.designation);
    const businessUnit = pickVal(
      kekaProfile?.businessUnit,
      linkedTravel?.businessUnit,
      linkedTravel?.du
    );
    const department = pickVal(
      kekaProfile?.department,
      linkedTravel?.department,
      claim.claimant?.department
    );
    const location = pickVal(kekaProfile?.location, linkedTravel?.origin);
    const reportingManager = pickVal(
      kekaProfile?.reportingManager?.name,
      linkedTravel?.reportingManager
    );
    const travelId = pickVal(
      claim.linkedTravel?.travelReference,
      claim.travelNumber,
      linkedTravel?.travelNumber
    );
    const projectCode = pickVal(linkedTravel?.projectCode);
    const submittedBy = employeeName;
    const submittedOn = formatDate(claim.submissionDate);

    const travelItems = items.filter(i => classifyItem(i) === 'travel');
    const localItems = items.filter(i => classifyItem(i) === 'local');
    const accomItems = items.filter(i => classifyItem(i) === 'accommodation');
    const foodItems = items.filter(i => classifyItem(i) === 'food');
    const otherItems = items.filter(i => classifyItem(i) === 'other');

    const sumOf = (arr: IExpenseItem[]): number => arr.reduce((s, x) => s + (Number(x.amount) || 0), 0);
    const fmt = (n: number): string => (isNaN(n) ? '0.00' : n.toFixed(2));

    const travelSum = sumOf(travelItems);
    const localSum = sumOf(localItems);
    const accomSum = sumOf(accomItems);
    const foodSum = sumOf(foodItems);
    const otherSum = sumOf(otherItems);
    const totalClaim =
      claim.financials?.totalClaim !== undefined
        ? Number(claim.financials.totalClaim)
        : travelSum + localSum + accomSum + foodSum + otherSum;
    const advanceDrawn =
      linkedTravel?.advanceAmount !== undefined && linkedTravel?.advanceAmount !== null && Number(linkedTravel.advanceAmount) > 0
        ? Number(linkedTravel.advanceAmount)
        : Number(claim.financials?.advanceDeducted || 0);

    // Parse approval lines from AuditTrail JSON or auditEntries[]
    let auditArr: any[] = [];
    try {
      const rawAudit = (claim as any).auditTrail || (claim as any).auditEntries;
      if (typeof rawAudit === 'string' && rawAudit.trim()) {
        const parsed = JSON.parse(rawAudit);
        if (Array.isArray(parsed)) auditArr = parsed;
      } else if (Array.isArray(rawAudit)) {
        auditArr = rawAudit;
      }
    } catch {
      auditArr = [];
    }

    const findAudit = (matchers: string[]): string => {
      const hit = auditArr.find(a => {
        const r = String(a?.actorRole || '').toLowerCase();
        const act = String(a?.action || '').toLowerCase();
        if (act.indexOf('reject') !== -1 || act.indexOf('submit') !== -1) return false;
        return matchers.some(rm => r.indexOf(rm) !== -1 || act.indexOf(rm) !== -1);
      });
      if (!hit) return '';
      const nm = hit.actorName || hit.actorEmail || '';
      const dt = hit.timestamp ? formatDate(hit.timestamp) : '';
      return nm || dt ? `(${[nm, dt].filter(Boolean).join(' - ')})` : '';
    };

    const rmApproval = findAudit(['reporting manager', 'rm approved']);
    const travelApproval =
      findAudit(['travel person', 'travel desk', 'approve bills', 'verified bills']) ||
      (claim.travelApproval?.approvedBy
        ? `(${[claim.travelApproval.approvedBy, formatDate(claim.travelApproval.approvedAt)].filter(Boolean).join(' - ')})`
        : '');
    const financeApproval =
      findAudit(['finance team', 'finance executive', 'settle', 'settlement']) ||
      (claim.financeApproval?.approvedBy
        ? `(${[claim.financeApproval.approvedBy, formatDate(claim.financeApproval.approvedAt)].filter(Boolean).join(' - ')})`
        : '');
    const finalApproval = findAudit(['admin head', 'purchase admin', 'final approval', 'purchase person', 'finance manager']);

    return {
      claimId: claim.claimReference || String(claim.id || ''),
      submittedBy,
      submittedOn,
      employeeNumber,
      employeeName,
      designation,
      businessUnit,
      department,
      location,
      reportingManager,
      travelId,
      status: claim.status || '',
      claimAmount: `${currency} ${fmt(totalClaim)}`,
      projectCode,
      travelRows: travelItems.map(it => {
        const m = it.meta || {};
        return {
          date: formatDate(m.travelDate || it.date),
          origin: m.origin || m.from || '',
          destination: m.destination || m.to || '',
          mode: [m.mode, m.travelClass || m.class].filter(Boolean).join(' '),
          amount: fmt(Number(it.amount || 0))
        };
      }),
      localRows: localItems.map(it => {
        const m = it.meta || {};
        return {
          date: formatDate(m.localDate || it.date),
          start: m.origin || m.from || '',
          end: m.destination || m.to || '',
          travelBy: m.mode || '',
          amount: fmt(Number(it.amount || 0))
        };
      }),
      accomRows: accomItems.map(it => {
        const m = it.meta || {};
        return {
          checkIn: formatDate(m.checkIn || it.date),
          checkOut: formatDate(m.checkOut),
          hotelName: m.hotel || m.merchant || m.location || '',
          invoiceNumber: m.invoice || '',
          amount: fmt(Number(it.amount || 0))
        };
      }),
      foodRows: foodItems.map(it => {
        const m = it.meta || {};
        const d =
          m.startDate && m.endDate
            ? `${formatDate(m.startDate)} to ${formatDate(m.endDate)}`
            : formatDate(m.billDate || it.date);
        const detailsLower = String(it.details || '').toLowerCase();
        const hasBillOrInvoice = Boolean(
          m.invoice ||
          m.billFile ||
          (Array.isArray(m.billFiles) && m.billFiles.length > 0) ||
          m.billFileName ||
          detailsLower.indexOf('food with bill') !== -1 ||
          detailsLower.indexOf('inv:') !== -1
        );
        const fType = m.type
          ? String(m.type)
          : hasBillOrInvoice
          ? 'Food with Bill'
          : detailsLower.indexOf('per diem') !== -1
          ? 'Per Diem'
          : '-';
        const eligible = String(fType).toLowerCase().indexOf('diem') !== -1 ? fmt(Number(it.amount || 0)) : '-';
        return {
          date: d,
          particulars: m.restaurant || m.merchant || it.details || '',
          type: fType,
          eligibleAmount: eligible,
          amount: fmt(Number(it.amount || 0))
        };
      }),
      otherRows: otherItems.map(it => {
        const m = it.meta || {};
        return {
          date: formatDate(it.date),
          type: m.type || it.category || 'Other',
          particulars: m.description || it.details || '',
          invoiceNumber: m.invoice || '',
          amount: fmt(Number(it.amount || 0))
        };
      }),
      travelTotal: fmt(travelSum),
      localTotal: fmt(localSum),
      accomTotal: fmt(accomSum),
      foodTotal: fmt(foodSum),
      otherTotal: fmt(otherSum),
      totalClaim: fmt(totalClaim),
      travelAdvanceDrawn: fmt(advanceDrawn),
      rmApproval,
      travelApproval,
      financeApproval,
      finalApproval
    };
  }

  /**
   * Renders the tagged Expense-Claim-form_tagged.docx template using PizZip + Docxtemplater
   * and triggers a direct .docx download (identical pattern to TravelFormDocxService).
   */
  public static downloadClaimDocx(
    claim: IExpensePayload,
    linkedTravel?: ITravelRequest | null,
    kekaProfile?: IKekaEmployee | null
  ): void {
    const data = this.buildClaimDocxData(claim, linkedTravel, kekaProfile);
    const zip = new PizZip(base64ToUint8Array(EXPENSE_CLAIM_TEMPLATE_BASE64));
    const doc = new Docxtemplater(zip, {
      paragraphLoop: true,
      linebreaks: true,
      nullGetter: () => ''
    });
    doc.render(data);
    const blob = doc.getZip().generate({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
    const safeRef = (claim.claimReference || String(claim.id || 'Claim')).replace(/[^a-zA-Z0-9_-]/g, '_');
    saveAs(blob, `Expense_Claim_${safeRef}.docx`);
  }
}
