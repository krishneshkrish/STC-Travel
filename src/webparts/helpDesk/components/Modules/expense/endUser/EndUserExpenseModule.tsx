import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../../../services/AuthService';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import { ExpenseService, IExpenseItem, IExpensePayload, ExpenseCategoryKey } from '../../../../services/ExpenseService';
import { ExpenseSPService } from '../../../../services/ExpenseSPService';
import { isTravelApprovedForExpense } from '../../TravelModule';
import styles from '../../../wireframe.module.scss';

export interface IExpenseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

interface ILinkedTravelContext {
  id: string;
  ref: string;
  destination: string;
  purpose: string;
  currency: string;
  advance: number;
  status: string;
  employeeName: string;
  employeeEmail: string;
  department: string;
}

const EXPENSE_CATEGORIES: Array<{ key: ExpenseCategoryKey; label: string }> = [
  { key: 'travel', label: 'Travel / Tickets' },
  { key: 'accommodation', label: 'Accommodation / Hotel' },
  { key: 'local', label: 'Local Conveyance' },
  { key: 'perdiem', label: 'Meals / Per Diem' },
  { key: 'other', label: 'Other Expenses' }
];

const readLinkedTravelFromSession = (user: IUserInfo): ILinkedTravelContext | null => {
  try {
    const id = sessionStorage.getItem('active_expense_travel_id') || '';
    if (!id) return null;
    return {
      id,
      ref: sessionStorage.getItem('active_expense_travel_ref') || id,
      destination: sessionStorage.getItem('active_expense_travel_destination') || '',
      purpose: sessionStorage.getItem('active_expense_travel_purpose') || '',
      currency: sessionStorage.getItem('active_expense_travel_currency') || 'INR',
      advance: parseFloat(sessionStorage.getItem('active_expense_travel_advance') || '0') || 0,
      status: sessionStorage.getItem('active_expense_travel_status') || '',
      employeeName: sessionStorage.getItem('active_expense_employee_name') || user.displayName || '',
      employeeEmail: sessionStorage.getItem('active_expense_employee_email') || user.email || '',
      department: sessionStorage.getItem('active_expense_employee_department') || user.department || ''
    };
  } catch {
    return null;
  }
};

export const EndUserExpenseModule: React.FC<IExpenseModuleProps> = ({ user, context, onNavigate }) => {
  const travelSPService = React.useMemo(() => new TravelSPService(context), [context]);
  const expenseSPService = React.useMemo(() => new ExpenseSPService(context), [context]);

  const [linkedTrip, setLinkedTrip] = React.useState<ILinkedTravelContext | null>(() =>
    readLinkedTravelFromSession(user)
  );
  const [approvedTrips, setApprovedTrips] = React.useState<ITravelRequest[]>([]);
  const [myClaims, setMyClaims] = React.useState<IExpensePayload[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  // Claim form state
  const [categoryKey, setCategoryKey] = React.useState<ExpenseCategoryKey>('travel');
  const [expenseDate, setExpenseDate] = React.useState<string>('');
  const [amountInput, setAmountInput] = React.useState<string>('');
  const [invoiceNumber, setInvoiceNumber] = React.useState<string>('');
  const [detailsInput, setDetailsInput] = React.useState<string>('');
  const [items, setItems] = React.useState<IExpenseItem[]>([]);
  const [attachedFiles, setAttachedFiles] = React.useState<File[]>([]);
  const [formError, setFormError] = React.useState<string | null>(null);
  const [submitSuccess, setSubmitSuccess] = React.useState<IExpensePayload | null>(null);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);

  const loadExpenseContext = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    try {
      const sessionTrip = readLinkedTravelFromSession(user);
      const userTrips = await travelSPService.getTravelRequests(user.email, false).catch(() => []);
      const approved = userTrips.filter(t => isTravelApprovedForExpense(t.status));
      setApprovedTrips(approved);

      if (sessionTrip) {
        // Re-verify against fetched trip if available so status cannot be spoofed
        const matched = userTrips.find(
          t => String(t.id) === String(sessionTrip.id) || t.travelNumber === sessionTrip.ref
        );
        if (matched) {
          setLinkedTrip({
            id: String(matched.id),
            ref: matched.travelNumber,
            destination: matched.destination,
            purpose: matched.purpose,
            currency: matched.forexExchange || matched.currency || 'INR',
            advance: Number(matched.advanceAmount || 0),
            status: matched.status,
            employeeName: matched.requestedBy || matched.employeeName || sessionTrip.employeeName,
            employeeEmail: matched.authorEmail || sessionTrip.employeeEmail,
            department: matched.department || sessionTrip.department
          });
        } else {
          setLinkedTrip(sessionTrip);
        }
      }

      const localClaims = ExpenseService.getAllExpenseClaims();
      let spClaims: IExpensePayload[] = [];
      try {
        spClaims = await expenseSPService.getExpenseClaims();
      } catch {
        spClaims = [];
      }

      const combined = [...localClaims];
      spClaims.forEach(sc => {
        if (!combined.some(lc => lc.claimReference === sc.claimReference)) {
          combined.push(sc);
        }
      });

      const lowerEmail = (user.email || '').toLowerCase().trim();
      const filteredClaims = combined.filter(c => {
        if (!lowerEmail) return true;
        const ce = (c.claimant?.email || c.requesterEmail || '').toLowerCase().trim();
        return !ce || ce === lowerEmail || ce.indexOf(lowerEmail) !== -1;
      });
      setMyClaims(filteredClaims);
    } finally {
      setIsLoading(false);
    }
  }, [travelSPService, expenseSPService, user]);

  React.useEffect(() => {
    loadExpenseContext().catch(console.error);
  }, [loadExpenseContext]);

  const handleSelectApprovedTrip = (trip: ITravelRequest): void => {
    if (!isTravelApprovedForExpense(trip.status)) {
      setFormError('Expense claims can only be created for Approved travel requests.');
      return;
    }
    const nextCtx: ILinkedTravelContext = {
      id: String(trip.id),
      ref: trip.travelNumber,
      destination: trip.destination,
      purpose: trip.purpose,
      currency: trip.forexExchange || trip.currency || 'INR',
      advance: Number(trip.advanceAmount || 0),
      status: trip.status,
      employeeName: trip.requestedBy || trip.employeeName || user.displayName || '',
      employeeEmail: trip.authorEmail || user.email || '',
      department: trip.department || user.department || ''
    };
    try {
      sessionStorage.setItem('active_expense_travel_id', nextCtx.id);
      sessionStorage.setItem('active_expense_travel_ref', nextCtx.ref);
      sessionStorage.setItem('active_expense_travel_destination', nextCtx.destination);
      sessionStorage.setItem('active_expense_travel_purpose', nextCtx.purpose);
      sessionStorage.setItem('active_expense_travel_currency', nextCtx.currency);
      sessionStorage.setItem('active_expense_travel_advance', String(nextCtx.advance));
      sessionStorage.setItem('active_expense_travel_status', nextCtx.status);
      sessionStorage.setItem('active_expense_employee_name', nextCtx.employeeName);
      sessionStorage.setItem('active_expense_employee_email', nextCtx.employeeEmail);
      sessionStorage.setItem('active_expense_employee_department', nextCtx.department);
    } catch {
      // ignore
    }
    setLinkedTrip(nextCtx);
    setSubmitSuccess(null);
    setFormError(null);
  };

  const handleAddLineItem = (): void => {
    setFormError(null);
    const amt = Number(amountInput);
    if (!amountInput || isNaN(amt) || amt <= 0) {
      setFormError('Please enter a valid positive amount for the expense line item.');
      return;
    }
    if (!detailsInput.trim()) {
      setFormError('Please enter expense details/description.');
      return;
    }

    const catObj = EXPENSE_CATEGORIES.find(c => c.key === categoryKey) || EXPENSE_CATEGORIES[0];
    const newItem: IExpenseItem = {
      id: `item-${Date.now()}-${Math.floor(Math.random() * 1000)}`,
      category: catObj.label,
      categoryKey,
      details: detailsInput.trim(),
      amount: amt,
      date: expenseDate || undefined,
      meta: {
        invoice: invoiceNumber.trim() || undefined
      }
    };

    setItems(prev => [...prev, newItem]);
    setAmountInput('');
    setInvoiceNumber('');
    setDetailsInput('');
  };

  const totalClaimAmount = items.reduce((sum, x) => sum + x.amount, 0);

  const handleSubmitClaim = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    setFormError(null);

    if (!linkedTrip || !isTravelApprovedForExpense(linkedTrip.status)) {
      setFormError('Expense creation is only allowed for Approved travel requests.');
      return;
    }

    if (items.length === 0) {
      setFormError('Please add at least one expense line item before submitting.');
      return;
    }

    setIsSubmitting(true);
    try {
      const year = new Date().getFullYear();
      const seq = String(Date.now()).slice(-4);
      let claimRef = `CLM-${year}-${seq}`;

      const payload: IExpensePayload = {
        claimReference: claimRef,
        travelNumber: linkedTrip.ref,
        requesterEmail: linkedTrip.employeeEmail || user.email,
        requestedBy: linkedTrip.employeeName || user.displayName,
        totalAmount: parseFloat(totalClaimAmount.toFixed(2)),
        submissionDate: new Date().toISOString(),
        status: 'Submitted',
        claimant: {
          name: linkedTrip.employeeName || user.displayName || 'Employee',
          email: linkedTrip.employeeEmail || user.email || '',
          department: linkedTrip.department || user.department || ''
        },
        linkedTravel: {
          travelId: linkedTrip.id,
          travelReference: linkedTrip.ref,
          destination: linkedTrip.destination,
          purpose: linkedTrip.purpose,
          currency: linkedTrip.currency || 'INR'
        },
        expenses: items,
        financials: {
          totalClaim: parseFloat(totalClaimAmount.toFixed(2)),
          advanceDeducted: parseFloat(Number(linkedTrip.advance || 0).toFixed(2)),
          netPayable: parseFloat((totalClaimAmount - Number(linkedTrip.advance || 0)).toFixed(2)),
          currency: linkedTrip.currency || 'INR'
        },
        attachments: attachedFiles.map(f => ({
          name: f.name,
          size: f.size,
          type: f.type
        }))
      };

      // Persist to SharePoint if available, preserving real CLM reference if generated
      try {
        const spRes = await expenseSPService.createExpenseClaimInSP(payload);
        if (spRes && spRes.claimReference) {
          claimRef = spRes.claimReference;
          payload.claimReference = spRes.claimReference;
          payload.id = spRes.itemId;
        }
        if (attachedFiles.length > 0) {
          await expenseSPService.uploadFilesToExpenseDocs(
            attachedFiles.map(f => ({
              file: f,
              name: f.name,
              size: f.size,
              type: f.type,
              invoiceNumber: items[0]?.meta?.invoice || ''
            })),
            linkedTrip.id,
            linkedTrip.ref,
            claimRef,
            spRes?.resolvedTravelId,
            payload.claimant.email,
            items[0]?.meta?.invoice || '',
            spRes?.itemId
          );
        }
      } catch (spErr) {
        console.warn('[ExpenseModule] SharePoint expense save skipped/fallback to local store:', spErr);
      }

      ExpenseService.saveExpenseClaim(payload);
      setSubmitSuccess(payload);
      setItems([]);
      setAttachedFiles([]);
      await loadExpenseContext();
    } catch (err: any) {
      setFormError(err?.message || 'Failed to submit expense claim.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const isLinkedTripValidAndApproved = Boolean(linkedTrip && isTravelApprovedForExpense(linkedTrip.status));

  return (
    <div style={{ maxWidth: '1180px', margin: '0 auto' }}>
      <div className={styles.pageHeader} style={{ flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <div style={{ fontSize: '24px', fontWeight: 800, color: '#0f172a' }}>💳 Expense Claims</div>
          <div style={{ fontSize: '13px', fontWeight: 400, color: '#64748b', marginTop: '4px' }}>
            Create expense claims linked to Approved travel requests
          </div>
        </div>
        {onNavigate && (
          <button
            type="button"
            onClick={() => onNavigate('Travel Requests')}
            style={{
              padding: '8px 14px',
              borderRadius: '6px',
              border: '1px solid #cbd5e1',
              backgroundColor: '#ffffff',
              color: '#334155',
              fontWeight: 600,
              fontSize: '13px',
              cursor: 'pointer'
            }}
          >
            ← Back to Travel Requests
          </button>
        )}
      </div>

      {isLoading ? (
        <div style={{ padding: '40px', textAlign: 'center', backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
          Loading expense context...
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
          {/* Non-approved gate */}
          {linkedTrip && !isLinkedTripValidAndApproved && (
            <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', borderRadius: '10px', padding: '20px', color: '#991b1b' }}>
              <h3 style={{ margin: '0 0 6px 0', fontSize: '16px' }}>Expense Creation Not Allowed</h3>
              <p style={{ margin: '0 0 12px 0', fontSize: '13px' }}>
                Travel Request <strong>{linkedTrip.ref}</strong> currently has status{' '}
                <strong>{linkedTrip.status || 'Unknown'}</strong>. Expense claims can only be created
                for requests with status <strong>Approved</strong>.
              </p>
              <button
                type="button"
                onClick={() => {
                  try {
                    sessionStorage.removeItem('active_expense_travel_id');
                  } catch {
                    // ignore
                  }
                  setLinkedTrip(null);
                  if (onNavigate) onNavigate('Travel Requests');
                }}
                style={{
                  padding: '8px 14px',
                  borderRadius: '6px',
                  border: 'none',
                  backgroundColor: '#dc2626',
                  color: '#ffffff',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                Return to Travel Requests
              </button>
            </div>
          )}

          {/* No linked trip selected yet */}
          {!linkedTrip && (
            <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '24px' }}>
              <h3 style={{ margin: '0 0 8px 0', fontSize: '16px', color: '#0f172a' }}>
                Select an Approved Travel Request
              </h3>
              <p style={{ margin: '0 0 16px 0', fontSize: '13px', color: '#64748b' }}>
                Expense claims must be linked to an Approved travel request. Choose one of your approved trips below or return to Travel Requests.
              </p>
              {approvedTrips.length === 0 ? (
                <div style={{ padding: '20px', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px dashed #cbd5e1', textAlign: 'center', fontSize: '13px', color: '#64748b' }}>
                  No Approved travel requests found for {user.displayName || user.email}.
                </div>
              ) : (
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '12px' }}>
                  {approvedTrips.map(t => (
                    <div
                      key={t.id}
                      style={{
                        border: '1px solid #cbd5e1',
                        borderRadius: '8px',
                        padding: '14px',
                        backgroundColor: '#f8fafc',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '6px'
                      }}
                    >
                      <div style={{ fontWeight: 700, color: '#1e3a8a', fontSize: '14px' }}>{t.travelNumber}</div>
                      <div style={{ fontSize: '13px', color: '#0f172a', fontWeight: 600 }}>
                        {t.origin ? `${t.origin} → ${t.destination}` : t.destination}
                      </div>
                      <div style={{ fontSize: '12px', color: '#64748b' }}>Status: {t.status}</div>
                      <button
                        type="button"
                        onClick={() => handleSelectApprovedTrip(t)}
                        style={{
                          marginTop: '6px',
                          padding: '7px 12px',
                          borderRadius: '6px',
                          border: 'none',
                          backgroundColor: '#10b981',
                          color: '#ffffff',
                          fontWeight: 700,
                          fontSize: '12px',
                          cursor: 'pointer'
                        }}
                      >
                        + Add Expense for This Trip
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* Expense Claim Form for Valid Approved Linked Trip */}
          {isLinkedTripValidAndApproved && linkedTrip && (
            <div style={{ backgroundColor: '#ffffff', borderRadius: '12px', border: '1.5px solid #0f172a', padding: '24px', boxShadow: '4px 4px 0px rgba(15,23,42,0.06)' }}>
              {/* Linked Travel & Employee Details Banner */}
              <div style={{ backgroundColor: '#eff6ff', border: '1px solid #bfdbfe', borderRadius: '8px', padding: '16px', marginBottom: '20px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', marginBottom: '10px' }}>
                  <div style={{ fontSize: '15px', fontWeight: 800, color: '#1e3a8a' }}>
                    Linked Travel Request: {linkedTrip.ref} (ID: {linkedTrip.id})
                  </div>
                  <span style={{ padding: '3px 10px', borderRadius: '999px', backgroundColor: '#dcfce7', color: '#15803d', fontSize: '11px', fontWeight: 700 }}>
                    {linkedTrip.status}
                  </span>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(190px, 1fr))', gap: '10px', fontSize: '12.5px', color: '#1e293b' }}>
                  <div><strong>Employee:</strong> {linkedTrip.employeeName}</div>
                  <div><strong>Email:</strong> {linkedTrip.employeeEmail}</div>
                  <div><strong>Department:</strong> {linkedTrip.department || 'N/A'}</div>
                  <div><strong>Destination:</strong> {linkedTrip.destination}</div>
                  <div><strong>Currency:</strong> {linkedTrip.currency}</div>
                  <div><strong>Advance Taken:</strong> {linkedTrip.currency} {linkedTrip.advance.toFixed(2)}</div>
                </div>
              </div>

              {submitSuccess && (
                <div style={{ backgroundColor: '#dcfce7', border: '1px solid #86efac', color: '#14532d', padding: '14px 18px', borderRadius: '8px', marginBottom: '18px', fontSize: '13px' }}>
                  <strong>Expense Claim Submitted:</strong> {submitSuccess.claimReference} linked to{' '}
                  <strong>{submitSuccess.linkedTravel.travelReference}</strong> ({submitSuccess.linkedTravel.currency}{' '}
                  {submitSuccess.financials.totalClaim.toFixed(2)}).
                </div>
              )}

              {formError && (
                <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', color: '#991b1b', padding: '12px 16px', borderRadius: '8px', marginBottom: '16px', fontSize: '13px', fontWeight: 600 }}>
                  {formError}
                </div>
              )}

              <form onSubmit={handleSubmitClaim}>
                <h3 style={{ margin: '0 0 12px 0', fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
                  Add Expense Line Items
                </h3>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '12px', marginBottom: '14px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Category</label>
                    <select
                      value={categoryKey}
                      onChange={e => setCategoryKey(e.target.value as ExpenseCategoryKey)}
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    >
                      {EXPENSE_CATEGORIES.map(c => (
                        <option key={c.key} value={c.key}>
                          {c.label}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Date</label>
                    <input
                      type="date"
                      value={expenseDate}
                      onChange={e => setExpenseDate(e.target.value)}
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                      Amount ({linkedTrip.currency}) *
                    </label>
                    <input
                      type="number"
                      min="0.01"
                      step="0.01"
                      value={amountInput}
                      onChange={e => setAmountInput(e.target.value)}
                      placeholder="0.00"
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>Invoice #</label>
                    <input
                      type="text"
                      value={invoiceNumber}
                      onChange={e => setInvoiceNumber(e.target.value)}
                      placeholder="Optional"
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    />
                  </div>
                </div>

                <div style={{ display: 'flex', gap: '12px', alignItems: 'flex-end', marginBottom: '18px', flexWrap: 'wrap' }}>
                  <div style={{ flex: '1 1 260px' }}>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                      Expense Details *
                    </label>
                    <input
                      type="text"
                      value={detailsInput}
                      onChange={e => setDetailsInput(e.target.value)}
                      placeholder="e.g., Flight ticket / Hotel stay / Airport cab"
                      className={styles.input}
                      style={{ marginBottom: 0 }}
                    />
                  </div>
                  <button
                    type="button"
                    onClick={handleAddLineItem}
                    style={{
                      padding: '10px 16px',
                      borderRadius: '8px',
                      border: 'none',
                      backgroundColor: '#2563eb',
                      color: '#ffffff',
                      fontWeight: 700,
                      fontSize: '13px',
                      cursor: 'pointer'
                    }}
                  >
                    + Add Line Item
                  </button>
                </div>

                {/* Line Items Table */}
                {items.length > 0 && (
                  <div style={{ border: '1px solid #e2e8f0', borderRadius: '8px', overflowX: 'auto', marginBottom: '16px' }}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th>Category</th>
                          <th>Details</th>
                          <th>Date</th>
                          <th>Amount ({linkedTrip.currency})</th>
                          <th>Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {items.map(it => (
                          <tr key={it.id}>
                            <td style={{ fontWeight: 600 }}>{it.category}</td>
                            <td>{it.details}</td>
                            <td>{it.date || '-'}</td>
                            <td style={{ fontWeight: 700 }}>{it.amount.toFixed(2)}</td>
                            <td>
                              <button
                                type="button"
                                onClick={() => setItems(prev => prev.filter(x => x.id !== it.id))}
                                style={{ border: 'none', background: 'none', color: '#dc2626', fontWeight: 600, cursor: 'pointer' }}
                              >
                                Remove
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                <div style={{ marginBottom: '16px' }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                    Attach Supporting Receipts / Bills (Optional)
                  </label>
                  <input
                    type="file"
                    multiple
                    accept=".pdf,.jpg,.jpeg,.png"
                    onChange={e => {
                      const files = e.target.files ? Array.prototype.slice.call(e.target.files) : [];
                      if (files.length > 0) setAttachedFiles(prev => [...prev, ...files]);
                    }}
                  />
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #e2e8f0', paddingTop: '16px', flexWrap: 'wrap', gap: '12px' }}>
                  <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
                    Total Claim: {linkedTrip.currency} {totalClaimAmount.toFixed(2)}
                  </div>
                  <button
                    type="submit"
                    disabled={isSubmitting}
                    className={styles.button}
                  >
                    {isSubmitting ? 'Submitting Claim...' : 'Submit Expense Claim'}
                  </button>
                </div>
              </form>
            </div>
          )}

          {/* End User's Existing Claims List */}
          <div style={{ backgroundColor: '#ffffff', borderRadius: '10px', border: '1px solid #e2e8f0', padding: '20px' }}>
            <h3 style={{ margin: '0 0 12px 0', fontSize: '16px', fontWeight: 700, color: '#0f172a' }}>
              My Expense Claims ({myClaims.length})
            </h3>
            {myClaims.length === 0 ? (
              <div style={{ fontSize: '13px', color: '#64748b' }}>No expense claims submitted yet.</div>
            ) : (
              <div style={{ overflowX: 'auto' }}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>Claim Reference</th>
                      <th>Travel #</th>
                      <th>Destination</th>
                      <th>Total Amount</th>
                      <th>Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {myClaims.map(c => (
                      <tr key={c.claimReference || String(c.id)}>
                        <td style={{ fontWeight: 700, color: '#1e3a8a' }}>{c.claimReference}</td>
                        <td>{c.linkedTravel?.travelReference || c.travelNumber || '-'}</td>
                        <td>{c.linkedTravel?.destination || '-'}</td>
                        <td style={{ fontWeight: 700 }}>
                          {(c.financials?.currency || c.linkedTravel?.currency || 'INR')}{' '}
                          {Number(c.financials?.totalClaim || c.totalAmount || 0).toFixed(2)}
                        </td>
                        <td>
                          <span className={`${styles.badge} ${styles.badgeOpen}`}>{c.status}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
