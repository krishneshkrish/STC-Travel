import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import {
  ALLOWED_BILL_ACCEPT,
  EXPENSE_TYPES,
  ExpenseTypeLabel,
  FOOD_TYPES,
  IApprovedTravelOption,
  IExpenseClaimGroup,
  IOnBehalfDraftEntry,
  IOnBehalfEmployeeOption,
  LOCAL_TRANSPORT_MODES,
  OTHER_EXPENSE_TYPES,
  TRANSPORT_MODES,
  formatINR,
  validateBillFile
} from '../types/expenseTypes';
import { TravelDeskExpenseService } from '../services/TravelDeskExpenseService';
import { ExpenseResponsiveStyles } from '../components/ExpenseResponsiveStyles';

export interface ITravelDeskOnBehalfCreateViewProps {
  user: IUserInfo;
  service: TravelDeskExpenseService;
  onCancel: () => void;
  onCreated: (claim: IExpenseClaimGroup) => void;
}

const emptyDraft = (): IOnBehalfDraftEntry => ({
  tempId: `draft-${Date.now()}-${Math.floor(Math.random() * 1000)}`,
  expenseType: 'Travelling Expenses',
  amount: '',
  merchant: '',
  invoiceNumber: '',
  expenseDate: '',
  fromLocation: '',
  toLocation: '',
  modeOfTransport: 'Flight',
  hotelName: '',
  checkInDate: '',
  checkOutDate: '',
  startDate: '',
  endDate: '',
  foodType: 'Food',
  otherExpenseType: 'Customer Meeting',
  expenseNotes: '',
  files: []
});

export const TravelDeskOnBehalfCreateView: React.FC<ITravelDeskOnBehalfCreateViewProps> = ({
  user,
  service,
  onCancel,
  onCreated
}) => {
  // Employee search (Keka primary -> Graph fallback)
  const [empQuery, setEmpQuery] = React.useState<string>('');
  const [empResults, setEmpResults] = React.useState<IOnBehalfEmployeeOption[]>([]);
  const [isSearchingEmp, setIsSearchingEmp] = React.useState<boolean>(false);
  const [selectedEmployee, setSelectedEmployee] = React.useState<IOnBehalfEmployeeOption | null>(null);
  const [onBehalfNote, setOnBehalfNote] = React.useState<string>('');

  // Approved Travel Requests
  const [approvedTrips, setApprovedTrips] = React.useState<IApprovedTravelOption[]>([]);
  const [isLoadingTrips, setIsLoadingTrips] = React.useState<boolean>(false);
  const [selectedTravelNo, setSelectedTravelNo] = React.useState<string>('');

  // Draft entry form
  const [formEntry, setFormEntry] = React.useState<IOnBehalfDraftEntry>(emptyDraft());
  const [editingTempId, setEditingTempId] = React.useState<string | null>(null);
  const [draftEntries, setDraftEntries] = React.useState<IOnBehalfDraftEntry[]>([]);

  const [formError, setFormError] = React.useState<string | null>(null);
  const [isSubmitting, setIsSubmitting] = React.useState<boolean>(false);

  const selectedTrip = approvedTrips.find(t => t.travelNumber === selectedTravelNo) || null;

  // Load approved travel requests when employee changes
  React.useEffect(() => {
    let active = true;
    setIsLoadingTrips(true);
    service
      .getApprovedTravelRequestsForEmployee(selectedEmployee?.email)
      .then(trips => {
        if (!active) return;
        setApprovedTrips(trips);
        if (trips.length > 0 && !trips.some(t => t.travelNumber === selectedTravelNo)) {
          setSelectedTravelNo(trips[0].travelNumber);
        } else if (trips.length === 0) {
          setSelectedTravelNo('');
        }
      })
      .catch(() => {
        if (active) setApprovedTrips([]);
      })
      .finally(() => {
        if (active) setIsLoadingTrips(false);
      });
    return () => {
      active = false;
    };
  }, [selectedEmployee?.email, service]);

  const handleSearchEmployee = async (): Promise<void> => {
    setFormError(null);
    if (!empQuery.trim() || empQuery.trim().length < 2) {
      setFormError('Enter at least 2 characters or an email address to search employees.');
      return;
    }
    setIsSearchingEmp(true);
    try {
      const results = await service.searchEmployees(empQuery.trim());
      setEmpResults(results);
      if (results.length === 0) {
        setFormError('No matching employee found in Keka or Microsoft Graph. Try searching by full email address.');
      }
    } catch (err: any) {
      setFormError(err?.message || 'Employee search failed.');
    } finally {
      setIsSearchingEmp(false);
    }
  };

  const handleCategoryChange = (nextType: ExpenseTypeLabel): void => {
    let defaultMode = 'Flight';
    if (nextType === 'Local Conveyance') defaultMode = 'Cab';
    setFormEntry(prev => ({
      ...prev,
      expenseType: nextType,
      modeOfTransport: defaultMode
    }));
  };

  const handleFilesSelected = (fileList: FileList | null): void => {
    if (!fileList || fileList.length === 0) return;
    setFormError(null);
    const incoming: File[] = Array.prototype.slice.call(fileList);
    const valid: File[] = [];
    for (let i = 0; i < incoming.length; i++) {
      const err = validateBillFile(incoming[i]);
      if (err) {
        setFormError(err);
        return;
      }
      valid.push(incoming[i]);
    }
    setFormEntry(prev => ({
      ...prev,
      files: [...prev.files, ...valid]
    }));
  };

  const validateSingleEntry = (e: IOnBehalfDraftEntry): string | null => {
    const amt = Number(e.amount);
    if (!e.amount || isNaN(amt) || amt <= 0) return 'Amount must be greater than 0.';
    if (!e.merchant.trim()) return 'Merchant / Vendor is required.';
    if (!e.files || e.files.length === 0) return 'At least one bill file is required for this entry.';
    for (let i = 0; i < e.files.length; i++) {
      const fErr = validateBillFile(e.files[i]);
      if (fErr) return fErr;
    }

    if (e.expenseType === 'Travelling Expenses' || e.expenseType === 'Local Conveyance') {
      if (!e.expenseDate) return 'Date is required.';
      if (!e.fromLocation.trim() || !e.toLocation.trim()) return 'From and To locations are required.';
      if (!e.modeOfTransport.trim()) return 'Mode of transport is required.';
    } else if (e.expenseType === 'Accommodation') {
      if (!e.checkInDate || !e.checkOutDate) return 'Check-in and Check-out dates are required.';
      if (e.checkOutDate < e.checkInDate) return 'Check-out date cannot be before Check-in date.';
      if (!e.hotelName.trim()) return 'Hotel name is required.';
    } else if (e.expenseType === 'Food / Per Diem') {
      if (!e.startDate || !e.endDate) return 'Start date and End date are required.';
      if (e.endDate < e.startDate) return 'End date cannot be before Start date.';
      if (!e.foodType.trim()) return 'Food / Per Diem type is required.';
    } else {
      if (!e.expenseDate) return 'Date is required.';
      if (!e.otherExpenseType.trim()) return 'Other expense type is required.';
    }
    return null;
  };

  const handleSaveDraftEntry = (): void => {
    setFormError(null);
    const err = validateSingleEntry(formEntry);
    if (err) {
      setFormError(err);
      return;
    }
    if (editingTempId) {
      setDraftEntries(prev => prev.map(x => (x.tempId === editingTempId ? formEntry : x)));
      setEditingTempId(null);
    } else {
      setDraftEntries(prev => [...prev, formEntry]);
    }
    setFormEntry(emptyDraft());
  };

  const handleEditDraft = (entry: IOnBehalfDraftEntry): void => {
    setEditingTempId(entry.tempId);
    setFormEntry({ ...entry, files: [...entry.files] });
    setFormError(null);
  };

  const handleRemoveDraft = (tempId: string): void => {
    setDraftEntries(prev => prev.filter(x => x.tempId !== tempId));
    if (editingTempId === tempId) {
      setEditingTempId(null);
      setFormEntry(emptyDraft());
    }
  };

  const draftTotal = draftEntries.reduce((sum, e) => sum + (Number(e.amount) || 0), 0);
  const advanceAmount = selectedTrip ? selectedTrip.advanceAmount : 0;
  const netPayable = Math.max(0, draftTotal - advanceAmount);
  const currency = selectedTrip?.currency || 'INR';

  const handleSubmitClaim = async (): Promise<void> => {
    setFormError(null);
    if (!selectedEmployee) {
      setFormError('Please select an employee for the On-Behalf claim.');
      return;
    }
    if (!selectedTravelNo) {
      setFormError('Please select an Approved Travel Request.');
      return;
    }
    if (draftEntries.length === 0) {
      setFormError('Please add at least one expense entry to the draft before submitting.');
      return;
    }

    setIsSubmitting(true);
    try {
      const created = await service.createOnBehalfClaim(user, {
        employee: selectedEmployee,
        travelNumber: selectedTravelNo,
        note: onBehalfNote,
        entries: draftEntries
      });
      onCreated(created);
    } catch (err: any) {
      setFormError(err?.message || 'Failed to submit On-Behalf expense claim.');
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div>
      <ExpenseResponsiveStyles />
      {/* Header */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          marginBottom: '20px',
          flexWrap: 'wrap',
          gap: '12px'
        }}
      >
        <div>
          <h2 style={{ fontSize: '22px', fontWeight: 700, color: '#0f172a', margin: 0 }}>
            New On-Behalf Expense Claim
          </h2>
          <p style={{ fontSize: '13px', color: '#64748b', margin: '2px 0 0 0' }}>
            Raised by Travel Desk on behalf of an employee • Linked to an Approved Travel Request
          </p>
        </div>
        <button type="button" onClick={onCancel} style={secondaryBtnStyle}>
          ← Back to List
        </button>
      </div>

      {formError && (
        <div
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            color: '#991b1b',
            borderRadius: '8px',
            padding: '12px 16px',
            marginBottom: '16px',
            fontSize: '13px',
            fontWeight: 600
          }}
        >
          {formError}
        </div>
      )}

      <div
        style={{
          backgroundColor: '#ffffff',
          borderRadius: '10px',
          border: '1px solid #e2e8f0',
          padding: '20px',
          boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
          display: 'flex',
          flexDirection: 'column',
          gap: '18px'
        }}
      >
        {/* Step 1: On-Behalf Employee & Linked Approved Travel */}
        <div
          style={{
            backgroundColor: '#f0f9ff',
            border: '1px solid #7dd3fc',
            borderRadius: '8px',
            padding: '14px'
          }}
        >
          <div style={{ fontSize: '11px', fontWeight: 700, color: '#0369a1', textTransform: 'uppercase', marginBottom: '10px' }}>
            Travel Desk — Select Employee (Keka Primary / Graph Fallback) &amp; Approved Trip
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '12px' }}>
            <div>
              <label style={labelStyle}>Search Employee (Name or Email) *</label>
              <div style={{ display: 'flex', gap: '6px' }}>
                <input
                  type="text"
                  value={empQuery}
                  onChange={e => setEmpQuery(e.target.value)}
                  placeholder="e.g., ananya.nair@domain.com"
                  style={inputStyle}
                  onKeyDown={e => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      handleSearchEmployee().catch(console.error);
                    }
                  }}
                />
                <button
                  type="button"
                  disabled={isSearchingEmp}
                  onClick={handleSearchEmployee}
                  style={{
                    padding: '7px 12px',
                    borderRadius: '6px',
                    border: 'none',
                    backgroundColor: '#0284c7',
                    color: '#ffffff',
                    fontWeight: 600,
                    fontSize: '12px',
                    cursor: isSearchingEmp ? 'not-allowed' : 'pointer',
                    whiteSpace: 'nowrap'
                  }}
                >
                  {isSearchingEmp ? '...' : 'Search'}
                </button>
              </div>
              {empResults.length > 0 && (
                <div style={{ marginTop: '6px', backgroundColor: '#ffffff', border: '1px solid #cbd5e1', borderRadius: '6px', maxHeight: '140px', overflowY: 'auto' }}>
                  {empResults.map(emp => (
                    <div
                      key={emp.email}
                      onClick={() => {
                        setSelectedEmployee(emp);
                        setEmpResults([]);
                        setEmpQuery(emp.displayName);
                      }}
                      style={{
                        padding: '7px 10px',
                        fontSize: '12px',
                        cursor: 'pointer',
                        borderBottom: '1px solid #f1f5f9'
                      }}
                    >
                      <strong>{emp.displayName}</strong> <span style={{ color: '#64748b' }}>({emp.email})</span>
                    </div>
                  ))}
                </div>
              )}
              {selectedEmployee && (
                <div style={{ marginTop: '6px', fontSize: '12px', color: '#0369a1', fontWeight: 600 }}>
                  Selected: {selectedEmployee.displayName} ({selectedEmployee.email})
                </div>
              )}
            </div>

            <div>
              <label style={labelStyle}>Approved Travel Request *</label>
              <select
                value={selectedTravelNo}
                onChange={e => setSelectedTravelNo(e.target.value)}
                disabled={isLoadingTrips}
                style={inputStyle}
              >
                <option value="">
                  {isLoadingTrips
                    ? 'Loading approved requests...'
                    : approvedTrips.length === 0
                    ? 'No approved travel requests found'
                    : 'Select an Approved Travel Request'}
                </option>
                {approvedTrips.map(t => (
                  <option key={t.travelNumber} value={t.travelNumber}>
                    {t.travelNumber} — {t.origin ? `${t.origin} → ${t.destination}` : t.destination} (Adv: {formatINR(t.advanceAmount, t.currency)})
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label style={labelStyle}>On-Behalf Reason / Note</label>
              <input
                type="text"
                value={onBehalfNote}
                onChange={e => setOnBehalfNote(e.target.value)}
                placeholder="Raised by Travel Desk on behalf of employee"
                style={inputStyle}
              />
            </div>
          </div>
        </div>

        {/* Step 2: Two-panel Entry Builder */}
        <div className="hd-exp-create-builder">
          {/* Bill Upload Panel */}
          <div style={{ backgroundColor: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: '8px', padding: '14px' }}>
            <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '10px' }}>
              Attach Bill(s) for This Entry *
            </div>
            <div style={{ border: '2px dashed #cbd5e1', borderRadius: '8px', padding: '16px', textAlign: 'center', backgroundColor: '#ffffff' }}>
              <div style={{ fontSize: '12.5px', fontWeight: 600, color: '#334155', marginBottom: '4px' }}>
                Upload PDF, JPG, JPEG, or PNG
              </div>
              <div style={{ fontSize: '11px', color: '#64748b', marginBottom: '10px' }}>
                Max 5 MB per file • At least 1 bill required per entry
              </div>
              <input
                type="file"
                multiple
                accept={ALLOWED_BILL_ACCEPT}
                onChange={e => {
                  handleFilesSelected(e.target.files);
                  e.target.value = '';
                }}
              />
            </div>
            {formEntry.files.length > 0 && (
              <div style={{ marginTop: '10px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                {formEntry.files.map((f, idx) => (
                  <div
                    key={`${f.name}-${idx}`}
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      fontSize: '12px',
                      backgroundColor: '#ffffff',
                      border: '1px solid #cbd5e1',
                      borderRadius: '6px',
                      padding: '6px 8px',
                      gap: '8px'
                    }}
                  >
                    <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      📎 {f.name} ({(f.size / 1024).toFixed(0)} KB)
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setFormEntry(prev => ({
                          ...prev,
                          files: prev.files.filter((_, i) => i !== idx)
                        }))
                      }
                      style={{ border: 'none', background: 'none', color: '#dc2626', fontWeight: 700, cursor: 'pointer' }}
                    >
                      ✕
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Dynamic Category Fields */}
          <div style={{ backgroundColor: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: '8px', padding: '14px' }}>
            <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '10px' }}>
              {editingTempId ? 'Edit Expense Entry' : 'Category & Dynamic Fields'}
            </div>

            <div className="hd-exp-fields-2col" style={{ marginBottom: '10px' }}>
              <div>
                <label style={labelStyle}>Expense Category *</label>
                <select
                  value={formEntry.expenseType}
                  onChange={e => handleCategoryChange(e.target.value as ExpenseTypeLabel)}
                  style={inputStyle}
                >
                  {EXPENSE_TYPES.map(cat => (
                    <option key={cat} value={cat}>
                      {cat}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label style={labelStyle}>Amount ({currency}) *</label>
                <input
                  type="number"
                  min="0.01"
                  step="0.01"
                  value={formEntry.amount}
                  onChange={e => setFormEntry(p => ({ ...p, amount: e.target.value }))}
                  placeholder="0.00"
                  style={inputStyle}
                />
              </div>
              <div>
                <label style={labelStyle}>Merchant / Vendor *</label>
                <input
                  type="text"
                  value={formEntry.merchant}
                  onChange={e => setFormEntry(p => ({ ...p, merchant: e.target.value }))}
                  placeholder="e.g., IndiGo / Taj Hotel"
                  style={inputStyle}
                />
              </div>
              <div>
                <label style={labelStyle}>Invoice Number</label>
                <input
                  type="text"
                  value={formEntry.invoiceNumber}
                  onChange={e => setFormEntry(p => ({ ...p, invoiceNumber: e.target.value }))}
                  placeholder="Optional"
                  style={inputStyle}
                />
              </div>

              {(formEntry.expenseType === 'Travelling Expenses' || formEntry.expenseType === 'Local Conveyance') && (
                <>
                  <div>
                    <label style={labelStyle}>Date *</label>
                    <input
                      type="date"
                      value={formEntry.expenseDate}
                      onChange={e => setFormEntry(p => ({ ...p, expenseDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div>
                    <label style={labelStyle}>Mode of Transport *</label>
                    <select
                      value={formEntry.modeOfTransport}
                      onChange={e => setFormEntry(p => ({ ...p, modeOfTransport: e.target.value }))}
                      style={inputStyle}
                    >
                      {(formEntry.expenseType === 'Local Conveyance' ? LOCAL_TRANSPORT_MODES : TRANSPORT_MODES).map(m => (
                        <option key={m} value={m}>
                          {m}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label style={labelStyle}>From *</label>
                    <input
                      type="text"
                      value={formEntry.fromLocation}
                      onChange={e => setFormEntry(p => ({ ...p, fromLocation: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div>
                    <label style={labelStyle}>To *</label>
                    <input
                      type="text"
                      value={formEntry.toLocation}
                      onChange={e => setFormEntry(p => ({ ...p, toLocation: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                </>
              )}

              {formEntry.expenseType === 'Accommodation' && (
                <>
                  <div>
                    <label style={labelStyle}>Check-In Date *</label>
                    <input
                      type="date"
                      value={formEntry.checkInDate}
                      onChange={e => setFormEntry(p => ({ ...p, checkInDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div>
                    <label style={labelStyle}>Check-Out Date *</label>
                    <input
                      type="date"
                      value={formEntry.checkOutDate}
                      onChange={e => setFormEntry(p => ({ ...p, checkOutDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div style={{ gridColumn: '1 / -1' }}>
                    <label style={labelStyle}>Hotel Name *</label>
                    <input
                      type="text"
                      value={formEntry.hotelName}
                      onChange={e => setFormEntry(p => ({ ...p, hotelName: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                </>
              )}

              {formEntry.expenseType === 'Food / Per Diem' && (
                <>
                  <div>
                    <label style={labelStyle}>Start Date *</label>
                    <input
                      type="date"
                      value={formEntry.startDate}
                      onChange={e => setFormEntry(p => ({ ...p, startDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div>
                    <label style={labelStyle}>End Date *</label>
                    <input
                      type="date"
                      value={formEntry.endDate}
                      onChange={e => setFormEntry(p => ({ ...p, endDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div style={{ gridColumn: '1 / -1' }}>
                    <label style={labelStyle}>Food / Per Diem Type *</label>
                    <select
                      value={formEntry.foodType}
                      onChange={e => setFormEntry(p => ({ ...p, foodType: e.target.value }))}
                      style={inputStyle}
                    >
                      {FOOD_TYPES.map(ft => (
                        <option key={ft} value={ft}>
                          {ft}
                        </option>
                      ))}
                    </select>
                  </div>
                </>
              )}

              {formEntry.expenseType === 'Other Expenses' && (
                <>
                  <div>
                    <label style={labelStyle}>Date *</label>
                    <input
                      type="date"
                      value={formEntry.expenseDate}
                      onChange={e => setFormEntry(p => ({ ...p, expenseDate: e.target.value }))}
                      style={inputStyle}
                    />
                  </div>
                  <div>
                    <label style={labelStyle}>Other Expense Type *</label>
                    <select
                      value={formEntry.otherExpenseType}
                      onChange={e => setFormEntry(p => ({ ...p, otherExpenseType: e.target.value }))}
                      style={inputStyle}
                    >
                      {OTHER_EXPENSE_TYPES.map(ot => (
                        <option key={ot} value={ot}>
                          {ot}
                        </option>
                      ))}
                    </select>
                  </div>
                </>
              )}

              <div style={{ gridColumn: '1 / -1' }}>
                <label style={labelStyle}>Notes (Optional)</label>
                <input
                  type="text"
                  value={formEntry.expenseNotes}
                  onChange={e => setFormEntry(p => ({ ...p, expenseNotes: e.target.value }))}
                  placeholder="Optional note for this entry"
                  style={inputStyle}
                />
              </div>
            </div>

            <div style={{ display: 'flex', gap: '8px' }}>
              <button
                type="button"
                onClick={handleSaveDraftEntry}
                style={{
                  backgroundColor: '#2563eb',
                  color: '#ffffff',
                  border: 'none',
                  padding: '8px 16px',
                  borderRadius: '6px',
                  fontWeight: 600,
                  fontSize: '12.5px',
                  cursor: 'pointer'
                }}
              >
                {editingTempId ? 'Update Entry' : '+ Add Expense to Claim'}
              </button>
              {editingTempId && (
                <button
                  type="button"
                  onClick={() => {
                    setEditingTempId(null);
                    setFormEntry(emptyDraft());
                  }}
                  style={secondaryBtnStyle}
                >
                  Cancel Edit
                </button>
              )}
            </div>
          </div>
        </div>

        {/* Draft Entries Table */}
        <div style={{ border: '1px solid #e2e8f0', borderRadius: '8px', overflow: 'hidden' }}>
          <div
            style={{
              padding: '12px 16px',
              backgroundColor: '#f8fafc',
              borderBottom: '1px solid #e2e8f0',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '10px'
            }}
          >
            <strong>Draft Entries ({draftEntries.length})</strong>
            <div style={{ display: 'flex', alignItems: 'center', gap: '14px', fontSize: '12.5px', flexWrap: 'wrap' }}>
              <span>
                Total: <strong>{formatINR(draftTotal, currency)}</strong>
              </span>
              <span>
                Advance: <strong>{formatINR(advanceAmount, currency)}</strong>
              </span>
              <span>
                Net: <strong style={{ color: '#2563eb' }}>{formatINR(netPayable, currency)}</strong>
              </span>
              <button
                type="button"
                disabled={isSubmitting || draftEntries.length === 0}
                onClick={handleSubmitClaim}
                style={{
                  backgroundColor: isSubmitting || draftEntries.length === 0 ? '#86efac' : '#16a34a',
                  color: '#ffffff',
                  border: 'none',
                  padding: '8px 16px',
                  borderRadius: '6px',
                  fontWeight: 700,
                  fontSize: '12.5px',
                  cursor: isSubmitting || draftEntries.length === 0 ? 'not-allowed' : 'pointer'
                }}
              >
                {isSubmitting ? 'Submitting...' : 'Submit Claim (Pending Travel Desk)'}
              </button>
            </div>
          </div>

          {draftEntries.length === 0 ? (
            <div style={{ padding: '20px', textAlign: 'center', fontSize: '13px', color: '#64748b' }}>
              No entries added yet. Use the form above to add one or more expense entries.
            </div>
          ) : (
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px', textAlign: 'left' }}>
                <thead>
                  <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0', color: '#475569' }}>
                    <th style={{ padding: '10px 12px' }}>Type</th>
                    <th style={{ padding: '10px 12px' }}>Merchant</th>
                    <th style={{ padding: '10px 12px' }}>Invoice #</th>
                    <th style={{ padding: '10px 12px' }}>Bills</th>
                    <th style={{ padding: '10px 12px', textAlign: 'right' }}>Amount</th>
                    <th style={{ padding: '10px 12px', textAlign: 'right' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {draftEntries.map(d => (
                    <tr key={d.tempId} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '10px 12px', fontWeight: 600 }}>{d.expenseType}</td>
                      <td style={{ padding: '10px 12px' }}>{d.merchant}</td>
                      <td style={{ padding: '10px 12px' }}>{d.invoiceNumber || '-'}</td>
                      <td style={{ padding: '10px 12px' }}>{d.files.map(f => f.name).join(', ')}</td>
                      <td style={{ padding: '10px 12px', textAlign: 'right', fontWeight: 700 }}>
                        {formatINR(Number(d.amount) || 0, currency)}
                      </td>
                      <td style={{ padding: '10px 12px', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <button
                          type="button"
                          onClick={() => handleEditDraft(d)}
                          style={{ border: 'none', background: 'none', color: '#2563eb', fontWeight: 600, cursor: 'pointer', marginRight: '10px' }}
                        >
                          Edit
                        </button>
                        <button
                          type="button"
                          onClick={() => handleRemoveDraft(d.tempId)}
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
        </div>
      </div>
    </div>
  );
};

const secondaryBtnStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  color: '#0f172a',
  border: '1.5px solid #cbd5e1',
  padding: '8px 14px',
  borderRadius: '6px',
  cursor: 'pointer',
  fontWeight: 600,
  fontSize: '13px'
};

const labelStyle: React.CSSProperties = {
  display: 'block',
  fontSize: '11.5px',
  fontWeight: 600,
  color: '#334155',
  marginBottom: '4px'
};

const inputStyle: React.CSSProperties = {
  width: '100%',
  padding: '7px 10px',
  borderRadius: '6px',
  border: '1px solid #cbd5e1',
  fontSize: '12.5px',
  backgroundColor: '#ffffff'
};
