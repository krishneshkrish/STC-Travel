import * as React from 'react';
import { IUserInfo } from '../../../../services/AuthService';
import { UserRole } from '../../../../services/RoleHelper';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { DownloadClaimFormModal } from '../../DownloadClaimFormModal';
import {
  EXPENSE_STATUS,
  IExpenseClaimGroup,
  IExpenseDocRef,
  IExpenseEntryRow,
  formatDateShort,
  formatINR,
  isFinalApprovedExpenseStatus,
  isPdfFile,
  isPendingTravelDesk,
  isSettledExpenseStatus
} from '../types/expenseTypes';
import { TravelDeskExpenseService } from '../services/TravelDeskExpenseService';
import { ExpenseStatusTimeline } from '../components/ExpenseStatusTimeline';
import { ExpenseAuditTrail } from '../components/ExpenseAuditTrail';
import { ExpenseResponsiveStyles } from '../components/ExpenseResponsiveStyles';
import { ConfirmActionModal } from '../../shared/ConfirmActionModal';

export interface ITravelDeskExpenseDetailViewProps {
  user: IUserInfo;
  claim: IExpenseClaimGroup;
  service: TravelDeskExpenseService;
  onBack: () => void;
  onClaimUpdated: (updated: IExpenseClaimGroup) => void;
}

export const TravelDeskExpenseDetailView: React.FC<ITravelDeskExpenseDetailViewProps> = ({
  user,
  claim,
  service,
  onBack,
  onClaimUpdated
}) => {
  const [selectedItemId, setSelectedItemId] = React.useState<number>(
    claim.entries[0]?.itemId || 0
  );
  const [selectedBillIndex, setSelectedBillIndex] = React.useState<number>(0);
  const [billBlobUrl, setBillBlobUrl] = React.useState<string | null>(null);
  const [billMime, setBillMime] = React.useState<string>('');
  const [isLoadingBill, setIsLoadingBill] = React.useState<boolean>(false);
  const [billError, setBillError] = React.useState<string | null>(null);
  const [previewRequested, setPreviewRequested] = React.useState<boolean>(false);
  const billBlobUrlRef = React.useRef<string | null>(null);
  const [showClaimFormModal, setShowClaimFormModal] = React.useState<boolean>(false);

  // Approval / Rejection state
  const [isApproving, setIsApproving] = React.useState<boolean>(false);
  const [isRejecting, setIsRejecting] = React.useState<boolean>(false);
  const [approvalRemarks, setApprovalRemarks] = React.useState<string>('');
  const [actionSuccess, setActionSuccess] = React.useState<string | null>(null);
  const [actionError, setActionError] = React.useState<string | null>(null);
  const [confirmAction, setConfirmAction] = React.useState<'approve' | 'reject' | null>(null);

  // Amount correction state
  const [editAmountVal, setEditAmountVal] = React.useState<string>('');
  const [editReason, setEditReason] = React.useState<string>('');
  const [isSavingAmount, setIsSavingAmount] = React.useState<boolean>(false);

  const canAct = isPendingTravelDesk(claim.claimStatus) && !claim.hasMixedStatuses;

  const selectedEntry: IExpenseEntryRow | undefined =
    claim.entries.find(e => e.itemId === selectedItemId) || claim.entries[0];

  const activeBill: IExpenseDocRef | null =
    selectedEntry && selectedEntry.bills[selectedBillIndex]
      ? selectedEntry.bills[selectedBillIndex]
      : selectedEntry && selectedEntry.bills[0]
      ? selectedEntry.bills[0]
      : null;

  React.useEffect(() => {
    setSelectedBillIndex(0);
  }, [selectedItemId]);

  React.useEffect(() => {
    if (billBlobUrlRef.current && billBlobUrlRef.current.indexOf('blob:') === 0) {
      try {
        URL.revokeObjectURL(billBlobUrlRef.current);
      } catch {
        // ignore
      }
      billBlobUrlRef.current = null;
    }
    setBillBlobUrl(null);
    setBillMime('');
    setBillError(null);
    setPreviewRequested(false);
  }, [activeBill?.serverRelativeUrl]);

  React.useEffect(() => {
    return () => {
      if (billBlobUrlRef.current && billBlobUrlRef.current.indexOf('blob:') === 0) {
        try {
          URL.revokeObjectURL(billBlobUrlRef.current);
        } catch {
          // ignore
        }
        billBlobUrlRef.current = null;
      }
    };
  }, []);

  const handlePreviewBillInline = async (billIndex?: number): Promise<void> => {
    const targetIdx = billIndex !== undefined ? billIndex : selectedBillIndex;
    const targetBill =
      selectedEntry && selectedEntry.bills[targetIdx]
        ? selectedEntry.bills[targetIdx]
        : activeBill;
    if (!targetBill) return;

    if (billIndex !== undefined && billIndex !== selectedBillIndex) {
      setSelectedBillIndex(billIndex);
    }

    setPreviewRequested(true);
    setBillError(null);
    setIsLoadingBill(true);
    try {
      const { blob, contentType } = await service.fetchDocumentBlob(targetBill.serverRelativeUrl);
      const url = URL.createObjectURL(blob);
      if (billBlobUrlRef.current && billBlobUrlRef.current.indexOf('blob:') === 0) {
        URL.revokeObjectURL(billBlobUrlRef.current);
      }
      billBlobUrlRef.current = url;
      setBillBlobUrl(url);
      setBillMime(contentType || blob.type || '');
    } catch (err: any) {
      setBillError(err?.message || 'Unable to load bill preview from SharePoint.');
    } finally {
      setIsLoadingBill(false);
    }
  };

  React.useEffect(() => {
    if (selectedEntry) {
      setEditAmountVal(String(selectedEntry.amount));
      setEditReason('');
    }
  }, [selectedEntry?.itemId, selectedEntry?.amount]);

  React.useEffect(() => {
    if (!claim.entries.some(e => e.itemId === selectedItemId) && claim.entries[0]) {
      setSelectedItemId(claim.entries[0].itemId);
    }
  }, [claim.entries, selectedItemId]);

  const groupedEntries = React.useMemo(() => {
    const map: Record<string, IExpenseEntryRow[]> = {};
    const order: string[] = [];
    claim.entries.forEach(entry => {
      const cat = entry.expenseType || 'Other Expenses';
      if (!map[cat]) {
        map[cat] = [];
        order.push(cat);
      }
      map[cat].push(entry);
    });
    return order.map(cat => ({
      category: cat,
      items: map[cat],
      subtotal: map[cat].reduce((s, x) => s + (x.amount || 0), 0)
    }));
  }, [claim.entries]);

  const [expandedGroup, setExpandedGroup] = React.useState<string>('');

  React.useEffect(() => {
    if (groupedEntries.length > 0 && !groupedEntries.some(g => g.category === expandedGroup)) {
      setExpandedGroup(groupedEntries[0].category);
    }
  }, [groupedEntries, expandedGroup]);

  const handleApproveBills = async (): Promise<void> => {
    if (isApproving || isRejecting || !canAct) return;
    setActionError(null);
    setActionSuccess(null);
    setIsApproving(true);
    try {
      const updated = await service.approveBills(user, claim.claimNumber, approvalRemarks);
      onClaimUpdated(updated);
      setApprovalRemarks('');
      setActionSuccess(
        `Approved bills for ${claim.claimNumber}. All entries moved to '${EXPENSE_STATUS.PENDING_FINANCE}'.`
      );
    } catch (err: any) {
      setActionError(err?.message || 'Failed to approve bills.');
    } finally {
      setIsApproving(false);
    }
  };

  const handleRejectClaim = async (): Promise<void> => {
    if (isApproving || isRejecting || !canAct) return;
    setActionError(null);
    setActionSuccess(null);
    if (!approvalRemarks.trim()) {
      setActionError('Please enter a reason in Remarks / Reason before rejecting this claim.');
      return;
    }
    setIsRejecting(true);
    try {
      const updated = await service.rejectClaim(user, claim.claimNumber, approvalRemarks);
      onClaimUpdated(updated);
      setApprovalRemarks('');
      setActionSuccess(
        `Rejected ${claim.claimNumber}. All entries moved to '${EXPENSE_STATUS.REJECTED}'.`
      );
    } catch (err: any) {
      setActionError(err?.message || 'Failed to reject claim.');
    } finally {
      setIsRejecting(false);
    }
  };

  const handleSaveAmount = async (): Promise<void> => {
    if (!selectedEntry || isSavingAmount || !canAct) return;
    setActionError(null);
    setActionSuccess(null);
    const parsed = parseFloat(editAmountVal);
    if (isNaN(parsed) || parsed <= 0) {
      setActionError('Please enter a valid positive amount greater than 0.');
      return;
    }
    setIsSavingAmount(true);
    try {
      const updated = await service.updateEntryAmount(
        user,
        claim.claimNumber,
        selectedEntry.itemId,
        parsed,
        editReason
      );
      onClaimUpdated(updated);
      setEditReason('');
      setActionSuccess(
        `Saved amount correction for Entry #${selectedEntry.itemId} to ${formatINR(parsed, claim.currency)} in SharePoint.`
      );
    } catch (err: any) {
      setActionError(err?.message || 'Failed to save amount correction.');
    } finally {
      setIsSavingAmount(false);
    }
  };

  // Convert saved SharePoint claim group to IExpensePayload for ClaimFormGenerator
  const claimFormPayload: IExpensePayload = React.useMemo(() => ({
    claimReference: claim.claimNumber,
    travelNumber: claim.travelNumber,
    requesterEmail: claim.requesterEmail || claim.employeeEmail,
    requestedBy: claim.employeeName,
    totalAmount: claim.totalAmount,
    submissionDate: claim.created,
    status: claim.claimStatus,
    ...({ auditTrail: claim.auditEntries } as any),
    claimant: {
      name: claim.employeeName,
      email: claim.employeeEmail
    },
    linkedTravel: {
      travelId: claim.travelNumber,
      travelReference: claim.travelNumber,
      destination: '',
      purpose: '',
      currency: claim.currency
    },
    expenses: claim.entries.map(e => ({
      id: String(e.itemId),
      category: e.expenseType,
      categoryKey: mapCategoryKey(e.expenseType),
      details: e.expenseNotes || e.hotelName || (e.fromLocation && e.toLocation ? `${e.fromLocation} → ${e.toLocation}` : ''),
      amount: e.amount,
      date: e.expenseDate || e.checkInDate || e.startDate || '',
      meta: {
        merchant: e.merchant,
        invoice: e.invoiceNumber,
        billFileName:
          e.mappedBillFileNames.length > 0
            ? e.mappedBillFileNames.join(', ')
            : e.bills.map(b => b.name).join(', '),
        from: e.fromLocation,
        to: e.toLocation,
        mode: e.modeOfTransport,
        hotel: e.hotelName,
        checkIn: e.checkInDate,
        checkOut: e.checkOutDate,
        startDate: e.startDate,
        endDate: e.endDate,
        type: e.foodType || e.otherExpenseType
      }
    })),
    financials: {
      totalClaim: claim.totalAmount,
      advanceDeducted: claim.advanceAmount,
      netPayable: claim.netPayable,
      currency: claim.currency
    },
    attachments: claim.allBills.map(b => ({
      name: b.name,
      size: b.size,
      type: b.type,
      serverRelativeUrl: b.serverRelativeUrl,
      url: b.url
    }))
  }), [claim]);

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
            Expense Claim: {claim.claimNumber}
          </h2>
          <p style={{ fontSize: '13px', color: '#64748b', margin: '2px 0 0 0' }}>
            Linked Travel: <strong>{claim.travelNumber || 'None'}</strong> • Employee:{' '}
            <strong>{claim.employeeName}</strong>
            {claim.raisedMode === 'OnBehalf' ? ` (On-Behalf by ${claim.createdByName || 'Travel Desk'})` : ''}
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
          {user.role === UserRole.TravelPerson &&
            (isFinalApprovedExpenseStatus(claim.claimStatus) || isSettledExpenseStatus(claim.claimStatus)) && (
              <button
                type="button"
                onClick={() => setShowClaimFormModal(true)}
                style={secondaryBtnStyle}
              >
                Download Claim Form
              </button>
            )}
          <button type="button" onClick={onBack} style={secondaryBtnStyle}>
            ← Back to List
          </button>
        </div>
      </div>

      {/* Feedback banners */}
      {actionSuccess && (
        <div style={{ backgroundColor: '#f0fdf4', border: '1px solid #bbf7d0', color: '#166534', borderRadius: '8px', padding: '12px 16px', marginBottom: '14px', fontSize: '13px', fontWeight: 600 }}>
          {actionSuccess}
        </div>
      )}
      {actionError && (
        <div style={{ backgroundColor: '#fef2f2', border: '1px solid #fca5a5', color: '#991b1b', borderRadius: '8px', padding: '12px 16px', marginBottom: '14px', fontSize: '13px', fontWeight: 600 }}>
          {actionError}
        </div>
      )}
      {claim.hasMixedStatuses && (
        <div style={{ backgroundColor: '#fffbeb', border: '1px solid #fde68a', color: '#92400e', borderRadius: '8px', padding: '12px 16px', marginBottom: '14px', fontSize: '13px' }}>
          <strong>Warning:</strong> Entries in this claim have mixed statuses in SharePoint. Approval is locked until statuses are consistent.
        </div>
      )}

      {/* Financial Summary Strip */}
      <div className="hd-exp-summary-grid">
        <SummaryCard label="Total Claim" value={formatINR(claim.totalAmount, claim.currency)} color="#0f172a" />
        <SummaryCard label="Travel Advance (TravelRequest)" value={formatINR(claim.advanceAmount, claim.currency)} color="#b45309" />
        <SummaryCard label="Net Payable" value={formatINR(claim.netPayable, claim.currency)} color="#15803d" highlight />
        <SummaryCard label="Entries" value={String(claim.entryCount)} color="#2563eb" />
      </div>

      {/* Two-Column Layout */}
      <div className="hd-exp-detail-layout">
        {/* Left Column */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '18px' }}>
          {/* Entries grouped by ExpenseType + Selected Entry Panel */}
          <div
            className="hd-exp-bill-card"
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '20px',
              boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '8px' }}>
              <strong style={{ fontSize: '14px', color: '#0f172a' }}>
                Expense Entries &amp; Bill Preview by Type
              </strong>
              <span style={{ fontSize: '12px', color: '#64748b' }}>
                {claim.entryCount} {claim.entryCount === 1 ? 'entry' : 'entries'}
              </span>
            </div>

            <div className="hd-exp-bill-layout">
              {/* Left list: grouped by ExpenseType */}
              <div>
                {groupedEntries.map(group => {
                  const isExpanded = expandedGroup === group.category;
                  return (
                  <div
                    key={group.category}
                    style={{
                      border: '1px solid #e2e8f0',
                      borderRadius: '8px',
                      marginBottom: '10px',
                      overflow: 'hidden'
                    }}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        if (isExpanded) {
                          setExpandedGroup('');
                        } else {
                          setExpandedGroup(group.category);
                          if (group.items[0]) {
                            setSelectedItemId(group.items[0].itemId);
                          }
                        }
                      }}
                      style={{
                        width: '100%',
                        border: 'none',
                        backgroundColor: '#f8fafc',
                        padding: '10px 14px',
                        fontSize: '12.5px',
                        fontWeight: 700,
                        color: '#0f172a',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        borderBottom: isExpanded ? '1px solid #e2e8f0' : 'none',
                        cursor: 'pointer',
                        textAlign: 'left'
                      }}
                    >
                      <span>
                        {group.category} ({group.items.length})
                      </span>
                      <span style={{ color: '#0f172a', fontWeight: 700 }}>{formatINR(group.subtotal, claim.currency)}</span>
                    </button>
                    {isExpanded && group.items.map(item => {
                      const isSelected = selectedEntry?.itemId === item.itemId;
                      return (
                        <div
                          key={item.itemId}
                          onClick={() => setSelectedItemId(item.itemId)}
                          style={{
                            padding: '9px 12px',
                            borderBottom: '1px solid #f1f5f9',
                            cursor: 'pointer',
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            gap: '8px',
                            fontSize: '12px',
                            backgroundColor: isSelected ? '#eff6ff' : '#ffffff',
                            borderLeft: isSelected ? '3px solid #2563eb' : '3px solid transparent'
                          }}
                        >
                          <div style={{ minWidth: 0 }}>
                            <div style={{ fontWeight: 700, color: '#0f172a' }}>
                              {(() => {
                                const t = (item.expenseType || '').toLowerCase();
                                const isTravelRow = t.indexOf('travel') !== -1 || t.indexOf('conveyance') !== -1;
                                const isFoodRow = t.indexOf('food') !== -1 || t.indexOf('per diem') !== -1;
                                const isAccomRow = t.indexOf('accommodation') !== -1 || t.indexOf('hotel') !== -1;
                                if (isTravelRow && item.fromLocation && item.toLocation) {
                                  return `${item.modeOfTransport ? item.modeOfTransport + ' ' : ''}${item.fromLocation} → ${item.toLocation}`;
                                }
                                if (isFoodRow) {
                                  return item.foodType || item.merchant || item.expenseType;
                                }
                                if (isAccomRow) {
                                  return item.hotelName || item.merchant || item.expenseType;
                                }
                                return item.otherExpenseType || item.merchant || item.expenseType;
                              })()}
                            </div>
                            <div style={{ fontSize: '11px', color: '#64748b' }}>
                              {[
                                item.merchant || item.hotelName || (item.invoiceNumber ? `Inv: ${item.invoiceNumber}` : ''),
                                item.bills.length > 0
                                  ? item.bills.map(b => b.name).join(', ')
                                  : item.hasMissingBill
                                  ? 'Missing bill'
                                  : 'No bill'
                              ]
                                .filter(Boolean)
                                .join(' • ')}
                            </div>
                          </div>
                          <strong style={{ whiteSpace: 'nowrap' }}>{formatINR(item.amount, claim.currency)}</strong>
                        </div>
                      );
                    })}
                  </div>
                  );
                })}
              </div>

              {/* Right panel: selected entry's own fields & bills */}
              {selectedEntry && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                  {/* Bills box */}
                  <div
                    style={{
                      backgroundColor: '#0f172a',
                      color: '#f8fafc',
                      borderRadius: '8px',
                      padding: '14px',
                      minHeight: '200px',
                      display: 'flex',
                      flexDirection: 'column',
                      justifyContent: 'space-between'
                    }}
                  >
                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        fontSize: '12px',
                        gap: '8px',
                        flexWrap: 'wrap',
                        marginBottom: '10px'
                      }}
                    >
                      <span style={{ wordBreak: 'break-word' }}>
                        <strong>Bill:</strong>{' '}
                        {activeBill ? activeBill.name : 'None attached'}
                      </span>
                      <span
                        style={{
                          padding: '2px 8px',
                          borderRadius: '10px',
                          backgroundColor: '#ede9fe',
                          color: '#5b21b6',
                          fontSize: '11px',
                          fontWeight: 700,
                          whiteSpace: 'nowrap'
                        }}
                      >
                        {selectedEntry.expenseType || 'Expense'}
                      </span>
                    </div>

                    {selectedEntry.bills.length === 0 || !activeBill ? (
                      <div
                        style={{
                          flex: 1,
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          color: '#94a3b8',
                          fontSize: '12.5px',
                          textAlign: 'center',
                          padding: '16px'
                        }}
                      >
                        {selectedEntry.hasMissingBill
                          ? `No bill available to view (missing: ${selectedEntry.missingBillNames.join(', ')}).`
                          : 'No bill available to view.'}
                      </div>
                    ) : isLoadingBill ? (
                      <div
                        style={{
                          flex: 1,
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          color: '#cbd5e1',
                          fontSize: '13px',
                          minHeight: '220px'
                        }}
                      >
                        Loading bill from SharePoint...
                      </div>
                    ) : billError ? (
                      <div
                        style={{
                          flex: 1,
                          display: 'flex',
                          flexDirection: 'column',
                          alignItems: 'center',
                          justifyContent: 'center',
                          color: '#fca5a5',
                          fontSize: '12.5px',
                          textAlign: 'center',
                          padding: '16px',
                          gap: '8px'
                        }}
                      >
                        <div>{billError}</div>
                        <button
                          type="button"
                          onClick={() => {
                            void handlePreviewBillInline();
                          }}
                          style={{
                            backgroundColor: '#2563eb',
                            color: '#ffffff',
                            border: 'none',
                            padding: '6px 12px',
                            borderRadius: '6px',
                            fontSize: '12px',
                            fontWeight: 600,
                            cursor: 'pointer'
                          }}
                        >
                          Retry
                        </button>
                      </div>
                    ) : !previewRequested ? (
                      <div
                        style={{
                          flex: 1,
                          display: 'flex',
                          flexDirection: 'column',
                          alignItems: 'center',
                          justifyContent: 'center',
                          gap: '10px',
                          textAlign: 'center',
                          padding: '20px',
                          color: '#cbd5e1',
                          fontSize: '12.5px'
                        }}
                      >
                        <div>
                          Click <strong>Preview Bill</strong> to view this document in-app without downloading.
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            void handlePreviewBillInline(selectedBillIndex);
                          }}
                          style={{
                            backgroundColor: '#2563eb',
                            color: '#ffffff',
                            border: 'none',
                            padding: '8px 14px',
                            borderRadius: '6px',
                            fontSize: '12px',
                            fontWeight: 600,
                            cursor: 'pointer'
                          }}
                        >
                          👁 Preview Bill
                        </button>
                      </div>
                    ) : billBlobUrl ? (
                      <div
                        style={{
                          flex: 1,
                          backgroundColor: '#ffffff',
                          borderRadius: '6px',
                          overflow: 'hidden',
                          minHeight: '260px',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center'
                        }}
                      >
                        {isPdfFile(activeBill.name, billMime) ? (
                          <iframe
                            src={`${billBlobUrl}#toolbar=0&navpanes=0`}
                            title={activeBill.name || 'Bill Preview'}
                            style={{ width: '100%', height: '340px', border: 'none' }}
                          />
                        ) : (
                          <img
                            src={billBlobUrl}
                            alt={activeBill.name}
                            style={{ maxWidth: '100%', maxHeight: '340px', objectFit: 'contain' }}
                          />
                        )}
                      </div>
                    ) : null}

                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        fontSize: '11px',
                        color: '#94a3b8',
                        marginTop: '8px',
                        gap: '8px',
                        flexWrap: 'wrap'
                      }}
                    >
                      <span>Isolated bill preview for Entry #{selectedEntry.itemId}</span>
                      {selectedEntry.bills.length > 1 && (
                        <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                          {selectedEntry.bills.map((b, idx) => (
                            <button
                              key={b.serverRelativeUrl}
                              type="button"
                              onClick={() => {
                                setSelectedBillIndex(idx);
                              }}
                              style={{
                                backgroundColor: idx === selectedBillIndex ? '#2563eb' : '#1e293b',
                                color: '#ffffff',
                                border: '1px solid #334155',
                                borderRadius: '4px',
                                padding: '2px 7px',
                                fontSize: '10.5px',
                                fontWeight: 600,
                                cursor: 'pointer'
                              }}
                            >
                              Bill {idx + 1}
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Selected Entry Fields */}
                  <div
                    style={{
                      backgroundColor: '#f8fafc',
                      border: '1px solid #e2e8f0',
                      borderRadius: '8px',
                      padding: '14px'
                    }}
                  >
                    <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '10px' }}>
                      Entry Details (Saved in SharePoint)
                    </div>
                    <div className="hd-exp-fields-2col" style={{ fontSize: '12.5px' }}>
                      <FieldItem label="Expense Type" value={selectedEntry.expenseType} />
                      <FieldItem label="Merchant" value={selectedEntry.merchant || '-'} />
                      <FieldItem label="Invoice #" value={selectedEntry.invoiceNumber || '-'} />
                      <FieldItem label="Amount" value={formatINR(selectedEntry.amount, claim.currency)} />

                      {(selectedEntry.expenseType === 'Travelling Expenses' || selectedEntry.expenseType === 'Local Conveyance') && (
                        <>
                          <FieldItem label="Expense Date" value={formatDateShort(selectedEntry.expenseDate)} />
                          <FieldItem label="Mode of Transport" value={selectedEntry.modeOfTransport || '-'} />
                          <FieldItem label="From" value={selectedEntry.fromLocation || '-'} />
                          <FieldItem label="To" value={selectedEntry.toLocation || '-'} />
                        </>
                      )}

                      {selectedEntry.expenseType === 'Accommodation' && (
                        <>
                          <FieldItem label="Hotel Name" value={selectedEntry.hotelName || '-'} />
                          <FieldItem label="Check-In" value={formatDateShort(selectedEntry.checkInDate)} />
                          <FieldItem label="Check-Out" value={formatDateShort(selectedEntry.checkOutDate)} />
                        </>
                      )}

                      {selectedEntry.expenseType === 'Food / Per Diem' && (
                        <>
                          <FieldItem label="Food Type" value={selectedEntry.foodType || '-'} />
                          <FieldItem label="Start Date" value={formatDateShort(selectedEntry.startDate)} />
                          <FieldItem label="End Date" value={formatDateShort(selectedEntry.endDate)} />
                        </>
                      )}

                      {selectedEntry.expenseType === 'Other Expenses' && (
                        <>
                          <FieldItem label="Other Expense Type" value={selectedEntry.otherExpenseType || '-'} />
                          <FieldItem label="Expense Date" value={formatDateShort(selectedEntry.expenseDate)} />
                        </>
                      )}
                    </div>
                    {selectedEntry.expenseNotes && (
                      <div style={{ marginTop: '10px', fontSize: '12px', color: '#334155' }}>
                        <span style={{ color: '#64748b', fontWeight: 600 }}>Notes: </span>
                        {selectedEntry.expenseNotes}
                      </div>
                    )}

                    {/* Amount Correction (only when Pending Travel Desk) */}
                    {canAct && (
                      <div
                        style={{
                          marginTop: '14px',
                          paddingTop: '12px',
                          borderTop: '1px dashed #cbd5e1'
                        }}
                      >
                        <div style={{ fontSize: '11.5px', fontWeight: 700, color: '#0f172a', marginBottom: '8px' }}>
                          Amount Correction (Saved to SharePoint &amp; Audited)
                        </div>
                        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'flex-end' }}>
                          <div style={{ flex: '0 0 130px' }}>
                            <label style={labelStyle}>New Amount</label>
                            <input
                              type="number"
                              min="0.01"
                              step="0.01"
                              value={editAmountVal}
                              onChange={e => setEditAmountVal(e.target.value)}
                              style={inputStyle}
                            />
                          </div>
                          <div style={{ flex: '1 1 160px' }}>
                            <label style={labelStyle}>Reason (Optional)</label>
                            <input
                              type="text"
                              value={editReason}
                              onChange={e => setEditReason(e.target.value)}
                              placeholder="e.g., Adjusted per receipt"
                              style={inputStyle}
                            />
                          </div>
                          <button
                            type="button"
                            disabled={isSavingAmount}
                            onClick={handleSaveAmount}
                            style={{
                              padding: '8px 14px',
                              borderRadius: '6px',
                              border: 'none',
                              backgroundColor: '#2563eb',
                              color: '#ffffff',
                              fontWeight: 600,
                              fontSize: '12px',
                              cursor: isSavingAmount ? 'not-allowed' : 'pointer'
                            }}
                          >
                            {isSavingAmount ? 'Saving...' : 'Save Amount'}
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* Travel Desk Action Card */}
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #e2e8f0',
              padding: '20px',
              boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)'
            }}
          >
            <strong style={{ fontSize: '14px', color: '#0f172a', display: 'block', marginBottom: '10px' }}>
              Travel Desk Action
            </strong>

            {canAct ? (
              <div>
                <div
                  style={{
                    backgroundColor: '#eff6ff',
                    border: '1px solid #bfdbfe',
                    color: '#1e40af',
                    borderRadius: '8px',
                    padding: '10px 14px',
                    fontSize: '12.5px',
                    marginBottom: '12px'
                  }}
                >
                  Verify all entries and bills above. Approving moves <strong>all {claim.entryCount} entries</strong> of{' '}
                  <strong>{claim.claimNumber}</strong> to <strong>{EXPENSE_STATUS.PENDING_FINANCE}</strong>.
                </div>
                <div style={{ marginBottom: '12px' }}>
                  <label style={labelStyle}>Remarks / Reason (Required for Reject)</label>
                  <input
                    type="text"
                    value={approvalRemarks}
                    onChange={e => setApprovalRemarks(e.target.value)}
                    placeholder="e.g., All bills verified, or enter rejection reason"
                    style={inputStyle}
                  />
                </div>
                <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    disabled={isApproving || isRejecting}
                    onClick={() => {
                      setActionError(null);
                      setActionSuccess(null);
                      setConfirmAction('approve');
                    }}
                    style={{
                      backgroundColor: isApproving || isRejecting ? '#86efac' : '#16a34a',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 18px',
                      borderRadius: '6px',
                      fontWeight: 700,
                      fontSize: '13px',
                      cursor: isApproving || isRejecting ? 'not-allowed' : 'pointer'
                    }}
                  >
                    {isApproving ? 'Approving...' : 'Approve Bills → Finance'}
                  </button>
                  <button
                    type="button"
                    disabled={isApproving || isRejecting}
                    onClick={() => {
                      setActionError(null);
                      setActionSuccess(null);
                      if (!approvalRemarks.trim()) {
                        setActionError('Please enter a reason in Remarks / Reason before rejecting this claim.');
                        return;
                      }
                      setConfirmAction('reject');
                    }}
                    style={{
                      backgroundColor: isApproving || isRejecting ? '#fca5a5' : '#dc2626',
                      color: '#ffffff',
                      border: 'none',
                      padding: '9px 18px',
                      borderRadius: '6px',
                      fontWeight: 700,
                      fontSize: '13px',
                      cursor: isApproving || isRejecting ? 'not-allowed' : 'pointer'
                    }}
                  >
                    {isRejecting ? 'Rejecting...' : 'Reject'}
                  </button>
                </div>
              </div>
            ) : (
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  border: '1px solid #cbd5e1',
                  color: '#475569',
                  borderRadius: '8px',
                  padding: '10px 14px',
                  fontSize: '12.5px'
                }}
              >
                Current status: <strong>{claim.claimStatus}</strong>. Travel Desk can approve bills only when the status is{' '}
                <strong>{EXPENSE_STATUS.PENDING_TRAVEL_DESK}</strong>.
              </div>
            )}

            <ExpenseAuditTrail entries={claim.auditEntries} />
          </div>
        </div>

        {/* Right Column: Vertical Status Timeline */}
        <ExpenseStatusTimeline
          status={claim.claimStatus}
          entryCount={claim.entryCount}
          auditEntries={claim.auditEntries}
          isLegacyStatus={claim.isLegacyStatus}
        />
      </div>

      {/* Claim Form Modal */}
      {showClaimFormModal && (
        <DownloadClaimFormModal
          claim={claimFormPayload}
          context={service.getContext()}
          onClose={() => setShowClaimFormModal(false)}
        />
      )}

      <ConfirmActionModal
        open={confirmAction !== null}
        title={confirmAction === 'approve' ? 'Confirm Approval → Finance' : 'Confirm Rejection'}
        message={
          confirmAction === 'approve'
            ? `Approve bills for claim ${claim.claimNumber} and move it to '${EXPENSE_STATUS.PENDING_FINANCE}'?`
            : `Reject claim ${claim.claimNumber} and move it to '${EXPENSE_STATUS.REJECTED}'?`
        }
        confirmLabel={confirmAction === 'approve' ? 'Confirm Approve' : 'Confirm Reject'}
        tone={confirmAction === 'approve' ? 'approve' : 'reject'}
        isBusy={isApproving || isRejecting}
        busyLabel="Saving..."
        onCancel={() => setConfirmAction(null)}
        onConfirm={async () => {
          const action = confirmAction;
          setConfirmAction(null);
          if (action === 'approve') {
            await handleApproveBills();
          } else if (action === 'reject') {
            await handleRejectClaim();
          }
        }}
      />
    </div>
  );
};

function mapCategoryKey(label: string): 'travel' | 'local' | 'accommodation' | 'perdiem' | 'other' {
  const l = (label || '').toLowerCase();
  if (l.indexOf('local') !== -1) return 'local';
  if (l.indexOf('travel') !== -1) return 'travel';
  if (l.indexOf('accom') !== -1 || l.indexOf('hotel') !== -1) return 'accommodation';
  if (l.indexOf('food') !== -1 || l.indexOf('diem') !== -1) return 'perdiem';
  return 'other';
}

const SummaryCard: React.FC<{ label: string; value: string; color: string; highlight?: boolean }> = ({
  label,
  value,
  color,
  highlight
}) => (
  <div
    style={{
      backgroundColor: highlight ? '#f0fdf4' : '#ffffff',
      borderRadius: '10px',
      border: highlight ? '1.5px solid #86efac' : '1px solid #e2e8f0',
      padding: '14px 16px'
    }}
  >
    <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: '#64748b' }}>{label}</div>
    <div style={{ fontSize: '18px', fontWeight: 800, color, marginTop: '4px' }}>{value}</div>
  </div>
);

const FieldItem: React.FC<{ label: string; value: string }> = ({ label, value }) => (
  <div style={{ minWidth: 0, overflowWrap: 'anywhere' }}>
    <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>{label}</div>
    <div style={{ fontWeight: 600, color: '#0f172a', marginTop: '2px', overflowWrap: 'anywhere' }}>{value}</div>
  </div>
);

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
