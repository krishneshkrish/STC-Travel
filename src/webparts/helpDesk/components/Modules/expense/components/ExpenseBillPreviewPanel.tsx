import * as React from 'react';
import { IExpensePayload } from '../../../../services/ExpenseService';
import { ExpenseFinanceService } from '../services/ExpenseFinanceService';
import {
  groupExpenseItemsByType,
  resolveAttachmentForExpenseItem
} from '../types/expenseTypes';

export interface IExpenseBillPreviewPanelProps {
  claim: IExpensePayload;
  financeService: ExpenseFinanceService;
  allowDownload?: boolean;
}

export const ExpenseBillPreviewPanel: React.FC<IExpenseBillPreviewPanelProps> = ({
  claim,
  financeService,
  allowDownload = true
}) => {
  const groups = React.useMemo(() => groupExpenseItemsByType(claim), [claim]);
  const [selectedIndex, setSelectedIndex] = React.useState<number>(0);
  const [expandedGroup, setExpandedGroup] = React.useState<string>(() => groups[0]?.expenseType || '');

  React.useEffect(() => {
    if (groups.length > 0 && !groups.some(g => g.expenseType === expandedGroup)) {
      setExpandedGroup(groups[0].expenseType);
    }
  }, [groups, expandedGroup]);
  const [blobUrl, setBlobUrl] = React.useState<string | null>(null);
  const [blobMime, setBlobMime] = React.useState<string>('');
  const [isLoadingBill, setIsLoadingBill] = React.useState<boolean>(false);
  const [billError, setBillError] = React.useState<string | null>(null);
  const [previewRequested, setPreviewRequested] = React.useState<boolean>(false);
  const blobUrlRef = React.useRef<string | null>(null);

  const selectedEntry = React.useMemo(() => {
    for (let g = 0; g < groups.length; g++) {
      for (let e = 0; e < groups[g].entries.length; e++) {
        if (groups[g].entries[e].index === selectedIndex) {
          return groups[g].entries[e];
        }
      }
    }
    return groups[0]?.entries[0] || null;
  }, [groups, selectedIndex]);

  const activeAttachment = React.useMemo(() => {
    if (!selectedEntry) return null;
    return resolveAttachmentForExpenseItem(
      selectedEntry.mappedBillFileName,
      claim.attachments,
      selectedEntry.index
    );
  }, [selectedEntry, claim.attachments]);

  React.useEffect(() => {
    if (blobUrlRef.current && blobUrlRef.current.indexOf('blob:') === 0) {
      try {
        URL.revokeObjectURL(blobUrlRef.current);
      } catch {
        // ignore
      }
      blobUrlRef.current = null;
    }
    setBlobUrl(null);
    setBlobMime('');
    setBillError(null);
    setPreviewRequested(false);
    setIsLoadingBill(false);
  }, [activeAttachment]);

  const handlePreviewBill = async (): Promise<void> => {
    if (!activeAttachment) return;
    setPreviewRequested(true);
    setBillError(null);
    setIsLoadingBill(true);
    try {
      const res = await financeService.fetchAttachmentBlobUrl(activeAttachment);
      if (blobUrlRef.current && blobUrlRef.current.indexOf('blob:') === 0) {
        URL.revokeObjectURL(blobUrlRef.current);
      }
      blobUrlRef.current = res.url;
      setBlobUrl(res.url);
      setBlobMime(res.mimeType);
    } catch (err: any) {
      setBillError(err?.message || 'Unable to load bill preview from SharePoint.');
    } finally {
      setIsLoadingBill(false);
    }
  };

  const handleDownloadBill = async (): Promise<void> => {
    if (!activeAttachment) return;
    setBillError(null);
    try {
      let urlToDownload = blobUrl;
      if (!urlToDownload) {
        setIsLoadingBill(true);
        const res = await financeService.fetchAttachmentBlobUrl(activeAttachment);
        blobUrlRef.current = res.url;
        setBlobUrl(res.url);
        setBlobMime(res.mimeType);
        urlToDownload = res.url;
      }
      const link = document.createElement('a');
      link.href = urlToDownload;
      link.download = activeAttachment.name || 'bill';
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    } catch (err: any) {
      setBillError(err?.message || 'Unable to download bill from SharePoint.');
    } finally {
      setIsLoadingBill(false);
    }
  };

  const currency = claim.financials?.currency || claim.linkedTravel?.currency || 'INR';
  const totalClaim = claim.financials?.totalClaim || 0;
  const entriesCount = (claim.expenses || []).length;

  return (
    <div
      className="hd-exp-bill-card"
      style={{
        backgroundColor: '#ffffff',
        borderRadius: '10px',
        border: '1px solid #e2e8f0',
        padding: '20px',
        boxShadow: '0 1px 3px rgba(0,0,0,0.05)'
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '8px' }}>
        <strong style={{ fontSize: '14px', color: '#0f172a' }}>
          Expense Entries &amp; Separate Bill Preview by Type
        </strong>
        <span
          style={{
            padding: '3px 10px',
            borderRadius: '12px',
            fontSize: '11px',
            fontWeight: 700,
            backgroundColor: '#dcfce7',
            color: '#15803d',
            border: '1px solid #bbf7d0'
          }}
        >
          {entriesCount} {entriesCount === 1 ? 'Entry' : 'Entries'} • Total {currency} {totalClaim.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
        </span>
      </div>

      {groups.length === 0 ? (
        <div style={{ padding: '24px', textAlign: 'center', color: '#64748b', fontSize: '13px', backgroundColor: '#f8fafc', borderRadius: '8px' }}>
          No expense entries recorded on this claim.
        </div>
      ) : (
        <div className="hd-exp-bill-layout">
          {/* Left: Grouped Entries List */}
          <div style={{ minWidth: 0 }}>
            {groups.map(group => {
              const isExpanded = expandedGroup === group.expenseType;
              return (
              <div
                key={group.expenseType}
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
                      setExpandedGroup(group.expenseType);
                      if (group.entries[0]) {
                        setSelectedIndex(group.entries[0].index);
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
                    {group.expenseType} ({group.entries.length})
                  </span>
                  <span style={{ color: '#0f172a', fontWeight: 700 }}>{currency} {group.subtotal.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
                </button>
                {isExpanded && group.entries.map(entry => {
                  const isSelected = selectedEntry?.index === entry.index;
                  return (
                    <div
                      key={entry.item.id || entry.index}
                      onClick={() => setSelectedIndex(entry.index)}
                      style={{
                        padding: '9px 12px',
                        borderBottom: '1px solid #f1f5f9',
                        cursor: 'pointer',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        fontSize: '12px',
                        backgroundColor: isSelected ? '#eff6ff' : '#ffffff',
                        borderLeft: isSelected ? '3px solid #2563eb' : '3px solid transparent'
                      }}
                    >
                      <div style={{ minWidth: 0, paddingRight: '8px' }}>
                        <div style={{ fontWeight: 700, color: '#0f172a' }}>
                          {(() => {
                            const em = entry.item.meta || {};
                            const t = String(entry.item.category || '').toLowerCase();
                            const isTravelRow = t.indexOf('travel') !== -1 || t.indexOf('conveyance') !== -1;
                            const isFoodRow = t.indexOf('food') !== -1 || t.indexOf('per diem') !== -1;
                            const isAccomRow = t.indexOf('accommodation') !== -1 || t.indexOf('hotel') !== -1;
                            const origin = em.origin || em.from || '';
                            const dest = em.destination || em.to || '';
                            if (isTravelRow && origin && dest) {
                              return `${em.mode ? em.mode + ' ' : ''}${origin} → ${dest}`;
                            }
                            if (isFoodRow) {
                              return em.type || em.restaurant || em.merchant || entry.item.category;
                            }
                            if (isAccomRow) {
                              return em.hotel || em.merchant || entry.item.category;
                            }
                            return em.type || em.merchant || entry.item.title || entry.item.category;
                          })()}
                        </div>
                        <div style={{ fontSize: '11px', color: '#64748b', marginTop: '2px' }}>
                          {[
                            (entry.item.meta || {}).merchant || (entry.item.meta || {}).hotel || (entry.item.meta || {}).restaurant || ((entry.item.meta || {}).invoice ? `Inv: ${(entry.item.meta || {}).invoice}` : ''),
                            entry.mappedBillFileName || 'No bill'
                          ]
                            .filter(Boolean)
                            .join(' • ')}
                        </div>
                      </div>
                      <strong style={{ color: '#0f172a', whiteSpace: 'nowrap' }}>
                        {currency} {Number(entry.item.amount || 0).toLocaleString('en-IN')}
                      </strong>
                    </div>
                  );
                })}
              </div>
              );
            })}
          </div>

          {/* Right: Isolated Bill Viewer + Selected Entry Details */}
          <div style={{ flex: '1.4 1 360px', minWidth: '280px' }}>
            <div
              style={{
                backgroundColor: '#0f172a',
                color: '#f8fafc',
                borderRadius: '8px',
                padding: '14px',
                minHeight: '280px',
                display: 'flex',
                flexDirection: 'column',
                justifyContent: 'space-between'
              }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px', marginBottom: '10px', gap: '8px', flexWrap: 'wrap' }}>
                <span>
                  <strong>Bill:</strong> {selectedEntry?.mappedBillFileName || activeAttachment?.name || 'None attached'}
                </span>
                {selectedEntry && (
                  <span style={{ padding: '2px 8px', borderRadius: '10px', backgroundColor: '#ede9fe', color: '#5b21b6', fontSize: '11px', fontWeight: 700 }}>
                    {selectedEntry.item.category}
                  </span>
                )}
              </div>

              {isLoadingBill ? (
                <div style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#cbd5e1', fontSize: '13px' }}>
                  Loading bill from SharePoint...
                </div>
              ) : billError ? (
                <div style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', color: '#fca5a5', fontSize: '12.5px', textAlign: 'center', padding: '16px' }}>
                  <div>{billError}</div>
                  {activeAttachment?.url && (
                    <a
                      href={activeAttachment.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      style={{ color: '#93c5fd', marginTop: '8px', textDecoration: 'underline' }}
                    >
                      Open directly in SharePoint
                    </a>
                  )}
                </div>
              ) : !activeAttachment ? (
                <div style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#94a3b8', fontSize: '12.5px', textAlign: 'center', padding: '16px' }}>
                  No bill available to view.
                </div>
              ) : !previewRequested ? (
                <div style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', color: '#cbd5e1', fontSize: '12.5px', textAlign: 'center', padding: '20px', gap: '12px' }}>
                  <div>Click <strong>Preview Bill</strong> to view this document in-app without downloading.</div>
                  <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', justifyContent: 'center' }}>
                    <button
                      type="button"
                      onClick={() => { void handlePreviewBill(); }}
                      style={{ backgroundColor: '#2563eb', color: '#ffffff', border: 'none', padding: '8px 14px', borderRadius: '6px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
                    >
                      👁 Preview Bill
                    </button>
                    {allowDownload && (
                      <button
                        type="button"
                        onClick={() => { void handleDownloadBill(); }}
                        style={{ backgroundColor: '#334155', color: '#ffffff', border: '1px solid #475569', padding: '8px 14px', borderRadius: '6px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
                      >
                        📥 Download Bill
                      </button>
                    )}
                  </div>
                </div>
              ) : blobUrl ? (
                <div style={{ flex: 1, backgroundColor: '#ffffff', borderRadius: '6px', overflow: 'hidden', minHeight: '220px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                  {blobMime.indexOf('pdf') !== -1 || (activeAttachment.name || '').toLowerCase().indexOf('.pdf') !== -1 ? (
                    <iframe
                      src={blobUrl}
                      title={activeAttachment.name || 'Bill Preview'}
                      style={{ width: '100%', height: '320px', border: 'none' }}
                    />
                  ) : (
                    <img
                      src={blobUrl}
                      alt={activeAttachment.name}
                      style={{ maxWidth: '100%', maxHeight: '260px', objectFit: 'contain' }}
                    />
                  )}
                </div>
              ) : null}

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '11px', color: '#94a3b8', marginTop: '8px' }}>
                <span>Isolated bill preview for Entry #{(selectedEntry?.index ?? 0) + 1}</span>
                {allowDownload && activeAttachment && (
                  <button
                    type="button"
                    onClick={() => { void handleDownloadBill(); }}
                    style={{ background: 'none', border: 'none', color: '#93c5fd', fontWeight: 600, cursor: 'pointer', fontSize: '11px', padding: 0 }}
                  >
                    📥 Download Bill
                  </button>
                )}
              </div>
            </div>

            {selectedEntry && (() => {
              const sm = selectedEntry.item.meta || {};
              const catLower = String(selectedEntry.item.category || '').toLowerCase();
              const isTravel = catLower.indexOf('travel') !== -1 || catLower.indexOf('conveyance') !== -1;
              const isAccom = catLower.indexOf('accommodation') !== -1 || catLower.indexOf('hotel') !== -1;
              const isFood = catLower.indexOf('food') !== -1 || catLower.indexOf('per diem') !== -1;
              const merchantDisplay = sm.merchant || sm.restaurant || sm.hotel || '-';
              const invoiceDisplay = sm.invoice || '-';
              const fmtDateShort = (val?: string): string => {
                if (!val) return '-';
                const d = new Date(val);
                if (isNaN(d.getTime())) return String(val);
                const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
                return `${('0' + d.getDate()).slice(-2)} ${m[d.getMonth()]} ${d.getFullYear()}`;
              };
              const fieldLabelStyle: React.CSSProperties = { color: '#64748b', fontSize: '11px', fontWeight: 600 };
              const fieldValueStyle: React.CSSProperties = { color: '#0f172a', fontWeight: 600 };
              return (
                <div
                  style={{
                    backgroundColor: '#f8fafc',
                    padding: '14px',
                    borderRadius: '8px',
                    border: '1px solid #e2e8f0',
                    marginTop: '12px'
                  }}
                >
                  <div style={{ fontSize: '11px', fontWeight: 700, color: '#2563eb', textTransform: 'uppercase', marginBottom: '10px' }}>
                    Entry Details (Saved in SharePoint)
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: '10px', fontSize: '12.5px' }}>
                    <div>
                      <div style={fieldLabelStyle}>Expense Type</div>
                      <div style={fieldValueStyle}>{selectedEntry.item.category || '-'}</div>
                    </div>
                    <div>
                      <div style={fieldLabelStyle}>Merchant</div>
                      <div style={fieldValueStyle}>{merchantDisplay}</div>
                    </div>
                    <div>
                      <div style={fieldLabelStyle}>Invoice #</div>
                      <div style={fieldValueStyle}>{invoiceDisplay}</div>
                    </div>
                    <div>
                      <div style={fieldLabelStyle}>Amount</div>
                      <div style={{ color: '#0f172a', fontWeight: 700 }}>
                        {currency} {Number(selectedEntry.item.amount || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                      </div>
                    </div>

                    {isTravel && (
                      <>
                        <div>
                          <div style={fieldLabelStyle}>Expense Date</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.travelDate || sm.localDate || selectedEntry.item.date)}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>Mode of Transport</div>
                          <div style={fieldValueStyle}>{sm.mode || '-'}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>From</div>
                          <div style={fieldValueStyle}>{sm.origin || sm.from || '-'}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>To</div>
                          <div style={fieldValueStyle}>{sm.destination || sm.to || '-'}</div>
                        </div>
                      </>
                    )}

                    {isAccom && (
                      <>
                        <div>
                          <div style={fieldLabelStyle}>Hotel Name</div>
                          <div style={fieldValueStyle}>{sm.hotel || sm.merchant || '-'}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>Check-In</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.checkIn || selectedEntry.item.date)}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>Check-Out</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.checkOut)}</div>
                        </div>
                      </>
                    )}

                    {isFood && (
                      <>
                        <div>
                          <div style={fieldLabelStyle}>Food Type</div>
                          <div style={fieldValueStyle}>{sm.type || '-'}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>Start Date</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.startDate || selectedEntry.item.date)}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>End Date</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.endDate)}</div>
                        </div>
                      </>
                    )}

                    {!isTravel && !isAccom && !isFood && (
                      <>
                        <div>
                          <div style={fieldLabelStyle}>Other Expense Type</div>
                          <div style={fieldValueStyle}>{sm.type || '-'}</div>
                        </div>
                        <div>
                          <div style={fieldLabelStyle}>Expense Date</div>
                          <div style={fieldValueStyle}>{fmtDateShort(sm.date || selectedEntry.item.date)}</div>
                        </div>
                      </>
                    )}
                  </div>
                  {selectedEntry.item.details && (
                    <div style={{ marginTop: '10px', paddingTop: '8px', borderTop: '1px solid #e2e8f0', fontSize: '12px', color: '#334155' }}>
                      <strong>Notes:</strong> {selectedEntry.item.details}
                    </div>
                  )}
                </div>
              );
            })()}
          </div>
        </div>
      )}
    </div>
  );
};
