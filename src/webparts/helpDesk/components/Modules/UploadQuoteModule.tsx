import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { SPService } from '../../services/SPService';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IUploadQuoteModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

interface IPRWithAttachments {
  id: string;
  prNumber: string;
  materialType: string;
  requestedDate: string;
  division: string;
  department: string;
  businessUnit: string;
  totalValue: number;
  currency: string;
  purpose: string;
  status: string;
  created: string;
  updated: string;
  authorEmail: string;
  attachments?: Array<{ FileName: string; ServerRelativeUrl: string }>;
  requiredBy?: string;
  quoteAmount?: number;
}

export const UploadQuoteModule: React.FC<IUploadQuoteModuleProps> = ({ user, context }) => {
  const [prs, setPrs] = React.useState<IPRWithAttachments[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [selectedPR, setSelectedPR] = React.useState<IPRWithAttachments | null>(null);
  const [loadingAttachments, setLoadingAttachments] = React.useState<{ [id: string]: boolean }>({});
  const [uploadingState, setUploadingState] = React.useState<{ [id: string]: boolean }>({});

  // States for new Quote Upload Modal
  const [showUploadModal, setShowUploadModal] = React.useState<boolean>(false);
  const [uploadModalPR, setUploadModalPR] = React.useState<IPRWithAttachments | null>(null);
  const [uploadModalFile, setUploadModalFile] = React.useState<File | null>(null);
  const [uploadModalAmount, setUploadModalAmount] = React.useState<string>('');
  const [uploadModalIsReplace, setUploadModalIsReplace] = React.useState<boolean>(false);
  const [uploadModalOldFileName, setUploadModalOldFileName] = React.useState<string>('');
  const [uploadModalError, setUploadModalError] = React.useState<string | null>(null);

  const spService = React.useMemo(() => new SPService(context), [context]);

  const loadData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    try {
      const allPrs = await spService.getPurchaseRequests();
      // Filter by status: "Reporting Manager Approved" or "Quote Generated" and exclude Non-IT requests
      const approvedPrs = allPrs.filter(p => {
        const statusLower = (p.status || '').toLowerCase();
        const isApproved = statusLower === 'reporting manager approved' || statusLower === 'quote generated';
        const isNonIT = p.requestType && p.requestType.toLowerCase().indexOf('non') !== -1;
        return isApproved && !isNonIT;
      }) as IPRWithAttachments[];
      
      setPrs(approvedPrs);

      // Load attachments for each PR dynamically
      approvedPrs.forEach(async (pr) => {
        setLoadingAttachments(prev => ({ ...prev, [pr.id]: true }));
        try {
          const files = await spService.getPurchaseRequestAttachments(Number(pr.id));
          setPrs(prev => prev.map(p => p.id === pr.id ? { ...p, attachments: files } : p));
        } catch (e) {
          console.error(`Failed to fetch attachments for PR ID ${pr.id}:`, e);
        } finally {
          setLoadingAttachments(prev => ({ ...prev, [pr.id]: false }));
        }
      });
    } catch (error) {
      console.error("Failed to load purchase requests for quote upload:", error);
    } finally {
      setIsLoading(false);
    }
  }, [spService]);

  React.useEffect(() => {
    loadData().catch(console.error);
  }, [loadData]);

  const handleUploadModalSubmit = async (): Promise<void> => {
    if (!uploadModalPR) return;
    setUploadModalError(null);

    if (!uploadModalFile) {
      setUploadModalError('Please select a supplier quote file.');
      return;
    }

    const parsedAmount = Math.round(parseFloat(uploadModalAmount) * 100) / 100;
    if (!uploadModalAmount || isNaN(parsedAmount) || parsedAmount <= 0) {
      setUploadModalError('Please enter a valid Quote Amount (numeric, greater than zero).');
      return;
    }

    const prId = uploadModalPR.id;
    setUploadingState(prev => ({ ...prev, [prId]: true }));
    try {
      if (uploadModalIsReplace) {
        // 1. Delete old attachment
        await spService.deletePurchaseRequestAttachment(Number(prId), uploadModalOldFileName);
        // 2. Upload new attachment
        await spService.uploadPurchaseRequestAttachment(Number(prId), uploadModalFile);
        // 3. Update Quote Amount and Status
        await spService.updatePurchaseRequestQuote(Number(prId), parsedAmount, 'Quote Generated');
        
        const pr = prs.filter(p => p.id === prId)[0];
        const prNum = pr ? pr.prNumber : prId;
        await spService.logUserAction(`Replaced Supplier Quote for PR: ${prNum} (new file: "${uploadModalFile.name}") and updated Quote Amount to ${parsedAmount}`);

        // Create a transaction record in the Purchase Transactions list
        if (pr) {
          const prDetails = {
            id: Number(pr.id),
            prNumber: pr.prNumber,
            materialType: pr.materialType,
            businessUnit: pr.businessUnit,
            totalValue: pr.totalValue,
            currency: pr.currency,
            purpose: pr.purpose || `Replaced Supplier Quote with "${uploadModalFile.name}" and updated Quote Amount to ${parsedAmount}`
          };
          await spService.addPurchaseTransaction(prDetails, 'Quote Generated');
        }
      } else {
        // 1. Upload attachment
        await spService.uploadPurchaseRequestAttachment(Number(prId), uploadModalFile);
        // 2. Update Quote Amount and Status
        await spService.updatePurchaseRequestQuote(Number(prId), parsedAmount, 'Quote Generated');
        
        const pr = prs.filter(p => p.id === prId)[0];
        const prNum = pr ? pr.prNumber : prId;
        await spService.logUserAction(`Uploaded Supplier Quote "${uploadModalFile.name}" and set Quote Amount to ${parsedAmount} for PR: ${prNum}`);

        // Create a transaction record in the Purchase Transactions list
        if (pr) {
          const prDetails = {
            id: Number(pr.id),
            prNumber: pr.prNumber,
            materialType: pr.materialType,
            businessUnit: pr.businessUnit,
            totalValue: pr.totalValue,
            currency: pr.currency,
            purpose: pr.purpose || `Uploaded Supplier Quote "${uploadModalFile.name}" and set Quote Amount to ${parsedAmount}`
          };
          await spService.addPurchaseTransaction(prDetails, 'Quote Generated');
        }
      }

      alert(`Quote successfully submitted and Quote Amount updated!`);
      
      // Reset modal state
      setShowUploadModal(false);
      setUploadModalPR(null);
      setUploadModalFile(null);
      setUploadModalAmount('');
      
      // Reload PR list data immediately
      await loadData();
      
      // Update selected PR if open
      if (selectedPR && selectedPR.id === prId) {
        const files = await spService.getPurchaseRequestAttachments(Number(prId));
        setSelectedPR(prev => prev ? { ...prev, attachments: files, quoteAmount: parsedAmount } : null);
      }
    } catch (e) {
      setUploadModalError(`Failed to submit quote: ${(e as Error).message}`);
    } finally {
      setUploadingState(prev => ({ ...prev, [prId]: false }));
    }
  };

  const handleDeleteAttachment = async (prId: string, fileName: string): Promise<void> => {
    if (!confirm(`Are you sure you want to delete the quote "${fileName}"?`)) return;

    setUploadingState(prev => ({ ...prev, [prId]: true }));
    try {
      await spService.deletePurchaseRequestAttachment(Number(prId), fileName);
      
      const pr = prs.filter(p => p.id === prId)[0];
      const prNum = pr ? pr.prNumber : prId;
      await spService.logUserAction(`Deleted Supplier Quote "${fileName}" from PR: ${prNum}`);

      // Reset Quote Amount to 0 and revert status to "Reporting Manager Approved"
      await spService.updatePurchaseRequestQuote(Number(prId), 0, 'Reporting Manager Approved');

      // Reload all PR list data
      await loadData();
      
      // Update selected PR if open
      if (selectedPR && selectedPR.id === prId) {
        const files = await spService.getPurchaseRequestAttachments(Number(prId));
        setSelectedPR(prev => prev ? { ...prev, attachments: files, quoteAmount: 0 } : null);
      }
      
      alert(`Quote "${fileName}" deleted successfully!`);
    } catch (e) {
      alert(`Failed to delete quote: ${(e as Error).message}`);
    } finally {
      setUploadingState(prev => ({ ...prev, [prId]: false }));
    }
  };

  const getAbsoluteAttachmentUrl = (relativeUrl: string): string => {
    const origin = window.location.origin;
    if (relativeUrl.toLowerCase().indexOf('http') === 0) {
      return relativeUrl;
    }
    return `${origin}${relativeUrl}`;
  };

  return (
    <div>
      <div className={styles.pageHeader}>
        <h1 style={{ margin: 0 }}>📋 Upload Supplier Quote</h1>
        <button className={styles.primaryButton} onClick={() => loadData().catch(console.error)}>
          🔄 Refresh
        </button>
      </div>

      <p style={{ color: '#475569', fontSize: '14px', marginBottom: '24px', lineHeight: '1.5' }}>
        Below are all your purchase requests that have been approved by your Reporting Manager. 
        Please upload or update the final supplier quote to move each request into the finance verification cycle.
      </p>

      {isLoading ? (
        <div style={{ textAlign: 'center', padding: '40px', fontSize: '16px', color: '#64748b' }}>
          Loading purchase requests...
        </div>
      ) : prs.length === 0 ? (
        <div className={styles.card} style={{ padding: '40px', color: '#64748b', fontSize: '15px' }}>
          📭 No purchase requests are currently in &quot;Reporting Manager Approved&quot; status.
        </div>
      ) : (
        <div className={styles.tableContainer}>
          <div className={styles.tableHeader}>
            <span style={{ fontSize: '15px', fontWeight: 700 }}>Manager Approved Requests ({prs.length})</span>
          </div>
          <div style={{ overflowX: 'auto', width: '100%' }}>
            <table className={styles.table} style={{ minWidth: '950px' }}>
              <thead>
                <tr>
                  <th>PR Number</th>
                  <th>Material Type</th>
                  <th>Value</th>
                  <th>Created</th>
                  <th>Quote Status</th>
                  <th style={{ textAlign: 'center' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {prs.map(pr => {
                  const quoteAttached = pr.attachments && pr.attachments.length > 0;
                  const quoteFile = quoteAttached && pr.attachments ? pr.attachments[0] : null;
                  const isUploading = uploadingState[pr.id] || false;

                  return (
                    <tr key={pr.id}>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>{pr.prNumber}</td>
                      <td>{pr.materialType}</td>
                      <td style={{ fontWeight: 600 }}>{pr.currency} {Number(pr.totalValue).toLocaleString()}</td>
                      <td>{pr.created}</td>
                      <td>
                        {loadingAttachments[pr.id] ? (
                          <span style={{ fontSize: '12px', color: '#64748b' }}>Checking...</span>
                        ) : quoteAttached && quoteFile ? (
                          <div style={{ display: 'flex', flexDirection: 'column' }}>
                            <span style={{ display: 'flex', alignItems: 'center', gap: '4px', color: '#15803d', fontWeight: 600, fontSize: '13px' }}>
                              ✅ Quote Attached
                            </span>
                            {pr.quoteAmount !== undefined && pr.quoteAmount !== null && (
                              <span style={{ fontSize: '11px', color: '#16a34a', fontWeight: 500, marginTop: '2px' }}>
                                Amount: {pr.currency} {Number(pr.quoteAmount).toLocaleString()}
                              </span>
                            )}
                          </div>
                        ) : (
                          <span style={{ color: '#b91c1c', fontWeight: 600, fontSize: '13px' }}>
                            ❌ Quote Missing
                          </span>
                        )}
                      </td>
                      <td>
                        <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', alignItems: 'center' }}>
                          <button 
                            className={styles.actionLink}
                            onClick={() => setSelectedPR(pr)}
                            style={{ marginRight: '10px' }}
                          >
                            👁️ View PR
                          </button>

                          {loadingAttachments[pr.id] ? (
                            <span style={{ fontSize: '12px', color: '#64748b' }}>Loading...</span>
                          ) : quoteAttached && quoteFile ? (
                            <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                              <button
                                className={styles.primaryButton}
                                style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#0f172a' }}
                                onClick={() => window.open(getAbsoluteAttachmentUrl(quoteFile.ServerRelativeUrl), '_blank')}
                              >
                                Open File
                              </button>
                              
                              <button 
                                className={styles.primaryButton} 
                                style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#f59e0b', border: 'none', cursor: 'pointer', margin: 0 }}
                                disabled={isUploading}
                                onClick={() => {
                                  setUploadModalPR(pr);
                                  setUploadModalFile(null);
                                  setUploadModalAmount(pr.quoteAmount ? String(pr.quoteAmount) : '');
                                  setUploadModalIsReplace(true);
                                  setUploadModalOldFileName(quoteFile.FileName);
                                  setUploadModalError(null);
                                  setShowUploadModal(true);
                                }}
                              >
                                Replace
                              </button>

                              <button
                                className={styles.primaryButton}
                                style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#ef4444' }}
                                disabled={isUploading}
                                onClick={() => handleDeleteAttachment(pr.id, quoteFile.FileName).catch(console.error)}
                              >
                                Delete
                              </button>
                            </div>
                          ) : (
                            <button 
                              className={styles.primaryButton} 
                              style={{ padding: '6px 16px', fontSize: '12px', backgroundColor: '#2563eb', border: 'none', cursor: 'pointer', margin: 0 }} 
                              disabled={isUploading}
                              onClick={() => {
                                setUploadModalPR(pr);
                                setUploadModalFile(null);
                                setUploadModalAmount(pr.quoteAmount ? String(pr.quoteAmount) : '');
                                setUploadModalIsReplace(false);
                                setUploadModalOldFileName('');
                                setUploadModalError(null);
                                setShowUploadModal(true);
                              }}
                            >
                              {isUploading ? 'Uploading...' : '📤 Upload Quote'}
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* PR Detail Modal */}
      {selectedPR && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          width: '100%',
          height: '100%',
          backgroundColor: 'rgba(15, 23, 42, 0.6)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 9999,
          backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '600px',
            maxWidth: '95%',
            padding: '24px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            position: 'relative',
            maxHeight: '90vh',
            overflowY: 'auto',
            textAlign: 'left'
          }}>
            <button 
              onClick={() => setSelectedPR(null)}
              style={{
                position: 'absolute',
                top: '16px',
                right: '16px',
                background: 'none',
                border: 'none',
                fontSize: '24px',
                cursor: 'pointer',
                color: '#64748b'
              }}
            >
              &times;
            </button>
            <h2 style={{ fontSize: '1.4rem', fontWeight: 800, color: '#0f172a', marginBottom: '4px', borderBottom: '2.5px solid #2563eb', paddingBottom: '8px' }}>
              🔍 Purchase Request: {selectedPR.prNumber}
            </h2>
            
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, 1fr)', gap: '16px', backgroundColor: '#f8fafc', padding: '16px', borderRadius: '10px', marginTop: '16px', border: '1px solid #e2e8f0' }}>
              <div>
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Material Type</span>
                <span style={{ fontSize: '14px', fontWeight: 700, color: '#1e293b' }}>{selectedPR.materialType}</span>
              </div>
              <div>
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Total Spend</span>
                <span style={{ fontSize: '14px', fontWeight: 700, color: '#1e293b' }}>{selectedPR.currency} {Number(selectedPR.totalValue).toLocaleString()}</span>
              </div>
              <div>
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Department</span>
                <span style={{ fontSize: '14px', color: '#334155' }}>{selectedPR.department} ({selectedPR.division})</span>
              </div>
              <div>
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Requested Date</span>
                <span style={{ fontSize: '14px', color: '#334155' }}>{selectedPR.requestedDate || selectedPR.created}</span>
              </div>
              <div>
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Required By</span>
                <span style={{ fontSize: '14px', color: '#334155' }}>{selectedPR.requiredBy || 'N/A'}</span>
              </div>
              {selectedPR.quoteAmount !== undefined && selectedPR.quoteAmount !== null && (
                <div>
                  <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', textTransform: 'uppercase', display: 'block', marginBottom: '2px' }}>Quote Amount</span>
                  <span style={{ fontSize: '14px', fontWeight: 700, color: '#16a34a' }}>{selectedPR.currency} {Number(selectedPR.quoteAmount).toLocaleString()}</span>
                </div>
              )}
            </div>

            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: '#0f172a', marginTop: '20px', marginBottom: '6px' }}>
              Purpose / Business Justification
            </h3>
            <div style={{ backgroundColor: '#f8fafc', padding: '12px 16px', borderRadius: '8px', border: '1px solid #e2e8f0', fontSize: '13px', color: '#475569', lineHeight: '1.5', whiteSpace: 'pre-wrap' }}>
              {selectedPR.purpose || 'No justification provided.'}
            </div>

            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: '#0f172a', marginTop: '20px', marginBottom: '8px' }}>
              Quote Attachment Actions
            </h3>
            <div style={{ backgroundColor: '#f8fafc', padding: '16px', borderRadius: '8px', border: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
              {selectedPR.attachments && selectedPR.attachments.length > 0 ? (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <span style={{ fontSize: '13px', fontWeight: 600, color: '#15803d' }}>
                    📎 {selectedPR.attachments[0].FileName}
                  </span>
                  <span style={{ fontSize: '11px', color: '#64748b' }}>Quote successfully uploaded to this request</span>
                </div>
              ) : (
                <span style={{ fontSize: '13px', color: '#b91c1c', fontWeight: 600 }}>
                  ⚠️ No supplier quote uploaded yet.
                </span>
              )}

              <div>
                {selectedPR.attachments && selectedPR.attachments.length > 0 ? (
                  <div style={{ display: 'flex', gap: '8px' }}>
                    <button
                      className={styles.primaryButton}
                      style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#0f172a' }}
                      onClick={() => window.open(getAbsoluteAttachmentUrl(selectedPR.attachments![0].ServerRelativeUrl), '_blank')}
                    >
                      Open
                    </button>
                    <button 
                      className={styles.primaryButton} 
                      style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#f59e0b', border: 'none', cursor: 'pointer', margin: 0 }}
                      onClick={() => {
                        setUploadModalPR(selectedPR);
                        setUploadModalFile(null);
                        setUploadModalAmount(selectedPR.quoteAmount ? String(selectedPR.quoteAmount) : '');
                        setUploadModalIsReplace(true);
                        setUploadModalOldFileName(selectedPR.attachments![0].FileName);
                        setUploadModalError(null);
                        setShowUploadModal(true);
                      }}
                    >
                      Replace
                    </button>
                  </div>
                ) : (
                  <button 
                    className={styles.primaryButton} 
                    style={{ padding: '8px 16px', fontSize: '13px', backgroundColor: '#2563eb', border: 'none', cursor: 'pointer', margin: 0 }}
                    onClick={() => {
                      setUploadModalPR(selectedPR);
                      setUploadModalFile(null);
                      setUploadModalAmount(selectedPR.quoteAmount ? String(selectedPR.quoteAmount) : '');
                      setUploadModalIsReplace(false);
                      setUploadModalOldFileName('');
                      setUploadModalError(null);
                      setShowUploadModal(true);
                    }}
                  >
                    📤 Upload Quote
                  </button>
                )}
              </div>
            </div>

            <button 
              className={styles.primaryButton}
              onClick={() => setSelectedPR(null)}
              style={{ width: '100%', marginTop: '24px', backgroundColor: '#64748b' }}
            >
              Close Details
            </button>
          </div>
        </div>
      )}

      {/* Quote Upload/Replace Modal */}
      {showUploadModal && uploadModalPR && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          width: '100%',
          height: '100%',
          backgroundColor: 'rgba(15, 23, 42, 0.6)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 10000,
          backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '450px',
            maxWidth: '95%',
            padding: '24px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            position: 'relative',
            maxHeight: '90vh',
            overflowY: 'auto',
            textAlign: 'left'
          }}>
            <button 
              onClick={() => setShowUploadModal(false)}
              style={{
                position: 'absolute',
                top: '16px',
                right: '16px',
                background: 'none',
                border: 'none',
                fontSize: '24px',
                cursor: 'pointer',
                color: '#64748b'
              }}
            >
              &times;
            </button>
            <h2 style={{ fontSize: '1.25rem', fontWeight: 800, color: '#0f172a', marginBottom: '16px', borderBottom: '2.5px solid #2563eb', paddingBottom: '8px' }}>
              {uploadModalIsReplace ? '🔄 Replace Supplier Quote' : '📤 Upload Supplier Quote'}
            </h2>
            <div style={{ fontSize: '13px', color: '#64748b', marginBottom: '16px' }}>
              PR Number: <strong>{uploadModalPR.prNumber}</strong>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                  Quote File *
                </label>
                <input 
                  type="file" 
                  className={styles.input}
                  style={{ width: '100%', boxSizing: 'border-box' }}
                  onChange={(e) => setUploadModalFile(e.target.files && e.target.files.length > 0 ? e.target.files[0] : null)}
                />
                {uploadModalIsReplace && uploadModalOldFileName && (
                  <span style={{ fontSize: '11px', color: '#64748b', marginTop: '4px', display: 'block' }}>
                    Replacing existing file: {uploadModalOldFileName}
                  </span>
                )}
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, color: '#334155', marginBottom: '6px' }}>
                  Quote Amount ({uploadModalPR.currency || 'INR'}) *
                </label>
                <input 
                  type="text" 
                  className={styles.input}
                  style={{ width: '100%', boxSizing: 'border-box', marginBottom: 0 }}
                  value={uploadModalAmount}
                  onChange={(e) => {
                    const val = e.target.value;
                    if (val === '' || /^[0-9]*\.?[0-9]*$/.test(val)) {
                      setUploadModalAmount(val);
                    }
                  }}
                  placeholder="Enter final quote amount"
                />
              </div>

              {uploadModalError && (
                <div style={{ color: '#ef4444', fontSize: '13px', fontWeight: 500, marginTop: '4px' }}>
                  ⚠️ {uploadModalError}
                </div>
              )}

              <div style={{ display: 'flex', gap: '12px', marginTop: '8px' }}>
                <button
                  className={styles.primaryButton}
                  style={{ flex: 1, backgroundColor: '#2563eb', borderColor: '#2563eb' }}
                  disabled={uploadingState[uploadModalPR.id]}
                  onClick={() => { handleUploadModalSubmit().catch(console.error); }}
                >
                  {uploadingState[uploadModalPR.id] ? 'Uploading...' : 'Submit Quote'}
                </button>
                <button
                  className={styles.primaryButton}
                  style={{ flex: 1, backgroundColor: '#64748b', borderColor: '#64748b' }}
                  onClick={() => setShowUploadModal(false)}
                >
                  Cancel
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
