import * as React from 'react';
import styles from '../wireframe.module.scss';
import { IUserInfo } from '../../services/AuthService';
import { SPService } from '../../services/SPService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { UserRole } from '../../services/RoleHelper';

export interface IClosePurchaseModuleProps {
  user: IUserInfo;
  context: WebPartContext;
}

interface IPRDetails {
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
  requiredBy?: string;
}

export const ClosePurchaseModule: React.FC<IClosePurchaseModuleProps> = ({ user, context }) => {
  const [prs, setPrs] = React.useState<IPRDetails[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [selectedPR, setSelectedPR] = React.useState<IPRDetails | null>(null);
  const [isUpdating, setIsUpdating] = React.useState<{ [id: string]: boolean }>({});
  
  // Detail overlay states
  const [prTransactions, setPrTransactions] = React.useState<any[]>([]);
  const [isLoadingTransactions, setIsLoadingTransactions] = React.useState<boolean>(false);
  const [attachments, setAttachments] = React.useState<Array<{ FileName: string; ServerRelativeUrl: string }>>([]);
  const [isLoadingAttachments, setIsLoadingAttachments] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [isSubmittingComment, setIsSubmittingComment] = React.useState<boolean>(false);
  const [prConversations, setPrConversations] = React.useState<any[]>([]);
  const [isLoadingConversations, setIsLoadingConversations] = React.useState<boolean>(false);

  const spService = React.useMemo(() => new SPService(context), [context]);

  const loadData = React.useCallback(async (): Promise<void> => {
    setIsLoading(true);
    try {
      const allPrs = await spService.getPurchaseRequests();
      // Filter by status: "Purchase initiated" (case-insensitive)
      const initiatedPrs = allPrs.filter(p => p.status && p.status.toLowerCase() === 'purchase initiated') as IPRDetails[];
      setPrs(initiatedPrs);
    } catch (error) {
      console.error("Failed to load purchase requests for closing:", error);
    } finally {
      setIsLoading(false);
    }
  }, [spService]);

  React.useEffect(() => {
    loadData().catch(console.error);
  }, [loadData]);

  const handleOpenPRDetail = async (pr: IPRDetails): Promise<void> => {
    setSelectedPR(pr);
    setIsLoadingTransactions(true);
    setIsLoadingAttachments(true);
    setIsLoadingConversations(true);
    setAttachments([]);
    setPrTransactions([]);
    setPrConversations([]);
    
    try {
      const [txs, files, convs] = await Promise.all([
        spService.getPurchaseTransactions(Number(pr.id), pr.prNumber || '', pr.materialType),
        spService.getPurchaseRequestAttachments(Number(pr.id)),
        spService.getPRConversations(Number(pr.id))
      ]);
      setPrTransactions(txs);
      setAttachments(files);
      setPrConversations(convs);
    } catch (e) {
      console.error("Failed to load PR details overlay:", e);
    } finally {
      setIsLoadingTransactions(false);
      setIsLoadingAttachments(false);
      setIsLoadingConversations(false);
    }
  };

  const handleAddComment = async (): Promise<void> => {
    if (!newComment.trim() || !selectedPR) return;
    setIsSubmittingComment(true);
    try {
      await spService.addPRConversationComment(Number(selectedPR.id), newComment.trim());
      await spService.logUserAction(`Added comment to PR ID: ${selectedPR.id}`);
      setNewComment('');
      
      // Refresh conversations
      const convs = await spService.getPRConversations(Number(selectedPR.id));
      setPrConversations(convs);
    } catch (err) {
      console.error("Error saving comment:", err);
      alert("Failed to save comment: " + (err as Error).message);
    } finally {
      setIsSubmittingComment(false);
    }
  };

  const handleClosePurchase = async (prId: string, prNumber: string): Promise<void> => {
    if (!confirm(`Are you sure you want to close Purchase Request ${prNumber}?`)) {
      return;
    }

    setIsUpdating(prev => ({ ...prev, [prId]: true }));
    try {
      await spService.updatePurchaseRequestStatus(Number(prId), 'Closed');
      await spService.logUserAction(`Closed Purchase Request: ${prNumber}`);
      alert(`Purchase Request ${prNumber} has been closed successfully.`);
      
      // Reload PR list data immediately
      await loadData();
      
      // Close details if open
      if (selectedPR && selectedPR.id === prId) {
        setSelectedPR(null);
      }
    } catch (e) {
      alert(`Failed to close purchase request: ${(e as Error).message}`);
    } finally {
      setIsUpdating(prev => ({ ...prev, [prId]: false }));
    }
  };

  const getAbsoluteAttachmentUrl = (relativeUrl: string): string => {
    if (!relativeUrl) return '';
    const host = window.location.protocol + '//' + window.location.host;
    if (relativeUrl.indexOf('http') === 0) return relativeUrl;
    return `${host}${relativeUrl}`;
  };

  const getStatusBadgeClass = (status: string): string => {
    const s = (status || '').toLowerCase();
    if (s === 'completed' || s === 'closed') return `${styles.badge} ${styles.badgeOpen}`;
    if (s.indexOf('rejected') !== -1) return `${styles.badge} ${styles.badgeHigh}`;
    return `${styles.badge} ${styles.badgeInProgress}`;
  };

  return (
    <div>
      <div className={styles.pageHeader}>
        <h1 style={{ margin: 0 }}>🔒 Close Purchase</h1>
        <button className={styles.primaryButton} onClick={() => loadData().catch(console.error)}>
          🔄 Refresh
        </button>
      </div>

      <p style={{ color: '#475569', fontSize: '14px', marginBottom: '24px', lineHeight: '1.5' }}>
        Below are all purchase requests currently in &quot;Purchase Initiated&quot; status. 
        After verifying the delivery or fulfillment, you can close these purchase requests to finalize their status history.
      </p>

      {isLoading ? (
        <div style={{ textAlign: 'center', padding: '40px', fontSize: '16px', color: '#64748b' }}>
          Loading purchase requests...
        </div>
      ) : prs.length === 0 ? (
        <div className={styles.card} style={{ padding: '40px', color: '#64748b', fontSize: '15px' }}>
          📭 No purchase requests are currently in &quot;Purchase Initiated&quot; status.
        </div>
      ) : (
        <div className={styles.tableContainer}>
          <div className={styles.tableHeader}>
            <span style={{ fontSize: '15px', fontWeight: 700 }}>Initiated Purchase Requests ({prs.length})</span>
          </div>
          <div style={{ overflowX: 'auto', width: '100%' }}>
            <table className={styles.table} style={{ minWidth: '950px' }}>
              <thead>
                <tr>
                  <th>PR Number</th>
                  <th>Material Type</th>
                  <th>Value</th>
                  <th>Created</th>
                  <th>Status</th>
                  <th style={{ textAlign: 'center' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {prs.map(pr => {
                  const updating = isUpdating[pr.id] || false;

                  return (
                    <tr key={pr.id}>
                      <td style={{ fontWeight: 600, color: '#0f172a' }}>{pr.prNumber}</td>
                      <td>{pr.materialType}</td>
                      <td style={{ fontWeight: 600 }}>{pr.currency} {Number(pr.totalValue).toLocaleString()}</td>
                      <td>{pr.created}</td>
                      <td>
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', color: '#2563eb', fontWeight: 600, fontSize: '13px' }}>
                          🔵 {pr.status}
                        </span>
                      </td>
                      <td>
                        <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', alignItems: 'center' }}>
                          <button 
                            className={styles.actionLink}
                            onClick={() => handleOpenPRDetail(pr).catch(console.error)}
                            style={{ marginRight: '10px' }}
                          >
                            👁️ View PR
                          </button>

                          <button
                            className={styles.primaryButton}
                            style={{ padding: '6px 16px', fontSize: '12px', backgroundColor: '#ef4444' }}
                            disabled={updating}
                            onClick={() => handleClosePurchase(pr.id, pr.prNumber).catch(console.error)}
                          >
                            {updating ? 'Closing...' : '🔒 Close Purchase'}
                          </button>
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

      {/* High-Fidelity detailed information Modal Overlay */}
      {selectedPR && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          backgroundColor: 'rgba(15, 23, 42, 0.6)',
          backdropFilter: 'blur(8px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 9999,
          padding: '20px'
        }}>
          <div style={{
            backgroundColor: '#ffffff',
            borderRadius: '16px',
            width: '100%',
            maxWidth: '750px',
            boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)',
            overflow: 'hidden',
            display: 'flex',
            flexDirection: 'column',
            maxHeight: '90vh'
          }}>
            {/* Modal Header */}
            <div style={{
              padding: '20px 24px',
              borderBottom: '1px solid #e2e8f0',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              background: '#f8fafc'
            }}>
              <div>
                <span style={{ fontSize: '12px', fontWeight: 600, color: '#2563eb', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Purchase Request Details</span>
                <h2 style={{ margin: '4px 0 0 0', fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
                  {selectedPR.prNumber || `PR-${selectedPR.id}`}
                </h2>
              </div>
              <button
                onClick={() => setSelectedPR(null)}
                style={{
                  border: 'none',
                  background: 'transparent',
                  fontSize: '20px',
                  fontWeight: 600,
                  color: '#64748b',
                  cursor: 'pointer',
                  padding: '4px 8px',
                  borderRadius: '4px',
                  transition: 'background-color 0.2s'
                }}
              >
                ✕
              </button>
            </div>

            {/* Modal Body */}
            <div style={{ padding: '24px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '24px' }}>
              
              {/* Properties Grid */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '20px' }}>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Material Type</span>
                  <span style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b', marginTop: '4px' }}>{selectedPR.materialType}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Total Value</span>
                  <span style={{ fontSize: '14px', fontWeight: 600, color: '#1e293b', marginTop: '4px' }}>{selectedPR.currency} {Number(selectedPR.totalValue || 0).toLocaleString()}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Business Unit</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.businessUnit}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Department / Division</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.department} ({selectedPR.division})</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Required By</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.requiredBy || 'N/A'}</span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Status</span>
                  <span style={{ marginTop: '4px', display: 'inline-block' }}>
                    <span className={getStatusBadgeClass(selectedPR.status)}>{selectedPR.status}</span>
                  </span>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column' }}>
                  <span style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Requester</span>
                  <span style={{ fontSize: '14px', color: '#334155', marginTop: '4px' }}>{selectedPR.authorEmail || 'N/A'}</span>
                </div>
              </div>

              {/* Purpose/Justification */}
              <div style={{ backgroundColor: '#f8fafc', padding: '16px', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                <h4 style={{ margin: '0 0 8px 0', fontSize: '13px', fontWeight: 600, color: '#475569' }}>Justification Purpose</h4>
                <p style={{ margin: 0, fontSize: '14px', color: '#334155', lineHeight: '1.5' }}>
                  {selectedPR.purpose || 'No description provided.'}
                </p>
              </div>

              {/* Attachments Section */}
              <div>
                <h4 style={{ margin: '0 0 10px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '6px' }}>
                  📎 Quotes & Documentation
                </h4>
                {isLoadingAttachments ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading attachments...</div>
                ) : attachments.length === 0 ? (
                  <div style={{ color: '#64748b', fontSize: '13px', fontStyle: 'italic', padding: '10px', backgroundColor: '#f8fafc', borderRadius: '6px' }}>No quotes uploaded for this PR.</div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                    {attachments.map(att => (
                      <div key={att.FileName} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '10px 14px', backgroundColor: '#f1f5f9', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                        <span style={{ fontSize: '13px', fontWeight: 500, color: '#334155' }}>{att.FileName}</span>
                        <button
                          className={styles.primaryButton}
                          style={{ padding: '4px 10px', fontSize: '11px', border: 'none', borderRadius: '4px', cursor: 'pointer' }}
                          onClick={() => window.open(getAbsoluteAttachmentUrl(att.ServerRelativeUrl), '_blank')}
                        >
                          View File ↗
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Dynamic Approval Timeline */}
              <div>
                <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a' }}>Approval Timeline & Status Logs</h4>
                {isLoadingTransactions ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading status timeline...</div>
                ) : (
                  (() => {
                    const filteredTx = prTransactions.filter(function(tx) { return tx.Status; });
                    const txs: any[] = [...filteredTx];
                    const hasStatus = (statusName: string): boolean => {
                      const lowerName = statusName.toLowerCase();
                      for (let i = 0; i < txs.length; i++) {
                        const s = ((txs[i] as any).Status || '').toLowerCase();
                        if (s === lowerName || 
                           (lowerName === 'quote generated' && s === 'quote uploaded') ||
                           (lowerName === 'closed' && s === 'completed') ||
                           (lowerName === 'request submitted' && s === 'submitted')) {
                             return true;
                        }
                      }
                      return false;
                    };

                    const currentStatus = (selectedPR.status || (selectedPR as any).Status || '').toLowerCase();

                    if (txs.length === 0) {
                      txs.push({
                        Id: 'virtual-sub',
                        Status: 'Request submitted',
                        Created: selectedPR.created,
                        Author: { Title: selectedPR.authorEmail ? selectedPR.authorEmail.split('@')[0] : 'Requester' }
                      });
                    }

                    if (currentStatus === 'quote generated' || currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('quote generated')) {
                        let subTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('sub') !== -1) {
                            subTx = txs[i];
                            break;
                          }
                        }
                        const baseDate = subTx ? new Date((subTx as any).Created || (subTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const quoteDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-quote-gen',
                          Status: 'Quote Generated',
                          Created: quoteDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'purchase initiated' || currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('purchase initiated')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('quote') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const initDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 10 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-purchase-init',
                          Status: 'Purchase initiated',
                          Created: initDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus === 'closed' || currentStatus === 'completed') {
                      if (!hasStatus('closed')) {
                        let baseTx: any = null;
                        for (let i = 0; i < txs.length; i++) {
                          if (((txs[i] as any).Status || '').toLowerCase().indexOf('initiated') !== -1) {
                            baseTx = txs[i];
                            break;
                          }
                        }
                        if (!baseTx) baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const closeDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 15 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-closed',
                          Status: 'Closed',
                          Created: closeDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    if (currentStatus.indexOf('rejected') !== -1) {
                      if (!hasStatus('rejected')) {
                        const baseTx = txs[txs.length - 1];
                        const baseDate = baseTx ? new Date((baseTx as any).Created || (baseTx as any).created) : new Date(selectedPR.created || Date.now());
                        const uDate = (selectedPR as any).updated || (selectedPR as any).Updated;
                        const rejectDate = (uDate && uDate !== 'N/A' && !isNaN(Date.parse(uDate))) ? uDate : new Date(baseDate.getTime() + 5 * 60000).toISOString();
                        txs.push({
                          Id: 'virtual-rejected',
                          Status: selectedPR.status || (selectedPR as any).Status || 'Rejected',
                          Created: rejectDate,
                          Author: { Title: 'System' }
                        });
                      }
                    }

                    txs.sort(function(a: any, b: any) { return new Date(a.Created || a.created).getTime() - new Date(b.Created || b.created).getTime(); });
                    const displayTxList = txs;

                    return (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0', width: '100%' }}>
                        {displayTxList.map((tx: any, idx, arr) => {
                          const isRejected = tx.Status && tx.Status.toLowerCase().indexOf('rejected') !== -1;
                          const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                          const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';

                          const dotColor = isRejected ? '#ef4444' : '#0078d4';
                          const glowColor = isRejected ? 'rgba(239,68,68,0.15)' : 'rgba(0,120,212,0.15)';
                          const nextIsRejected = arr[idx + 1]?.Status && arr[idx + 1].Status.toLowerCase().indexOf('rejected') !== -1;

                          return (
                            <div key={tx.Id || idx} style={{ display: 'flex', alignItems: 'flex-start', gap: '16px', position: 'relative', width: '100%' }}>
                              {idx < arr.length - 1 && (
                                <div style={{
                                  position: 'absolute',
                                  left: '9px',
                                  top: '22px',
                                  width: '2px',
                                  bottom: 0,
                                  backgroundColor: nextIsRejected ? '#ef4444' : '#0078d4'
                                }} />
                              )}
                              <div style={{
                                width: '20px',
                                height: '20px',
                                borderRadius: '50%',
                                backgroundColor: dotColor,
                                flexShrink: 0,
                                marginTop: '2px',
                                boxShadow: `0 0 0 3px ${glowColor}`
                              }} />
                              <div style={{ paddingBottom: '28px', textAlign: 'left' }}>
                                <div style={{ fontWeight: 600, color: isRejected ? '#ef4444' : '#1a1a1a', fontSize: '14px' }}>{tx.Status}</div>
                                <div style={{ fontSize: '12px', color: '#666', marginTop: '2px' }}>
                                  {dateStr}
                                </div>
                                {(user.role === UserRole.SuperAdmin || user.role === UserRole.PurchaseAdmin) && tx.ApproverComments && (
                                  <div style={{ fontSize: '12px', color: '#64748b', marginTop: '4px', fontStyle: 'italic' }}>
                                    {tx.ApproverComments}
                                  </div>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    );
                  })()
                )}
              </div>

              {/* Conversations comments section */}
              <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: '20px' }}>
                <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', fontWeight: 600, color: '#0f172a' }}>Conversations</h4>
                {isLoadingConversations ? (
                  <div style={{ color: '#64748b', fontSize: '13px' }}>Loading conversations...</div>
                ) : prConversations.length === 0 ? (
                  <div style={{ color: '#64748b', fontSize: '13px', fontStyle: 'italic', padding: '10px', backgroundColor: '#f8fafc', borderRadius: '6px' }}>No comments recorded for this request.</div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '12px', width: '100%', boxSizing: 'border-box' }}>
                    {prConversations.map((tx, idx) => {
                      const dateVal = new Date(tx.Created || tx.created || selectedPR.created);
                      const dateStr = dateVal.getTime() > 0 ? dateVal.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
                      const commenter = tx.Author?.Title || tx.Author || 'System';

                      return (
                        <div
                          key={tx.Id || idx}
                          style={{
                            backgroundColor: '#f8fafc',
                            border: '1px solid #e2e8f0',
                            borderRadius: '8px',
                            padding: '12px 16px',
                            display: 'flex',
                            flexDirection: 'column',
                            gap: '6px',
                            width: '100%',
                            boxSizing: 'border-box'
                          }}
                        >
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                            <span style={{ fontWeight: 600, fontSize: '13px', color: '#2563eb' }}>{commenter}</span>
                            <span style={{ fontSize: '11px', color: '#64748b' }}>{dateStr}</span>
                          </div>
                          <div style={{ fontSize: '13px', color: '#334155', lineHeight: '1.5', whiteSpace: 'pre-wrap' }}>
                            {tx.ApproverComments}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {/* Comment Input Tab/Box */}
                <div style={{ marginTop: '20px', paddingTop: '16px', borderTop: '1px solid #f1f5f9', width: '100%' }}>
                  <h5 style={{ margin: '0 0 10px 0', color: '#475569', fontSize: '13px', fontWeight: 600 }}>
                    Add a Message
                  </h5>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', width: '100%' }}>
                    <textarea
                      placeholder="Type your message here..."
                      rows={3}
                      style={{
                        width: '100%',
                        boxSizing: 'border-box',
                        borderRadius: '6px',
                        border: '1.5px solid #cbd5e1',
                        padding: '10px',
                        fontSize: '13px',
                        fontFamily: 'inherit',
                        resize: 'vertical',
                        outline: 'none',
                        transition: 'border-color 0.2s',
                        minHeight: '60px'
                      }}
                      value={newComment}
                      onChange={(e) => setNewComment(e.target.value)}
                    />
                    <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                      <button
                        className={styles.primaryButton}
                        onClick={handleAddComment}
                        disabled={isSubmittingComment || !newComment.trim()}
                        style={{
                          padding: '6px 16px',
                          fontSize: '13px',
                          fontWeight: 600,
                          backgroundColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                          borderColor: newComment.trim() ? '#2563eb' : '#94a3b8',
                          color: '#fff',
                          cursor: newComment.trim() ? 'pointer' : 'not-allowed',
                          transition: 'all 0.2s'
                        }}
                      >
                        {isSubmittingComment ? 'Sending...' : 'Send Message 💬'}
                      </button>
                    </div>
                  </div>
                </div>
              </div>

            </div>

            {/* Modal Footer */}
            <div style={{
              padding: '16px 24px',
              borderTop: '1px solid #e2e8f0',
              display: 'flex',
              justifyContent: 'flex-end',
              gap: '12px',
              background: '#f8fafc'
            }}>
              <button
                className={styles.primaryButton}
                style={{ backgroundColor: '#ef4444' }}
                disabled={isUpdating[selectedPR.id] || false}
                onClick={() => handleClosePurchase(selectedPR.id, selectedPR.prNumber).catch(console.error)}
              >
                {isUpdating[selectedPR.id] ? 'Closing...' : '🔒 Close Purchase'}
              </button>
              <button
                className={styles.primaryButton}
                onClick={() => setSelectedPR(null)}
                style={{ backgroundColor: '#64748b', cursor: 'pointer' }}
              >
                Close View
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
