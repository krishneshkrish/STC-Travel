export type ExpenseCategoryKey = 'travel' | 'local' | 'accommodation' | 'perdiem' | 'other';

export interface IExpenseItem {
  id: string;
  category: string;
  categoryKey: ExpenseCategoryKey;
  details: string;
  title?: string;
  amount: number;
  date?: string;
  mappedBillFileName?: string;
  meta?: Record<string, any>;
}

export interface IExpensePayload {
  id?: number | string;
  itemIds?: number[];
  spListTitle?: string;
  claimReference: string;
  travelNumber?: string;
  requesterEmail?: string;
  requestedBy?: string;
  totalAmount?: number;
  submissionDate: string;
  status: string; // 'Pending Travel Approval' | 'Travel Approved' | 'Finance Approved' | 'Rejected'
  claimant: {
    name: string;
    email: string;
    department?: string;
  };
  linkedTravel: {
    travelId: string;
    travelReference: string;
    destination: string;
    purpose: string;
    currency: string;
  };
  expenseType?: string;
  expenseDate?: string;
  fromLocation?: string;
  toLocation?: string;
  modeOfTransport?: string;
  checkInDate?: string;
  checkOutDate?: string;
  expenses: IExpenseItem[];
  financials: {
    totalClaim: number;
    advanceDeducted: number;
    netPayable: number;
    currency: string;
  };
  attachments: Array<{
    name: string;
    size: number;
    type: string;
    serverRelativeUrl?: string;
    url?: string;
    dataUrl?: string;
    file?: File | Blob;
    base64?: string;
    content?: string;
  }>;
  raisedMode?: string;
  onBehalfEmployee?: string;
  groupEmployees?: string;
  auditTrail?: string;
  travelApproval?: {
    approvedBy: string;
    approvedAt: string;
    remarks?: string;
  };
  financeApproval?: {
    approvedBy: string;
    approvedAt: string;
    remarks?: string;
  };
  reportingManagerApproval?: {
    approvedBy: string;
    approvedAt: string;
    remarks?: string;
  };
  purchaseAdminApproval?: {
    approvedBy: string;
    approvedAt: string;
    remarks?: string;
  };
  settlementStatus?: string;
  settlementDetails?: {
    settledBy: string;
    settledAt: string;
    reference?: string;
    remarks?: string;
  };
  rejection?: {
    rejectedBy: string;
    rejectedAt: string;
    reason?: string;
    stage: 'Travel' | 'Finance' | 'ReportingManager' | 'PurchaseAdmin';
  };
}

export class ExpenseService {
  private static readonly REGISTRY_KEY = 'nest_all_expense_claims';
  private static readonly IDB_NAME = 'NeSTExpenseAttachmentsDB';
  private static readonly IDB_STORE = 'bills';

  private static openAttachmentDb(): Promise<IDBDatabase | null> {
    return new Promise(resolve => {
      try {
        if (typeof window === 'undefined' || !window.indexedDB) {
          resolve(null);
          return;
        }
        const req = window.indexedDB.open(this.IDB_NAME, 1);
        req.onupgradeneeded = () => {
          const db = req.result;
          if (!db.objectStoreNames.contains(this.IDB_STORE)) {
            db.createObjectStore(this.IDB_STORE);
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });
  }

  public static async saveAttachmentData(
    claimReference: string,
    fileName: string,
    dataUrl: string,
    travelReference?: string
  ): Promise<void> {
    if (!dataUrl || !fileName) return;
    try {
      const db = await this.openAttachmentDb();
      if (!db) return;
      const tx = db.transaction(this.IDB_STORE, 'readwrite');
      const store = tx.objectStore(this.IDB_STORE);
      if (claimReference) {
        store.put(dataUrl, `${claimReference}::${fileName}`);
      }
      if (travelReference && travelReference !== 'N/A') {
        store.put(dataUrl, `${travelReference}::${fileName}`);
      }
      store.put(dataUrl, `name::${fileName}`);
    } catch {
      // ignore IndexedDB failures
    }
  }

  public static async getAttachmentData(
    claimReference?: string,
    fileName?: string,
    travelReference?: string
  ): Promise<string | null> {
    if (!fileName) return null;
    try {
      const db = await this.openAttachmentDb();
      if (!db) return null;
      const keys: string[] = [];
      if (claimReference) keys.push(`${claimReference}::${fileName}`);
      if (travelReference && travelReference !== 'N/A') keys.push(`${travelReference}::${fileName}`);
      keys.push(`name::${fileName}`);

      for (let i = 0; i < keys.length; i++) {
        const val = await new Promise<string | null>(resolve => {
          try {
            const tx = db.transaction(this.IDB_STORE, 'readonly');
            const store = tx.objectStore(this.IDB_STORE);
            const req = store.get(keys[i]);
            req.onsuccess = () => resolve(typeof req.result === 'string' ? req.result : null);
            req.onerror = () => resolve(null);
          } catch {
            resolve(null);
          }
        });
        if (val) return val;
      }
    } catch {
      // ignore
    }
    return null;
  }

  public static mergeAttachments(
    primary?: IExpensePayload['attachments'],
    fallback?: IExpensePayload['attachments']
  ): IExpensePayload['attachments'] {
    const p = Array.isArray(primary) ? primary : [];
    const f = Array.isArray(fallback) ? fallback : [];
    if (p.length === 0) return f;
    const merged = p.map((att, idx) => {
      const attLower = String(att.name || '').toLowerCase();
      const match = f.find(x => String(x.name || '').toLowerCase() === attLower) || (f.length === p.length ? f[idx] : undefined);
      if (!match) return att;
      return {
        ...match,
        ...att,
        dataUrl: att.dataUrl || match.dataUrl,
        base64: att.base64 || match.base64,
        content: att.content || match.content,
        serverRelativeUrl: att.serverRelativeUrl || match.serverRelativeUrl,
        url: att.url || match.url,
        file: att.file || match.file
      };
    });
    const seenNames: { [k: string]: boolean } = {};
    merged.forEach(m => {
      const k = String(m.name || '').toLowerCase();
      if (k) seenNames[k] = true;
    });
    f.forEach(extra => {
      const k = String(extra.name || '').toLowerCase();
      if (!k || !seenNames[k]) {
        merged.push(extra);
        if (k) seenNames[k] = true;
      }
    });
    return merged;
  }

  /**
   * Retrieves an expense claim by travelId, travelReference, or claimReference
   */
  public static getExpenseClaim(travelId?: string, travelReference?: string, claimReference?: string): IExpensePayload | null {
    try {
      if (claimReference) {
        const byClaim = localStorage.getItem(`nest_expense_claim_${claimReference}`);
        if (byClaim) {
          return JSON.parse(byClaim) as IExpensePayload;
        }
      }
      if (travelId) {
        const byId = localStorage.getItem(`nest_expense_claim_${travelId}`);
        if (byId) {
          return JSON.parse(byId) as IExpensePayload;
        }
      }
      if (travelReference && travelReference !== 'N/A') {
        const byRef = localStorage.getItem(`nest_expense_claim_${travelReference}`);
        if (byRef) {
          return JSON.parse(byRef) as IExpensePayload;
        }
      }

      // Check in all registered claims
      const all = this.getAllExpenseClaims();
      const found = all.find(c =>
        (claimReference && c.claimReference === claimReference) ||
        (travelId && (c.linkedTravel?.travelId === travelId || String(c.id) === travelId)) ||
        (travelReference && (c.linkedTravel?.travelReference === travelReference || c.claimReference === travelReference))
      );
      if (found) {
        return found;
      }
    } catch (e) {
      console.warn('[ExpenseService] Error parsing expense claim:', e);
    }
    return null;
  }

  private static writeClaimKeys(claimToStore: IExpensePayload): void {
    const json = JSON.stringify(claimToStore);
    if (claimToStore.claimReference) {
      localStorage.setItem(`nest_expense_claim_${claimToStore.claimReference}`, json);
    }
    if (claimToStore.linkedTravel && claimToStore.linkedTravel.travelId) {
      localStorage.setItem(`nest_expense_claim_${claimToStore.linkedTravel.travelId}`, json);
    }
    if (claimToStore.linkedTravel && claimToStore.linkedTravel.travelReference && claimToStore.linkedTravel.travelReference !== 'N/A') {
      localStorage.setItem(`nest_expense_claim_${claimToStore.linkedTravel.travelReference}`, json);
    }
    if (claimToStore.id) {
      localStorage.setItem(`nest_expense_claim_${claimToStore.id}`, json);
    }
  }

  /**
   * Saves an expense claim and updates the global registry
   */
  public static saveExpenseClaim(claim: IExpensePayload): void {
    try {
      const existing = this.getExpenseClaim(
        claim.linkedTravel?.travelId,
        claim.linkedTravel?.travelReference,
        claim.claimReference
      );

      // Preserve attachment bytes / SharePoint URLs when saving partial updates
      const mergedAttachments = this.mergeAttachments(claim.attachments, existing?.attachments);

      // Persist binary dataUrls into IndexedDB asynchronously so large files never get lost
      mergedAttachments.forEach(att => {
        const inlineData = att.dataUrl || att.base64;
        if (inlineData && att.name) {
          this.saveAttachmentData(
            claim.claimReference,
            att.name,
            inlineData,
            claim.linkedTravel?.travelReference
          ).catch(() => { /* ignore */ });
        }
      });

      const serializableAttachments = mergedAttachments.map(att => {
        const copy: any = { ...att };
        delete copy.file;
        return copy;
      });

      const normalizedClaim: IExpensePayload = {
        ...(existing || {}),
        ...claim,
        attachments: serializableAttachments
      };

      const slimClaim: IExpensePayload = {
        ...normalizedClaim,
        attachments: serializableAttachments.map(att => {
          const slimAtt: any = { ...att };
          delete slimAtt.dataUrl;
          delete slimAtt.base64;
          delete slimAtt.content;
          return slimAtt;
        })
      };

      try {
        this.writeClaimKeys(normalizedClaim);
      } catch (quotaErr) {
        console.warn('[ExpenseService] localStorage quota hit for full claim; storing slim metadata (bytes preserved in IndexedDB):', quotaErr);
        this.writeClaimKeys(slimClaim);
      }

      // Update the all-claims registry (match strictly by unique Claim Reference or SharePoint Item ID so multiple claims for one trip never overwrite each other)
      const all = this.getAllExpenseClaims();
      const existingIdx = all.findIndex(c =>
        (normalizedClaim.claimReference && c.claimReference === normalizedClaim.claimReference) ||
        (normalizedClaim.id !== undefined && normalizedClaim.id !== '' && c.id === normalizedClaim.id)
      );

      if (existingIdx >= 0) {
        all[existingIdx] = normalizedClaim;
      } else {
        all.unshift(normalizedClaim);
      }

      try {
        localStorage.setItem(this.REGISTRY_KEY, JSON.stringify(all));
      } catch {
        const slimAll = all.map(item => ({
          ...item,
          attachments: (item.attachments || []).map(att => ({
            name: att.name,
            size: att.size,
            type: att.type,
            serverRelativeUrl: att.serverRelativeUrl,
            url: att.url
          }))
        }));
        localStorage.setItem(this.REGISTRY_KEY, JSON.stringify(slimAll));
      }

      // Dispatch custom event for real-time UI synchronisation
      if (typeof window !== 'undefined' && window.dispatchEvent) {
        window.dispatchEvent(new CustomEvent('nest_expense_claim_updated', { detail: normalizedClaim }));
      }
    } catch (e) {
      console.warn('[ExpenseService] Error saving expense claim:', e);
    }
  }

  /**
   * Returns all stored expense claims
   */
  public static getAllExpenseClaims(): IExpensePayload[] {
    const claims: IExpensePayload[] = [];
    const seenRefs = new Set<string>();

    try {
      const regStr = localStorage.getItem(this.REGISTRY_KEY);
      if (regStr) {
        const parsed = JSON.parse(regStr) as IExpensePayload[];
        if (Array.isArray(parsed)) {
          parsed.forEach(c => {
            const key = c.claimReference || (c.id ? String(c.id) : '') || c.linkedTravel?.travelId || '';
            if (key && !seenRefs.has(key)) {
              seenRefs.add(key);
              claims.push(c);
            }
          });
        }
      }
    } catch {
      // ignore
    }

    // Fallback: scan localStorage keys for nest_expense_claim_*
    try {
      for (let i = 0; i < localStorage.length; i++) {
        const key = localStorage.key(i);
        if (key && key.startsWith('nest_expense_claim_')) {
          const val = localStorage.getItem(key);
          if (val) {
            try {
              const c = JSON.parse(val) as IExpensePayload;
              const ref = c.claimReference || (c.id ? String(c.id) : '') || c.linkedTravel?.travelId || key;
              if (ref && !seenRefs.has(ref)) {
                seenRefs.add(ref);
                claims.push(c);
              }
            } catch {
              // ignore
            }
          }
        }
      }
    } catch {
      // ignore
    }

    return claims;
  }

  /**
   * Helper: Check if an expense claim is pending Travel Desk approval
   */
  public static isPendingTravelApproval(status?: string): boolean {
    if (!status) return true; // Default unassigned claims to pending travel approval
    const s = status.toLowerCase().trim();
    if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) return false;
    if (s.indexOf('travel approved') !== -1) return false;
    if (s.indexOf('finance approved') !== -1 || s.indexOf('settled') !== -1 || s.indexOf('paid') !== -1) return false;
    if (s.indexOf('pending finance') !== -1) return false;
    return (
      s.indexOf('pending travel') !== -1 ||
      s.indexOf('travel desk') !== -1 ||
      s.indexOf('travel review') !== -1 ||
      s.indexOf('travel approval') !== -1 ||
      s.indexOf('submitted') !== -1 ||
      s === 'pending' ||
      s === 'request submitted'
    );
  }

  /**
   * Helper: Check if an expense claim is approved by Travel Desk and pending Finance Team
   */
  public static isPendingFinanceApproval(status?: string): boolean {
    if (!status) return false;
    const s = status.toLowerCase().trim();
    if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) return false;
    if (s.indexOf('finance approved') !== -1 || s.indexOf('settled') !== -1 || s.indexOf('paid') !== -1 || s === 'approved') return false;
    if (s.indexOf('pending reporting manager') !== -1 || s.indexOf('pending purchase admin') !== -1) return false;
    return (
      s === 'pending finance manager' ||
      s === 'pending finance' ||
      s.indexOf('pending finance') !== -1 ||
      s.indexOf('finance review') !== -1
    );
  }

  /**
   * Helper: Check if an expense claim is approved by Finance Team (or settled)
   */
  public static isFinanceApproved(status?: string): boolean {
    if (!status) return false;
    const s = status.toLowerCase().trim();
    if (s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1) return false;
    return (
      s.indexOf('pending reporting manager') !== -1 ||
      s.indexOf('pending purchase admin') !== -1 ||
      s.indexOf('finance approved') !== -1 ||
      s.indexOf('settled') !== -1 ||
      s.indexOf('paid') !== -1 ||
      s === 'approved'
    );
  }

  /**
   * Helper: Check if an expense claim is rejected
   */
  public static isRejected(status?: string): boolean {
    if (!status) return false;
    const s = status.toLowerCase().trim();
    return s.indexOf('reject') !== -1 || s.indexOf('cancel') !== -1;
  }

  /**
   * Approves an expense claim by Travel Desk -> Moves status to 'Travel Approved' (Pending Finance)
   */
  public static approveByTravelDesk(
    travelId?: string,
    travelReference?: string,
    approverName?: string,
    approverEmail?: string,
    remarks?: string,
    claimReference?: string
  ): IExpensePayload | null {
    const claim = this.getExpenseClaim(travelId, travelReference, claimReference);
    if (!claim) return null;

    claim.status = 'Travel Approved';
    claim.travelApproval = {
      approvedBy: approverName || 'Travel Desk Person',
      approvedAt: new Date().toISOString(),
      remarks: remarks || 'Approved by Travel Desk. Forwarded to Finance Team for audit and reimbursement settlement.'
    };

    this.saveExpenseClaim(claim);
    return claim;
  }

  /**
   * Approves an expense claim by Finance Team -> Moves status to 'Finance Approved'
   */
  public static approveByFinance(
    travelId?: string,
    travelReference?: string,
    approverName?: string,
    approverEmail?: string,
    remarks?: string,
    claimReference?: string
  ): IExpensePayload | null {
    const claim = this.getExpenseClaim(travelId, travelReference, claimReference);
    if (!claim) return null;

    claim.status = 'Finance Approved';
    claim.financeApproval = {
      approvedBy: approverName || 'Finance Team',
      approvedAt: new Date().toISOString(),
      remarks: remarks || 'Expense claim verified, approved, and authorized for reimbursement settlement by Finance Team.'
    };

    this.saveExpenseClaim(claim);
    return claim;
  }

  /**
   * Rejects an expense claim by Travel Desk or Finance Team
   */
  public static rejectClaim(
    travelId?: string,
    travelReference?: string,
    rejecterName?: string,
    stage: 'Travel' | 'Finance' = 'Travel',
    reason?: string,
    claimReference?: string
  ): IExpensePayload | null {
    const claim = this.getExpenseClaim(travelId, travelReference, claimReference);
    if (!claim) return null;

    claim.status = stage === 'Travel' ? 'Rejected by Travel Desk' : 'Rejected by Finance';
    claim.rejection = {
      rejectedBy: rejecterName || 'Reviewer',
      rejectedAt: new Date().toISOString(),
      reason: reason || 'Expense claim does not meet required policy or receipt documentation.',
      stage
    };

    this.saveExpenseClaim(claim);
    return claim;
  }
}
