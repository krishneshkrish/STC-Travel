import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IExpensePayload } from '../../services/ExpenseService';
import { ITravelRequest, TravelSPService } from '../../services/TravelSPService';
import { IKekaEmployee } from '../../services/KekaService';
import { EmployeeDirectoryService } from '../../services/directory/EmployeeDirectoryService';
import { ExpenseClaimDocxService } from '../../services/expense/ExpenseClaimDocxService';

export interface IDownloadClaimFormModalProps {
  claim: IExpensePayload;
  linkedTravel?: ITravelRequest | null;
  kekaProfile?: IKekaEmployee | null;
  isLoadingProfile?: boolean;
  context?: WebPartContext;
  onClose: () => void;
}

export const DownloadClaimFormModal: React.FC<IDownloadClaimFormModalProps> = ({
  claim,
  linkedTravel,
  kekaProfile,
  isLoadingProfile = false,
  context,
  onClose
}) => {
  const [resolvedTravel, setResolvedTravel] = React.useState<ITravelRequest | null>(linkedTravel || null);
  const [resolvedKeka, setResolvedKeka] = React.useState<IKekaEmployee | null>(kekaProfile || null);
  const [isFetchingDetails, setIsFetchingDetails] = React.useState<boolean>(false);

  React.useEffect(() => {
    let cancelled = false;
    setResolvedTravel(linkedTravel || null);
    setResolvedKeka(kekaProfile || null);

    if (!context) return () => { cancelled = true; };

    const needTravel = !linkedTravel && Boolean(claim.travelNumber || claim.linkedTravel?.travelReference || claim.linkedTravel?.travelId);
    const email = (claim.claimant?.email || claim.requesterEmail || linkedTravel?.authorEmail || '').trim();
    const needKeka = !kekaProfile && Boolean(email);

    if (!needTravel && !needKeka) return () => { cancelled = true; };

    setIsFetchingDetails(true);
    const tasks: Promise<void>[] = [];

    if (needTravel) {
      const ref = claim.linkedTravel?.travelReference || claim.travelNumber || '';
      const id = claim.linkedTravel?.travelId || ref;
      tasks.push(
        new TravelSPService(context)
          .getTravelRequestById(id, ref)
          .then(tr => {
            if (!cancelled && tr) setResolvedTravel(tr);
          })
          .catch(() => undefined)
      );
    }

    if (needKeka && email) {
      tasks.push(
        EmployeeDirectoryService.fromContext(context)
          .getEmployeeProfile(email)
          .then(prof => {
            if (!cancelled && prof) {
              setResolvedKeka({
                id: prof.employeeId || '',
                employeeNumber: prof.employeeId || '',
                displayName: prof.displayName || '',
                email: prof.email || email,
                jobTitle: prof.designation || '',
                department: prof.department || '',
                businessUnit: prof.businessUnit || '',
                location: prof.location || '',
                reportingManager: prof.reportingManager
                  ? {
                      id: '',
                      name: prof.reportingManager.name || '',
                      email: prof.reportingManager.email || ''
                    }
                  : undefined
              } as IKekaEmployee);
            }
          })
          .catch(() => undefined)
      );
    }

    Promise.all(tasks)
      .then(() => {
        if (!cancelled) setIsFetchingDetails(false);
      })
      .catch(() => {
        if (!cancelled) setIsFetchingDetails(false);
      });

    return () => {
      cancelled = true;
    };
  }, [context, claim, linkedTravel, kekaProfile]);

  const busyLoading = isLoadingProfile || isFetchingDetails;
  return (
    <div
      style={{
        position: 'fixed',
        top: 0,
        left: 0,
        right: 0,
        bottom: 0,
        backgroundColor: 'rgba(15, 23, 42, 0.65)',
        zIndex: 10000,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        padding: '20px'
      }}
      onClick={onClose}
    >
      <div
        style={{
          backgroundColor: '#ffffff',
          borderRadius: '12px',
          boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.2), 0 10px 10px -5px rgba(0, 0, 0, 0.1)',
          width: '580px',
          maxWidth: '92vw',
          padding: '24px',
          position: 'relative'
        }}
        onClick={e => e.stopPropagation()}
      >
        {/* Modal Header */}
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '16px' }}>
          <div>
            <h3 style={{ margin: '0 0 4px 0', fontSize: '18px', fontWeight: 700, color: '#0f172a', display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span>📥</span>
              <span>Download Official Claim Form</span>
            </h3>
            <div style={{ fontSize: '13px', color: '#64748b' }}>
              Claim: <strong style={{ color: '#0284c7' }}>{claim.claimReference || claim.id}</strong> — Linked Travel: <strong style={{ color: '#0284c7' }}>{linkedTravel?.travelNumber || claim.linkedTravel?.travelReference || '-'}</strong>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            style={{
              background: 'none',
              border: 'none',
              fontSize: '20px',
              lineHeight: '1',
              color: '#64748b',
              cursor: 'pointer',
              padding: '4px 8px',
              borderRadius: '4px'
            }}
            title="Close"
          >
            ✕
          </button>
        </div>

        <p style={{ margin: '0 0 18px 0', fontSize: '13px', color: '#475569', lineHeight: 1.5 }}>
          Download or print the official Expense Claim Form for executive sign-off and auditing. The form includes itemized expense tables, claim summary, advance deductions, and full approval audit trail:
        </p>

        {/* Options Cards */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '14px', marginBottom: '20px' }}>
          <div
            style={{
              border: '1.5px solid #cbd5e1',
              borderRadius: '8px',
              padding: '16px',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '16px',
              backgroundColor: '#f8fafc'
            }}
          >
            <div style={{ flex: 1 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
                <span style={{ fontSize: '18px' }}>🧾</span>
                <strong style={{ fontSize: '14px', color: '#0f172a' }}>Expense Claim Form</strong>
                <span style={{ fontSize: '10.5px', padding: '2px 8px', borderRadius: '4px', backgroundColor: '#e2e8f0', color: '#334155', fontWeight: 600 }}>
                  Claim ID: {claim.claimReference || claim.id}
                </span>
              </div>
              <div style={{ fontSize: '12px', color: '#64748b', lineHeight: 1.4 }}>
                Official claim expense document with itemized travel, conveyance, accommodation, food, and other expense tables, claim summary, advance deductions, and verified approval trail.
              </div>
            </div>
            <button
              type="button"
              disabled={busyLoading}
              onClick={() => {
                ExpenseClaimDocxService.downloadClaimDocx(claim, resolvedTravel, resolvedKeka);
                onClose();
              }}
              style={{
                backgroundColor: '#0f172a',
                color: '#ffffff',
                border: 'none',
                borderRadius: '6px',
                padding: '9px 16px',
                fontSize: '12.5px',
                fontWeight: 600,
                cursor: isLoadingProfile ? 'wait' : 'pointer',
                opacity: isLoadingProfile ? 0.7 : 1,
                whiteSpace: 'nowrap',
                boxShadow: '0 2px 4px rgba(15,23,42,0.2)',
                display: 'flex',
                alignItems: 'center',
                gap: '6px'
              }}
            >
              <span>📥</span>
              <span>{isLoadingProfile ? 'Loading Employee Details...' : 'Download Form'}</span>
            </button>
          </div>
        </div>

        {/* Modal Footer */}
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', paddingTop: '12px', borderTop: '1px solid #e2e8f0' }}>
          <button
            type="button"
            onClick={onClose}
            style={{
              padding: '8px 18px',
              backgroundColor: '#f1f5f9',
              color: '#475569',
              border: '1px solid #cbd5e1',
              borderRadius: '6px',
              fontWeight: 600,
              cursor: 'pointer',
              fontSize: '13px'
            }}
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
};

