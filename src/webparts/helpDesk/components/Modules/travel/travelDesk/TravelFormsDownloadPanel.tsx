import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  IPreparedDownloadBundle,
  TravelFormDocxService,
  isTravelStatusEligibleForForms
} from '../../../../services/travel/TravelFormDocxService';

export interface ITravelFormsDownloadPanelProps {
  context: WebPartContext;
  travel: ITravelRequest;
}

type DownloadAction =
  | { kind: 'single_justification'; travellerIndex: number }
  | { kind: 'single_tour'; travellerIndex: number }
  | { kind: 'single_both'; travellerIndex: number }
  | { kind: 'all_zip' };

interface IPendingWarning {
  bundle: IPreparedDownloadBundle;
  action: DownloadAction;
  missingSummary: Array<{ label: string; fields: string[] }>;
}

const parsePreviewTravellers = (travel: ITravelRequest): Array<{ name: string; email: string }> => {
  const raw = travel.groupEmployees;
  if (raw && typeof raw === 'string' && raw.trim()) {
    const trimmed = raw.trim();
    if (trimmed.charAt(0) === '[') {
      try {
        const parsed = JSON.parse(trimmed);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed
            .map((e: { name?: string; displayName?: string; email?: string } | string) =>
              typeof e === 'string'
                ? { name: e.trim(), email: '' }
                : {
                    name: String(e.name || e.displayName || e.email || '').trim(),
                    email: String(e.email || '').trim()
                  }
            )
            .filter(x => Boolean(x.name));
        }
      } catch {
        // fallback to delimiter split below
      }
    }
    return trimmed
      .split(/[;,\n]+/)
      .map(name => ({ name: name.trim(), email: '' }))
      .filter(x => Boolean(x.name));
  }
  return [];
};

const btnBase: React.CSSProperties = {
  padding: '6px 12px',
  borderRadius: '6px',
  fontSize: '12px',
  fontWeight: 600,
  cursor: 'pointer',
  border: '1px solid #cbd5e1',
  backgroundColor: '#ffffff',
  color: '#0f172a'
};

const btnPrimary: React.CSSProperties = {
  ...btnBase,
  backgroundColor: '#1d4ed8',
  borderColor: '#1d4ed8',
  color: '#ffffff'
};

export const TravelFormsDownloadPanel: React.FC<ITravelFormsDownloadPanelProps> = ({
  context,
  travel
}) => {
  const service = React.useMemo(() => new TravelFormDocxService(context), [context]);
  const [isBusy, setIsBusy] = React.useState<boolean>(false);
  const [busyLabel, setBusyLabel] = React.useState<string>('');
  const [errorMsg, setErrorMsg] = React.useState<string | null>(null);
  const [pendingWarning, setPendingWarning] = React.useState<IPendingWarning | null>(null);
  const inFlightRef = React.useRef<boolean>(false);

  React.useEffect(() => {
    setErrorMsg(null);
    setPendingWarning(null);
  }, [travel.id, travel.status]);

  if (!isTravelStatusEligibleForForms(travel.status)) {
    return null;
  }

  const groupPreview = parsePreviewTravellers(travel);
  const isGroup = (travel.raisedMode || '').toLowerCase() === 'group' || groupPreview.length > 0;

  const executeDownload = async (bundle: IPreparedDownloadBundle, action: DownloadAction): Promise<void> => {
    setBusyLabel('Generating Word documents...');
    if (action.kind === 'all_zip') {
      if (!bundle.isGroup && bundle.travellers.length === 1) {
        service.downloadBothForTraveller(bundle.travellers[0]);
      } else {
        await service.downloadAllAsZip(bundle);
      }
      return;
    }

    const target = bundle.travellers[action.travellerIndex];
    if (!target) {
      throw new Error('Selected traveller could not be found in the latest SharePoint record.');
    }

    if (action.kind === 'single_justification') {
      service.downloadJustification(target);
    } else if (action.kind === 'single_tour') {
      service.downloadTourApproval(target);
    } else if (action.kind === 'single_both') {
      service.downloadBothForTraveller(target);
    }
  };

  const buildMissingSummary = (
    bundle: IPreparedDownloadBundle,
    action: DownloadAction
  ): Array<{ label: string; fields: string[] }> => {
    const items: Array<{ label: string; fields: string[] }> = [];
    const targets =
      action.kind === 'all_zip'
        ? bundle.travellers
        : bundle.travellers[action.travellerIndex]
        ? [bundle.travellers[action.travellerIndex]]
        : [];

    targets.forEach(t => {
      const includeJust = action.kind === 'all_zip' || action.kind === 'single_both' || action.kind === 'single_justification';
      const includeTour = action.kind === 'all_zip' || action.kind === 'single_both' || action.kind === 'single_tour';
      if (includeJust && t.missingFields.justification.length > 0) {
        items.push({
          label: `${t.traveller.name} — Travel Justification Form`,
          fields: t.missingFields.justification
        });
      }
      if (includeTour && t.missingFields.tourApproval.length > 0) {
        items.push({
          label: `${t.traveller.name} — Corporate Tour Approval`,
          fields: t.missingFields.tourApproval
        });
      }
    });

    return items;
  };

  const handleTriggerDownload = async (action: DownloadAction): Promise<void> => {
    if (inFlightRef.current || isBusy) return;
    inFlightRef.current = true;
    setIsBusy(true);
    setErrorMsg(null);
    setBusyLabel('Verifying access and fetching latest request data...');

    try {
      const bundle = await service.prepareForms(travel.id);
      const missingSummary = buildMissingSummary(bundle, action);

      if (missingSummary.length > 0) {
        setPendingWarning({ bundle, action, missingSummary });
        return;
      }

      await executeDownload(bundle, action);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to generate travel forms.';
      setErrorMsg(message);
    } finally {
      setIsBusy(false);
      setBusyLabel('');
      inFlightRef.current = false;
    }
  };

  const handleConfirmPendingDownload = async (): Promise<void> => {
    if (!pendingWarning || inFlightRef.current || isBusy) return;
    const { bundle, action } = pendingWarning;
    setPendingWarning(null);
    inFlightRef.current = true;
    setIsBusy(true);
    setErrorMsg(null);
    try {
      await executeDownload(bundle, action);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to generate travel forms.';
      setErrorMsg(message);
    } finally {
      setIsBusy(false);
      setBusyLabel('');
      inFlightRef.current = false;
    }
  };

  return (
    <div
      style={{
        marginTop: '14px',
        padding: '14px',
        borderRadius: '8px',
        backgroundColor: '#f8fafc',
        border: '1px solid #cbd5e1'
      }}
    >
      {/* Missing Fields Confirmation Modal */}
      {pendingWarning && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(15, 23, 42, 0.55)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 10001,
            padding: '16px'
          }}
          onClick={() => setPendingWarning(null)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '10px',
              border: '1px solid #cbd5e1',
              boxShadow: '0 20px 50px rgba(15, 23, 42, 0.25)',
              padding: '20px',
              maxWidth: '540px',
              width: '100%',
              maxHeight: '80vh',
              overflowY: 'auto'
            }}
            onClick={e => e.stopPropagation()}
          >
            <h4 style={{ margin: '0 0 8px 0', fontSize: '16px', fontWeight: 700, color: '#0f172a' }}>
              Empty Form Fields Detected
            </h4>
            <p style={{ margin: '0 0 12px 0', fontSize: '12.5px', color: '#475569', lineHeight: 1.5 }}>
              The following fields have no matching value in SharePoint and will be left blank in the
              downloaded Word document(s):
            </p>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginBottom: '16px' }}>
              {pendingWarning.missingSummary.map((entry, idx) => (
                <div
                  key={idx}
                  style={{
                    backgroundColor: '#fffbeb',
                    border: '1px solid #fde68a',
                    borderRadius: '6px',
                    padding: '10px 12px',
                    fontSize: '12px',
                    color: '#92400e'
                  }}
                >
                  <div style={{ fontWeight: 700, marginBottom: '4px' }}>{entry.label}</div>
                  <div>{entry.fields.join(', ')}</div>
                </div>
              ))}
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              <button
                type="button"
                onClick={() => setPendingWarning(null)}
                style={btnBase}
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={() => {
                  void handleConfirmPendingDownload();
                }}
                style={btnPrimary}
              >
                Proceed &amp; Download
              </button>
            </div>
          </div>
        </div>
      )}

      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: '8px',
          marginBottom: '10px'
        }}
      >
        <div>
          <div style={{ fontSize: '13.5px', fontWeight: 700, color: '#0f172a' }}>
            Travel Forms (Word — Browser Only)
          </div>
          <div style={{ fontSize: '11.5px', color: '#64748b' }}>
            Generated fresh in your browser from SharePoint. Nothing is saved or uploaded.
          </div>
        </div>
        <button
          type="button"
          disabled={isBusy}
          onClick={() => {
            void handleTriggerDownload({ kind: 'all_zip' });
          }}
          style={{
            ...btnPrimary,
            opacity: isBusy ? 0.65 : 1,
            cursor: isBusy ? 'wait' : 'pointer'
          }}
        >
          {isGroup ? 'Download all (ZIP)' : 'Download all'}
        </button>
      </div>

      {isBusy && (
        <div style={{ fontSize: '12px', color: '#1d4ed8', fontWeight: 600, marginBottom: '8px' }}>
          {busyLabel || 'Working...'}
        </div>
      )}

      {errorMsg && (
        <div
          role="alert"
          style={{
            backgroundColor: '#fef2f2',
            border: '1px solid #fca5a5',
            color: '#991b1b',
            borderRadius: '6px',
            padding: '8px 12px',
            fontSize: '12px',
            fontWeight: 600,
            marginBottom: '10px'
          }}
        >
          {errorMsg}
        </div>
      )}

      {isGroup && groupPreview.length > 0 ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
          {groupPreview.map((t, idx) => (
            <div
              key={`${t.name}-${idx}`}
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                flexWrap: 'wrap',
                gap: '8px',
                backgroundColor: '#ffffff',
                border: '1px solid #e2e8f0',
                borderRadius: '6px',
                padding: '8px 12px'
              }}
            >
              <div style={{ fontSize: '12.5px', fontWeight: 600, color: '#0f172a' }}>
                {t.name}
                {t.email ? (
                  <span style={{ fontWeight: 400, color: '#64748b', marginLeft: '6px' }}>
                    ({t.email})
                  </span>
                ) : null}
              </div>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => {
                    void handleTriggerDownload({ kind: 'single_justification', travellerIndex: idx });
                  }}
                  style={{ ...btnBase, opacity: isBusy ? 0.6 : 1, cursor: isBusy ? 'wait' : 'pointer' }}
                >
                  Justification (.docx)
                </button>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => {
                    void handleTriggerDownload({ kind: 'single_tour', travellerIndex: idx });
                  }}
                  style={{ ...btnBase, opacity: isBusy ? 0.6 : 1, cursor: isBusy ? 'wait' : 'pointer' }}
                >
                  Tour Approval (.docx)
                </button>
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <button
            type="button"
            disabled={isBusy}
            onClick={() => {
              void handleTriggerDownload({ kind: 'single_justification', travellerIndex: 0 });
            }}
            style={{ ...btnBase, opacity: isBusy ? 0.6 : 1, cursor: isBusy ? 'wait' : 'pointer' }}
          >
            Download Travel Justification (.docx)
          </button>
          <button
            type="button"
            disabled={isBusy}
            onClick={() => {
              void handleTriggerDownload({ kind: 'single_tour', travellerIndex: 0 });
            }}
            style={{ ...btnBase, opacity: isBusy ? 0.6 : 1, cursor: isBusy ? 'wait' : 'pointer' }}
          >
            Download Tour Approval (.docx)
          </button>
        </div>
      )}
    </div>
  );
};
