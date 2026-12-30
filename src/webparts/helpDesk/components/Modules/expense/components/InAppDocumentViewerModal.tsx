import * as React from 'react';
import { IExpenseDocRef, isImageFile, isPdfFile } from '../types/expenseTypes';

export interface IDocumentBlobFetcher {
  fetchDocumentBlob(serverRelativeUrl: string): Promise<{ blob: Blob; contentType: string }>;
}

export interface IInAppDocumentViewerModalProps {
  docs: IExpenseDocRef[];
  initialIndex?: number;
  service: IDocumentBlobFetcher;
  onClose: () => void;
  allowDownload?: boolean;
}

type ViewerStatus = 'loading' | 'ready' | 'unsupported' | 'missing' | 'denied' | 'error';

export const InAppDocumentViewerModal: React.FC<IInAppDocumentViewerModalProps> = ({
  docs,
  initialIndex = 0,
  service,
  onClose,
  allowDownload = true
}) => {
  const [currentIndex, setCurrentIndex] = React.useState<number>(
    initialIndex >= 0 && initialIndex < docs.length ? initialIndex : 0
  );
  const [status, setStatus] = React.useState<ViewerStatus>('loading');
  const [errorMessage, setErrorMessage] = React.useState<string>('');
  const [objectUrl, setObjectUrl] = React.useState<string | null>(null);
  const [blobRef, setBlobRef] = React.useState<Blob | null>(null);
  const [contentType, setContentType] = React.useState<string>('');
  const [zoom, setZoom] = React.useState<number>(1);
  const [rotation, setRotation] = React.useState<number>(0);

  const currentDoc = docs[currentIndex];
  const objectUrlRef = React.useRef<string | null>(null);

  const revokeCurrentUrl = React.useCallback((): void => {
    if (objectUrlRef.current) {
      URL.revokeObjectURL(objectUrlRef.current);
      objectUrlRef.current = null;
    }
    setObjectUrl(null);
  }, []);

  React.useEffect(() => {
    const onKeyDown = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        onClose();
      } else if (e.key === 'ArrowLeft' && currentIndex > 0) {
        setCurrentIndex(i => i - 1);
      } else if (e.key === 'ArrowRight' && currentIndex < docs.length - 1) {
        setCurrentIndex(i => i + 1);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose, currentIndex, docs.length]);

  React.useEffect(() => {
    let cancelled = false;
    setZoom(1);
    setRotation(0);
    setBlobRef(null);
    setErrorMessage('');
    setContentType('');
    revokeCurrentUrl();

    if (!currentDoc) {
      setStatus('missing');
      setErrorMessage('No document selected.');
      return () => undefined;
    }

    setStatus('loading');

    service
      .fetchDocumentBlob(currentDoc.serverRelativeUrl)
      .then(({ blob, contentType: mime }) => {
        if (cancelled) return;
        setBlobRef(blob);
        setContentType(mime);
        const url = URL.createObjectURL(blob);
        objectUrlRef.current = url;
        setObjectUrl(url);

        if (isPdfFile(currentDoc.name, mime) || isImageFile(currentDoc.name, mime)) {
          setStatus('ready');
        } else {
          setStatus('unsupported');
        }
      })
      .catch((err: Error) => {
        if (cancelled) return;
        const msg = err?.message || 'Unable to load document.';
        if (msg.indexOf('MISSING_FILE:') === 0) {
          setStatus('missing');
          setErrorMessage(msg.replace('MISSING_FILE:', '').trim());
        } else if (msg.indexOf('ACCESS_DENIED:') === 0) {
          setStatus('denied');
          setErrorMessage(msg.replace('ACCESS_DENIED:', '').trim());
        } else {
          setStatus('error');
          setErrorMessage(msg.replace('LOAD_FAILED:', '').trim());
        }
      });

    return () => {
      cancelled = true;
      revokeCurrentUrl();
    };
  }, [currentDoc, service, revokeCurrentUrl]);

  const handleDownload = (): void => {
    if (!currentDoc || !blobRef) return;
    const dlUrl = URL.createObjectURL(blobRef);
    const a = document.createElement('a');
    a.href = dlUrl;
    a.download = currentDoc.name || 'document';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(dlUrl), 1000);
  };

  const showImage = currentDoc && isImageFile(currentDoc.name, contentType);
  const showPdf = currentDoc && isPdfFile(currentDoc.name, contentType);

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="In-app document viewer"
      style={{
        position: 'fixed',
        inset: 0,
        backgroundColor: 'rgba(15, 23, 42, 0.8)',
        backdropFilter: 'blur(3px)',
        zIndex: 11000,
        display: 'flex',
        flexDirection: 'column',
        padding: '16px'
      }}
      onClick={onClose}
    >
      <div
        style={{
          backgroundColor: '#0f172a',
          color: '#f8fafc',
          borderRadius: '10px',
          border: '1px solid #334155',
          display: 'flex',
          flexDirection: 'column',
          flex: 1,
          maxWidth: '1200px',
          width: '100%',
          margin: '0 auto',
          overflow: 'hidden',
          boxShadow: '0 24px 48px rgba(0, 0, 0, 0.45)'
        }}
        onClick={e => e.stopPropagation()}
      >
        {/* Top Toolbar */}
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            padding: '12px 16px',
            borderBottom: '1px solid #334155',
            backgroundColor: '#1e293b',
            gap: '12px',
            flexWrap: 'wrap'
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', minWidth: 0, flex: 1 }}>
            <span style={{ fontSize: '18px' }}>{showPdf ? '📄' : showImage ? '🖼️' : '📎'}</span>
            <div style={{ minWidth: 0 }}>
              <div
                style={{
                  fontWeight: 700,
                  fontSize: '14px',
                  whiteSpace: 'nowrap',
                  overflow: 'hidden',
                  textOverflow: 'ellipsis'
                }}
                title={currentDoc?.name}
              >
                {currentDoc?.name || 'Document'}
              </div>
              <div style={{ fontSize: '11px', color: '#94a3b8' }}>
                {docs.length > 0 ? `File ${currentIndex + 1} of ${docs.length}` : 'No files'}
                {currentDoc?.size ? ` • ${(currentDoc.size / 1024).toFixed(1)} KB` : ''}
              </div>
            </div>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
            {docs.length > 1 && (
              <>
                <button
                  type="button"
                  disabled={currentIndex <= 0}
                  onClick={() => setCurrentIndex(i => Math.max(0, i - 1))}
                  style={toolbarBtnStyle(currentIndex <= 0)}
                >
                  ‹ Prev
                </button>
                <button
                  type="button"
                  disabled={currentIndex >= docs.length - 1}
                  onClick={() => setCurrentIndex(i => Math.min(docs.length - 1, i + 1))}
                  style={toolbarBtnStyle(currentIndex >= docs.length - 1)}
                >
                  Next ›
                </button>
              </>
            )}

            {status === 'ready' && (
              <>
                <button
                  type="button"
                  onClick={() => setZoom(z => Math.max(0.5, parseFloat((z - 0.25).toFixed(2))))}
                  style={toolbarBtnStyle(false)}
                  title="Zoom Out"
                >
                  −
                </button>
                <span style={{ fontSize: '12px', minWidth: '42px', textAlign: 'center', color: '#cbd5e1' }}>
                  {Math.round(zoom * 100)}%
                </span>
                <button
                  type="button"
                  onClick={() => setZoom(z => Math.min(3, parseFloat((z + 0.25).toFixed(2))))}
                  style={toolbarBtnStyle(false)}
                  title="Zoom In"
                >
                  +
                </button>
                {showImage && (
                  <button
                    type="button"
                    onClick={() => setRotation(r => (r + 90) % 360)}
                    style={toolbarBtnStyle(false)}
                    title="Rotate 90°"
                  >
                    ↻ Rotate
                  </button>
                )}
              </>
            )}

            {allowDownload && (
              <button
                type="button"
                disabled={!blobRef}
                onClick={handleDownload}
                style={{
                  ...toolbarBtnStyle(!blobRef),
                  backgroundColor: blobRef ? '#2563eb' : '#334155',
                  borderColor: blobRef ? '#3b82f6' : '#475569'
                }}
              >
                ⬇ Download
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              style={{
                ...toolbarBtnStyle(false),
                backgroundColor: '#dc2626',
                borderColor: '#ef4444'
              }}
              title="Close (Esc)"
            >
              ✕ Close
            </button>
          </div>
        </div>

        {/* Viewer Body */}
        <div
          style={{
            flex: 1,
            overflow: 'auto',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            backgroundColor: '#0f172a',
            padding: '16px',
            minHeight: '300px'
          }}
        >
          {status === 'loading' && (
            <div style={{ textAlign: 'center', color: '#cbd5e1', fontSize: '14px' }}>
              <div style={{ fontSize: '28px', marginBottom: '10px' }}>⏳</div>
              Loading document from SharePoint...
            </div>
          )}

          {status === 'missing' && (
            <div style={{ textAlign: 'center', maxWidth: '420px', color: '#fca5a5' }}>
              <div style={{ fontSize: '36px', marginBottom: '10px' }}>🔍</div>
              <div style={{ fontSize: '16px', fontWeight: 700, marginBottom: '6px' }}>File Not Found</div>
              <div style={{ fontSize: '13px', color: '#cbd5e1' }}>
                {errorMessage || 'This file is missing from SharePoint ExpenseDocs.'}
              </div>
            </div>
          )}

          {status === 'denied' && (
            <div style={{ textAlign: 'center', maxWidth: '420px', color: '#fde68a' }}>
              <div style={{ fontSize: '36px', marginBottom: '10px' }}>🔒</div>
              <div style={{ fontSize: '16px', fontWeight: 700, marginBottom: '6px' }}>Access Denied</div>
              <div style={{ fontSize: '13px', color: '#cbd5e1' }}>
                {errorMessage || 'You do not have SharePoint permission to access this file.'}
              </div>
            </div>
          )}

          {status === 'error' && (
            <div style={{ textAlign: 'center', maxWidth: '440px', color: '#fca5a5' }}>
              <div style={{ fontSize: '36px', marginBottom: '10px' }}>⚠️</div>
              <div style={{ fontSize: '16px', fontWeight: 700, marginBottom: '6px' }}>Unable to Preview</div>
              <div style={{ fontSize: '13px', color: '#cbd5e1' }}>{errorMessage}</div>
            </div>
          )}

          {status === 'unsupported' && (
            <div style={{ textAlign: 'center', maxWidth: '440px', color: '#e2e8f0' }}>
              <div style={{ fontSize: '36px', marginBottom: '10px' }}>📎</div>
              <div style={{ fontSize: '16px', fontWeight: 700, marginBottom: '6px' }}>Preview Not Supported</div>
              <div style={{ fontSize: '13px', color: '#94a3b8', marginBottom: '16px' }}>
                {allowDownload
                  ? 'This file type cannot be previewed inline in the Helpdesk viewer. You can download it instead.'
                  : 'This file type cannot be previewed inline in the Helpdesk viewer.'}
              </div>
              {allowDownload && (
                <button
                  type="button"
                  onClick={handleDownload}
                  style={{
                    padding: '9px 18px',
                    borderRadius: '6px',
                    border: 'none',
                    backgroundColor: '#2563eb',
                    color: '#ffffff',
                    fontWeight: 600,
                    cursor: 'pointer'
                  }}
                >
                  ⬇ Download File
                </button>
              )}
            </div>
          )}

          {status === 'ready' && objectUrl && showPdf && (
            <div
              style={{
                width: '100%',
                height: '100%',
                minHeight: '70vh',
                display: 'flex',
                justifyContent: 'center',
                overflow: 'auto'
              }}
            >
              <iframe
                src={objectUrl}
                title={currentDoc?.name || 'PDF Preview'}
                style={{
                  width: `${Math.max(100, zoom * 100)}%`,
                  height: '75vh',
                  border: 'none',
                  borderRadius: '6px',
                  backgroundColor: '#ffffff'
                }}
              />
            </div>
          )}

          {status === 'ready' && objectUrl && showImage && (
            <div
              style={{
                width: '100%',
                height: '100%',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                overflow: 'auto'
              }}
            >
              <img
                src={objectUrl}
                alt={currentDoc?.name || 'Receipt'}
                style={{
                  maxWidth: zoom === 1 ? '100%' : 'none',
                  maxHeight: zoom === 1 ? '75vh' : 'none',
                  transform: `scale(${zoom}) rotate(${rotation}deg)`,
                  transformOrigin: 'center center',
                  transition: 'transform 0.15s ease',
                  borderRadius: '6px',
                  backgroundColor: '#ffffff'
                }}
              />
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

function toolbarBtnStyle(disabled: boolean): React.CSSProperties {
  return {
    padding: '6px 10px',
    borderRadius: '6px',
    border: '1px solid #475569',
    backgroundColor: disabled ? '#1e293b' : '#334155',
    color: disabled ? '#64748b' : '#f8fafc',
    fontSize: '12px',
    fontWeight: 600,
    cursor: disabled ? 'not-allowed' : 'pointer'
  };
}
