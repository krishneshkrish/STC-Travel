import * as React from 'react';
import { ITravelRequest } from '../../../../services/TravelSPService';
import {
  ITravelAttachment,
  getEffectiveTypeOfTravel,
  getTravelStatusBadgeStyle,
  parseHrDocuments
} from '../types/travelTypes';
import { formatGroupEmployeesText } from './GroupEmployeesDetail';

export interface ITravelRequisitionDetailsCardProps {
  travel: ITravelRequest;
  attachments?: ITravelAttachment[];
}

const cardStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  borderRadius: '10px',
  border: '1px solid #e2e8f0',
  boxShadow: '0 1px 3px rgba(0, 0, 0, 0.05)',
  padding: '22px'
};

const fieldLabelStyle: React.CSSProperties = {
  fontSize: '11px',
  fontWeight: 700,
  color: '#64748b',
  textTransform: 'uppercase',
  letterSpacing: '0.03em'
};

const fieldValueStyle: React.CSSProperties = {
  fontSize: '14px',
  fontWeight: 600,
  color: '#0f172a',
  marginTop: '2px',
  overflowWrap: 'anywhere'
};

const fieldSubStyle: React.CSSProperties = {
  fontSize: '12px',
  color: '#64748b',
  marginTop: '2px',
  overflowWrap: 'anywhere'
};

export const TravelRequisitionDetailsCard: React.FC<ITravelRequisitionDetailsCardProps> = ({
  travel,
  attachments = []
}) => {
  const statusBadge = getTravelStatusBadgeStyle(travel.status);
  const travelType = getEffectiveTypeOfTravel(travel);
  const hrDocNames = React.useMemo(() => parseHrDocuments(travel.hrDocuments), [travel.hrDocuments]);
  const currency =
    travel.tripType === 'International' && travel.forexExchange
      ? travel.forexExchange
      : travel.currency || 'INR';
  const cost = Number(travel.anticipatedCost || travel.estimatedCost || 0);
  const advance = Number(travel.advanceAmount || 0);
  const isInternational = (travel.tripType || '').trim().toLowerCase() === 'international';
  const groupText = React.useMemo(() => formatGroupEmployeesText(travel.groupEmployees), [travel.groupEmployees]);
  const raisedSubParts = [travel.onBehalfEmployee, groupText].filter(Boolean);

  return (
    <div style={cardStyle}>
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'flex-start',
          borderBottom: '1px solid #f1f5f9',
          paddingBottom: '16px',
          marginBottom: '18px',
          flexWrap: 'wrap',
          gap: '12px'
        }}
      >
        <div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
            <h3 style={{ margin: 0, fontSize: '20px', fontWeight: 800, color: '#0f172a' }}>
              {travel.travelNumber}
            </h3>
            <span
              style={{
                padding: '4px 12px',
                borderRadius: '999px',
                fontSize: '12px',
                fontWeight: 700,
                backgroundColor: statusBadge.bg,
                color: statusBadge.color,
                border: `1px solid ${statusBadge.border}`
              }}
            >
              {travel.status}
            </span>
          </div>
          <div style={{ fontSize: '13px', color: '#64748b', marginTop: '4px' }}>
            Requested by <strong>{travel.requestedBy || travel.employeeName || 'Employee'}</strong>
            {travel.created ? ` on ${travel.created}` : ''}
          </div>
        </div>
      </div>

      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))',
          gap: '16px'
        }}
      >
        <div>
          <div style={fieldLabelStyle}>Type of Travel</div>
          <div style={{ ...fieldValueStyle, fontWeight: 700 }}>{travelType}</div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Trip Type &amp; Mode</div>
          <div style={fieldValueStyle}>
            {travel.tripType || 'Domestic'} • {travel.modeOfTransport || 'N/A'}
            {travel.travelClass ? ` (${travel.travelClass})` : ''}
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Route</div>
          <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
            {travel.origin ? `${travel.origin} → ${travel.destination}` : travel.destination || 'N/A'}
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Travel Dates</div>
          <div style={fieldValueStyle}>
            {travel.departureDate || '-'} to {travel.returnDate || '-'}
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Department &amp; Units</div>
          <div style={fieldValueStyle}>{travel.department || 'N/A'}</div>
          <div style={fieldSubStyle}>
            DU: {travel.du || 'N/A'} • BU: {travel.businessUnit || 'N/A'}
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Project</div>
          <div style={fieldValueStyle}>{travel.projectName || travel.project || 'Internal'}</div>
          <div style={fieldSubStyle}>
            Code: {travel.projectCode || 'N/A'}
            {travel.subproject ? ` • ${travel.subproject}` : ''}
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Reporting Manager</div>
          <div style={fieldValueStyle}>{travel.reportingManager || 'N/A'}</div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Arrangements</div>
          <div style={{ fontSize: '13px', color: '#0f172a', marginTop: '2px' }}>
            Travel by Co.: <strong>{travel.travelArrangedByCompany ? 'Yes' : 'No'}</strong>
          </div>
          <div style={{ fontSize: '13px', color: '#0f172a' }}>
            Accommodation: <strong>{travel.accommodationArrangedByCompany ? 'Yes' : 'No'}</strong>
          </div>
        </div>

        <div>
          <div style={fieldLabelStyle}>Anticipated Cost</div>
          <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
            {currency} {cost.toLocaleString('en-IN')}
          </div>
          {travel.originalAnticipatedCost !== undefined &&
            travel.originalAnticipatedCost !== cost && (
              <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                {currency} {Number(travel.originalAnticipatedCost).toLocaleString('en-IN')}
              </div>
            )}
        </div>

        <div>
          <div style={fieldLabelStyle}>Travel Advance</div>
          <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
            INR {advance.toLocaleString('en-IN')}
          </div>
          {travel.originalAdvanceAmount !== undefined &&
            travel.originalAdvanceAmount !== advance && (
              <div style={{ ...fieldSubStyle, textDecoration: 'line-through' }}>
                INR {Number(travel.originalAdvanceAmount).toLocaleString('en-IN')}
              </div>
            )}
        </div>

        {isInternational && travel.totalCost !== undefined && (
          <div>
            <div style={fieldLabelStyle}>Total Cost (Intl)</div>
            <div style={{ ...fieldValueStyle, fontWeight: 700 }}>
              {currency} {Number(travel.totalCost).toLocaleString('en-IN')}
            </div>
          </div>
        )}

        {(travel.raisedMode || raisedSubParts.length > 0) && (
          <div>
            <div style={fieldLabelStyle}>Raised Mode</div>
            <div style={fieldValueStyle}>{travel.raisedMode || (groupText ? 'Group' : 'Self')}</div>
            {raisedSubParts.length > 0 && (
              <div style={fieldSubStyle}>{raisedSubParts.join(' • ')}</div>
            )}
          </div>
        )}
      </div>

      <div style={{ marginTop: '18px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
        <div style={{ ...fieldLabelStyle, marginBottom: '4px' }}>Purpose of Travel</div>
        <div style={{ fontSize: '13.5px', color: '#1e293b', lineHeight: 1.5, overflowWrap: 'anywhere' }}>
          {travel.purpose || 'N/A'}
        </div>
      </div>

      {(hrDocNames.length > 0 || attachments.length > 0) && (
        <div style={{ marginTop: '16px', paddingTop: '14px', borderTop: '1px solid #f1f5f9' }}>
          <div style={{ ...fieldLabelStyle, marginBottom: '8px' }}>Supporting Documents</div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
            {attachments.map(att => (
              <a
                key={att.ServerRelativeUrl}
                href={att.ServerRelativeUrl}
                target="_blank"
                rel="noopener noreferrer"
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '6px',
                  padding: '6px 10px',
                  borderRadius: '6px',
                  backgroundColor: '#eff6ff',
                  border: '1px solid #bfdbfe',
                  color: '#1d4ed8',
                  fontSize: '12px',
                  fontWeight: 600,
                  textDecoration: 'none'
                }}
              >
                {att.FileName}
              </a>
            ))}
            {hrDocNames
              .filter(name => !attachments.some(a => a.FileName.toLowerCase() === name.toLowerCase()))
              .map((doc, idx) => (
                <span
                  key={`${doc}-${idx}`}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    padding: '6px 10px',
                    borderRadius: '6px',
                    backgroundColor: '#f8fafc',
                    border: '1px solid #e2e8f0',
                    color: '#334155',
                    fontSize: '12px',
                    fontWeight: 600
                  }}
                >
                  {doc}
                </span>
              ))}
          </div>
        </div>
      )}
    </div>
  );
};
