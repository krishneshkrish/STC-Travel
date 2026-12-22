import * as React from 'react';

export interface IParsedGroupEmployee {
  name: string;
  email?: string;
}

export const parseGroupEmployeesList = (raw?: string): IParsedGroupEmployee[] => {
  if (!raw || typeof raw !== 'string') return [];
  const trimmed = raw.trim();
  if (!trimmed) return [];

  if (trimmed.charAt(0) === '[') {
    try {
      const parsed: unknown = JSON.parse(trimmed);
      if (Array.isArray(parsed)) {
        return parsed
          .map((item: unknown) => {
            if (typeof item === 'string') {
              return { name: item.trim() };
            }
            if (item && typeof item === 'object') {
              const obj = item as { name?: string; displayName?: string; email?: string };
              return {
                name: String(obj.name || obj.displayName || obj.email || '').trim(),
                email: obj.email ? String(obj.email).trim() : undefined
              };
            }
            return { name: '' };
          })
          .filter(x => Boolean(x.name));
      }
    } catch {
      // fall through to delimiter split
    }
  }

  return trimmed
    .split(/[;,\n]+/)
    .map(name => ({ name: name.trim() }))
    .filter(x => Boolean(x.name));
};

export const formatGroupEmployeesText = (raw?: string): string => {
  const list = parseGroupEmployeesList(raw);
  if (list.length === 0) return '';
  return list
    .map(e => (e.email ? `${e.name} (${e.email})` : e.name))
    .join(', ');
};

export interface IGroupEmployeesDetailProps {
  raisedMode?: string;
  onBehalfEmployee?: string;
  groupEmployees?: string;
  style?: React.CSSProperties;
}

const labelStyle: React.CSSProperties = {
  fontSize: '11px',
  fontWeight: 700,
  color: '#64748b',
  textTransform: 'uppercase',
  letterSpacing: '0.03em'
};

const valueStyle: React.CSSProperties = {
  fontSize: '14px',
  fontWeight: 600,
  color: '#0f172a',
  marginTop: '2px'
};

const subStyle: React.CSSProperties = {
  fontSize: '12.5px',
  color: '#475569',
  marginTop: '2px',
  lineHeight: 1.45,
  overflowWrap: 'anywhere'
};

export const GroupEmployeesDetail: React.FC<IGroupEmployeesDetailProps> = ({
  raisedMode,
  onBehalfEmployee,
  groupEmployees,
  style
}) => {
  const groupText = React.useMemo(() => formatGroupEmployeesText(groupEmployees), [groupEmployees]);
  const modeLabel = (raisedMode || '').trim() || (groupText ? 'Group' : '');
  const subParts = [onBehalfEmployee, groupText].filter(Boolean);

  if (!modeLabel && subParts.length === 0) {
    return null;
  }

  return (
    <div style={{ minWidth: 0, overflowWrap: 'anywhere', ...style }}>
      <div style={labelStyle}>Raised Mode</div>
      <div style={valueStyle}>{modeLabel || 'Self'}</div>
      {subParts.length > 0 && (
        <div style={subStyle}>{subParts.join(' • ')}</div>
      )}
    </div>
  );
};
