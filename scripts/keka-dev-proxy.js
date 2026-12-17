/**
 * Local-dev-only proxy for Keka API (reads credentials from .env).
 * Run with: node scripts/keka-dev-proxy.js
 * Keeps Keka secrets out of the browser and avoids CORS during `npm run serve`.
 */
const http = require('http');
const fs = require('fs');
const path = require('path');

function loadEnvFile() {
  const envPath = path.resolve(__dirname, '..', '.env');
  if (!fs.existsSync(envPath)) return;
  const lines = fs.readFileSync(envPath, 'utf8').split(/\r?\n/);
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) continue;
    const eqIdx = trimmed.indexOf('=');
    if (eqIdx === -1) continue;
    const key = trimmed.slice(0, eqIdx).trim();
    const val = trimmed.slice(eqIdx + 1).trim().replace(/^["']|["']$/g, '');
    if (key && !(key in process.env)) {
      process.env[key] = val;
    }
  }
}

loadEnvFile();

const PORT = Number(process.env.KEKA_PROXY_PORT || 3001);
let cachedToken = null;
let tokenExpiresAt = 0;

async function getAccessToken() {
  if (cachedToken && Date.now() < tokenExpiresAt - 60000) {
    return cachedToken;
  }

  const clientId = process.env.KEKA_CLIENT_ID;
  const clientSecret = process.env.KEKA_CLIENT_SECRET;
  const apiKey = process.env.KEKA_API_KEY;
  const tokenUrl = process.env.KEKA_TOKEN_URL || 'https://login.keka.com/connect/token';
  const grantType = process.env.KEKA_GRANT_TYPE || 'kekaapi';
  const scope = process.env.KEKA_SCOPE || 'kekaapi';

  if (!clientId || !clientSecret || !apiKey) {
    return null;
  }

  const body = new URLSearchParams({
    grant_type: grantType,
    scope,
    client_id: clientId,
    client_secret: clientSecret,
    api_key: apiKey
  });

  const res = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: body.toString()
  });

  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Keka token error (${res.status}): ${text}`);
  }

  const data = await res.json();
  cachedToken = data.access_token;
  tokenExpiresAt = Date.now() + Number(data.expires_in || 3600) * 1000;
  return cachedToken;
}

function extractGroupTitle(groups, groupType) {
  if (!Array.isArray(groups)) return '';
  const match = groups.find((g) => g && Number(g.groupType) === groupType);
  return match && match.title ? String(match.title).trim() : '';
}

function extractCustomFieldValue(customFields, titleMatch) {
  if (!Array.isArray(customFields)) return '';
  const lowerTitle = titleMatch.toLowerCase();
  const field = customFields.find(
    (f) => f && f.title && String(f.title).toLowerCase() === lowerTitle
  );
  if (!field || field.value === undefined || field.value === null) return '';
  if (Array.isArray(field.value)) {
    return field.value
      .map((v) => (typeof v === 'object' && v ? v.name || v.title || v.value || '' : String(v)))
      .filter(Boolean)
      .join(', ');
  }
  if (typeof field.value === 'object') {
    return String(field.value.name || field.value.title || field.value.value || '').trim();
  }
  return String(field.value).trim();
}

function mapRawKekaEmployee(emp) {
  const mgr = emp.reportsTo || emp.reportingManager || emp.manager || {};
  const department =
    (emp.department && emp.department.name) ||
    (typeof emp.department === 'string' ? emp.department : '') ||
    extractGroupTitle(emp.groups, 2);
  const businessUnit =
    (emp.businessUnit && emp.businessUnit.name) ||
    (typeof emp.businessUnit === 'string' ? emp.businessUnit : '') ||
    extractGroupTitle(emp.groups, 1);
  const location =
    (emp.location && emp.location.name) ||
    (typeof emp.location === 'string' ? emp.location : '') ||
    extractGroupTitle(emp.groups, 3);
  const rawCustomDu = extractCustomFieldValue(emp.customFields, 'Delivery Unit');
  const du =
    (emp.du && emp.du.name) ||
    (typeof emp.du === 'string' ? emp.du : '') ||
    (rawCustomDu && rawCustomDu.toLowerCase() !== 'not available' ? rawCustomDu : '') ||
    extractGroupTitle(emp.groups, 6);

  return {
    id: emp.id,
    employeeNumber: emp.employeeNumber || '',
    firstName: emp.firstName || '',
    lastName: emp.lastName || '',
    displayName: emp.displayName || `${emp.firstName || ''} ${emp.lastName || ''}`.trim(),
    email: (emp.email || emp.workEmail || '').toLowerCase(),
    jobTitle: (emp.jobTitle && emp.jobTitle.title) || emp.jobTitle || '',
    department,
    du,
    businessUnit,
    location,
    reportingManager:
      mgr.email || mgr.displayName
        ? {
            id: mgr.id,
            name: mgr.displayName || `${mgr.firstName || ''} ${mgr.lastName || ''}`.trim(),
            email: (mgr.email || '').toLowerCase()
          }
        : undefined
  };
}

let cachedEmployees = null;
let employeesExpiresAt = 0;

async function fetchAllKekaEmployees(token) {
  if (cachedEmployees && Date.now() < employeesExpiresAt) {
    return cachedEmployees;
  }

  const baseUrl = (process.env.KEKA_BASE_URL || '').replace(/\/+$/, '');
  if (!baseUrl) {
    throw new Error('KEKA_BASE_URL is not configured in .env');
  }

  const all = [];
  const pageSize = 200;
  let pageNumber = 1;
  let totalPages = 1;

  do {
    const url = `${baseUrl}/hris/employees?include=manager,department,location&employmentStatus=Working&pageNumber=${pageNumber}&pageSize=${pageSize}`;
    const res = await fetch(url, {
      headers: {
        Authorization: `Bearer ${token}`,
        accept: 'application/json'
      }
    });

    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Keka employees error (${res.status}): ${text}`);
    }

    const payload = await res.json();
    const list = Array.isArray(payload.data) ? payload.data : Array.isArray(payload) ? payload : [];
    all.push(...list);

    totalPages = Number(payload.totalPages || 1);
    if (list.length === 0) break;
    pageNumber += 1;
  } while (pageNumber <= totalPages && pageNumber <= 20);

  cachedEmployees = all;
  employeesExpiresAt = Date.now() + 5 * 60 * 1000;
  return all;
}

async function fetchKekaEmployee(email, token) {
  const list = await fetchAllKekaEmployees(token);
  const lower = (email || '').toLowerCase().trim();
  const emp = list.find((e) => (e.email || e.workEmail || '').toLowerCase().trim() === lower);
  return emp ? mapRawKekaEmployee(emp) : null;
}

function sendJson(res, status, data) {
  res.writeHead(status, {
    'Content-Type': 'application/json',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Allow-Private-Network': 'true'
  });
  res.end(JSON.stringify(data));
}

const server = http.createServer(async (req, res) => {
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Access-Control-Allow-Private-Network': 'true'
    });
    res.end();
    return;
  }

  if (req.method !== 'POST' || req.url !== '/keka') {
    sendJson(res, 404, { error: 'Not found. POST /keka' });
    return;
  }

  let rawBody = '';
  req.on('data', (chunk) => {
    rawBody += chunk;
  });

  req.on('end', async () => {
    try {
      const body = rawBody ? JSON.parse(rawBody) : {};
      const action = body.action || 'employee';
      const token = await getAccessToken();
      if (!token) {
        sendJson(res, 503, { error: 'Keka credentials not configured in .env; use fallback.' });
        return;
      }

      if (action === 'search') {
        const q = (body.query || '').toLowerCase().trim();
        if (!q) {
          sendJson(res, 200, []);
          return;
        }
        const list = await fetchAllKekaEmployees(token);
        const matches = list
          .map(mapRawKekaEmployee)
          .filter(
            (e) =>
              (e.displayName || '').toLowerCase().includes(q) ||
              (e.email || '').toLowerCase().includes(q)
          )
          .slice(0, 15);
        sendJson(res, 200, matches);
        return;
      }

      if (action === 'team') {
        const mgrEmail = (body.managerEmail || '').toLowerCase().trim();
        const list = await fetchAllKekaEmployees(token);
        const team = list
          .map(mapRawKekaEmployee)
          .filter(
            (e) =>
              e.reportingManager &&
              ((e.reportingManager.email || '').toLowerCase() === mgrEmail ||
                (e.reportingManager.name || '').toLowerCase() === mgrEmail)
          );
        sendJson(res, 200, team);
        return;
      }

      const employee = await fetchKekaEmployee(body.email, token);
      if (!employee) {
        sendJson(res, 404, { error: 'Employee not found in Keka' });
        return;
      }

      sendJson(res, 200, employee);
    } catch (err) {
      sendJson(res, 500, { error: err.message || 'Keka proxy error' });
    }
  });
});

server.listen(PORT, () => {
  console.log(`[keka-dev-proxy] Listening on http://localhost:${PORT}/keka`);
});
