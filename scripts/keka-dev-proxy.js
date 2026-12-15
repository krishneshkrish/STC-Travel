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

async function fetchKekaEmployee(email, token) {
  const baseUrl = (process.env.KEKA_BASE_URL || '').replace(/\/+$/, '');
  if (!baseUrl) {
    throw new Error('KEKA_BASE_URL is not configured in .env');
  }

  const url = `${baseUrl}/hris/employees?include=manager,department,location&employmentStatus=Working`;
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
  const lower = (email || '').toLowerCase().trim();
  const emp = list.find((e) => (e.email || e.workEmail || '').toLowerCase().trim() === lower);
  if (!emp) return null;

  const mgr = emp.reportsTo || emp.reportingManager || emp.manager || {};
  return {
    id: emp.id,
    employeeNumber: emp.employeeNumber || '',
    firstName: emp.firstName || '',
    lastName: emp.lastName || '',
    displayName: emp.displayName || `${emp.firstName || ''} ${emp.lastName || ''}`.trim(),
    email: (emp.email || emp.workEmail || lower).toLowerCase(),
    jobTitle: (emp.jobTitle && emp.jobTitle.title) || emp.jobTitle || '',
    department: (emp.department && emp.department.name) || emp.department || '',
    businessUnit: (emp.businessUnit && emp.businessUnit.name) || emp.businessUnit || '',
    location: (emp.location && emp.location.name) || emp.location || '',
    reportingManager: mgr.email || mgr.displayName
      ? {
          id: mgr.id,
          name: mgr.displayName || `${mgr.firstName || ''} ${mgr.lastName || ''}`.trim(),
          email: (mgr.email || '').toLowerCase()
        }
      : undefined
  };
}

function sendJson(res, status, data) {
  res.writeHead(status, {
    'Content-Type': 'application/json',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type'
  });
  res.end(JSON.stringify(data));
}

const server = http.createServer(async (req, res) => {
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type'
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
      const { email } = rawBody ? JSON.parse(rawBody) : {};
      const token = await getAccessToken();
      if (!token) {
        sendJson(res, 503, { error: 'Keka credentials not configured in .env; use fallback.' });
        return;
      }

      const employee = await fetchKekaEmployee(email, token);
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
