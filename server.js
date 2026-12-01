/**
 * DSR / WSR Report Generator — Zero-Dependency Local Server & Jira/Zephyr Proxy
 *
 * Uses ONLY Node.js built-in modules (http, fs, path, url) — no `npm install` needed!
 * Requires Node.js 18+ (built-in fetch).
 *
 * Why this local proxy is included:
 * Corporate Jira Data Center & Zephyr endpoints normally block direct browser fetch()
 * requests via CORS and may use enterprise SSL certificates. Running `node server.js`
 * serves the basic HTML/CSS/JS app on http://localhost:8090 and forwards read-only
 * Jira/Zephyr requests using credentials held strictly in RAM (never written to disk).
 */

const http = require('http');
const fs = require('fs');
const path = require('path');
const { URL } = require('url');

// Lightweight .env loader (no external dotenv dependency required)
function loadDotEnv() {
  const envPath = path.join(__dirname, '.env');
  if (!fs.existsSync(envPath)) return;
  try {
    const lines = fs.readFileSync(envPath, 'utf8').split(/\r?\n/);
    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line || line.startsWith('#')) continue;
      const eqIdx = line.indexOf('=');
      if (eqIdx === -1) continue;
      const key = line.slice(0, eqIdx).trim();
      let val = line.slice(eqIdx + 1).trim();
      if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
        val = val.slice(1, -1);
      }
      if (key && process.env[key] === undefined) {
        process.env[key] = val;
      }
    }
  } catch (err) {
    console.warn('[WARN] Could not read .env file:', err.message);
  }
}

loadDotEnv();

if (process.env.ALLOW_INSECURE_TLS === '1' || process.env.ALLOW_INSECURE_TLS === 'true') {
  process.env.NODE_TLS_REJECT_UNAUTHORIZED = '0';
  console.warn('[WARN] ALLOW_INSECURE_TLS is enabled for local corporate certificate support.');
}

const PORT = Number(process.env.PORT) || 8090;
const ROOT_DIR = __dirname;

// In-memory session only (cleared automatically when server stops)
let activeSession = null;

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.ico': 'image/x-icon',
  '.txt': 'text/plain; charset=utf-8'
};

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function cleanBaseUrl(raw) {
  const parsed = new URL(String(raw || '').trim());
  if (!['http:', 'https:'].includes(parsed.protocol)) {
    throw new Error('Only HTTP and HTTPS Jira Base URLs are allowed.');
  }
  return parsed.toString().replace(/\/+$/, '');
}

function sendJson(res, statusCode, payload) {
  if (res.writableEnded || res.destroyed) return;
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff'
  });
  res.end(body);
}

function readJsonBody(req, maxBytes = 10 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', chunk => {
      size += chunk.length;
      if (size > maxBytes) {
        reject(new Error('Request body too large.'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      const raw = Buffer.concat(chunks).toString('utf8');
      if (!raw.trim()) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch {
        reject(new Error('Invalid JSON payload.'));
      }
    });
    req.on('error', reject);
  });
}

function buildAuthHeaders(session, extraHeaders = {}) {
  const headers = {
    Accept: 'application/json',
    'Content-Type': 'application/json',
    'User-Agent': 'ZephyrApiClient/1.0',
    ...extraHeaders
  };

  if (session.authType === 'bearer') {
    headers.Authorization = `Bearer ${session.secret}`;
  } else {
    const encoded = Buffer.from(`${session.username}:${session.secret}`).toString('base64');
    headers.Authorization = `Basic ${encoded}`;
  }
  return headers;
}

/**
 * Validates that proxied endpoints only target Jira REST / Agile / Zephyr Data Center APIs
 * and are strictly read-only (GET or POST to /rest/api/.../search).
 */
function isAllowedEndpoint(method, endpoint) {
  const cleanEp = String(endpoint || '').trim();
  if (!cleanEp.startsWith('/rest/')) return false;
  if (cleanEp.includes('..')) return false;

  const upperMethod = String(method || 'GET').toUpperCase();
  if (upperMethod === 'GET') {
    return (
      cleanEp.startsWith('/rest/api/') ||
      cleanEp.startsWith('/rest/agile/') ||
      cleanEp.startsWith('/rest/zapi/') ||
      cleanEp.startsWith('/rest/zephyr/')
    );
  }
  if (upperMethod === 'POST') {
    // Allow POST only for Jira search (long JQL queries) or Zephyr ZQL search
    return (
      /^\/rest\/api\/(latest|2|3)\/search(\?.*)?$/.test(cleanEp) ||
      /^\/rest\/(zapi|zephyr)\/latest\/zql\//.test(cleanEp)
    );
  }
  return false;
}

async function forwardToJira(session, { endpoint, method = 'GET', body = null }) {
  if (!session) {
    const err = new Error('Not connected to Jira. Please connect first.');
    err.statusCode = 401;
    throw err;
  }

  const upperMethod = String(method || 'GET').toUpperCase();
  if (!isAllowedEndpoint(upperMethod, endpoint)) {
    const err = new Error(`Blocked disallowed or non-read-only endpoint: ${upperMethod} ${endpoint}`);
    err.statusCode = 403;
    throw err;
  }

  const targetUrl = session.baseUrl + endpoint;
  const maxRetries = 3;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    const fetchOpts = {
      method: upperMethod,
      headers: buildAuthHeaders(session)
    };
    if (upperMethod === 'POST' && body != null) {
      fetchOpts.body = typeof body === 'string' ? body : JSON.stringify(body);
    }

    let response;
    try {
      response = await fetch(targetUrl, fetchOpts);
    } catch (netErr) {
      const causeCode = netErr?.cause?.code || netErr?.code || '';
      const causeMsg = netErr?.cause?.message || netErr?.message || 'Network error';
      const isTls = /CERT|SSL|TLS|SELF_SIGNED|UNABLE_TO_VERIFY/i.test(`${causeCode} ${causeMsg}`);
      const hint = isTls
        ? ' Corporate SSL certificate rejected by Node. Set ALLOW_INSECURE_TLS=1 in .env and restart node server.js.'
        : '';
      const wrapped = new Error(`Network fetch failed (${causeCode || causeMsg}).${hint}`);
      wrapped.statusCode = 502;
      throw wrapped;
    }
    const textBody = await response.text();
    const contentType = response.headers.get('content-type') || '';

    let parsed;
    try {
      parsed = JSON.parse(textBody);
    } catch {
      parsed = null;
    }

    const isHtmlLoginPage =
      !parsed &&
      (contentType.includes('text/html') || /^\s*<!doctype html|^\s*<html/i.test(textBody));

    const errorMessage = isHtmlLoginPage
      ? 'Received HTML login/SSO page instead of JSON. Verify Jira Base URL, PAT/credentials, or corporate proxy authentication.'
      : parsed?.errorMessages?.join('; ') ||
        parsed?.message ||
        parsed?.error ||
        `Upstream returned HTTP ${response.status}`;

    const isRateLimited = response.status === 429 || /rate\s*limit/i.test(errorMessage);

    if (isRateLimited && attempt < maxRetries) {
      const retryAfterSec = Number(response.headers.get('retry-after'));
      const delayMs =
        Number.isFinite(retryAfterSec) && retryAfterSec > 0
          ? Math.min(retryAfterSec * 1000, 15000)
          : Math.min(2000 * Math.pow(2, attempt), 15000);
      console.warn(`[RATE-LIMIT] HTTP ${response.status} on ${endpoint}. Retrying in ${delayMs}ms...`);
      await sleep(delayMs);
      continue;
    }

    if (!response.ok || isHtmlLoginPage) {
      const err = new Error(errorMessage);
      err.statusCode = isHtmlLoginPage ? 401 : response.status;
      err.upstreamStatus = response.status;
      throw err;
    }

    return parsed !== null ? parsed : { raw: textBody };
  }
}

function serveStaticFile(req, res) {
  const parsedUrl = new URL(req.url, `http://localhost:${PORT}`);
  let relPath = decodeURIComponent(parsedUrl.pathname);
  if (relPath === '/' || relPath === '') relPath = '/index.html';

  const safePath = path.normalize(relPath).replace(/^(\.\.[/\\])+/, '');
  const absPath = path.join(ROOT_DIR, safePath);

  if (!absPath.startsWith(ROOT_DIR)) {
    res.writeHead(403, { 'Content-Type': 'text/plain' });
    res.end('Forbidden');
    return;
  }

  // Never serve sensitive files
  const baseName = path.basename(absPath).toLowerCase();
  if (baseName.startsWith('.env') || baseName === 'server.js') {
    res.writeHead(403, { 'Content-Type': 'text/plain' });
    res.end('Forbidden');
    return;
  }

  fs.stat(absPath, (err, stats) => {
    if (err || !stats.isFile()) {
      res.writeHead(404, { 'Content-Type': 'text/plain' });
      res.end('Not found');
      return;
    }

    const ext = path.extname(absPath).toLowerCase();
    const contentType = MIME_TYPES[ext] || 'application/octet-stream';
    res.writeHead(200, {
      'Content-Type': contentType,
      'Cache-Control': 'no-store'
    });
    fs.createReadStream(absPath).pipe(res);
  });
}

const server = http.createServer(async (req, res) => {
  try {
    const parsedUrl = new URL(req.url, `http://localhost:${PORT}`);
    const pathname = parsedUrl.pathname;

    // 1. Proxy health & default config
    if (req.method === 'GET' && pathname === '/api/status') {
      sendJson(res, 200, {
        proxyActive: true,
        connected: Boolean(activeSession),
        defaultJiraUrl: (process.env.JIRA_BASE_URL || '').trim(),
        user: activeSession
          ? {
              username: activeSession.username,
              displayName: activeSession.displayName,
              authType: activeSession.authType,
              baseUrl: activeSession.baseUrl
            }
          : null
      });
      return;
    }

    // 2. Connect & verify credentials against Jira (+ optional Zephyr check)
    if (req.method === 'POST' && pathname === '/api/connect') {
      const body = await readJsonBody(req);
      const authType = body.authType || 'bearer';
      const baseUrl = cleanBaseUrl(body.baseUrl);
      const username = String(body.username || '').trim();
      const secret = String(body.secret || '');

      if (!baseUrl || !secret) {
        sendJson(res, 400, { error: 'Jira Base URL and Password / PAT Token are required.' });
        return;
      }
      if (authType !== 'bearer' && !username) {
        sendJson(res, 400, { error: 'Login ID / Username is required for Basic or Cloud authentication.' });
        return;
      }

      const candidate = { baseUrl, username, secret, authType, displayName: username };

      // Verify Jira connection via /rest/api/latest/myself (fallback /rest/api/3/myself)
      let me;
      try {
        me = await forwardToJira(candidate, { endpoint: '/rest/api/latest/myself', method: 'GET' });
      } catch (firstErr) {
        try {
          me = await forwardToJira(candidate, { endpoint: '/rest/api/3/myself', method: 'GET' });
        } catch {
          throw firstErr;
        }
      }

      candidate.username = me.name || me.emailAddress || candidate.username || 'Jira User';
      candidate.displayName = me.displayName || candidate.username;
      activeSession = candidate;

      // Probe Zephyr availability (non-fatal if systemInfo returns 404 on some Zephyr versions)
      let zephyrInfo = { available: false, detail: 'Not verified yet' };
      try {
        const zInfo = await forwardToJira(activeSession, {
          endpoint: '/rest/zapi/latest/systemInfo',
          method: 'GET'
        });
        zephyrInfo = { available: true, systemInfo: zInfo };
      } catch (zErr) {
        // Fallback probe: testExecutionStatus endpoint
        try {
          const statuses = await forwardToJira(activeSession, {
            endpoint: '/rest/zapi/latest/util/testExecutionStatus',
            method: 'GET'
          });
          zephyrInfo = { available: true, statuses };
        } catch {
          zephyrInfo = {
            available: false,
            detail: `Zephyr probe returned: ${zErr.message}. You can still test specific Cycle/ZQL endpoints.`
          };
        }
      }

      console.log(`[CONNECT] Connected to ${activeSession.baseUrl} as ${activeSession.displayName} (${activeSession.authType})`);

      sendJson(res, 200, {
        connected: true,
        baseUrl: activeSession.baseUrl,
        username: activeSession.username,
        displayName: activeSession.displayName,
        authType: activeSession.authType,
        zephyr: zephyrInfo
      });
      return;
    }

    // 3. Disconnect & wipe credentials from RAM
    if (req.method === 'POST' && pathname === '/api/disconnect') {
      activeSession = null;
      sendJson(res, 200, { disconnected: true });
      return;
    }

    // 4. Generic read-only Jira & Zephyr API proxy
    if (req.method === 'POST' && pathname === '/api/proxy') {
      const body = await readJsonBody(req);
      const result = await forwardToJira(activeSession, {
        endpoint: body.endpoint,
        method: body.method || 'GET',
        body: body.body || null
      });
      sendJson(res, 200, result);
      return;
    }

    // 5. Static HTML / CSS / JS files
    if (req.method === 'GET') {
      serveStaticFile(req, res);
      return;
    }

    sendJson(res, 404, { error: 'Route not found' });
  } catch (err) {
    const status = Number(err.statusCode) || 500;
    console.error(`[ERROR] ${req.method} ${req.url} -> ${status}: ${err.message}`);
    sendJson(res, status, { error: err.message || 'Unexpected server error', statusCode: status });
  }
});

server.listen(PORT, 'localhost', () => {
  console.log('==========================================================');
  console.log(`  DSR / WSR Status Report Generator running!`);
  console.log(`  Open in browser: http://localhost:${PORT}`);
  console.log(`  Credentials stay in RAM only and clear on exit.`);
  console.log('==========================================================');
});
