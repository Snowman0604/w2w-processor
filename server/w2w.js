// Server-side gateway to the WhenToWork (W2W) read-only API.
// Runs only on the server (Vercel function / Vite dev server) - never import this from src/.
// The browser asks for a named resource; this module holds the key, calls W2W, and returns trimmed rows.
import { createHash, timingSafeEqual } from 'node:crypto';

const MAX_RANGE_DAYS = 31; // W2W rejects date ranges over 31 days
const UPSTREAM_TIMEOUT_MS = 15000;
const MIN_PASSCODE_LENGTH = 12; // long enough that guessing is hopeless even without rate limiting
const MAX_FAILED_ATTEMPTS = 10; // wrong passcodes allowed per address...
const LOCKOUT_WINDOW_MS = 10 * 60 * 1000; // ...within this long

// The only W2W calls the browser can reach, and the only fields each one returns.
// To expose more data later, add a resource (or a field) here - nothing else is forwarded.
export const RESOURCES = {
  employees: {
    path: 'EmployeeList',
    dated: false,
    fields: ['W2W_EMPLOYEE_ID', 'EMPLOYEE_NUMBER', 'FIRST_NAME', 'LAST_NAME']
  },
  positions: {
    path: 'PositionList',
    dated: false,
    fields: ['POSITION_ID', 'POSITION_NAME']
  },
  shifts: {
    path: 'AssignedShiftList',
    dated: true,
    fields: ['SHIFT_ID', 'PUBLISHED', 'W2W_EMPLOYEE_ID', 'FIRST_NAME', 'LAST_NAME',
             'START_DATE', 'START_TIME', 'END_DATE', 'END_TIME', 'DURATION',
             'POSITION_ID', 'POSITION_NAME', 'CATEGORY_NAME', 'DESCRIPTION', 'LAST_CHANGED_TS']
  },
  timeoff: {
    path: 'ApprovedTimeOff',
    dated: true,
    fields: ['TIMEOFF_ID', 'W2W_EMPLOYEE_ID', 'FIRST_NAME', 'LAST_NAME', 'DESCRIPTION', 'PARTIAL_DAY',
             'START_DATE', 'START_TIME', 'END_DATE', 'END_TIME', 'WHEN_REQUESTED_TS']
  }
};

const fail = (status, error) => ({ status, body: { ok: false, error } });

// Accepts the base (".../api") or any endpoint URL copied from W2W's API Configure page
export function resolveBaseUrl(raw) {
  const match = (raw || '').trim().match(/^(https:\/\/[^?#\s]*?\/api)(?:[/?#]|$)/i);
  if (!match) return null;
  const host = new URL(match[1]).hostname.toLowerCase();
  // Only ever send the key to W2W itself
  if (!/(^|\.)(whentowork|when2work)\.com$/.test(host)) return null;
  return match[1];
}

// mm/dd/yyyy, the format W2W's START_DATE / END_DATE take
export function parseApiDate(value) {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(value || '');
  if (!match) return null;
  const [month, day, year] = [+match[1], +match[2], +match[3]];
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCMonth() === month - 1 && d.getUTCDate() === day ? d : null;
}

function passcodeMatches(given, expected) {
  const digest = s => createHash('sha256').update(String(s)).digest();
  return timingSafeEqual(digest(given), digest(expected));
}

// Slows passcode guessing: counts wrong passcodes per client address and blocks after too many.
// Kept in memory, so on serverless it is best-effort (each warm instance counts separately) -
// the passcode length rule above is what actually makes guessing impractical.
export function createThrottle({ max = MAX_FAILED_ATTEMPTS, windowMs = LOCKOUT_WINDOW_MS, now = Date.now } = {}) {
  const failures = new Map(); // address -> { count, resetAt }
  const current = id => {
    const entry = failures.get(id);
    if (entry && entry.resetAt <= now()) { failures.delete(id); return null; }
    return entry || null;
  };
  return {
    isBlocked: id => (current(id)?.count || 0) >= max,
    recordFailure(id) {
      if (failures.size > 5000) failures.clear(); // bound memory under a flood of addresses
      const entry = current(id) || { count: 0, resetAt: now() + windowMs };
      entry.count++;
      failures.set(id, entry);
    }
  };
}
const throttle = createThrottle();

// W2W's docs list the fields but not the JSON envelope, so accept a bare array or an object wrapping one
export function extractRows(data) {
  if (Array.isArray(data)) return data;
  if (data && typeof data === 'object') {
    const lists = Object.values(data).filter(Array.isArray);
    if (lists.length === 1) return lists[0];
  }
  return null;
}

// Keep only the allowlisted fields (matched case-insensitively, returned under the documented names)
export function pickFields(row, fields) {
  const byUpper = {};
  Object.keys(row || {}).forEach(k => { byUpper[k.toUpperCase()] = row[k]; });
  const out = {};
  fields.forEach(f => { if (f in byUpper) out[f] = byUpper[f]; });
  return out;
}

// query: { resource, start, end, position }  passcode: what the visitor typed  env: process.env-like
export async function handleW2WRequest({ query = {}, passcode, env = {}, fetchImpl = fetch }) {
  const key = (env.W2W_API_KEY || '').trim();
  const base = resolveBaseUrl(env.W2W_API_BASE_URL);
  const expectedPasscode = (env.W2W_PAGE_PASSCODE || '').trim();

  if (!key || !expectedPasscode || !env.W2W_API_BASE_URL) {
    return fail(500, 'The server is not set up yet: W2W_API_KEY, W2W_API_BASE_URL and W2W_PAGE_PASSCODE must all be set (see README-API.md).');
  }
  if (expectedPasscode.length < MIN_PASSCODE_LENGTH) {
    return fail(500, `W2W_PAGE_PASSCODE is too short to be safe. Set one with at least ${MIN_PASSCODE_LENGTH} characters, then restart or redeploy.`);
  }
  if (!base) {
    return fail(500, 'W2W_API_BASE_URL is not a WhenToWork API address. Copy an endpoint URL from W2W Settings > Pro > API Configure.');
  }
  if (!passcode || !passcodeMatches(passcode, expectedPasscode)) {
    return fail(401, 'Wrong or missing page passcode.');
  }

  const resource = Object.hasOwn(RESOURCES, query.resource) ? RESOURCES[query.resource] : null;
  if (!resource) {
    return fail(400, `Unknown data type "${String(query.resource || '').slice(0, 40)}". Available: ${Object.keys(RESOURCES).join(', ')}.`);
  }

  const params = new URLSearchParams();
  if (resource.dated) {
    const start = parseApiDate(query.start);
    const end = parseApiDate(query.end);
    if (!start || !end) return fail(400, 'Start and end dates are required, as mm/dd/yyyy.');
    const days = (end - start) / 86400000 + 1; // counting both the start and end day
    if (days < 1) return fail(400, 'The end date is before the start date.');
    if (days > MAX_RANGE_DAYS) return fail(400, `WhenToWork allows at most ${MAX_RANGE_DAYS} days per request.`);
    params.set('START_DATE', query.start);
    params.set('END_DATE', query.end);
    if (query.position) {
      if (!/^\d+$/.test(query.position)) return fail(400, 'Position must be a numeric position ID.');
      params.set('POSITION', query.position);
    }
  }

  let response, text;
  try {
    // Key goes in the "key" header, not the URL, so it stays out of logs and history
    response = await fetchImpl(`${base}/${resource.path}${params.size ? `?${params}` : ''}`, {
      method: 'GET',
      headers: { key, Accept: 'application/json' },
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS)
    });
    text = await response.text();
  } catch (e) {
    const timedOut = e?.name === 'TimeoutError' || e?.name === 'AbortError';
    return fail(502, timedOut ? 'WhenToWork did not respond in time. Try again.' : 'Could not reach WhenToWork. Check W2W_API_BASE_URL and the network.');
  }

  let rows = null;
  try { rows = extractRows(JSON.parse(text)); } catch { /* not JSON - reported below */ }

  if (!response.ok || !rows) {
    // W2W's own message is the most useful clue (bad key, IP not allowed...), minus the key if echoed
    const detail = text.replace(/<[^>]*>/g, ' ').split(key).join('[key]').replace(/\s+/g, ' ').trim().slice(0, 200);
    return fail(502, `WhenToWork rejected the request (HTTP ${response.status}).${detail ? ` It said: "${detail}"` : ''} Check the API key, that API access is enabled, and any IP restriction.`);
  }

  return {
    status: 200,
    body: { ok: true, resource: query.resource, count: rows.length, rows: rows.map(r => pickFields(r, resource.fields)) }
  };
}

// Shared by the Vercel function and the Vite dev server: Node (req, res) in, JSON out
export async function respond(req, res, env) {
  const send = ({ status, body }) => {
    res.statusCode = status;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.end(JSON.stringify(body));
  };
  if (req.method !== 'GET') return send(fail(405, 'Only GET is supported.'));
  // Vercel sets x-real-ip itself, so a visitor cannot fake it to dodge the lockout
  const client = String(req.headers['x-real-ip'] || req.socket?.remoteAddress || 'unknown');
  if (throttle.isBlocked(client)) {
    return send(fail(429, 'Too many wrong passcodes. Wait 10 minutes and try again.'));
  }
  try {
    const url = new URL(req.url, 'http://localhost');
    const result = await handleW2WRequest({
      query: Object.fromEntries(url.searchParams),
      passcode: req.headers['x-page-passcode'],
      env
    });
    if (result.status === 401) throttle.recordFailure(client);
    send(result);
  } catch {
    send(fail(500, 'Unexpected server error.'));
  }
}
