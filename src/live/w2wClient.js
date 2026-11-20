// Browser-side client for the live page. Talks only to our own /api/w2w - it never sees the W2W key.

const PASSCODE_KEY = 'w2w-page-passcode';

// Kept for this browser tab only, so it is gone when the tab closes
export const passcodeStore = {
  get() { try { return sessionStorage.getItem(PASSCODE_KEY) || ''; } catch { return ''; } },
  set(value) { try { sessionStorage.setItem(PASSCODE_KEY, value); } catch { /* private mode */ } },
  clear() { try { sessionStorage.removeItem(PASSCODE_KEY); } catch { /* private mode */ } }
};

export class W2WError extends Error {
  constructor(message, status) {
    super(message);
    this.status = status;
  }
}

// Date -> mm/dd/yyyy, the format W2W takes
export function toApiDate(date) {
  const pad = n => String(n).padStart(2, '0');
  return `${pad(date.getMonth() + 1)}/${pad(date.getDate())}/${date.getFullYear()}`;
}

// resource: a key of RESOURCES in server/w2w.js; params: { start, end, position }
export async function fetchW2W(resource, params = {}, passcode = passcodeStore.get()) {
  const query = new URLSearchParams({ resource });
  Object.entries(params).forEach(([k, v]) => { if (v) query.set(k, v); });

  // Browsers refuse to send odd characters in a header, so such a passcode can never be right
  if (!/^[\x20-\x7e]{1,200}$/.test(passcode)) throw new W2WError('Wrong or missing page passcode.', 401);

  let response;
  try {
    response = await fetch(`/api/w2w?${query}`, { headers: { 'X-Page-Passcode': passcode } });
  } catch {
    throw new W2WError('Could not reach the server. Check your internet connection and try again.', 0);
  }

  let body = null;
  try { body = await response.json(); } catch { /* not JSON - handled below */ }

  if (!body) {
    // Plain static hosting (or the old build) answers /api/w2w with an HTML page instead of JSON
    throw new W2WError(`The secure API function is not running here (HTTP ${response.status}). Use "npm run dev" locally or deploy to Vercel - see README-API.md.`, response.status);
  }
  if (!response.ok || !body.ok) {
    throw new W2WError(body.error || `Request failed (HTTP ${response.status}).`, response.status);
  }
  return body.rows;
}
