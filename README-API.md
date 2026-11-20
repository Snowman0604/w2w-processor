# W2W Live Data page (API)

A separate page (`/live.html`) that reads live data from the WhenToWork API. The existing
Attendance Helper (`/`) is unchanged and does not depend on any of this.

## How it fits together

```
Browser (live.html)  ──►  /api/w2w  (our small server function)  ──►  WhenToWork API
   sends: passcode           holds: API key                              returns: JSON
   gets: trimmed rows        allows: 4 named data types only
```

The API key lives only on the server. The browser never receives it.

## Setup

You need three values:

| Name | What it is |
|---|---|
| `W2W_API_KEY` | The key from W2W **Settings > Pro > API Configure** ("Your current key"). |
| `W2W_API_BASE_URL` | Any endpoint URL copied from that page with **"Include Key in the URL" unchecked**. |
| `W2W_PAGE_PASSCODE` | A passcode you invent, **at least 12 characters** (the server refuses shorter ones). Anyone using the live page must type it. |

### Run it on your computer

1. Copy `.env.example` to `.env.local` and fill in the three values.
2. `npm install`, then `npm run dev`.
3. Open http://localhost:5173/live.html, enter the passcode, press **Fetch from W2W**.

`.env.local` is in `.gitignore`. Never put the key in any other file.

### Deploy (Vercel)

1. Import the GitHub repo at vercel.com (framework preset: Vite). The `api/` folder is picked up automatically.
2. Project **Settings > Environment Variables**: add the three names above, then redeploy.
3. Open `https://<your-site>/live.html`.

On a host with no server functions (for example GitHub Pages) the processor still works, but the
live page will report that the secure API function is not running.

## Files

| File | Role |
|---|---|
| `server/w2w.js` | All server logic: allowed data types and fields, validation, the call to W2W. |
| `api/w2w.js` | Vercel wrapper around `server/w2w.js`. |
| `server/devPlugin.js` | Serves the same `/api/w2w` during `npm run dev`. |
| `src/live/w2wClient.js` | Browser helper that calls `/api/w2w`. |
| `src/live/views.js` | What the page can show (one entry per table). |
| `src/live/LivePage.jsx` | Page shell: passcode gate and the list of sections. |
| `src/live/DailyProcessor.jsx` | Daily flow: live call-offs + pasted pickups, scored by `src/policy.js`, exported as the Sheets script. |
| `src/live/adapters.js` | Turns W2W rows into the entries `src/policy.js` scores; cleans names and comments. |
| `src/live/RawData.jsx` | Connection test tables. |
| `src/w2wParser.js`, `src/sheetsScript.js` | Paste parser and Sheets-script builder, shared with the Attendance Helper. |
| `vercel.json` | Security headers for the whole site (no inline scripts, no framing). |

To expose another W2W call or field: add it to `RESOURCES` in `server/w2w.js`, then add a view in
`src/live/views.js`.

## Protections on the passcode

- Wrong passcodes are counted per visitor address; after 10 in 10 minutes that address is blocked for a while.
  On Vercel this count is per running server copy, so treat it as a speed bump - the 12+ character
  passcode is what makes guessing impractical.
- Change the passcode by editing `W2W_PAGE_PASSCODE` (and redeploying on Vercel).

## If the key leaks

W2W **Settings > Pro > API Configure > "Cancel this key and generate new key"**, then update
`W2W_API_KEY` in `.env.local` and on Vercel.
