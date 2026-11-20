// Converts rows from the W2W API into the entry shape src/policy.js already scores,
// so live data goes through exactly the same rules as pasted data.

// W2W gives all-day time off no shift time; the paste parser falls back to the same dinner shift
export const DEFAULT_SHIFT_TIME = '5:15pm - 9:05pm';

const NAMED_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

// W2W sends comments HTML-encoded ("I&#8217;m"). Decoded as plain text only - never parsed as HTML.
export function decodeEntities(text) {
  return String(text ?? '').replace(/&(?:#(\d{1,7})|#x([0-9a-f]{1,6})|([a-z]+));/gi, (whole, dec, hex, named) => {
    if (named) return NAMED_ENTITIES[named.toLowerCase()] ?? whole;
    const code = dec ? parseInt(dec, 10) : parseInt(hex, 16);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

// Names end up in the Google Sheets script, so keep only name characters: drops W2W's "(deleted)"
// tag and anything that could start a spreadsheet formula (=, +, -, @)
export function cleanNamePart(value) {
  return decodeEntities(value)
    .replace(/\([^)]*\)/g, ' ')
    .replace(/[^\p{L}\p{M}\s'’.-]/gu, '')
    .replace(/^[^\p{L}]+/u, '')
    .replace(/\s+/g, ' ')
    .trim();
}

// "Last, First" - the format the NS-C Log uses
export function sheetName(row) {
  const last = cleanNamePart(row.LAST_NAME);
  const first = cleanNamePart(row.FIRST_NAME);
  return last && first ? `${last}, ${first}` : last || first;
}

// "10/17/2026" -> local Date
export function parseW2WDate(value) {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(value ?? '').trim());
  if (!match) return null;
  const d = new Date(+match[3], +match[1] - 1, +match[2]);
  return d.getMonth() === +match[1] - 1 ? d : null;
}

// "10/4/2026 4:36:01 PM" -> local Date
export function parseW2WTimestamp(value) {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([ap])m$/i.exec(String(value ?? '').trim());
  if (!match) return null;
  let hour = +match[4] % 12;
  if (match[7].toLowerCase() === 'p') hour += 12;
  const d = new Date(+match[3], +match[1] - 1, +match[2], hour, +match[5], +(match[6] || 0));
  return isNaN(d) ? null : d;
}

function isPartialDay(row) {
  if (row.PARTIAL_DAY) return String(row.PARTIAL_DAY).toUpperCase() === 'Y';
  return !(/^12(:00)?am$/i.test(row.START_TIME || '') && /^11:59pm$/i.test(row.END_TIME || ''));
}

// One ApprovedTimeOff row -> a call-off entry for AttendancePolicyEngine. Returns null if unusable.
// notes lists anything a manager should double-check before trusting the result.
export function timeOffToCalloffEntry(row) {
  const shiftDate = parseW2WDate(row.START_DATE);
  const name = sheetName(row);
  if (!shiftDate || !name) return null;

  const notes = [];
  const partial = isPartialDay(row) && row.START_TIME && row.END_TIME;
  if (!partial) notes.push('All-day request: shift time assumed to be 5:15pm');

  const endDate = parseW2WDate(row.END_DATE);
  if (endDate && endDate > shiftDate) notes.push(`Covers several days (through ${row.END_DATE}): only the first is listed`);

  const requestedDate = parseW2WTimestamp(row.WHEN_REQUESTED_TS);
  if (!requestedDate) notes.push('Request time missing: treated as no notice');

  return {
    key: `timeoff:${row.TIMEOFF_ID ?? `${name}|${row.START_DATE}|${row.START_TIME}`}`,
    name,
    shiftDate,
    shiftTime: partial ? `${row.START_TIME} - ${row.END_TIME}` : DEFAULT_SHIFT_TIME,
    requestedDate,
    comment: decodeEntities(row.DESCRIPTION).trim(),
    isPickup: false,
    isHostShift: false,
    notes
  };
}

export function timeOffToCalloffEntries(rows) {
  return rows.map(timeOffToCalloffEntry).filter(Boolean);
}
