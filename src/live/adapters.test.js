import { test } from 'node:test';
import assert from 'node:assert/strict';
import { cleanNamePart, decodeEntities, parseW2WTimestamp, sheetName, timeOffToCalloffEntry, DEFAULT_SHIFT_TIME } from './adapters.js';
import { AttendancePolicyEngine } from '../policy.js';
import { buildGoogleSheetsScript, buildWoExpirationEntries } from '../sheetsScript.js';

const row = (over = {}) => ({
  TIMEOFF_ID: 1, FIRST_NAME: 'Emely', LAST_NAME: 'Hernandez', DESCRIPTION: 'sick', PARTIAL_DAY: 'N',
  START_DATE: '10/17/2026', START_TIME: '12am', END_DATE: '10/17/2026', END_TIME: '11:59pm',
  WHEN_REQUESTED_TS: '10/17/2026 7:35:27 AM', ...over
});
const classify = entry => AttendancePolicyEngine.determineInfractionType(entry, { nsCWindow: 48 });

test('timestamps parse in W2W\'s format, including noon and midnight', () => {
  assert.deepEqual(parseW2WTimestamp('10/4/2026 4:36:01 PM'), new Date(2026, 9, 4, 16, 36, 1));
  assert.deepEqual(parseW2WTimestamp('10/27/2026 12:45:05 AM'), new Date(2026, 9, 27, 0, 45, 5));
  assert.deepEqual(parseW2WTimestamp('10/21/2026 12:51:58 PM'), new Date(2026, 9, 21, 12, 51, 58));
  assert.equal(parseW2WTimestamp('yesterday'), null);
});

test('all-day sick call-off: default shift time, flagged, scored by the existing engine', () => {
  const entry = timeOffToCalloffEntry(row());
  assert.equal(entry.name, 'Hernandez, Emely');
  assert.deepEqual(entry.shiftDate, new Date(2026, 9, 17));
  assert.equal(entry.shiftTime, DEFAULT_SHIFT_TIME);
  assert.equal(entry.notes.length, 1);
  assert.equal(classify(entry).type, 'NS/S');
});

test('partial-day request uses its own times; a prelim comment is excused before the new rules', () => {
  const entry = timeOffToCalloffEntry(row({
    PARTIAL_DAY: 'Y', START_DATE: '10/20/2026', END_DATE: '10/20/2026', START_TIME: '5:15pm', END_TIME: '9:05pm',
    DESCRIPTION: 'Hello! I have Chem2090 Prelim on Tues 10/20 at 7:30pm.', WHEN_REQUESTED_TS: '10/18/2026 11:39:07 AM'
  }));
  assert.equal(entry.shiftTime, '5:15pm - 9:05pm');
  assert.deepEqual(entry.notes, []);
  assert.equal(classify(entry).type, 'Prelim');
});

test('late notice is scored from the real request time', () => {
  const late = timeOffToCalloffEntry(row({ DESCRIPTION: 'I&#8217;m a bit busy, can&#8217;t make it', WHEN_REQUESTED_TS: '10/16/2026 7:00:58 PM' }));
  assert.equal(late.comment, 'I’m a bit busy, can’t make it');
  assert.equal(classify(late).type, 'NS/LC');
  const early = timeOffToCalloffEntry(row({ DESCRIPTION: 'out of town', WHEN_REQUESTED_TS: '10/4/2026 4:36:01 PM' }));
  assert.equal(classify(early).type, 'NS/C');
});

test('multi-day and missing-request-time rows are flagged for review', () => {
  const multi = timeOffToCalloffEntry(row({ END_DATE: '10/19/2026' }));
  assert.match(multi.notes.join(' '), /several days/);
  const noTs = timeOffToCalloffEntry(row({ WHEN_REQUESTED_TS: '' }));
  assert.equal(noTs.requestedDate, null);
  assert.match(noTs.notes.join(' '), /Request time missing/);
  assert.equal(timeOffToCalloffEntry(row({ START_DATE: 'soon' })), null);
});

test('names: "(deleted)" tag removed, formula and markup characters stripped', () => {
  assert.equal(sheetName({ LAST_NAME: 'Isaacs (deleted)', FIRST_NAME: 'Ali' }), 'Isaacs, Ali');
  assert.equal(sheetName({ LAST_NAME: 'Dcunha', FIRST_NAME: 'Nicole Esther' }), 'Dcunha, Nicole Esther');
  assert.equal(sheetName({ LAST_NAME: "O'Brien-Smith", FIRST_NAME: 'Zoë' }), "O'Brien-Smith, Zoë");
  assert.equal(cleanNamePart('=HYPERLINK("http://evil","x")'), 'HYPERLINK');
  assert.equal(cleanNamePart('+1-@cmd'), 'cmd');
  assert.equal(cleanNamePart('<img src=x onerror=alert(1)>'), 'img srcx onerroralert');
});

test('entities decode to text only; unknown ones are left alone', () => {
  assert.equal(decodeEntities('a &amp; b &#60;b&#62; &#x27;q&#x27; &bogus;'), "a & b <b> 'q' &bogus;");
});

test('hostile text cannot break out of the generated Google Sheets script', () => {
  const hostile = '"}]; SpreadsheetApp.getActive().deleteSheet(x); //';
  const entry = { ...timeOffToCalloffEntry(row()), name: hostile, infraction: 'NS/C', points: 1, isCancelled: false };
  const script = buildGoogleSheetsScript([entry], buildWoExpirationEntries([entry]));
  // The whole script still parses as one function, and the name survives only as an inert string value
  assert.doesNotThrow(() => new Function(script));
  assert.equal(script.match(/^function /gm).length, 1);
  const embedded = JSON.parse(script.match(/const entries = (\[[\s\S]*?\]);\n  const woExpiration/)[1]);
  assert.deepEqual(embedded.map(e => e.name), [hostile]);
});
