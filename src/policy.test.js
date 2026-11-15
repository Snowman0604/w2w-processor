import { test } from 'node:test';
import assert from 'node:assert/strict';
import { AttendancePolicyEngine, scoreInfractions, shouldShowMorrisonToggle, usesNewRules } from './policy.js';

const NO_MISSING = { nsc: 0, nslc: 0, nsnc: 0, nss: 0, nsls: 0 };
const TODAY = new Date(2026, 11, 5); // Dec 5, 2026: inside the make-up window for late-Nov / early-Dec shifts

const calloff = (shiftDate, comment, hoursBefore) => {
  const shift = new Date(shiftDate);
  const requested = new Date(shift);
  requested.setHours(17, 0, 0, 0);
  requested.setTime(requested.getTime() - hoursBefore * 3600 * 1000);
  return { shiftDate: shift, shiftTime: '5:00pm - 9:00pm', requestedDate: requested, comment, isPickup: false, isHostShift: false };
};
const classify = (entry, opts = {}) => AttendancePolicyEngine.determineInfractionType(entry, { nsCWindow: 48, ...opts });
const score = (infractions, wos, { missing = NO_MISSING, today = TODAY } = {}) => {
  const pool = wos.map(w => (typeof w === 'string' ? { woDate: w, isHost: false } : w));
  const result = scoreInfractions(infractions, missing, pool, today);
  return { result, total: result.reduce((s, i) => s + i.points, 0), leftover: pool.length };
};

test('cutoff: Nov 29, 2026 uses the original rules, Nov 30 onward uses the new rules', () => {
  assert.equal(usesNewRules('11/29/2026'), false);
  assert.equal(usesNewRules(new Date(2026, 10, 29, 23, 59)), false);
  assert.equal(usesNewRules('11/30/2026'), true);
  assert.equal(usesNewRules('12/1/2026 Tue'), true);
  assert.equal(usesNewRules(null), false);
});

// --- Prelims / Morrison toggle ---

test('before cutoff: prelims are still excused unless the Morrison toggle is on', () => {
  const e = calloff('Nov 29, 2026', 'I have a prelim', 72);
  assert.equal(classify(e).type, 'Prelim');
  assert.equal(classify(e).points, 0);
  assert.equal(classify(e, { morrisonMode: true }).type, 'NS/C');
  assert.equal(classify(calloff('Nov 20, 2026', 'prelim', 5), { morrisonMode: true }).type, 'NS/LC');
});

test('on/after cutoff: prelims always count as NS/C or NS/LC, toggle or not', () => {
  assert.equal(classify(calloff('Nov 30, 2026', 'I have a prelim', 72)).type, 'NS/C');
  assert.equal(classify(calloff('Dec 3, 2026', 'final exam', 5)).type, 'NS/LC');
  assert.equal(classify(calloff('Dec 3, 2026', 'final exam', 5), { morrisonMode: true }).type, 'NS/LC');
});

test('non-prelim call-offs and pickups classify the same on both sides of the cutoff', () => {
  for (const date of ['Nov 29, 2026', 'Nov 30, 2026']) {
    assert.equal(classify(calloff(date, 'family thing', 72)).type, 'NS/C');
    assert.equal(classify(calloff(date, 'family thing', 5)).type, 'NS/LC');
    assert.equal(classify(calloff(date, 'family thing', -1)).type, 'NS/NC');
    assert.equal(classify(calloff(date, 'feeling sick', 5)).type, 'NS/S');
    assert.equal(classify({ shiftDate: new Date(date), shiftTime: '5pm', isPickup: true, isHostShift: false }).points, -1);
  }
});

test('Morrison toggle shows only while it can affect a pre-cutoff call-off', () => {
  const before = { shiftDate: new Date(2026, 10, 29) };
  const after = { shiftDate: new Date(2026, 10, 30) };
  assert.equal(shouldShowMorrisonToggle([], new Date(2026, 10, 15)), true);
  assert.equal(shouldShowMorrisonToggle([after], new Date(2026, 10, 29)), true);
  assert.equal(shouldShowMorrisonToggle([], new Date(2026, 10, 30)), false);
  assert.equal(shouldShowMorrisonToggle([after], new Date(2026, 11, 5)), false);
  assert.equal(shouldShowMorrisonToggle([after, before], new Date(2026, 11, 5)), true);
});

// --- Make-ups (emails) ---

test('before cutoff: an NS/LC is made up by only one WO; the second WO stays unused', () => {
  const { result, total, leftover } = score([{ date: '11/29/2026', type: 'NS/LC' }], ['11/25/2026', '11/27/2026']);
  assert.equal(total, 1);
  assert.equal(result[0].status, ' (already made up)');
  assert.equal(leftover, 1);
});

test('before cutoff: an NS/NC can still be made up by one WO (3 -> 2)', () => {
  const { result, total } = score([{ date: '11/20/2026', type: 'NS/NC' }], ['11/22/2026']);
  assert.equal(total, 2);
  assert.equal(result[0].status, ' (already made up)');
});

test('on/after cutoff: an NS/LC is made up by two WOs (2 -> 0)', () => {
  const { result, total, leftover } = score([{ date: '11/30/2026', type: 'NS/LC' }], ['11/25/2026', '12/2/2026']);
  assert.equal(total, 0);
  assert.equal(result[0].status, ' (already made up)');
  assert.equal(leftover, 0);
});

test('on/after cutoff: an NS/LC with one WO is partly made up', () => {
  const open = score([{ date: '12/1/2026', type: 'NS/LC' }], ['12/2/2026']);
  assert.equal(open.total, 1);
  assert.equal(open.result[0].status, ' (1 of 2 made up)');

  const closed = score([{ date: '12/1/2026', type: 'NS/LC' }], ['12/2/2026'], { today: new Date(2026, 11, 20) });
  assert.equal(closed.total, 1);
  assert.equal(closed.result[0].status, ' (1 of 2 made up - can no longer make up the rest)');
});

test('on/after cutoff: an NS/NC cannot be made up and leaves the WO for other infractions', () => {
  const { result, total } = score(
    [{ date: '12/1/2026', type: 'NS/NC' }, { date: '12/2/2026', type: 'NS/C' }],
    ['12/3/2026']
  );
  assert.equal(result[0].points, 3);
  assert.equal(result[0].status, ' (cannot be made up)');
  assert.equal(result[1].points, 0);
  assert.equal(total, 3);
});

test('on/after cutoff: the 14-day window and host cap still apply to both NS/LC make-ups', () => {
  const outside = score([{ date: '12/1/2026', type: 'NS/LC' }], ['12/3/2026', '12/20/2026']);
  assert.equal(outside.total, 1);

  const host = d => ({ woDate: d, isHost: true });
  const capped = score(
    [{ date: '11/1/2026', type: 'NS/C' }, { date: '11/2/2026', type: 'NS/C' }, { date: '12/1/2026', type: 'NS/LC' }],
    [host('11/3/2026'), host('11/4/2026'), host('12/2/2026'), host('12/3/2026')]
  );
  assert.deepEqual(capped.result.map(i => i.points), [0, 0, 1]);
});

test('mixed history: each infraction follows the rules for its own shift date', () => {
  const { result, total } = score(
    [
      { date: '11/28/2026', type: 'NS/LC' }, // old: 1 WO -> 1
      { date: '11/29/2026', type: 'NS/NC' }, // old: 1 WO -> 2
      { date: '12/1/2026', type: 'NS/LC' },  // new: 2 WOs -> 0
      { date: '12/2/2026', type: 'NS/NC' }   // new: no make-up -> 3
    ],
    ['11/26/2026', '11/27/2026', '12/1/2026', '12/3/2026', '12/4/2026']
  );
  assert.deepEqual(result.map(i => i.points), [1, 2, 0, 3]);
  assert.equal(total, 6);
});

test('undated historical infractions keep the original one-WO rule', () => {
  const { result, total } = score([], ['1/1/2026', '1/2/2026'], { missing: { ...NO_MISSING, nslc: 1, nsnc: 1 } });
  assert.deepEqual(result.map(i => [i.type, i.points]), [['NS/LC', 1], ['NS/NC', 2]]);
  assert.equal(total, 3);
});
