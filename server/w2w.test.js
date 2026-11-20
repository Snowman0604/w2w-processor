import { test } from 'node:test';
import assert from 'node:assert/strict';
import { handleW2WRequest, resolveBaseUrl, extractRows, createThrottle } from './w2w.js';

const ENV = {
  W2W_API_KEY: 'SECRET-KEY-123',
  W2W_API_BASE_URL: 'https://www3.whentowork.com/cgi-bin/w2wX.dll/api/EmployeeList',
  W2W_PAGE_PASSCODE: 'correct-horse-battery'
};

// Stands in for W2W: records each call and answers with the given body
const upstream = (body, status = 200) => {
  const calls = [];
  const fetchImpl = async (url, init) => {
    calls.push({ url, init });
    return { ok: status >= 200 && status < 300, status, text: async () => (typeof body === 'string' ? body : JSON.stringify(body)) };
  };
  return { calls, fetchImpl };
};
const call = (query, { passcode = 'correct-horse-battery', env = ENV, up = upstream([]) } = {}) =>
  handleW2WRequest({ query, passcode, env, fetchImpl: up.fetchImpl });

test('base URL: accepts copied endpoint URLs, drops the key, refuses other hosts', () => {
  assert.equal(resolveBaseUrl('https://www3.whentowork.com/cgi-bin/w2wX.dll/api/EmployeeList?key=abc'), 'https://www3.whentowork.com/cgi-bin/w2wX.dll/api');
  assert.equal(resolveBaseUrl('https://www3.whentowork.com/cgi-bin/w2wX.dll/api'), 'https://www3.whentowork.com/cgi-bin/w2wX.dll/api');
  assert.equal(resolveBaseUrl('https://evil.example.com/api/EmployeeList'), null);
  assert.equal(resolveBaseUrl('https://whentowork.com.evil.example/api/x'), null);
  assert.equal(resolveBaseUrl('http://www3.whentowork.com/cgi-bin/w2wX.dll/api'), null);
});

test('refuses without the page passcode, and never calls W2W', async () => {
  const up = upstream([]);
  for (const passcode of [null, '', 'wrong']) {
    const res = await call({ resource: 'employees' }, { passcode, up });
    assert.equal(res.status, 401);
  }
  assert.equal(up.calls.length, 0);
});

test('fails closed when the server is missing configuration', async () => {
  for (const missing of Object.keys(ENV)) {
    const res = await call({ resource: 'employees' }, { env: { ...ENV, [missing]: '' } });
    assert.equal(res.status, 500);
  }
});

test('only allowlisted resources are reachable', async () => {
  const up = upstream([]);
  for (const resource of ['DailyTotals', '../EmployeeList', 'constructor', undefined]) {
    assert.equal((await call({ resource }, { up })).status, 400);
  }
  assert.equal(up.calls.length, 0);
});

test('employees: key sent as a header, sensitive fields stripped', async () => {
  const up = upstream([{ W2W_EMPLOYEE_ID: 7, FIRST_NAME: 'Ada', LAST_NAME: 'Lovelace', EMPLOYEE_NUMBER: '42',
                         PHONE: '555-0100', EMAILS: 'ada@example.com', ADDRESS: '1 Main St', PAY_RATE: 20 }]);
  const res = await call({ resource: 'employees' }, { up });
  assert.equal(res.status, 200);
  assert.deepEqual(res.body.rows, [{ W2W_EMPLOYEE_ID: 7, EMPLOYEE_NUMBER: '42', FIRST_NAME: 'Ada', LAST_NAME: 'Lovelace' }]);
  assert.equal(up.calls[0].url, 'https://www3.whentowork.com/cgi-bin/w2wX.dll/api/EmployeeList');
  assert.equal(up.calls[0].init.headers.key, 'SECRET-KEY-123');
  assert.ok(!JSON.stringify(res).includes('SECRET-KEY-123'));
});

test('shifts: dates are required, validated, and capped at 31 days', async () => {
  const up = upstream([]);
  assert.equal((await call({ resource: 'shifts' }, { up })).status, 400);
  assert.equal((await call({ resource: 'shifts', start: '2026-11-17', end: '2026-11-20' }, { up })).status, 400);
  assert.equal((await call({ resource: 'shifts', start: '02/30/2026', end: '03/01/2026' }, { up })).status, 400);
  assert.equal((await call({ resource: 'shifts', start: '11/20/2026', end: '11/17/2026' }, { up })).status, 400);
  assert.equal((await call({ resource: 'shifts', start: '11/01/2026', end: '12/02/2026' }, { up })).status, 400);
  assert.equal(up.calls.length, 0);

  assert.equal((await call({ resource: 'shifts', start: '11/01/2026', end: '12/01/2026', position: '12' }, { up })).status, 200);
  const sent = new URL(up.calls[0].url);
  assert.equal(sent.pathname.endsWith('/api/AssignedShiftList'), true);
  assert.equal(sent.searchParams.get('START_DATE'), '11/01/2026');
  assert.equal(sent.searchParams.get('END_DATE'), '12/01/2026');
  assert.equal(sent.searchParams.get('POSITION'), '12');
  assert.equal(sent.searchParams.has('key'), false);
});

test('rows are found in a bare array or a single wrapping object', () => {
  assert.deepEqual(extractRows([{ a: 1 }]), [{ a: 1 }]);
  assert.deepEqual(extractRows({ EmployeeList: [{ a: 1 }] }), [{ a: 1 }]);
  assert.equal(extractRows({ error: 'Invalid key' }), null);
});

test('W2W errors become readable messages without leaking the key', async () => {
  const denied = await call({ resource: 'employees' }, { up: upstream('<html>Invalid key SECRET-KEY-123</html>', 403) });
  assert.equal(denied.status, 502);
  assert.match(denied.body.error, /HTTP 403/);
  assert.match(denied.body.error, /Invalid key \[key\]/);
  assert.ok(!denied.body.error.includes('SECRET-KEY-123'));

  const down = await handleW2WRequest({ query: { resource: 'employees' }, passcode: 'correct-horse-battery', env: ENV,
    fetchImpl: async () => { throw new Error('ECONNREFUSED SECRET-KEY-123'); } });
  assert.equal(down.status, 502);
  assert.ok(!down.body.error.includes('SECRET-KEY-123'));
});

test('a short page passcode is refused as unsafe', async () => {
  const res = await call({ resource: 'employees' }, { passcode: 'short', env: { ...ENV, W2W_PAGE_PASSCODE: 'short' } });
  assert.equal(res.status, 500);
  assert.match(res.body.error, /too short/);
});

test('throttle blocks an address after too many wrong passcodes, then recovers', () => {
  let clock = 0;
  const throttle = createThrottle({ max: 3, windowMs: 1000, now: () => clock });
  for (let i = 0; i < 3; i++) { assert.equal(throttle.isBlocked('1.2.3.4'), false); throttle.recordFailure('1.2.3.4'); }
  assert.equal(throttle.isBlocked('1.2.3.4'), true);
  assert.equal(throttle.isBlocked('5.6.7.8'), false);
  clock = 1001;
  assert.equal(throttle.isBlocked('1.2.3.4'), false);
});
