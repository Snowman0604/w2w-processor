import { test } from 'node:test';
import assert from 'node:assert/strict';
import { W2WParser } from './w2wParser.js';

const PENDING_TIME_OFF = `Approved Time Off
		
  		Clear All 	Approve All 	Deny All
	From 	Through 	Days 	Comment 	Requested 	Approve 	Deny
Shirley Qin 	Sat, Dec 12, 2026 	Sat, Dec 12, 2026 	1 		Dec-7 - 8:37p 		
Comment to include with approval/denial message: 	
Choose if want following conflicting shifts to be unassigned:
	Dec 12, 2026 	10:20am - 2:50pm 	FSW 	LUN 		  Published
	Dec 12, 2026 	5:15pm - 9:05pm 	FSW 	DIN 		  Published

	From 	Through 	Days 	Comment 	Requested 	Approve 	Deny
Shirley Qin 	Sun, Dec 13, 2026 	Sun, Dec 13, 2026 	1 		Dec-7 - 8:37p 		
Comment to include with approval/denial message: 	
Choose if want following conflicting shifts to be unassigned:
	Dec 13, 2026 	9:50am - 2:20pm 	FSW 	BR 		  Published

Approve All 	Deny All 	Clear All`;

test('call-offs: every conflicting shift is its own entry, so a two-shift day counts twice', () => {
  const entries = W2WParser.parseCalloffPage(PENDING_TIME_OFF);
  assert.deepEqual(
    entries.map(e => [e.name, e.shiftDate.toDateString(), e.shiftTime]),
    [
      ['Qin, Shirley', 'Sat Dec 12 2026', '10:20am - 2:50pm'],
      ['Qin, Shirley', 'Sat Dec 12 2026', '5:15pm - 9:05pm'],
      ['Qin, Shirley', 'Sun Dec 13 2026', '9:50am - 2:20pm'],
    ]
  );
  assert.ok(entries.every(e => e.requestedDate.getTime() === new Date(2026, 11, 7, 20, 37).getTime()));
});
