const P = require('./parse.js');
const assert = require('assert');
const now = new Date(2026, 11, 6, 13, 28); // Sun Dec 6 2026
let fails = 0;
const eq = (name, got, exp) => { try { assert.deepStrictEqual(got, exp); } catch (e) { fails++; console.log('FAIL', name, '\n  got', JSON.stringify(got), '\n  exp', JSON.stringify(exp)); } };

let r = P.parseLine('Send report fri 3pm #work !! @finance', now);
eq('basic', [r.title, r.due, r.time, r.priority, r.listName, r.tags], ['Send report', '2026-12-11', '15:00', 2, 'work', ['finance']]);
r = P.parseLine('- [ ] Call mom tomorrow', now); eq('bullet', [r.title, r.due], ['Call mom', '2026-12-07']);
r = P.parseLine('1. Pay rent on 12/15', now); eq('mdy', [r.title, r.due], ['Pay rent', '2026-12-15']);
r = P.parseLine('Book flights Jan 5', now); eq('month', [r.title, r.due], ['Book flights', '2027-01-05']);
r = P.parseLine('Mark 5 items complete', now); eq('mark-not-month', [r.title, r.due], ['Mark 5 items complete', '']);
r = P.parseLine('Stand-up every weekday 9:15am', now); eq('repeat', [r.title, r.repeat, r.time, r.due], ['Stand-up', 'weekdays', '09:15', '2026-12-07']);
r = P.parseLine('Review budget every monday', now); eq('every mon', [r.title, r.repeat, r.due], ['Review budget', 'weekly', '2026-12-07']);
r = P.parseLine('Submit taxes in 2 weeks', now); eq('in 2 weeks', [r.title, r.due], ['Submit taxes', '2026-12-20']);
r = P.parseLine('Ship it by 2026-12-31 p1', now); eq('iso+p1', [r.title, r.due, r.priority], ['Ship it', '2026-12-31', 3]);
r = P.parseLine('Weekly sync prep', now); eq('weekly-word-kept', [r.title, r.repeat], ['Weekly sync prep', '']);
r = P.parseLine('Dentist next week', now); eq('next week', [r.due], ['2026-12-07']);
r = P.parseLine('Wrap up eow', now); eq('eow', [r.due], ['2026-12-11']);
r = P.parseLine('Dinner tonight', now); eq('tonight', [r.due, r.time], ['2026-12-06', '19:00']);
r = P.parseLine('Email Sam at 5pm', now); eq('time only', [r.due, r.time], ['2026-12-06', '17:00']);
r = P.parseLine('Email Sam at 9am', now); eq('time passed', [r.due, r.time], ['2026-12-07', '09:00']);
r = P.parseLine('We sat down and talked', now); eq('sat-word', [r.due], ['']);

const email = `From: Jane Doe <jane@contoso.com>
Sent: Monday, December 8, 2026 10:05 AM
To: Dennis B <d@contoso.com>; Pat Lee <pat@contoso.com>
Subject: RE: Q1 vendor review

Hi Dennis,
Please send the updated vendor scorecard by Friday.
Can you also confirm the renewal dates with procurement?
Thanks,
Jane`;
let m = P.parseMessage(email, now);
eq('email kind', [m.kind, m.subject, m.people.length], ['email', 'Q1 vendor review', 2]);
eq('email actions', m.actions.length, 2);

const inv = `Subject: Weekly Ops Sync
When: Tuesday, December 9, 2026 2:00 PM-3:00 PM (UTC-06:00) Central Time (US & Canada)
Where: Microsoft Teams Meeting
Required: Alex Kim; Sam Roy
Organizer: Taylor Wong

Agenda:
- Incident review
- Q1 staffing
- Open risks

Join the meeting now: https://teams.microsoft.com/l/meetup-join/abc123`;
m = P.parseMessage(inv, now);
eq('invite', [m.kind, m.subject, m.where, m.link.startsWith('https://teams'), m.agenda], ['invite', 'Weekly Ops Sync', 'Microsoft Teams Meeting', true, ['Incident review', 'Q1 staffing', 'Open risks']]);
eq('invite when', [P.ymd(m.when.start), m.when.start.getHours(), m.when.end.getHours()], ['2026-12-09', 14, 15]);
eq('invite people', m.people, ['Alex Kim', 'Sam Roy']);

const ics = `BEGIN:VCALENDAR
BEGIN:VEVENT
SUMMARY:Design review
DTSTART:20261210T150000Z
DTEND:20261210T160000Z
LOCATION:Room 4
ATTENDEE;CN="Lee, Pat":mailto:pat@x.com
ORGANIZER;CN=Jo:mailto:jo@x.com
DESCRIPTION:Agenda:\\n- Mockups\\n- Timeline\\nhttps://zoom.us/j/123
END:VEVENT
END:VCALENDAR`;
const ev = P.parseICS(ics);
eq('ics', [ev.length, ev[0].subject, ev[0].where, ev[0].organizer, ev[0].link, ev[0].agenda], [1, 'Design review', 'Room 4', 'Jo', 'https://zoom.us/j/123', ['Mockups', 'Timeline']]);
r = P.parseLine('Firewall adjustment (Ticket #1871184)', now); eq('ticket-hash', [r.title, r.listName], ['Firewall adjustment (Ticket #1871184)', '']);
r = P.parseLine('Plan trip #Travel', now); eq('real-list', [r.title, r.listName], ['Plan trip', 'Travel']);
const ol = P.parseOutline(`Weekly Review 2026-12-07
  - [ ] Process flagged emails
  - [x] Close completed tasks
  > Org time
  > - a bullet inside the note
  >
  > Second paragraph
Call vendor tomorrow !!
  plain indented note
- Task with a bullet at top level
`, now);
eq('outline count', ol.map(x => x.title), ['Weekly Review', 'Call vendor', 'Task with a bullet at top level']);
eq('outline steps', ol[0].steps, [{ t: 'Process flagged emails', done: false }, { t: 'Close completed tasks', done: true }]);
eq('outline notes', ol[0].notes, 'Org time\n- a bullet inside the note\n\nSecond paragraph');
eq('outline task2', [ol[1].due, ol[1].priority, ol[1].notes, ol[1].steps.length], ['2026-12-07', 2, 'plain indented note', 0]);
eq('outline due', ol[0].due, '2026-12-07');
const ol2 = P.parseOutline('   A\n     - s1\n   B', now); eq('dedent', [ol2.length, ol2[0].steps.length], [2, 1]);

// smart add
const sm = P.parseSmart(`From: Jane Doe <j@x.com>
Sent: Friday, December 4, 2026 3:12 PM
Subject: RE: Calibration report - action needed

Hi Dennis,
Please send comments by Friday 12/11 at 3pm. Urgent. Ref INC0123456.
- Check table
- [x] Sign sheet
Thanks,
Jane`, now, { lists: [{ id: 'w', name: 'Work' }], tasks: [{ title: 'calibration report review', list: 'w' }] });
eq('smart title', sm.title, 'Calibration report - action needed');
eq('smart due/time/pri', [sm.due, sm.time, sm.priority], ['2026-12-11', '15:00', 3]);
eq('smart steps', sm.steps, [{ t: 'Check table', done: false }, { t: 'Sign sheet', done: true }]);
eq('smart ref + list', [sm.refs, sm.listGuess && sm.listGuess.id], [['INC0123456'], 'w']);
eq('smart ignores Sent date', P.parseSmart('Subject: Hello\nSent: Friday, December 4, 2026 3:12 PM\n\nCall Bob', now).due, '');
eq('smart chat', P.parseSmart('Jane Doe  10:32 AM\nCan you send the vendor list before end of day tomorrow?', now).due, '2026-12-07');
eq('ocr clean', P.cleanOCR('| Buy milk |\n« Call Bob\nINCO123456 x'), 'Buy milk\n- Call Bob\nINC0123456 x');
eq('ocr clean ref', P.cleanOCR('Ref INCO123456'), 'Ref INC0123456');
console.log(fails ? fails + ' FAILED' : 'all parser tests passed');
process.exit(fails ? 1 : 0);
