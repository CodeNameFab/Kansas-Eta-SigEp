// Run: node tests/parser.test.js   (uses invented names only; no real member data)
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const src = fs.readFileSync(path.join(__dirname, '../apps-script/ProgrammingSystem.gs'), 'utf8');
const ctx = { module: { exports: {} } };
const J = x => JSON.parse(JSON.stringify(x));
vm.createContext(ctx);
vm.runInContext(src, ctx);
const { parseGuestList_, buildRosterIndex_, summarize_, titleFromSlug_, EVENT_ID_RE } = ctx.module.exports;

// 1. Full guest list, status on the same line
let g = parseGuestList_([
  'Thursday Volleyball - Guest List', 'Name RSVP Checked In',
  'Doe, John Going Checked in 7:04 PM',
  'Smith, Alex Going',
  "O'Neil, Pat Maybe",
  'Lee, Sam Not Going',
  'Page 1 of 1  Total checked in: 1',
].join('\n'), {});
assert.strictEqual(g.length, 4);
assert.deepStrictEqual(J(g.map(x => [x.display, x.rsvp, x.checkedIn])), [
  ['Doe, John', 'Yes', true], ['Smith, Alex', 'Yes', false], ["O'Neil, Pat", 'Maybe', false], ['Lee, Sam', 'No', false]]);
assert.strictEqual(g[0].time, '7:04 PM');

// 2. Status on the next line (table cells split by OCR)
g = parseGuestList_('Doe, John\nGoing\n7:04 PM\nSmith, Alex\nGoing\n', {});
assert.deepStrictEqual(J(g.map(x => [x.display, x.checkedIn])), [['Doe, John', true], ['Smith, Alex', false]]);

// 3. Check-ins-only export: everyone listed is checked in
g = parseGuestList_('Check-ins only\nDoe, John\nSmith, Alex', {});
assert.ok(g.every(x => x.checkedIn));

// 4. Roster matching: preferred name and Flare override
const roster = [
  ['KE-001', 'Doe', 'Jonathan', 'John', '', 'Active', '', '', 'a@x.test', '', ''],
  ['KE-002', 'Smith', 'Alexander', '', 'Smith, Alex', 'New Member', '', '', '', '', ''],
  ['KE-003', 'Gray', 'Old', '', '', 'Alumni', '', '', '', '', ''],
];
const idx = buildRosterIndex_(roster, ['active', 'new member']);
assert.strictEqual(idx.activeCount, 2);
assert.strictEqual(idx.lookup('Doe', 'John').id, 'KE-001');
assert.strictEqual(idx.lookup('SMITH', 'alex').id, 'KE-002');
assert.strictEqual(idx.lookup('Nobody', 'Here'), null);

// 5. Event ID from file name
const m = '2027-01-21-thursday-volleyball (1).pdf'.match(EVENT_ID_RE);
assert.strictEqual(m[0], '2027-01-21-thursday-volleyball');
assert.strictEqual(titleFromSlug_(m[4]), 'Thursday Volleyball');

// 6. Member summary and reach-out flag
const d = s => new Date(s + 'T12:00:00');
const att = [];
['2027-01-07', '2027-01-14', '2027-01-21', '2027-01-28'].forEach((dt, i) => {
  att.push([dt + '-ev', d(dt), 'Ev', 'KE-001', 'Doe, John', 'Yes', i === 0 ? 'Yes' : 'No', '', 'Member', '', '']);
  att.push([dt + '-ev', d(dt), 'Ev', 'KE-002', 'Smith, Alex', 'Yes', 'Yes', '', 'Member', '', '']);
});
const sum = summarize_(roster, att, ['active', 'new member'], 3);
const r1 = sum.find(r => r[0] === 'KE-001');
const r2 = sum.find(r => r[0] === 'KE-002');
assert.strictEqual(r1[4], 1); assert.strictEqual(r1[7], 3); assert.strictEqual(r1[9], 'Missed last 3 tracked events');
assert.strictEqual(r2[5], 1); assert.strictEqual(r2[9], '');
assert.strictEqual(sum.find(r => r[0] === 'KE-003')[9], ''); // alumni never flagged
console.log('All parser tests passed');
