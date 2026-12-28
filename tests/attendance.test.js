import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {
  arrangeSessions, buildReport, decodeText, parseTeamsReport, passesCriteria,
  pastedRows, pastedToNominations, reportFilename, rowsToNominations,
} from '../src/lib/attendance.js';
import { buildWorkbook, readSheetRows } from '../src/lib/workbook.js';

const teams = (people, { title = 'Java FSD Training', start = '12/24/26, 9:00:12 AM' } = {}) =>
  [
    '1. Summary', `Meeting title\t${title}`, `Attended participants\t${people.length}`, `Start time\t${start}`,
    'End time\t12/24/26, 5:00:00 PM', 'Meeting duration\t8h 0m 1s', '',
    '2. Participants', 'Name\tFirst Join\tLast Leave\tIn-Meeting Duration\tEmail\tParticipant ID (UPN)\tRole',
    ...people.map(([name, minutes, email = '']) => `${name}\t${start}\t12/24/26, 5:00:00 PM\t${minutes}m 5s\t${email}\t${email}\tAttendee`),
    '', '3. In-Meeting Activities', 'Name\tJoin Time\tLeave Time\tDuration\tEmail\tRole',
    ...people.map(([name, minutes, email = '']) => `${name}\tx\ty\t${minutes}m\t${email}\tAttendee`),
  ].join('\r\n');
const hex = (id) => `${id}@hexaware.com`;
const report = (files, nominations, minimumMinutes = 0) => {
  const { sessions, skipped } = arrangeSessions(files.map(([text, name]) => parseTeamsReport(text, name)));
  return { sessions, skipped, ...buildReport({ sessions, nominations, minimumMinutes }) };
};
const statuses = (row) => row.attendance.map((item) => item.status);

test('reads UTF-16 Teams files and Excel-saved comma files the same way', () => {
  const text = teams([['Ravi K', 60, hex(2000100001)]]);
  const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(text, 'utf16le')]);
  const fromTeams = parseTeamsReport(decodeText(utf16), 'a - Attendance report 12-24-26.csv');
  const commas = text.split('\r\n').map((line) => line.split('\t').map((cell) => (cell.includes(',') ? `"${cell}"` : cell)).join(',')).join('\r\n');
  const fromExcel = parseTeamsReport(decodeText(Buffer.from(commas)), 'a - Attendance report 12-24-26.csv');
  for (const parsed of [fromTeams, fromExcel]) {
    assert.equal(parsed.title, 'Java FSD Training');
    assert.equal(parsed.day.format('YYYY-MM-DD'), '2026-12-24');
    assert.deepEqual(parsed.participants, [{ id: '2000100001', name: 'Ravi K', email: hex(2000100001), minutes: 61 }]);
  }
});

test('keeps nomination order, has no duplicates, and marks absentees No Show even at 0 minutes', () => {
  const nominations = rowsToNominations([
    ['S.No', 'Emp ID', 'Emp Name'], ['1', '2000100003', 'Zara'], ['2', '2000100001', 'Ravi K'], ['3', '2000100002', 'Anu'], ['4', '2000100001', 'Ravi K'],
  ]);
  assert.equal(nominations.duplicates, 1);
  const result = report([[teams([['Anu', 30, hex(2000100002)], ['Ravi K.', 20, hex(2000100001)], ['Ravi K (Guest)', 25], ['Trainer', 90, hex(2000100009)]]), 'x 12-24-26.csv']], nominations.nominations);
  assert.deepEqual(result.rows.map((row) => row.id), ['2000100003', '2000100001', '2000100002']);
  assert.deepEqual(result.rows.map((row) => statuses(row)[0]), ['No Show', 'Present', 'Present']);
  assert.equal(result.rows[1].attendance[0].minutes, 47);
  assert.deepEqual(result.unmatched.map((row) => row.name), ['Trainer']);
});

test('is alphabetical without nominations', () => {
  const result = report([
    [teams([['zara', 30, hex(2000100003)], ['Anu', 30, hex(2000100002)]]), 'x 12-24-26.csv'],
    [teams([['Mani', 30, hex(2000100004)], ['Anu', 30, hex(2000100002)]], { start: '12/25/26, 9:00:00 AM' }), 'x 12-25-26.csv'],
  ]);
  assert.deepEqual(result.rows.map((row) => row.name), ['Anu', 'Mani', 'zara']);
});

test('people who share a name but not an ID stay separate', () => {
  const nominations = [{ id: '2000100001', name: 'Sanjay V' }, { id: '2000100002', name: 'Sanjay V' }];
  const result = report([[teams([['Sanjay V', 30, hex(2000100002)]]), 'x 12-24-26.csv']], nominations);
  assert.deepEqual(result.rows.map((row) => statuses(row)[0]), ['No Show', 'Present']);
});

test('matches by name when the Teams email has no employee ID', () => {
  const result = report([[teams([['Ravi K', 30, 'ravi1998@hexaware.com']]), 'x 12-24-26.csv']], [{ id: '2000100001', name: 'ravi k' }]);
  assert.equal(statuses(result.rows[0])[0], 'Present');
  assert.equal(result.unmatched.length, 0);
});

test('uses the 80 percent rule', () => {
  assert.equal(passesCriteria(8, 10), true);
  assert.equal(passesCriteria(7, 10), false);
  assert.equal(passesCriteria(4, 5), true);
  assert.equal(passesCriteria(4, 6), false);
  assert.equal(passesCriteria(5, 6), true);
});

test('minimum stay below the limit is a No Show', () => {
  const result = report([[teams([['Ravi K', 10, hex(2000100001)]]), 'x 12-24-26.csv']], null, 30);
  assert.equal(statuses(result.rows[0])[0], 'No Show');
});

test('the same report uploaded twice counts once; two sessions on a day both count', () => {
  const morning = teams([['Ravi K', 30, hex(2000100001)]]);
  const evening = teams([['Ravi K', 30, hex(2000100001)]], { start: '12/24/26, 2:00:00 PM' });
  const result = report([[evening, 'b 12-24-26.csv'], [morning, 'a 12-24-26.csv'], [morning, 'a 12-24-26 (1).csv']]);
  assert.deepEqual(result.labels, ['24-Dec-26', '24-Dec-26 (2)']);
  assert.equal(result.sessions[0].filename, 'a 12-24-26.csv');
  assert.equal(result.skipped.length, 1);
});

test('names the file after the training and its date', () => {
  const name = (...items) => reportFilename(arrangeSessions(items.map(([title, date, start]) => parseTeamsReport(teams([['A', 5]], { title, start }), date))).sessions);
  assert.equal(name(['Java FSD: React/JS', 'x 12-24-26.csv', '12/24/26, 9:00 AM']), 'Java FSD React JS_24-Dec-26.xlsx');
  assert.equal(name(['Python Training - Day 1', 'r1.csv', '12/14/26, 9:00 AM'], ['Python Training - Day 2', 'r2.csv', '12/15/26, 9:00 AM']), 'Python Training_14-Dec-26 to 15-Dec-26.xlsx');
});

test('accepts both columns pasted together, with or without headings', () => {
  const expected = [{ id: '2000100002', name: 'Anu' }, { id: '2000100001', name: 'Ravi K' }];
  for (const text of [
    'Emp ID\tEmp Name\r\n2000100002\tAnu\r\n2000100001\tRavi K\r\n',
    '2000100002\tAnu\n2000100001\tRavi K',
    '2000100002  Anu\n2000100001 - Ravi K',
    '1\t2000100002\tAnu\n2\t2000100001\tRavi K',
    'Anu\t2000100002\nRavi K\t2000100001',
  ]) assert.deepEqual(pastedToNominations(text).nominations, expected, text);
  assert.deepEqual(rowsToNominations(pastedRows('Anu\t2000100002\nRavi K\t2000100001')).nominations, expected);
});

test('pasted IDs with letters are read as ID first, name second; repeats and blanks are handled', () => {
  assert.deepEqual(pastedToNominations('AB12\tAnu\nCD34\tRavi K').nominations, [{ id: 'AB12', name: 'Anu' }, { id: 'CD34', name: 'Ravi K' }]);
  const result = pastedToNominations('2000100002\tAnu\n\n\tNo Id Yet\n2000100002\tAnu\n');
  assert.deepEqual(result, { nominations: [{ id: '2000100002', name: 'Anu' }, { id: '', name: 'No Id Yet' }], duplicates: 1 });
});

test('workbook: Calibri 11 everywhere, red No Show, Status only for several sessions', async () => {
  const nominations = [{ id: '2000100002', name: 'Anu' }, { id: '2000100001', name: 'Ravi K' }];
  const files = [14, 15, 16, 17, 18].map((day) => [
    teams([...(day < 18 ? [['Anu', 30, hex(2000100002)]] : []), ...(day < 17 ? [['Ravi K', 30, hex(2000100001)]] : []), ['Trainer', 60, hex(2000100009)]], { start: `12/${day}/26, 9:00 AM` }),
    `x 12-${day}-26.csv`,
  ]);
  const load = async (result) => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await buildWorkbook({ ...result, hasNominations: true }).xlsx.writeBuffer());
    return workbook.worksheets[0];
  };
  const sheet = await load(report(files, nominations));
  assert.equal(sheet.getRow(1).values.at(-1), 'Status');
  assert.equal(sheet.getCell('M2').result, 'YES');
  assert.equal(sheet.getCell('M3').result, 'NO');
  assert.equal(sheet.getCell('K2').value, 'No Show');
  assert.equal(sheet.getCell('K2').font.color.argb, 'FFFF0000');
  sheet.eachRow((row) => row.eachCell((cell) => assert.deepEqual([cell.font.name, cell.font.size], ['Calibri', 11], cell.address)));

  const single = await load(report(files.slice(0, 1), nominations));
  assert.deepEqual(single.getRow(1).values.slice(1), ['Emp_Id', 'Emp_Name', '14-Dec-26', 'Duration']);
});

test('reads a nomination workbook with numeric IDs and a title row', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('N');
  sheet.addRows([['Java batch nominations'], ['S.No', 'Emp Name', 'Emp ID'], [1, 'Zara', 2000100003], [2, 'Anu', 2000100002]]);
  const rows = await readSheetRows(await workbook.xlsx.writeBuffer(), 'n.xlsx');
  assert.deepEqual(rowsToNominations(rows).nominations, [{ id: '2000100003', name: 'Zara' }, { id: '2000100002', name: 'Anu' }]);
});
