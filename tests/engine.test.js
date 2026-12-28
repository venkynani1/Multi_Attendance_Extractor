// Synthetic people only.
import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import { buildReport } from '../src/lib/attendance.js';
import { createEngine } from '../src/lib/engine.js';
import { readSheetRows, safeText } from '../src/lib/workbook.js';

const file = (name, people, start = '12/24/26, 9:00:00 AM') =>
  new File(
    [['Meeting title\tJava', `Start time\t${start}`, '2. Participants', 'Name\tIn-Meeting Duration\tEmail', ...people.map((person) => person.join('\t'))].join('\r\n')],
    name
  );
const none = { option: 'No' };

test('engine: extracts, hands over only the preview, and exports the full workbook', async () => {
  const engine = createEngine();
  const people = Array.from({ length: 12 }, (_, index) => [`Person ${String(index).padStart(2, '0')}`, '45m', `${2000100000 + index}@example.com`]);
  const steps = [];
  const result = await engine.extract({ files: [file('a 12-24-26.csv', people)], nominations: none, minimumMinutes: 45 }, (step) => steps.push(step.text));
  assert.deepEqual([result.report.rowCount, result.report.presentCount, result.report.previewRows.length], [12, 12, 5]);
  assert.equal(result.fileName, 'Java_24-Dec-26.xlsx');
  assert.equal(steps[0], 'Reading file 1 of 1');
  const rows = await readSheetRows(await (await engine.exportFile()).arrayBuffer(), 'out.xlsx');
  assert.equal(rows.length, 13);
});

test('engine: a failed extraction leaves nothing to export', async () => {
  const engine = createEngine();
  await engine.extract({ files: [file('a 12-24-26.csv', [['Anu', '5m', '']])], nominations: none, minimumMinutes: 0 });
  await assert.rejects(engine.extract({ files: [new File(['a,b'], 'junk.csv')], nominations: none, minimumMinutes: 0 }), /"junk\.csv" doesn't look like a Teams attendance report/);
  await assert.rejects(engine.exportFile(), /Extract the attendance again/);
});

test('minimum stay: one minute under is a No Show, exactly the limit is Present', async () => {
  const { report } = await createEngine().extract({
    files: [file('a 12-24-26.csv', [['A', '44m', ''], ['B', '45m', ''], ['C', '44m 1s', '']])],
    nominations: none,
    minimumMinutes: 45,
  });
  assert.deepEqual(report.previewRows.map((row) => row.attendance[0].status), ['No Show', 'Present', 'Present']);
});

test('names and emails that Excel could run as formulas are neutralised; phone numbers are left alone', () => {
  for (const text of ['=1+1', '+cmd|x', '-2+cmd|x', '@SUM(A1)', '\t=1', ' =1']) assert.equal(safeText(text), `'${text}`);
  for (const text of ['Ravi K', '2000100001', '+91 98765 43210', '-', 'a=b', 'x@example.com', '']) assert.equal(safeText(text), text);
});

test('formula text in a Teams name stays text in the workbook', async () => {
  const engine = createEngine();
  await engine.extract({ files: [file('a 12-24-26.csv', [['=HYPERLINK("http://x")', '5m', '']])], nominations: none, minimumMinutes: 0 });
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await (await engine.exportFile()).arrayBuffer());
  assert.equal(workbook.worksheets[0].getCell('B2').value, `'=HYPERLINK("http://x")`);
});

test('matching: an ID or email learnt from one session is used for the next', () => {
  const session = (label, participants) => ({ label, participants });
  const { rows, unmatched } = buildReport({
    nominations: [{ id: '', name: 'Anu' }, { id: '2000100001', name: 'Ravi K' }],
    sessions: [
      session('one', [{ id: '2000100002', name: 'Anu', email: 'anu@example.com', minutes: 5 }]),
      session('two', [{ id: '2000100002', name: 'Anu (phone)', email: '', minutes: 6 }, { id: '', name: 'Someone', email: 'ANU@example.com', minutes: 7 }]),
    ],
  });
  assert.deepEqual([rows[0].id, rows[0].totalMinutes, rows[1].presentCount, unmatched.length], ['2000100002', 18, 0, 0]);
});

test('matching 5,000 people in 20 sessions takes seconds, not minutes', () => {
  const people = Array.from({ length: 5000 }, (_, index) => ({ id: String(2000100000 + index), name: `Person ${index}`, email: '', minutes: 60 }));
  const sessions = Array.from({ length: 20 }, (_, index) => ({ label: String(index), participants: people }));
  const startedAt = performance.now();
  const { rows } = buildReport({ sessions, nominations: people.map(({ id, name }) => ({ id, name })) });
  assert.ok(rows.every((row) => row.criteria === 'YES'));
  assert.ok(performance.now() - startedAt < 10000);
});
