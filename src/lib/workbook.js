import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import { NO_SHOW, PASS_PERCENT, PRESENT, decodeText } from './attendance.js';
import { formatDuration } from './text.js';

const FONT = { name: 'Calibri', size: 11, family: 2 };
const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const line = { style: 'thin', color: { argb: 'FFD1D5DB' } };
const BORDER = { top: line, left: line, bottom: line, right: line };
const RED = 'FFFF0000';

const makeStyle = ({ font = {}, background, align = 'center' } = {}) => ({
  font: { ...FONT, ...font },
  border: BORDER,
  alignment: { horizontal: align, vertical: 'middle' },
  ...(background ? { fill: fill(background) } : {}),
});

// Each style is made once and shared by its cells. A large report has hundreds of thousands of them.
const STYLES = {
  header: makeStyle({ font: { bold: true, color: { argb: 'FFFFFFFF' } }, background: 'FF0F172A' }),
  person: makeStyle({ align: 'left' }),
  present: makeStyle({ background: 'FFC6EFCE' }),
  noShow: makeStyle({ font: { bold: true, color: { argb: RED } }, background: 'FFFFC7CE' }),
  duration: makeStyle({ background: 'FFF3F4F6' }),
  yes: makeStyle({ font: { bold: true, color: { argb: 'FF047857' } } }),
  no: makeStyle({ font: { bold: true, color: { argb: RED } } }),
  unmatchedTitle: makeStyle({ font: { bold: true }, background: 'FFF59E0B', align: 'left' }),
  unmatchedHeader: makeStyle({ font: { bold: true }, background: 'FFFBBF24' }),
  centred: makeStyle(),
};

const paint = (cell, style) => {
  cell.style = style;
};

/**
 * Names, IDs and emails come from other people's files. One that Excel could run as a formula gets a leading apostrophe.
 * Plain numbers such as a dial-in caller's "+91 98765 43210" are harmless and stay as they are.
 */
export function safeText(value) {
  const text = String(value ?? '');
  return /^\s*[=+\-@]/.test(text) && !/^\s*[+-][\d\s().*-]*$/.test(text) ? `'${text}` : text;
}

export function buildWorkbook({ labels, rows, unmatched, hasNominations }, onProgress = () => {}) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Attendance Report', { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
  const withStatus = labels.length > 1;
  const header = ['Emp_Id', 'Emp_Name', ...labels.flatMap((label) => [label, 'Duration']), ...(withStatus ? ['Status'] : [])];

  sheet.addRow(header).eachCell((cell) => paint(cell, STYLES.header));

  const lastSessionColumn = sheet.getColumn(2 + labels.length * 2).letter;
  rows.forEach((person, position) => {
    if (position % 200 === 0) onProgress(position, rows.length);
    const row = sheet.addRow([
      safeText(person.id),
      safeText(person.name),
      ...person.attendance.flatMap((item) => [item.status, formatDuration(item.minutes)]),
    ]);
    paint(row.getCell(1), STYLES.person);
    paint(row.getCell(2), STYLES.person);
    person.attendance.forEach((item, index) => {
      paint(row.getCell(3 + index * 2), item.status === NO_SHOW ? STYLES.noShow : STYLES.present);
      paint(row.getCell(4 + index * 2), STYLES.duration);
    });
    if (withStatus) {
      // A formula, so Status follows if someone corrects a Present or No Show by hand.
      const cell = row.getCell(3 + labels.length * 2);
      const range = `C${row.number}:${lastSessionColumn}${row.number}`;
      cell.value = {
        formula: `IF(COUNTIF(${range},"${PRESENT}")*100>=${labels.length}*${PASS_PERCENT},"YES","NO")`,
        result: person.criteria,
      };
      paint(cell, person.criteria === 'YES' ? STYLES.yes : STYLES.no);
    }
  });
  sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: rows.length + 1, column: header.length } };

  if (hasNominations) {
    sheet.addRow([]);
    const title = sheet.addRow(['These are the unmatched records']);
    for (let column = 1; column <= 5; column += 1) paint(title.getCell(column), STYLES.unmatchedTitle);
    if (unmatched.length) {
      sheet.addRow(['Emp_Id', 'Emp_Name', 'Sessions', 'Duration', 'Email']).eachCell((cell) => paint(cell, STYLES.unmatchedHeader));
      unmatched.forEach((person) => {
        sheet
          .addRow([
            safeText(person.id),
            safeText(person.name),
            `${person.joinedCount} of ${labels.length}`,
            formatDuration(person.totalMinutes),
            safeText(person.email),
          ])
          .eachCell({ includeEmpty: true }, (cell, column) => paint(cell, column === 3 || column === 4 ? STYLES.centred : STYLES.person));
      });
    } else {
      paint(sheet.addRow(['No unmatched records found']).getCell(1), STYLES.person);
    }
    sheet.mergeCells(title.number, 1, title.number, 5);
  }

  sheet.columns.forEach((column, index) => {
    let longest = 11;
    column.eachCell((cell, rowNumber) => {
      if (rowNumber > rows.length + 1 && index > 1) return; // long emails must not stretch the date columns
      if (cell.isMerged || cell.value === 'No unmatched records found') return;
      longest = Math.max(longest, String(cell.value?.result ?? cell.value ?? '').length + 3);
    });
    column.width = Math.min(longest, 42);
  });
  return workbook;
}

function cellText(cell) {
  const value = cell.value;
  if (value === null || value === undefined) return '';
  if (typeof value === 'object') {
    if (value.richText) return value.richText.map((item) => item.text).join('');
    if (value.text) return typeof value.text === 'object' ? (value.text.richText || []).map((item) => item.text).join('') : String(value.text);
    if (value.result !== undefined) return String(value.result ?? '');
    return '';
  }
  return String(value);
}

/** All rows of the first sheet that holds data (or of a CSV file). */
export async function readSheetRows(buffer, filename) {
  if (/\.csv$/i.test(filename)) return Papa.parse(decodeText(buffer), { skipEmptyLines: true }).data;
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    throw new Error(`"${filename}" couldn't be opened. Save it as an .xlsx file without a password and try again.`);
  }
  const sheet = workbook.worksheets.find((item) => item.actualRowCount > 0);
  if (!sheet) return [];
  const rows = [];
  const { columnCount } = sheet; // counted over every row each time it's read
  sheet.eachRow((row) => {
    const cells = [];
    for (let column = 1; column <= columnCount; column += 1) cells.push(cellText(row.getCell(column)));
    rows.push(cells);
  });
  return rows;
}
