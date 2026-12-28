// Reading nominations from a sheet, a paste or the two paste boxes.
import { clean, employeeId, idKey, looksLikeEmail, normalizeName } from './text.js';

const ID_HEADER = /^((emp(loyee)?|associate|candidate|participant)[\s_.-]*(id|no|number|code)|id)\.?$/i;
const NAME_HEADER = /name/i;

/**
 * Turns a sheet or pasted text into nominations, in the given order.
 * Finds the ID and name columns by heading, or by what the cells hold, so an S.No column or swapped columns are fine.
 */
export function rowsToNominations(rawRows, { keepDuplicates = false } = {}) {
  const rows = rawRows.map((row) => row.map(clean)).filter((row) => row.some(Boolean));
  if (!rows.length) return { nominations: [], duplicates: 0 };

  let idAt = -1;
  let nameAt = -1;
  let body = rows;
  const headerAt = rows.slice(0, 10).findIndex(
    (row) => row.some((cell) => ID_HEADER.test(cell)) || (row.some((cell) => NAME_HEADER.test(cell)) && !row.some((cell) => employeeId(cell)))
  );
  if (headerAt !== -1) {
    idAt = rows[headerAt].findIndex((cell) => ID_HEADER.test(cell));
    const names = rows[headerAt].map((cell, index) => (NAME_HEADER.test(cell) ? index : -1)).filter((index) => index !== -1);
    nameAt = names.find((index) => /emp|full|candidate|participant|trainee|^name$/i.test(rows[headerAt][index])) ?? names[0] ?? -1;
    body = rows.slice(headerAt + 1);
  }

  const width = rows.reduce((widest, row) => Math.max(widest, row.length), 0);
  const score = (index, test) => body.filter((row) => row[index] && test(row[index])).length;
  const best = (test, skip) => {
    let winner = -1;
    let top = 0;
    for (let index = 0; index < width; index += 1) {
      const points = index === skip ? 0 : score(index, test);
      if (points > top) [winner, top] = [index, points];
    }
    return winner;
  };
  if (idAt === -1) idAt = best((cell) => /^\d{4,}(\.0+)?$/.test(cell) || /^\d{4,}@/.test(cell), nameAt);
  if (nameAt === -1) nameAt = best((cell) => /\p{L}/u.test(cell) && !looksLikeEmail(cell), idAt);

  const nominations = [];
  const byId = new Map();
  const namesWithoutId = new Set();
  let duplicates = 0;
  body.forEach((row) => {
    const rawId = idAt === -1 ? '' : row[idAt] || '';
    const name = nameAt === -1 ? '' : row[nameAt] || '';
    if (!rawId && !name) return;
    const id = employeeId(rawId) || rawId;
    if (id) {
      if (!keepDuplicates && byId.has(idKey(id))) return void (duplicates += 1);
      byId.set(idKey(id), true);
    } else {
      if (!keepDuplicates && namesWithoutId.has(normalizeName(name))) return void (duplicates += 1);
      namesWithoutId.add(normalizeName(name));
    }
    nominations.push({ id, name });
  });
  return { nominations, duplicates };
}

/** Splits pasted text into cells: Excel copies use tabs; mails often use spaces or commas. */
export function pastedRows(text) {
  return String(text ?? '')
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => {
      if (line.includes('\t')) return line.split('\t').map(clean);
      const pair = clean(line).match(/^(\d{4,})(?:@\S+)?[\s,;:|-]+(\D.*)$/);
      return pair ? [pair[1], clean(pair[2])] : [clean(line)];
    });
}

const trimBlankEnd = (lines) => {
  const copy = [...lines];
  while (copy.length && !copy[copy.length - 1]) copy.pop();
  return copy;
};

/** The two paste boxes: line 1 of the IDs belongs to line 1 of the names, and so on. */
export function columnsToNominations(idText, nameText) {
  const split = (text) => trimBlankEnd(String(text ?? '').replace(/\r\n?/g, '\n').split('\n').map(clean));
  let ids = split(idText);
  let names = split(nameText);
  if (ids[0] && ID_HEADER.test(ids[0])) ids = ids.slice(1);
  if (names[0] && /^(emp(loyee)?|full|candidate|participant|trainee)?[\s_.-]*name$/i.test(names[0])) names = names.slice(1);
  if (ids.length && names.length && ids.length !== names.length) {
    throw new Error(`The pasted columns don't line up: ${ids.length} employee IDs but ${names.length} names. Copy both columns with the same number of rows.`);
  }
  const rows = Array.from({ length: Math.max(ids.length, names.length) }, (_, index) => [ids[index] || '', names[index] || '']);
  return rowsToNominations([['Emp ID', 'Emp Name'], ...rows]);
}
