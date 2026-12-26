// Attendance rules, kept apart from the screen so they can be tested on their own.
import Papa from 'papaparse';
import moment from 'moment';

export const PRESENT = 'Present';
export const NO_SHOW = 'No Show';
export const PASS_PERCENT = 80;
export const DATE_FORMAT = 'DD-MMM-YY';

const clean = (value) => String(value ?? '').replace(/[\u200b-\u200f\u202a-\u202e\ufeff\0]/g, '').replace(/\u00a0/g, ' ').trim();
const looksLikeEmail = (value) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean(value));

/* ---------- names and employee IDs ---------- */

/** "Ravi K. (External)" and "ravi  k" are the same person. */
export function normalizeName(value) {
  return clean(value)
    .replace(/\((?:external|guest|unverified)\)/gi, ' ')
    .replace(/[.,]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/** Numeric employee ID, or '' when the text doesn't hold one. "2000200769@hexaware.com" → "2000200769". */
export function employeeId(value) {
  const text = clean(value).replace(/\.0+$/, '');
  if (!text) return '';
  const base = text.includes('@') ? text.split('@')[0] : text;
  const digits = base.match(/\d{4,}/);
  return digits ? digits[0] : '';
}

/** IDs typed by Teams users are trusted only when they look like one, so "ravi1998@…" isn't employee 1998. */
function participantId(value) {
  const text = clean(value).split('@')[0];
  if (/^\d{4,}$/.test(text)) return text;
  const digits = text.match(/\d{6,}/);
  return digits ? digits[0] : '';
}

function idKey(value) {
  return employeeId(value) || clean(value).toLowerCase();
}

/* ---------- durations ---------- */

export function durationToMinutes(value) {
  const text = clean(value).toLowerCase();
  if (!text) return 0;
  if (/^\d+(\.\d+)?$/.test(text)) return Math.round(Number(text));

  const clock = text.match(/^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
  if (clock) return Number(clock[1]) * 60 + Number(clock[2]) + Math.ceil(Number(clock[3] || 0) / 60);

  const part = (pattern) => Number((text.match(pattern) || [])[1] || 0);
  return Math.ceil(
    part(/(\d+(?:\.\d+)?)\s*h/) * 60 + part(/(\d+(?:\.\d+)?)\s*m/) + part(/(\d+(?:\.\d+)?)\s*s/) / 60
  );
}

export function formatDuration(totalMinutes) {
  const mins = Math.round(Number(totalMinutes) || 0);
  const hours = Math.floor(mins / 60);
  const rest = mins % 60;
  if (!hours) return `${rest} mins`;
  return rest ? `${hours}hr ${rest} mins` : `${hours}hr`;
}

/* ---------- reading the Teams file ---------- */

/** Teams saves its reports as UTF-16; Excel re-saves them as UTF-8. Both must work. */
export function decodeText(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  const sample = bytes.subarray(0, 400);
  const zeros = sample.reduce((count, byte) => count + (byte === 0 ? 1 : 0), 0);
  if (zeros > sample.length / 4) return new TextDecoder(sample[0] === 0 ? 'utf-16be' : 'utf-16le').decode(bytes);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

function toRows(text) {
  const delimiter = text.includes('\t') ? '\t' : ',';
  const { data } = Papa.parse(text, { delimiter, skipEmptyLines: false });
  return data.map((row) => row.flatMap((cell) => String(cell ?? '').split('\t')).map(clean));
}

const isParticipantHeader = (cells) => {
  const lower = cells.map((cell) => cell.toLowerCase());
  return (
    lower.some((cell) => ['name', 'full name', 'display name', 'participant name', 'user name'].includes(cell)) &&
    lower.some((cell) => cell.includes('duration'))
  );
};

function columnIndex(header, tests) {
  for (const test of tests) {
    const index = header.findIndex((cell) => test(cell.toLowerCase()));
    if (index !== -1) return index;
  }
  return -1;
}

const DATE_PATTERN = /(\d{1,2})[-_/.](\d{1,2})[-_/.](\d{4}|\d{2})(?!\d)/g;

/** Teams writes month first (12-24-26). Day first is used only when month first is impossible. */
function parseDateText(text) {
  const iso = clean(text).match(/(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    const parsed = moment(iso[0], 'YYYY-MM-DD', true);
    if (parsed.isValid()) return parsed;
  }
  const found = [...clean(text).matchAll(DATE_PATTERN)].pop();
  if (!found) return null;
  const [, first, second, year] = found;
  const fullYear = year.length === 2 ? `20${year}` : year;
  for (const [month, day] of [[first, second], [second, first]]) {
    const parsed = moment(`${fullYear}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`, 'YYYY-MM-DD', true);
    if (parsed.isValid()) return parsed;
  }
  return null;
}

function titleFromFilename(filename) {
  return clean(filename)
    .replace(/\.csv$/i, '')
    .replace(/\(\d+\)\s*$/, '')
    .replace(DATE_PATTERN, ' ')
    .replace(/attendance\s*(report)?/gi, ' ')
    .replace(/[\s_-]+$/, '')
    .replace(/^[\s_-]+/, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function parseTeamsReport(text, filename = '') {
  const rows = toRows(text);
  const sectionStart = rows.findIndex((cells) => cells.some((cell) => /^2\.\s*participants$/i.test(cell)));
  const headerIndex = rows.findIndex((cells, index) => index >= Math.max(sectionStart, 0) && isParticipantHeader(cells));
  if (headerIndex === -1) {
    throw new Error(`"${filename}" doesn't look like a Teams attendance report. The participants list wasn't found.`);
  }

  const summary = (label) => {
    const row = rows.slice(0, headerIndex).find((cells) => label.test(cells[0] || ''));
    return row ? row.slice(1).filter(Boolean).join(', ') : '';
  };
  const title = summary(/^meeting title$/i) || titleFromFilename(filename);
  const startTime = summary(/^(meeting )?start time$/i);
  const day = parseDateText(filename.replace(/\.csv$/i, '')) || parseDateText(startTime);

  const header = rows[headerIndex];
  const nameAt = columnIndex(header, [(h) => /^(full |display |participant |user )?name$/.test(h)]);
  const durationAt = columnIndex(header, [(h) => h.includes('in-meeting'), (h) => h.includes('duration')]);
  const emailAt = columnIndex(header, [(h) => h.includes('email')]);
  const upnAt = columnIndex(header, [(h) => h.includes('upn') || h.includes('participant id')]);

  const participants = [];
  for (const cells of rows.slice(headerIndex + 1)) {
    if (/^\d+\.\s+\D/.test(cells[0] || '')) break; // next section, e.g. "3. In-Meeting Activities"
    const name = cells[nameAt] || '';
    const email = (emailAt !== -1 && cells[emailAt]) || cells.find(looksLikeEmail) || '';
    if (!name && !email) continue;
    const upn = (upnAt !== -1 && cells[upnAt]) || '';
    participants.push({
      id: participantId(email) || participantId(upn) || participantId(name),
      name: name || email,
      email,
      minutes: durationToMinutes(cells[durationAt]),
    });
  }
  if (!participants.length) throw new Error(`No participants were found in "${filename}".`);

  return { filename, title, day, startTime, participants };
}

/** Oldest first, same report never counted twice, and a separate heading for each session on one day. */
export function arrangeSessions(reports) {
  const seen = new Set();
  const skipped = [];
  const kept = reports.filter((report) => {
    const signature = JSON.stringify([report.title, report.startTime, report.day && report.day.format('YYYY-MM-DD'), report.participants]);
    if (seen.has(signature)) {
      skipped.push(report.filename);
      return false;
    }
    seen.add(signature);
    return true;
  });

  const time = (report) => {
    const clock = report.startTime.match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap]m)?/i);
    let minutes = 0;
    if (clock) {
      const hour = Number(clock[1]);
      minutes = (clock[3] ? (hour % 12) + (/pm/i.test(clock[3]) ? 12 : 0) : hour) * 60 + Number(clock[2]);
    }
    return (report.day ? report.day.valueOf() : Number.MAX_SAFE_INTEGER / 2) + minutes * 60000;
  };
  kept.sort((a, b) => time(a) - time(b));

  const used = {};
  const sessions = kept.map((report) => {
    const base = report.day ? report.day.format(DATE_FORMAT) : 'No date';
    used[base] = (used[base] || 0) + 1;
    return { ...report, label: used[base] === 1 ? base : `${base} (${used[base]})` };
  });
  return { sessions, skipped };
}

/* ---------- nominations ---------- */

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

  const width = Math.max(...rows.map((row) => row.length));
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

/* ---------- building the report ---------- */

/** YES when present in at least 80% of the sessions (8 of 10 passes, 7 of 10 doesn't). */
export function passesCriteria(presentCount, totalSessions) {
  return totalSessions > 0 && presentCount * 100 >= totalSessions * PASS_PERCENT;
}

class People {
  constructor() {
    this.list = [];
  }

  add(person) {
    const entry = { id: '', name: '', email: '', minutes: {}, ...person };
    this.list.push(entry);
    return entry;
  }

  /** Employee ID decides. The name is used only when an ID is missing and exactly one person has that name. */
  find(participant) {
    if (participant.id) {
      const sameId = this.list.find((person) => person.id && idKey(person.id) === idKey(participant.id));
      if (sameId) return sameId;
    }
    const email = clean(participant.email).toLowerCase();
    if (email) {
      const sameEmail = this.list.find((person) => clean(person.email).toLowerCase() === email);
      if (sameEmail) return sameEmail;
    }
    const name = normalizeName(participant.name);
    const sameName = name ? this.list.filter((person) => normalizeName(person.name) === name) : [];
    if (sameName.length !== 1) return null;
    const [person] = sameName;
    return participant.id && person.id ? null : person;
  }

  record(person, participant, label) {
    person.minutes[label] = (person.minutes[label] || 0) + participant.minutes;
    if (!person.id) person.id = participant.id;
    if (!person.name) person.name = participant.name;
    if (!person.email) person.email = participant.email;
  }
}

export function buildReport({ sessions, nominations = null, minimumMinutes = 0 }) {
  const nominated = new People();
  const others = new People();
  (nominations || []).forEach((nomination) => nominated.add(nomination));

  // People with an ID go first, so a second join without one can be added to the right person.
  const entries = sessions
    .flatMap((session) => session.participants.map((participant) => ({ participant, label: session.label })))
    .sort((a, b) => Number(!a.participant.id) - Number(!b.participant.id));
  entries.forEach(({ participant, label }) => {
    const match = nominated.find(participant);
    if (match) return nominated.record(match, participant, label);
    const person = others.find(participant) || others.add({ id: participant.id, name: participant.name, email: participant.email });
    return others.record(person, participant, label);
  });

  const labels = sessions.map((session) => session.label);
  const finish = (person) => {
    const attendance = labels.map((label) => {
      const joined = label in person.minutes;
      const minutes = person.minutes[label] || 0;
      return { label, minutes, status: joined && minutes >= Number(minimumMinutes) ? PRESENT : NO_SHOW };
    });
    const presentCount = attendance.filter((item) => item.status === PRESENT).length;
    return {
      id: person.id,
      name: person.name,
      email: person.email,
      attendance,
      joinedCount: Object.keys(person.minutes).length,
      totalMinutes: Object.values(person.minutes).reduce((sum, minutes) => sum + minutes, 0),
      presentCount,
      noShowCount: labels.length - presentCount,
      criteria: passesCriteria(presentCount, labels.length) ? 'YES' : 'NO',
    };
  };
  const alphabetical = (a, b) => normalizeName(a.name).localeCompare(normalizeName(b.name)) || a.id.localeCompare(b.id);

  if (nominations) {
    return { labels, rows: nominated.list.map(finish), unmatched: others.list.map(finish).sort(alphabetical) };
  }
  return { labels, rows: others.list.map(finish).sort(alphabetical), unmatched: [] };
}

/* ---------- file name ---------- */

/** One title as it is; several titles ("Java Day 1", "Java Day 2") become what they share ("Java"). */
export function trainingName(sessions) {
  const titles = [...new Set(sessions.map((session) => clean(session.title)).filter(Boolean))];
  if (!titles.length) return 'Attendance';
  if (titles.length === 1) return titles[0];
  const words = titles.map((title) => title.split(/\s+/));
  const shared = [];
  while (words.every((list) => list[shared.length] && list[shared.length].toLowerCase() === words[0][shared.length].toLowerCase())) {
    shared.push(words[0][shared.length]);
  }
  const name = shared.join(' ').replace(/[\s_:|(–-]*\b(day|session|part|module)?[\s_:|(–-]*$/i, '').trim();
  return name.length >= 3 ? name : titles[0];
}

export function reportFilename(sessions) {
  const name = trainingName(sessions).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120).replace(/[. ]+$/, '');
  const days = sessions.map((session) => session.day).filter(Boolean);
  if (!days.length) return `${name || 'Attendance'}.xlsx`;
  const first = days[0].format(DATE_FORMAT);
  const last = days[days.length - 1].format(DATE_FORMAT);
  return `${name || 'Attendance'}_${first === last ? first : `${first} to ${last}`}.xlsx`;
}
