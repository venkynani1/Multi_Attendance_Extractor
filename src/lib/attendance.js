// Attendance rules, kept apart from the screen so they can be tested on their own.
import Papa from 'papaparse';
import moment from 'moment';
import { clean, employeeId, formatDuration, idKey, looksLikeEmail, normalizeName } from './text.js';

export { employeeId, formatDuration, normalizeName };
export { columnsToNominations, pastedRows, rowsToNominations } from './nominations.js';

export const PRESENT = 'Present';
export const NO_SHOW = 'No Show';
export const PASS_PERCENT = 80;
export const DATE_FORMAT = 'DD-MMM-YY';

/** IDs typed by Teams users are trusted only when they look like one, so "ravi1998@…" isn't employee 1998. */
function participantId(value) {
  const text = clean(value).split('@')[0];
  if (/^\d{4,}$/.test(text)) return text;
  const digits = text.match(/\d{6,}/);
  return digits ? digits[0] : '';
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
  const skipped = [];
  const alike = new Map();
  const signature = (report) => JSON.stringify(report.participants);
  // The full lists are compared only for files that agree on title, start, date and head count.
  const kept = reports.filter((report) => {
    const key = JSON.stringify([report.title, report.startTime, report.day && report.day.format('YYYY-MM-DD'), report.participants.length]);
    const group = alike.get(key);
    if (!group) {
      alike.set(key, { first: report, signatures: null });
      return true;
    }
    group.signatures ??= new Set([signature(group.first)]);
    const own = signature(report);
    if (group.signatures.has(own)) {
      skipped.push(report.filename);
      return false;
    }
    group.signatures.add(own);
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

/* ---------- building the report ---------- */

/** YES when present in at least 80% of the sessions (8 of 10 passes, 7 of 10 doesn't). */
export function passesCriteria(presentCount, totalSessions) {
  return totalSessions > 0 && presentCount * 100 >= totalSessions * PASS_PERCENT;
}

const emailKey = (value) => clean(value).toLowerCase();

/** Everyone in the report, indexed so that a match doesn't have to look through the whole list. */
class People {
  constructor() {
    this.list = [];
    this.byId = new Map();
    this.byEmail = new Map();
    this.byName = new Map();
  }

  add(person) {
    const entry = { id: '', name: '', email: '', minutes: {}, ...person, position: this.list.length };
    this.list.push(entry);
    if (entry.id) this.keepFirst(this.byId, idKey(entry.id), entry);
    this.keepFirst(this.byEmail, emailKey(entry.email), entry);
    this.indexName(entry);
    return entry;
  }

  /** When two people share a key, the one higher in the list wins. */
  keepFirst(index, key, entry) {
    if (!key) return;
    const current = index.get(key);
    if (!current || entry.position < current.position) index.set(key, entry);
  }

  indexName(entry) {
    const key = normalizeName(entry.name);
    if (!key) return;
    const same = this.byName.get(key);
    if (same) same.push(entry);
    else this.byName.set(key, [entry]);
  }

  /** Employee ID decides. The name is used only when an ID is missing and exactly one person has that name. */
  find(participant) {
    if (participant.id) {
      const sameId = this.byId.get(idKey(participant.id));
      if (sameId) return sameId;
    }
    const sameEmail = this.byEmail.get(emailKey(participant.email));
    if (sameEmail) return sameEmail;
    const sameName = this.byName.get(normalizeName(participant.name)) || [];
    if (sameName.length !== 1) return null;
    const [person] = sameName;
    return participant.id && person.id ? null : person;
  }

  record(person, participant, label) {
    person.minutes[label] = (person.minutes[label] || 0) + participant.minutes;
    if (!person.id && participant.id) {
      person.id = participant.id;
      this.keepFirst(this.byId, idKey(person.id), person);
    }
    if (!person.name && participant.name) {
      person.name = participant.name;
      this.indexName(person);
    }
    if (!person.email && participant.email) {
      person.email = participant.email;
      this.keepFirst(this.byEmail, emailKey(person.email), person);
    }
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
  const { compare } = new Intl.Collator();
  const alphabetically = (list) =>
    list
      .map((person) => ({ person, name: normalizeName(person.name) }))
      .sort((a, b) => compare(a.name, b.name) || compare(a.person.id, b.person.id))
      .map(({ person }) => person);

  if (nominations) {
    return { labels, rows: nominated.list.map(finish), unmatched: alphabetically(others.list.map(finish)) };
  }
  return { labels, rows: alphabetically(others.list.map(finish)), unmatched: [] };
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