// Text helpers shared by the screen and the report rules. Kept free of libraries so the page opens quickly.

export const clean = (value) => String(value ?? '').replace(/[\u200b-\u200f\u202a-\u202e\ufeff\0]/g, '').replace(/\u00a0/g, ' ').trim();
export const looksLikeEmail = (value) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean(value));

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

export function idKey(value) {
  return employeeId(value) || clean(value).toLowerCase();
}

export function formatDuration(totalMinutes) {
  const mins = Math.round(Number(totalMinutes) || 0);
  const hours = Math.floor(mins / 60);
  const rest = mins % 60;
  if (!hours) return `${rest} mins`;
  return rest ? `${hours}hr ${rest} mins` : `${hours}hr`;
}
