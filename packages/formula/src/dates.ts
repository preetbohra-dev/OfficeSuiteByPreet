/**
 * Excel's 1900 date system. Serial 1 is 1900-01-01 and serial 60 is the fictitious
 * 1900-02-29 that Excel keeps for Lotus 1-2-3 compatibility. Times are fractions of a day.
 */

const DAY_MS = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

/** Largest serial Excel accepts: 9999-12-31. */
export const MAX_SERIAL = 2_958_465;

export interface DateParts {
  year: number;
  month: number;
  day: number;
}

/**
 * Serial number for a date, normalising month/day overflow like Excel's DATE.
 * Years 0-1899 are offset by 1900. Returns undefined when out of range.
 */
export function dateToSerial(year: number, month: number, day: number): number | undefined {
  year = Math.trunc(year);
  month = Math.trunc(month);
  day = Math.trunc(day);
  if (year < 0 || year >= 10000) return undefined;
  if (year < 1900) year += 1900;
  const first = new Date(0);
  first.setUTCFullYear(year, month - 1, 1);
  let serial = Math.round((first.getTime() - EPOCH) / DAY_MS);
  if (serial < 61) serial -= 1;
  serial += day - 1;
  return serial < 0 || serial > MAX_SERIAL ? undefined : serial;
}

/** Splits the integer part of a serial into year/month/day. Serial 0 is 1900-01-00. */
export function serialToDate(serial: number): DateParts {
  const n = Math.floor(serial);
  if (n === 0) return { year: 1900, month: 1, day: 0 };
  if (n === 60) return { year: 1900, month: 2, day: 29 };
  const d = new Date(EPOCH + (n < 60 ? n + 1 : n) * DAY_MS);
  return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, day: d.getUTCDate() };
}

/** Day of week, 0 = Sunday, matching Excel (which treats 1900-01-01 as a Sunday). */
export function dayOfWeek(serial: number): number {
  return (((Math.floor(serial) + 6) % 7) + 7) % 7;
}

/** Hours, minutes and seconds of a serial's time part, rounded to the nearest second. */
export function serialToTime(serial: number): { hour: number; minute: number; second: number } {
  const frac = serial - Math.floor(serial);
  let secs = Math.round(frac * 86400);
  if (secs >= 86400) secs = 86399;
  return { hour: Math.floor(secs / 3600), minute: Math.floor(secs / 60) % 60, second: secs % 60 };
}

/** Serial for a JS Date, using its local date and time. */
export function jsDateToSerial(d: Date): number {
  const days = dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) ?? 0;
  const secs =
    d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds() + d.getMilliseconds() / 1000;
  return days + secs / 86400;
}

export function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

export function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) || year === 1900 ? 29 : 28;
  return [4, 6, 9, 11].includes(month) ? 30 : 31;
}

export const MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

export const DAY_NAMES = [
  'Sunday',
  'Monday',
  'Tuesday',
  'Wednesday',
  'Thursday',
  'Friday',
  'Saturday',
];

const MONTH_LOOKUP = new Map(
  MONTH_NAMES.flatMap((m, i) => [
    [m.toLowerCase(), i + 1],
    [m.slice(0, 3).toLowerCase(), i + 1],
  ]),
);

function parseTime(text: string): number | undefined {
  const m = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([AaPp][Mm]?)?$/.exec(text);
  if (!m) return undefined;
  let h = Number(m[1]);
  const min = Number(m[2]);
  const s = Number(m[3] ?? 0);
  if (min > 59 || s >= 60) return undefined;
  if (m[4]) {
    if (h < 1 || h > 12) return undefined;
    const pm = m[4][0]!.toLowerCase() === 'p';
    h = (h % 12) + (pm ? 12 : 0);
  }
  return (h * 3600 + min * 60 + s) / 86400;
}

/**
 * Parses common date/time text (`2024-03-05`, `3/5/2024`, `5-Mar-2024`, `March 5, 2024`,
 * `14:30`, `2:30 PM`, or a date followed by a time) into a serial.
 */
export function parseDateText(text: string): number | undefined {
  const t = text.trim();
  const time = parseTime(t);
  if (time !== undefined) return time;
  const m =
    /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](.+))?$/.exec(t) ??
    /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(.+))?$/.exec(t) ??
    /^(\d{1,2})[- ]([A-Za-z]+)[- ](\d{2,4})(?:\s+(.+))?$/.exec(t) ??
    /^([A-Za-z]+) (\d{1,2}),? (\d{4})(?:\s+(.+))?$/.exec(t);
  if (!m) return undefined;
  let y: number, mo: number, d: number;
  if (/^\d{4}-/.test(t)) {
    [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  } else if (t.includes('/')) {
    [mo, d, y] = [Number(m[1]), Number(m[2]), Number(m[3])];
  } else if (/^\d/.test(t)) {
    [d, mo, y] = [Number(m[1]), MONTH_LOOKUP.get(m[2]!.toLowerCase()) ?? 0, Number(m[3])];
  } else {
    [mo, d, y] = [MONTH_LOOKUP.get(m[1]!.toLowerCase()) ?? 0, Number(m[2]), Number(m[3])];
  }
  if (y < 100) y += y < 30 ? 2000 : 1900;
  if (mo < 1 || mo > 12 || d < 1 || d > daysInMonth(y, mo)) return undefined;
  const serial = dateToSerial(y, mo, d);
  if (serial === undefined) return undefined;
  if (m[4] === undefined) return serial;
  const tm = parseTime(m[4].trim());
  return tm === undefined ? undefined : serial + tm;
}
