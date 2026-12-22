import type { EvalValue, NumberFormatType } from './types';

export type TemporalFormatType = 'date' | 'datetime' | 'time' | 'timestamp';

export function isTemporalFormat(fmt?: NumberFormatType): fmt is TemporalFormatType {
  return fmt === 'date' || fmt === 'datetime' || fmt === 'time' || fmt === 'timestamp';
}

export interface ParsedDate {
  year: number;
  month: number; // 1..12
  day: number; // 1..31
  hour: number; // 0..23
  minute: number; // 0..59
  second: number; // 0..59
  ms: number; // 0..999
  hasTime: boolean;
  /** True when the input was a time-only value like "14:30" or a fractional serial < 1 */
  timeOnly: boolean;
}

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];
const MONTH_ABBR = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
];
const DAY_NAMES = [
  'Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday',
];
const DAY_ABBR = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

const MONTH_LOOKUP = new Map<string, number>();
MONTH_NAMES.forEach((n, i) => MONTH_LOOKUP.set(n.toLowerCase(), i + 1));
MONTH_ABBR.forEach((n, i) => MONTH_LOOKUP.set(n.toLowerCase(), i + 1));
MONTH_LOOKUP.set('sept', 9);

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30); // 1899-12-30
const MS_PER_DAY = 86_400_000;

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28;
  if (month === 4 || month === 6 || month === 9 || month === 11) return 30;
  return 31;
}

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return false;
  if (year < 1 || year > 9999) return false;
  if (month < 1 || month > 12) return false;
  if (day < 1 || day > daysInMonth(year, month)) return false;
  return true;
}

function normalizeTwoDigitYear(y: number): number {
  if (y >= 100) return y;
  return y <= 29 ? 2000 + y : 1900 + y;
}

function parseTimeParts(
  hourStr?: string,
  minStr?: string,
  secStr?: string,
  msStr?: string,
  ampm?: string,
): { hour: number; minute: number; second: number; ms: number } | null {
  if (hourStr === undefined || minStr === undefined) {
    return { hour: 0, minute: 0, second: 0, ms: 0 };
  }
  let hour = parseInt(hourStr, 10);
  const minute = parseInt(minStr, 10);
  const second = secStr ? parseInt(secStr, 10) : 0;
  const ms = msStr ? Math.round(Number(`0.${msStr}`) * 1000) : 0;

  if (minute < 0 || minute > 59 || second < 0 || second > 59) return null;
  if (ampm) {
    const upper = ampm.toUpperCase();
    if (hour < 1 || hour > 12) return null;
    if (upper === 'AM') {
      hour = hour === 12 ? 0 : hour;
    } else if (upper === 'PM') {
      hour = hour === 12 ? 12 : hour + 12;
    }
  } else if (hour < 0 || hour > 23) {
    return null;
  }
  return { hour, minute, second, ms };
}

export function serialToParsedDate(serial: number): ParsedDate | null {
  if (!Number.isFinite(serial) || serial < 0 || serial > 2958465.999999) return null;

  let wholeDays = Math.floor(serial);
  let timeMs = Math.round((serial - wholeDays) * MS_PER_DAY);
  if (timeMs >= MS_PER_DAY) {
    wholeDays += 1;
    timeMs -= MS_PER_DAY;
  }

  // Excel 1900 leap-year compatibility for serials 1..59
  let utcMs = EXCEL_EPOCH_UTC + wholeDays * MS_PER_DAY;
  if (wholeDays >= 1 && wholeDays < 60) {
    utcMs += MS_PER_DAY;
  }

  const d = new Date(utcMs);
  const hour = Math.floor(timeMs / 3_600_000);
  const remAfterHour = timeMs % 3_600_000;
  const minute = Math.floor(remAfterHour / 60_000);
  const remAfterMin = remAfterHour % 60_000;
  const second = Math.floor(remAfterMin / 1000);
  const ms = remAfterMin % 1000;

  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
    hour,
    minute,
    second,
    ms,
    hasTime: serial !== Math.floor(serial),
    timeOnly: wholeDays === 0,
  };
}

export function parsedDateToSerial(pd: ParsedDate): number {
  const utcMs = Date.UTC(pd.year, pd.month - 1, pd.day);
  let days = Math.round((utcMs - EXCEL_EPOCH_UTC) / MS_PER_DAY);
  // Adjust for Excel's phantom Feb 29, 1900
  if (days >= 2 && days <= 60 && (pd.year === 1900 && pd.month <= 2)) {
    days -= 1;
  }
  const timeFrac =
    (pd.hour * 3_600_000 + pd.minute * 60_000 + pd.second * 1000 + pd.ms) / MS_PER_DAY;
  return days + timeFrac;
}

export function parsedDateToUtcDay(pd: ParsedDate): number {
  return Math.floor(Date.UTC(pd.year, pd.month - 1, pd.day) / MS_PER_DAY);
}

export function utcDayToParsedDate(utcDay: number): ParsedDate {
  const d = new Date(utcDay * MS_PER_DAY);
  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
    hour: 0,
    minute: 0,
    second: 0,
    ms: 0,
    hasTime: false,
    timeOnly: false,
  };
}

export function dayOfWeekOf(pd: ParsedDate): number {
  return new Date(Date.UTC(pd.year, pd.month - 1, pd.day)).getUTCDay(); // 0=Sun..6=Sat
}

export function formatIsoDate(year: number, month: number, day: number): string {
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

export function formatIsoTime(hour: number, minute: number, second: number): string {
  return `${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}:${String(second).padStart(2, '0')}`;
}

export function parseDateString(raw: string): ParsedDate | null {
  const s = raw.trim();
  if (!s) return null;

  // 1) ISO: YYYY-MM-DD or YYYY/MM/DD with optional time & optional Z/offset
  const iso = s.match(
    /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?(Z|[+-]\d{2}:?\d{2})?)?$/i,
  );
  if (iso) {
    // If an explicit timezone designator (Z or ±HH:MM) is present, convert to local wall-clock time
    if (iso[9]) {
      const normalizedIso = s.replace(' ', 'T');
      const nativeDate = new Date(normalizedIso);
      if (!Number.isNaN(nativeDate.getTime())) {
        return {
          year: nativeDate.getFullYear(),
          month: nativeDate.getMonth() + 1,
          day: nativeDate.getDate(),
          hour: nativeDate.getHours(),
          minute: nativeDate.getMinutes(),
          second: nativeDate.getSeconds(),
          ms: nativeDate.getMilliseconds(),
          hasTime: true,
          timeOnly: false,
        };
      }
    }
    const year = parseInt(iso[1], 10);
    const month = parseInt(iso[2], 10);
    const day = parseInt(iso[3], 10);
    if (!isValidCalendarDate(year, month, day)) return null;
    const t = parseTimeParts(iso[4], iso[5], iso[6], iso[7], iso[8]);
    if (!t) return null;
    return {
      year,
      month,
      day,
      ...t,
      hasTime: iso[4] !== undefined,
      timeOnly: false,
    };
  }

  // 2) US M/D/YYYY or M-D-YY with optional time
  const us = s.match(
    /^(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?)?$/i,
  );
  if (us) {
    const month = parseInt(us[1], 10);
    const day = parseInt(us[2], 10);
    const year = normalizeTwoDigitYear(parseInt(us[3], 10));
    if (!isValidCalendarDate(year, month, day)) return null;
    const t = parseTimeParts(us[4], us[5], us[6], us[7], us[8]);
    if (!t) return null;
    return {
      year,
      month,
      day,
      ...t,
      hasTime: us[4] !== undefined,
      timeOnly: false,
    };
  }

  // 3) Month name first: "Dec 21, 2026" / "December 21 2026 2:30 PM"
  const mdyText = s.match(
    /^([A-Za-z]+)\.?\s+(\d{1,2}),?\s+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?)?$/i,
  );
  if (mdyText) {
    const month = MONTH_LOOKUP.get(mdyText[1].toLowerCase());
    if (month) {
      const day = parseInt(mdyText[2], 10);
      const year = normalizeTwoDigitYear(parseInt(mdyText[3], 10));
      if (!isValidCalendarDate(year, month, day)) return null;
      const t = parseTimeParts(mdyText[4], mdyText[5], mdyText[6], mdyText[7], mdyText[8]);
      if (!t) return null;
      return {
        year,
        month,
        day,
        ...t,
        hasTime: mdyText[4] !== undefined,
        timeOnly: false,
      };
    }
  }

  // 4) Day month year: "21 Dec 2026" / "21-Dec-2026"
  const dmyText = s.match(
    /^(\d{1,2})[\s-]+([A-Za-z]+)\.?[\s,-]+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?)?$/i,
  );
  if (dmyText) {
    const month = MONTH_LOOKUP.get(dmyText[2].toLowerCase());
    if (month) {
      const day = parseInt(dmyText[1], 10);
      const year = normalizeTwoDigitYear(parseInt(dmyText[3], 10));
      if (!isValidCalendarDate(year, month, day)) return null;
      const t = parseTimeParts(dmyText[4], dmyText[5], dmyText[6], dmyText[7], dmyText[8]);
      if (!t) return null;
      return {
        year,
        month,
        day,
        ...t,
        hasTime: dmyText[4] !== undefined,
        timeOnly: false,
      };
    }
  }

  // 5) Month & Year only: "Dec 2026" / "December 2026"
  const myText = s.match(/^([A-Za-z]+)\.?[\s-]+(\d{4})$/i);
  if (myText) {
    const month = MONTH_LOOKUP.get(myText[1].toLowerCase());
    if (month) {
      const year = parseInt(myText[2], 10);
      if (!isValidCalendarDate(year, month, 1)) return null;
      return { year, month, day: 1, hour: 0, minute: 0, second: 0, ms: 0, hasTime: false, timeOnly: false };
    }
  }

  // 6) Time-only: "14:30", "14:30:05", "2:30 PM"
  const timeOnly = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*(AM|PM))?$/i);
  if (timeOnly) {
    const t = parseTimeParts(timeOnly[1], timeOnly[2], timeOnly[3], timeOnly[4], timeOnly[5]);
    if (!t) return null;
    return {
      year: 1899,
      month: 12,
      day: 30,
      ...t,
      hasTime: true,
      timeOnly: true,
    };
  }

  // 7) Plain numeric string representing a serial date (e.g. "46023")
  if (/^\d+(\.\d+)?$/.test(s)) {
    return serialToParsedDate(Number(s));
  }

  return null;
}

export function unixTimestampToParsedDate(num: number): ParsedDate | null {
  if (!Number.isFinite(num)) return null;
  let ms: number | null = null;
  // 12–14 digits: Unix epoch milliseconds (e.g. 1766413805000)
  if (num >= 100_000_000_000 && num <= 9_999_999_999_999) {
    ms = Math.round(num);
  } else if (num >= 1_000_000_000 && num <= 9_999_999_999) {
    // 10 digits: Unix epoch seconds (e.g. 1766413805)
    ms = Math.round(num * 1000);
  }
  if (ms === null) return null;
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return null;
  return {
    year: d.getFullYear(),
    month: d.getMonth() + 1,
    day: d.getDate(),
    hour: d.getHours(),
    minute: d.getMinutes(),
    second: d.getSeconds(),
    ms: d.getMilliseconds(),
    hasTime: true,
    timeOnly: false,
  };
}

export function parseDateOrTimestamp(val: EvalValue): ParsedDate | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'boolean') return null;
  if (typeof val === 'number') {
    return unixTimestampToParsedDate(val) ?? serialToParsedDate(val);
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (/^\d{9,14}(\.\d+)?$/.test(trimmed)) {
      const fromUnix = unixTimestampToParsedDate(Number(trimmed));
      if (fromUnix) return fromUnix;
    }
    return parseDateString(trimmed);
  }
  return null;
}

export function formatDateByStyle(pd: ParsedDate, fmt: TemporalFormatType): string {
  const monthShort = MONTH_ABBR[pd.month - 1];
  const datePart = `${monthShort} ${pd.day}, ${pd.year}`;
  const hour12 = pd.hour % 12 || 12;
  const ampm = pd.hour < 12 ? 'AM' : 'PM';
  const minPad = String(pd.minute).padStart(2, '0');
  const secPad = String(pd.second).padStart(2, '0');

  if (fmt === 'date') {
    return datePart;
  }
  if (fmt === 'time') {
    return pd.second > 0 ? `${hour12}:${minPad}:${secPad} ${ampm}` : `${hour12}:${minPad} ${ampm}`;
  }
  if (fmt === 'datetime') {
    return `${datePart} ${hour12}:${minPad} ${ampm}`;
  }
  // 'timestamp' -> unambiguous sortable ISO-style timestamp
  return `${formatIsoDate(pd.year, pd.month, pd.day)} ${formatIsoTime(pd.hour, pd.minute, pd.second)}`;
}

export function toDateInputValue(val: EvalValue, mode: TemporalFormatType): string {
  const pd = parseDateOrTimestamp(val);
  if (!pd) return '';
  if (mode === 'date') {
    return formatIsoDate(pd.year, pd.month, pd.day);
  }
  if (mode === 'time') {
    return formatIsoTime(pd.hour, pd.minute, pd.second);
  }
  if (mode === 'datetime') {
    const dateStr = formatIsoDate(pd.year, pd.month, pd.day);
    const hh = String(pd.hour).padStart(2, '0');
    const mm = String(pd.minute).padStart(2, '0');
    return `${dateStr}T${hh}:${mm}`;
  }
  // 'timestamp'
  return `${formatIsoDate(pd.year, pd.month, pd.day)}T${formatIsoTime(pd.hour, pd.minute, pd.second)}`;
}

export function fromDateInputValue(inputVal: string, mode: TemporalFormatType): string {
  const trimmed = inputVal.trim();
  if (!trimmed) return '';
  if (mode === 'date') return trimmed;
  if (mode === 'time') return trimmed.length === 5 ? `${trimmed}:00` : trimmed;
  // Convert HTML datetime-local ("YYYY-MM-DDTHH:mm[:ss]") to clean spreadsheet timestamp
  const normalized = trimmed.replace('T', ' ');
  if (mode === 'timestamp' && normalized.length === 16) {
    return `${normalized}:00`;
  }
  return normalized;
}

export function parseSpreadsheetDate(val: EvalValue): ParsedDate | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'boolean') return null;
  if (typeof val === 'number') return serialToParsedDate(val);
  if (typeof val === 'string') return parseDateString(val);
  return null;
}

export function requireDate(val: EvalValue): ParsedDate {
  if (typeof val === 'object' && val !== null && 'error' in val) {
    throw new Error(val.error);
  }
  const pd = parseSpreadsheetDate(val);
  if (!pd) throw new Error('#VALUE!');
  return pd;
}

export function makeDateIsoFromParts(year: number, month: number, day: number): EvalValue {
  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day)) {
    return { error: '#NUM!' };
  }
  let y = Math.trunc(year);
  if (y >= 0 && y < 1900) y += 1900;
  const m = Math.trunc(month);
  const d = Math.trunc(day);
  // Use setUTCFullYear to prevent 0..99 from remapping to 1900..1999
  const dt = new Date(0);
  dt.setUTCFullYear(y, m - 1, d);
  const ry = dt.getUTCFullYear();
  if (ry < 1 || ry > 9999) return { error: '#NUM!' };
  return formatIsoDate(ry, dt.getUTCMonth() + 1, dt.getUTCDate());
}

export function makeTimeIsoFromParts(hour: number, minute: number, second: number): EvalValue {
  if (!Number.isFinite(hour) || !Number.isFinite(minute) || !Number.isFinite(second)) {
    return { error: '#NUM!' };
  }
  const totalSec =
    Math.trunc(hour) * 3600 + Math.trunc(minute) * 60 + Math.trunc(second);
  if (totalSec < 0) return { error: '#NUM!' };
  const wrapped = ((totalSec % 86400) + 86400) % 86400;
  const h = Math.floor(wrapped / 3600);
  const m = Math.floor((wrapped % 3600) / 60);
  const s = wrapped % 60;
  return formatIsoTime(h, m, s);
}

export function addMonthsToDate(pd: ParsedDate, months: number): ParsedDate {
  const whole = Math.trunc(months);
  const totalMonths = pd.year * 12 + (pd.month - 1) + whole;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = ((totalMonths % 12) + 12) % 12 + 1;
  const maxDay = daysInMonth(targetYear, targetMonth);
  const targetDay = Math.min(pd.day, maxDay);
  return {
    year: targetYear,
    month: targetMonth,
    day: targetDay,
    hour: 0,
    minute: 0,
    second: 0,
    ms: 0,
    hasTime: false,
    timeOnly: false,
  };
}

export function endOfMonthDate(pd: ParsedDate, months: number): ParsedDate {
  const whole = Math.trunc(months);
  const totalMonths = pd.year * 12 + (pd.month - 1) + whole;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = ((totalMonths % 12) + 12) % 12 + 1;
  return {
    year: targetYear,
    month: targetMonth,
    day: daysInMonth(targetYear, targetMonth),
    hour: 0,
    minute: 0,
    second: 0,
    ms: 0,
    hasTime: false,
    timeOnly: false,
  };
}

export function computeWeekday(pd: ParsedDate, returnType = 1): EvalValue {
  const dow = dayOfWeekOf(pd); // 0=Sun .. 6=Sat
  const rt = Math.trunc(returnType);
  switch (rt) {
    case 1:
    case 17:
      return dow + 1; // Sun=1..Sat=7
    case 2:
    case 11:
      return dow === 0 ? 7 : dow; // Mon=1..Sun=7
    case 3:
      return dow === 0 ? 6 : dow - 1; // Mon=0..Sun=6
    case 12:
      return ((dow + 5) % 7) + 1; // Tue=1..Mon=7
    case 13:
      return ((dow + 4) % 7) + 1; // Wed=1..Tue=7
    case 14:
      return ((dow + 3) % 7) + 1; // Thu=1..Wed=7
    case 15:
      return ((dow + 2) % 7) + 1; // Fri=1..Thu=7
    case 16:
      return ((dow + 1) % 7) + 1; // Sat=1..Fri=7
    default:
      return { error: '#NUM!' };
  }
}

export function computeIsoWeekNum(pd: ParsedDate): number {
  const target = new Date(Date.UTC(pd.year, pd.month - 1, pd.day));
  const dayNum = (target.getUTCDay() + 6) % 7; // Mon=0..Sun=6
  target.setUTCDate(target.getUTCDate() - dayNum + 3); // Thursday in current week
  const firstThursday = new Date(Date.UTC(target.getUTCFullYear(), 0, 4));
  const firstDayNum = (firstThursday.getUTCDay() + 6) % 7;
  firstThursday.setUTCDate(firstThursday.getUTCDate() - firstDayNum + 3);
  return 1 + Math.round((target.getTime() - firstThursday.getTime()) / (7 * MS_PER_DAY));
}

export function computeWeekNum(pd: ParsedDate, returnType = 1): EvalValue {
  const rt = Math.trunc(returnType);
  if (rt === 21) return computeIsoWeekNum(pd);

  let weekStart: number; // 0=Sun..6=Sat
  switch (rt) {
    case 1:
    case 17:
      weekStart = 0;
      break;
    case 2:
    case 11:
      weekStart = 1;
      break;
    case 12:
      weekStart = 2;
      break;
    case 13:
      weekStart = 3;
      break;
    case 14:
      weekStart = 4;
      break;
    case 15:
      weekStart = 5;
      break;
    case 16:
      weekStart = 6;
      break;
    default:
      return { error: '#NUM!' };
  }

  const jan1 = new Date(Date.UTC(pd.year, 0, 1));
  const jan1Dow = jan1.getUTCDay();
  const offset = (jan1Dow - weekStart + 7) % 7;
  const dayOfYear = Math.floor((Date.UTC(pd.year, pd.month - 1, pd.day) - jan1.getTime()) / MS_PER_DAY);
  return Math.floor((dayOfYear + offset) / 7) + 1;
}

export function computeDateDif(start: ParsedDate, end: ParsedDate, unitRaw: string): EvalValue {
  const sDay = parsedDateToUtcDay(start);
  const eDay = parsedDateToUtcDay(end);
  if (sDay > eDay) return { error: '#NUM!' };

  const unit = unitRaw.trim().toUpperCase();
  if (unit === 'D') {
    return eDay - sDay;
  }
  if (unit === 'Y') {
    let years = end.year - start.year;
    if (end.month < start.month || (end.month === start.month && end.day < start.day)) {
      years -= 1;
    }
    return Math.max(0, years);
  }
  if (unit === 'M') {
    let months = (end.year - start.year) * 12 + (end.month - start.month);
    if (end.day < start.day) {
      months -= 1;
    }
    return Math.max(0, months);
  }
  if (unit === 'YM') {
    let months = end.month - start.month;
    if (end.day < start.day) months -= 1;
    if (months < 0) months += 12;
    return months;
  }
  if (unit === 'YD') {
    const startThisYearDay = parsedDateToUtcDay({
      ...start,
      year: end.year,
      day: Math.min(start.day, daysInMonth(end.year, start.month)),
    });
    if (startThisYearDay <= eDay) {
      return eDay - startThisYearDay;
    }
    const prevYear = end.year - 1;
    const startPrevYearDay = parsedDateToUtcDay({
      ...start,
      year: prevYear,
      day: Math.min(start.day, daysInMonth(prevYear, start.month)),
    });
    return eDay - startPrevYearDay;
  }
  if (unit === 'MD') {
    if (end.day >= start.day) {
      return end.day - start.day;
    }
    // Days in the month immediately preceding end
    const prevMonth = end.month === 1 ? 12 : end.month - 1;
    const prevYear = end.month === 1 ? end.year - 1 : end.year;
    const dim = daysInMonth(prevYear, prevMonth);
    return dim - Math.min(start.day, dim) + end.day;
  }
  return { error: '#VALUE!' };
}

export function computeDays360(
  start: ParsedDate,
  end: ParsedDate,
  european = false,
): number {
  let d1 = start.day;
  let m1 = start.month;
  const y1 = start.year;
  let d2 = end.day;
  let m2 = end.month;
  const y2 = end.year;

  if (european) {
    if (d1 === 31) d1 = 30;
    if (d2 === 31) d2 = 30;
  } else {
    const isEndFeb = m1 === 2 && d1 === daysInMonth(y1, 2);
    if (isEndFeb) d1 = 30;
    if (d1 === 31) d1 = 30;
    if (d2 === 31 && d1 === 30) d2 = 30;
    if (isEndFeb && m2 === 2 && d2 === daysInMonth(y2, 2)) d2 = 30;
  }

  return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
}

export function computeYearFrac(
  start: ParsedDate,
  end: ParsedDate,
  basis = 0,
): EvalValue {
  const b = Math.trunc(basis);
  if (b < 0 || b > 4) return { error: '#NUM!' };

  let s = start;
  let e = end;
  if (parsedDateToUtcDay(s) > parsedDateToUtcDay(e)) {
    const tmp = s;
    s = e;
    e = tmp;
  }

  const diffDays = parsedDateToUtcDay(e) - parsedDateToUtcDay(s);
  if (diffDays === 0) return 0;

  switch (b) {
    case 0:
      return computeDays360(s, e, false) / 360;
    case 4:
      return computeDays360(s, e, true) / 360;
    case 2:
      return diffDays / 360;
    case 3:
      return diffDays / 365;
    case 1: {
      // Actual / Actual
      if (s.year === e.year) {
        return diffDays / (isLeapYear(s.year) ? 366 : 365);
      }
      if (e.year - s.year === 1 && (e.month < s.month || (e.month === s.month && e.day <= s.day))) {
        const hasFeb29 =
          (isLeapYear(s.year) && s.month <= 2) ||
          (isLeapYear(e.year) && (e.month > 2 || (e.month === 2 && e.day === 29)));
        return diffDays / (hasFeb29 ? 366 : 365);
      }
      let totalDaysInYears = 0;
      const yearCount = e.year - s.year + 1;
      for (let y = s.year; y <= e.year; y++) {
        totalDaysInYears += isLeapYear(y) ? 366 : 365;
      }
      return diffDays / (totalDaysInYears / yearCount);
    }
    default:
      return { error: '#NUM!' };
  }
}

export function buildHolidayDaySet(holidayVals: EvalValue[]): Set<number> {
  const set = new Set<number>();
  for (const v of holidayVals) {
    if (v === null || v === undefined || v === '') continue;
    const pd = parseSpreadsheetDate(v);
    if (!pd) throw new Error('#VALUE!');
    set.add(parsedDateToUtcDay(pd));
  }
  return set;
}

export function computeWorkday(
  start: ParsedDate,
  days: number,
  holidays: Set<number>,
): EvalValue {
  if (!Number.isFinite(days)) return { error: '#NUM!' };
  let remaining = Math.trunc(days);
  let cur = parsedDateToUtcDay(start);
  if (remaining === 0) return formatIsoDate(start.year, start.month, start.day);

  const step = remaining > 0 ? 1 : -1;
  remaining = Math.abs(remaining);

  let guard = 0;
  while (remaining > 0 && guard < 1_000_000) {
    cur += step;
    guard++;
    const dow = new Date(cur * MS_PER_DAY).getUTCDay();
    if (dow !== 0 && dow !== 6 && !holidays.has(cur)) {
      remaining--;
    }
  }
  if (remaining > 0) return { error: '#NUM!' };
  const pd = utcDayToParsedDate(cur);
  return formatIsoDate(pd.year, pd.month, pd.day);
}

export function computeNetworkdays(
  start: ParsedDate,
  end: ParsedDate,
  holidays: Set<number>,
): number {
  const sDay = parsedDateToUtcDay(start);
  const eDay = parsedDateToUtcDay(end);
  const sign = sDay <= eDay ? 1 : -1;
  const lo = Math.min(sDay, eDay);
  const hi = Math.max(sDay, eDay);

  let count = 0;
  for (let d = lo; d <= hi; d++) {
    const dow = new Date(d * MS_PER_DAY).getUTCDay();
    if (dow !== 0 && dow !== 6 && !holidays.has(d)) {
      count++;
    }
  }
  return count * sign;
}

// --- TEXT(value, format_text) Formatting Engine ---

function splitFormatSections(fmt: string): string[] {
  const sections: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\' && !inQuotes && i + 1 < fmt.length) {
      cur += ch + fmt[i + 1];
      i++;
      continue;
    }
    if (ch === '"') {
      inQuotes = !inQuotes;
      cur += ch;
      continue;
    }
    if (ch === ';' && !inQuotes) {
      sections.push(cur);
      cur = '';
      continue;
    }
    cur += ch;
  }
  sections.push(cur);
  return sections;
}

function stripBracketDirectives(section: string): string {
  // Remove [Red], [Green], [Color3], [>100], etc., while preserving elapsed [h], [m], [s]
  let out = '';
  let inQuotes = false;
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '\\' && !inQuotes && i + 1 < section.length) {
      out += ch + section[i + 1];
      i++;
      continue;
    }
    if (ch === '"') {
      inQuotes = !inQuotes;
      out += ch;
      continue;
    }
    if (ch === '[' && !inQuotes) {
      const close = section.indexOf(']', i + 1);
      if (close !== -1) {
        const inner = section.slice(i + 1, close);
        if (/^(h+|m+|s+)$/i.test(inner)) {
          out += section.slice(i, close + 1);
        }
        i = close;
        continue;
      }
    }
    out += ch;
  }
  return out;
}

function stripLiteralsForCheck(section: string): string {
  let out = '';
  let inQuotes = false;
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '\\' && !inQuotes && i + 1 < section.length) {
      i++;
      continue;
    }
    if (ch === '"') {
      inQuotes = !inQuotes;
      continue;
    }
    if (!inQuotes) out += ch;
  }
  return out;
}

function isDateFormatSection(section: string): boolean {
  const bare = stripLiteralsForCheck(section);
  return /(\[(h+|m+|s+)\]|am\/pm|a\/p|[ymdhs])/i.test(bare) && !/[#?@]/.test(bare) && !/e[+-]/i.test(bare);
}

interface DateToken {
  kind: 'lit' | 'tok';
  value: string;
}

function tokenizeDateFormat(section: string): DateToken[] {
  const tokens: DateToken[] = [];
  let i = 0;
  const len = section.length;

  while (i < len) {
    const ch = section[i];
    if (ch === '"') {
      let lit = '';
      i++;
      while (i < len && section[i] !== '"') {
        lit += section[i++];
      }
      i++; // skip closing quote
      tokens.push({ kind: 'lit', value: lit });
      continue;
    }
    if (ch === '\\' && i + 1 < len) {
      tokens.push({ kind: 'lit', value: section[i + 1] });
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = section.indexOf(']', i + 1);
      if (close !== -1) {
        const inner = section.slice(i + 1, close);
        if (/^(h+|m+|s+)$/i.test(inner)) {
          tokens.push({ kind: 'tok', value: `[${inner.toLowerCase()}]` });
          i = close + 1;
          continue;
        }
      }
    }
    const rest = section.slice(i);
    const ampmMatch = rest.match(/^(AM\/PM|am\/pm|A\/P|a\/p)/i);
    if (ampmMatch) {
      tokens.push({ kind: 'tok', value: ampmMatch[1] });
      i += ampmMatch[1].length;
      continue;
    }
    if (/[yYmMdDhHsS]/.test(ch)) {
      const lower = ch.toLowerCase();
      let j = i;
      while (j < len && section[j].toLowerCase() === lower) j++;
      tokens.push({ kind: 'tok', value: section.slice(i, j).toLowerCase() });
      i = j;
      continue;
    }
    if (ch === '0' && tokens.length > 0 && tokens[tokens.length - 1].kind === 'lit' && tokens[tokens.length - 1].value === '.') {
      let j = i;
      while (j < len && section[j] === '0') j++;
      tokens.push({ kind: 'tok', value: `frac:${j - i}` });
      i = j;
      continue;
    }
    tokens.push({ kind: 'lit', value: ch });
    i++;
  }
  return tokens;
}

function formatDateWithSection(pd: ParsedDate, section: string, rawNumber: number | null): string {
  const tokens = tokenizeDateFormat(section);
  const hasMeridiem = tokens.some(
    (t) => t.kind === 'tok' && /^(am\/pm|a\/p)$/i.test(t.value),
  );

  // Determine which m/mm tokens represent minutes instead of months
  const isMinuteToken = new Array<boolean>(tokens.length).fill(false);
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.kind !== 'tok') continue;
    if (t.value !== 'm' && t.value !== 'mm') continue;
    // Look backwards for nearest token
    let prevTok: string | null = null;
    for (let j = i - 1; j >= 0; j--) {
      if (tokens[j].kind === 'tok') {
        prevTok = tokens[j].value;
        break;
      }
    }
    let nextTok: string | null = null;
    for (let j = i + 1; j < tokens.length; j++) {
      if (tokens[j].kind === 'tok') {
        nextTok = tokens[j].value;
        break;
      }
    }
    if (
      (prevTok && /^(h|hh|\[h+\])$/.test(prevTok)) ||
      (nextTok && /^(s|ss|\[s+\])$/.test(nextTok))
    ) {
      isMinuteToken[i] = true;
    }
  }

  const dow = dayOfWeekOf(pd);
  const elapsedDays = rawNumber !== null ? rawNumber : parsedDateToSerial(pd);
  const totalSeconds = Math.round(Math.max(0, elapsedDays) * 86400);

  let out = '';
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.kind === 'lit') {
      out += t.value;
      continue;
    }
    const v = t.value;
    if (v === 'yyyy' || v === 'yyy') {
      out += String(pd.year).padStart(4, '0');
    } else if (v === 'yy' || v === 'y') {
      out += String(pd.year % 100).padStart(2, '0');
    } else if (v === 'mmmm') {
      out += MONTH_NAMES[pd.month - 1];
    } else if (v === 'mmm') {
      out += MONTH_ABBR[pd.month - 1];
    } else if (v === 'mm') {
      out += isMinuteToken[i]
        ? String(pd.minute).padStart(2, '0')
        : String(pd.month).padStart(2, '0');
    } else if (v === 'm') {
      out += isMinuteToken[i] ? String(pd.minute) : String(pd.month);
    } else if (v.startsWith('mmmmm')) {
      out += MONTH_NAMES[pd.month - 1][0];
    } else if (v === 'dddd') {
      out += DAY_NAMES[dow];
    } else if (v === 'ddd') {
      out += DAY_ABBR[dow];
    } else if (v === 'dd') {
      out += String(pd.day).padStart(2, '0');
    } else if (v === 'd') {
      out += String(pd.day);
    } else if (v === 'hh' || v === 'h') {
      const h = hasMeridiem ? pd.hour % 12 || 12 : pd.hour;
      out += v === 'hh' ? String(h).padStart(2, '0') : String(h);
    } else if (v === 'ss') {
      out += String(pd.second).padStart(2, '0');
    } else if (v === 's') {
      out += String(pd.second);
    } else if (v.startsWith('frac:')) {
      const digits = parseInt(v.slice(5), 10);
      out += String(pd.ms).padStart(3, '0').slice(0, digits).padEnd(digits, '0');
    } else if (/^\[h+\]$/.test(v)) {
      const pad = v.length - 2;
      out += String(Math.floor(totalSeconds / 3600)).padStart(pad, '0');
    } else if (/^\[m+\]$/.test(v)) {
      const pad = v.length - 2;
      out += String(Math.floor(totalSeconds / 60)).padStart(pad, '0');
    } else if (/^\[s+\]$/.test(v)) {
      const pad = v.length - 2;
      out += String(totalSeconds).padStart(pad, '0');
    } else if (v === 'AM/PM') {
      out += pd.hour < 12 ? 'AM' : 'PM';
    } else if (v === 'am/pm') {
      out += pd.hour < 12 ? 'am' : 'pm';
    } else if (v === 'A/P') {
      out += pd.hour < 12 ? 'A' : 'P';
    } else if (v === 'a/p') {
      out += pd.hour < 12 ? 'a' : 'p';
    } else if (/^am\/pm$/i.test(v)) {
      const upper = v === v.toUpperCase();
      out += upper ? (pd.hour < 12 ? 'AM' : 'PM') : pd.hour < 12 ? 'am' : 'pm';
    } else if (/^a\/p$/i.test(v)) {
      const upper = v === v.toUpperCase();
      out += upper ? (pd.hour < 12 ? 'A' : 'P') : pd.hour < 12 ? 'a' : 'p';
    } else {
      out += v;
    }
  }
  return out;
}

interface ParsedMaskChar {
  kind: 'lit' | 'ph';
  value: string;
}

function tokenizeNumberSection(section: string): ParsedMaskChar[] {
  const out: ParsedMaskChar[] = [];
  let inQuotes = false;
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '\\' && !inQuotes && i + 1 < section.length) {
      out.push({ kind: 'lit', value: section[i + 1] });
      i++;
      continue;
    }
    if (ch === '"') {
      inQuotes = !inQuotes;
      continue;
    }
    if (inQuotes) {
      out.push({ kind: 'lit', value: ch });
      continue;
    }
    if (ch === '_') {
      if (i + 1 < section.length) {
        out.push({ kind: 'lit', value: ' ' });
        i++;
      }
      continue;
    }
    if (ch === '0' || ch === '#' || ch === '?' || ch === '.' || ch === ',' || ch === '%') {
      out.push({ kind: 'ph', value: ch });
    } else {
      out.push({ kind: 'lit', value: ch });
    }
  }
  return out;
}

function insertThousandsGrouping(digits: string): string {
  return digits.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function formatScientific(num: number, section: string): string {
  const bare = stripLiteralsForCheck(section);
  const expMatch = bare.match(/^(.*?)([eE])([+-])(0+)$/);
  if (!expMatch) return String(num);
  const [, mantissaMask, eChar, signChar, expZeros] = expMatch;
  const dotIdx = mantissaMask.indexOf('.');
  const decDigits = dotIdx === -1 ? 0 : (mantissaMask.slice(dotIdx + 1).match(/[0#?]/g) || []).length;

  const absNum = Math.abs(num);
  const expStr = absNum.toExponential(decDigits);
  const [mantStr, rawExp] = expStr.split(/e/i);
  const expNum = parseInt(rawExp, 10);
  const expSign = expNum < 0 ? '-' : signChar === '+' ? '+' : '';
  const expAbs = String(Math.abs(expNum)).padStart(expZeros.length, '0');
  const sign = num < 0 ? '-' : '';
  return `${sign}${mantStr}${eChar}${expSign}${expAbs}`;
}

function formatNumberWithSection(rawNum: number, section: string, isNegativeAuto: boolean): string {
  const bare = stripLiteralsForCheck(section);

  // If section has no numeric placeholders at all (e.g. "Zero" or "-"), emit literals only
  if (!/[0#?@]/.test(bare)) {
    return tokenizeNumberSection(section)
      .map((t) => t.value)
      .join('');
  }

  // Scientific notation
  if (/[eE][+-]0+/.test(bare)) {
    return formatScientific(rawNum, section);
  }

  const tokens = tokenizeNumberSection(section);

  // Count % signs and apply scaling
  let percentCount = 0;
  for (const t of tokens) {
    if (t.kind === 'ph' && t.value === '%') percentCount++;
  }
  let scaled = Math.abs(rawNum) * Math.pow(100, percentCount);

  // Check decimal point
  const dotIdx = tokens.findIndex((t) => t.kind === 'ph' && t.value === '.');
  const intEnd = dotIdx === -1 ? tokens.length : dotIdx;

  // Detect trailing scaling commas immediately after the last digit placeholder in integer part
  let lastIntDigitIdx = -1;
  for (let i = intEnd - 1; i >= 0; i--) {
    if (tokens[i].kind === 'ph' && (tokens[i].value === '0' || tokens[i].value === '#' || tokens[i].value === '?')) {
      lastIntDigitIdx = i;
      break;
    }
  }
  let trailingCommas = 0;
  const trailingCommaIndices = new Set<number>();
  if (lastIntDigitIdx !== -1) {
    for (let i = lastIntDigitIdx + 1; i < intEnd; i++) {
      if (tokens[i].kind === 'ph' && tokens[i].value === ',') {
        trailingCommas++;
        trailingCommaIndices.add(i);
      } else {
        break;
      }
    }
  }
  // Also support scaling commas placed immediately after the fractional digits (e.g. $#,##0.0,,"M")
  if (dotIdx !== -1) {
    let lastFracDigitIdx = -1;
    for (let i = tokens.length - 1; i > dotIdx; i--) {
      if (tokens[i].kind === 'ph' && (tokens[i].value === '0' || tokens[i].value === '#' || tokens[i].value === '?')) {
        lastFracDigitIdx = i;
        break;
      }
    }
    if (lastFracDigitIdx !== -1) {
      for (let i = lastFracDigitIdx + 1; i < tokens.length; i++) {
        if (tokens[i].kind === 'ph' && tokens[i].value === ',') {
          trailingCommas++;
          trailingCommaIndices.add(i);
        } else {
          break;
        }
      }
    }
  }
  if (trailingCommas > 0) {
    scaled /= Math.pow(1000, trailingCommas);
  }

  // Detect internal grouping commas between integer placeholders
  let useGrouping = false;
  let firstIntDigitIdx = -1;
  for (let i = 0; i < intEnd; i++) {
    if (tokens[i].kind === 'ph' && (tokens[i].value === '0' || tokens[i].value === '#' || tokens[i].value === '?')) {
      firstIntDigitIdx = i;
      break;
    }
  }
  const internalCommaIndices = new Set<number>();
  if (firstIntDigitIdx !== -1 && lastIntDigitIdx !== -1) {
    for (let i = firstIntDigitIdx + 1; i < lastIntDigitIdx; i++) {
      if (tokens[i].kind === 'ph' && tokens[i].value === ',') {
        useGrouping = true;
        internalCommaIndices.add(i);
      }
    }
  }

  // Gather integer & fractional digit placeholder positions
  const intPhIndices: number[] = [];
  for (let i = 0; i < intEnd; i++) {
    if (tokens[i].kind === 'ph' && (tokens[i].value === '0' || tokens[i].value === '#' || tokens[i].value === '?')) {
      intPhIndices.push(i);
    }
  }
  const fracPhIndices: number[] = [];
  if (dotIdx !== -1) {
    for (let i = dotIdx + 1; i < tokens.length; i++) {
      if (tokens[i].kind === 'ph' && (tokens[i].value === '0' || tokens[i].value === '#' || tokens[i].value === '?')) {
        fracPhIndices.push(i);
      }
    }
  }

  // Round scaled value to fracPhIndices.length decimal places
  const fracMax = fracPhIndices.length;
  const roundedStr = scaled.toFixed(Math.min(fracMax, 15));
  const [rawIntDigits, rawFracDigits = ''] = roundedStr.split('.');

  // Avoid showing "-0" when value rounds to zero
  const isAllZero = Number(roundedStr) === 0;
  const showMinus = isNegativeAuto && rawNum < 0 && !isAllZero;

  // Map integer digits to placeholder slots right-to-left
  const intDigitSlots = new Array<string>(intPhIndices.length).fill('');
  const significantInt = rawIntDigits === '0' ? '' : rawIntDigits;
  let dPos = significantInt.length - 1;
  for (let p = intPhIndices.length - 1; p >= 0; p--) {
    const phType = tokens[intPhIndices[p]].value;
    if (dPos >= 0) {
      intDigitSlots[p] = significantInt[dPos--];
    } else if (phType === '0') {
      intDigitSlots[p] = '0';
    } else if (phType === '?') {
      intDigitSlots[p] = ' ';
    } else {
      intDigitSlots[p] = '';
    }
  }
  // Extra leading integer digits overflow into the first slot
  const overflowInt = dPos >= 0 ? significantInt.slice(0, dPos + 1) : '';

  // Map fractional digits left-to-right (strip trailing zeros for '#' slots)
  let trimmedFrac = rawFracDigits;
  while (trimmedFrac.length > 0 && trimmedFrac.endsWith('0')) {
    const lastSlotIdx = trimmedFrac.length - 1;
    if (lastSlotIdx < fracPhIndices.length && tokens[fracPhIndices[lastSlotIdx]].value === '#') {
      trimmedFrac = trimmedFrac.slice(0, -1);
    } else {
      break;
    }
  }
  const fracDigitSlots = new Array<string>(fracPhIndices.length).fill('');
  for (let p = 0; p < fracPhIndices.length; p++) {
    const phType = tokens[fracPhIndices[p]].value;
    if (p < trimmedFrac.length) {
      fracDigitSlots[p] = trimmedFrac[p];
    } else if (phType === '0') {
      fracDigitSlots[p] = '0';
    } else if (phType === '?') {
      fracDigitSlots[p] = ' ';
    } else {
      fracDigitSlots[p] = '';
    }
  }

  // Build integer string — handle thousands grouping cleanly for standard masks
  const intPhMap = new Map<number, string>();
  intPhIndices.forEach((tokIdx, pos) => intPhMap.set(tokIdx, intDigitSlots[pos]));
  const fracPhMap = new Map<number, string>();
  fracPhIndices.forEach((tokIdx, pos) => fracPhMap.set(tokIdx, fracDigitSlots[pos]));

  let prefix = '';
  let intBody = '';
  let suffix = '';

  if (firstIntDigitIdx !== -1 && lastIntDigitIdx !== -1) {
    for (let i = 0; i < firstIntDigitIdx; i++) {
      prefix += tokens[i].value;
    }
    if (useGrouping) {
      // Combine integer digits and apply standard 3-digit grouping
      let plainDigits = overflowInt;
      let leadSpaces = '';
      for (let i = firstIntDigitIdx; i <= lastIntDigitIdx; i++) {
        if (internalCommaIndices.has(i)) continue;
        if (intPhMap.has(i)) {
          const ch = intPhMap.get(i)!;
          if (ch === ' ') leadSpaces += ' ';
          else plainDigits += ch;
        }
      }
      intBody = leadSpaces + insertThousandsGrouping(plainDigits);
    } else {
      // Preserve literals inside fixed masks like "000-000-0000"
      let placedOverflow = false;
      for (let i = firstIntDigitIdx; i <= lastIntDigitIdx; i++) {
        if (intPhMap.has(i)) {
          const ch = intPhMap.get(i)!;
          if (!placedOverflow && overflowInt) {
            intBody += overflowInt + ch;
            placedOverflow = true;
          } else {
            intBody += ch;
          }
        } else if (!trailingCommaIndices.has(i) && !internalCommaIndices.has(i)) {
          intBody += tokens[i].value;
        }
      }
    }
  } else {
    for (let i = 0; i < intEnd; i++) {
      if (!trailingCommaIndices.has(i)) {
        prefix += tokens[i].value;
      }
    }
  }

  let fracBody = '';
  const hasAnyFracOutput = fracDigitSlots.some((c) => c !== '');
  if (dotIdx !== -1) {
    const showDot = hasAnyFracOutput || (fracPhIndices.length === 0 && bare.endsWith('.'));
    if (showDot) fracBody += '.';
    for (let i = dotIdx + 1; i < tokens.length; i++) {
      if (trailingCommaIndices.has(i)) continue;
      if (fracPhMap.has(i)) {
        fracBody += fracPhMap.get(i)!;
      } else if (tokens[i].kind === 'ph' && tokens[i].value === '%') {
        suffix += '%';
      } else {
        suffix += tokens[i].value;
      }
    }
  } else {
    const afterInt = lastIntDigitIdx !== -1 ? lastIntDigitIdx + 1 : intEnd;
    for (let i = afterInt; i < tokens.length; i++) {
      if (trailingCommaIndices.has(i)) continue;
      suffix += tokens[i].value;
    }
  }

  // Place minus sign naturally before prefix (e.g. "-$1,234.50" or "-42%")
  return `${showMinus ? '-' : ''}${prefix}${intBody}${fracBody}${suffix}`;
}

export function formatValueWithTextPattern(val: EvalValue, formatText: string): EvalValue {
  if (typeof val === 'object' && val !== null && 'error' in val) return val;
  if (val === null) return formatValueWithTextPattern('', formatText);
  if (formatText === '') return typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val);

  const sections = splitFormatSections(formatText).map(stripBracketDirectives);

  // If value is a non-numeric, non-date string:
  const asNum =
    typeof val === 'number'
      ? val
      : typeof val === 'string' && val.trim() !== '' && /^-?\d{1,3}(,\d{3})*(\.\d+)?$|^-?\d+(\.\d+)?$/.test(val.trim())
        ? Number(val.trim().replace(/,/g, ''))
        : null;

  const asDate =
    typeof val === 'string'
      ? parseDateString(val)
      : typeof val === 'number'
        ? serialToParsedDate(val)
        : null;

  // 1) Check if format is clearly a date/time pattern
  const firstSection = sections[0];
  if (isDateFormatSection(firstSection)) {
    if (asDate) {
      return formatDateWithSection(asDate, firstSection, typeof val === 'number' ? val : null);
    }
    if (typeof val === 'string') return val;
    if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
    return { error: '#VALUE!' };
  }

  // 2) Numeric value formatting
  if (asNum !== null && Number.isFinite(asNum)) {
    if (asNum < 0) {
      if (sections.length >= 2) {
        return formatNumberWithSection(asNum, sections[1], false);
      }
      return formatNumberWithSection(asNum, sections[0], true);
    }
    if (asNum === 0 && sections.length >= 3) {
      return formatNumberWithSection(0, sections[2], false);
    }
    return formatNumberWithSection(asNum, sections[0], false);
  }

  // 3) Text value formatting (4th section if present, else replace '@' if present)
  const textStr = typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val);
  if (sections.length >= 4) {
    return sections[3].replace(/@/g, textStr).replace(/"([^"]*)"/g, '$1');
  }
  if (stripLiteralsForCheck(firstSection).includes('@')) {
    return firstSection.replace(/@/g, textStr).replace(/"([^"]*)"/g, '$1');
  }
  return textStr;
}
