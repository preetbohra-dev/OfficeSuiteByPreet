import { toNumber, toText } from '../coerce';
import {
  MAX_SERIAL,
  dateToSerial,
  dayOfWeek,
  daysInMonth,
  jsDateToSerial,
  serialToDate,
  serialToTime,
} from '../dates';
import { Errors, isError, type FormulaError, type Scalar } from '../types';
import { argNumber, eachValue, scalarFn } from './helpers';
import type { FunctionRegistry } from './registry';

/** Coerces a date argument to a whole serial; negative or too-large dates give #NUM!. */
function serialArg(v: Scalar | undefined): number | FormulaError {
  const n = argNumber(v ?? null);
  if (isError(n)) return n;
  if (n < 0 || n >= MAX_SERIAL + 1) return Errors.NUM;
  return Math.floor(n);
}

function dateFn(fn: (serial: number, rest: Scalar[]) => Scalar) {
  return scalarFn(([a, ...rest]) => {
    const s = serialArg(a);
    return isError(s) ? s : fn(s, rest);
  });
}

function timeFn(fn: (t: { hour: number; minute: number; second: number }) => number) {
  return scalarFn(([a]) => {
    const n = argNumber(a ?? null);
    if (isError(n)) return n;
    if (n < 0) return Errors.NUM;
    return fn(serialToTime(n));
  });
}

const WEEKDAY_START: Record<number, [start: number, base: number]> = {
  1: [0, 1],
  2: [1, 1],
  3: [1, 0],
  11: [1, 1],
  12: [2, 1],
  13: [3, 1],
  14: [4, 1],
  15: [5, 1],
  16: [6, 1],
  17: [0, 1],
};

function addMonths(serial: number, months: number): number | undefined {
  const { year, month, day } = serialToDate(serial);
  const total = year * 12 + (month - 1) + Math.trunc(months);
  const y = Math.floor(total / 12);
  const m = (total % 12) + 1;
  return dateToSerial(y, m, Math.min(day, daysInMonth(y, m)));
}

function datedif(start: number, end: number, unit: string): Scalar {
  if (start > end) return Errors.NUM;
  const a = serialToDate(start);
  const b = serialToDate(end);
  const months = (b.year - a.year) * 12 + (b.month - a.month) - (b.day < a.day ? 1 : 0);
  switch (unit.toUpperCase()) {
    case 'Y':
      return Math.floor(months / 12);
    case 'M':
      return months;
    case 'D':
      return end - start;
    case 'YM':
      return months % 12;
    case 'MD': {
      if (b.day >= a.day) return b.day - a.day;
      const pm = b.month === 1 ? 12 : b.month - 1;
      const py = b.month === 1 ? b.year - 1 : b.year;
      return daysInMonth(py, pm) - a.day + b.day;
    }
    case 'YD': {
      let s = dateToSerial(b.year, a.month, Math.min(a.day, daysInMonth(b.year, a.month))) ?? 0;
      if (s > end)
        s =
          dateToSerial(b.year - 1, a.month, Math.min(a.day, daysInMonth(b.year - 1, a.month))) ?? 0;
      return end - s;
    }
    default:
      return Errors.NUM;
  }
}

export function registerDate(reg: FunctionRegistry): void {
  reg.register('TODAY', {
    category: 'date',
    description: "Today's date as a serial number.",
    signature: '',
    volatile: true,
    call: (_args, ctx) => Math.floor(jsDateToSerial(ctx.now())),
  });

  reg.register('NOW', {
    category: 'date',
    description: 'The current date and time as a serial number.',
    signature: '',
    volatile: true,
    call: (_args, ctx) => jsDateToSerial(ctx.now()),
  });

  reg.register('DATE', {
    category: 'date',
    description: 'Serial number for a year, month and day.',
    signature: 'year, month, day',
    call: scalarFn((xs) => {
      const [y, m, d] = xs.map((x) => toNumber(x ?? null));
      for (const v of [y, m, d]) if (isError(v)) return v;
      return dateToSerial(y as number, m as number, d as number) ?? Errors.NUM;
    }),
  });

  reg.register('TIME', {
    category: 'date',
    description: 'Serial fraction for an hour, minute and second.',
    signature: 'hour, minute, second',
    call: scalarFn((xs) => {
      const [h, m, s] = xs.map((x) => toNumber(x ?? null));
      for (const v of [h, m, s]) if (isError(v)) return v;
      const secs =
        Math.trunc(h as number) * 3600 + Math.trunc(m as number) * 60 + Math.trunc(s as number);
      if (secs < 0) return Errors.NUM;
      return (secs % 86400) / 86400;
    }),
  });

  reg.register('YEAR', {
    category: 'date',
    description: 'Year of a date.',
    signature: 'serial_number',
    call: dateFn((s) => serialToDate(s).year),
  });

  reg.register('MONTH', {
    category: 'date',
    description: 'Month of a date (1-12).',
    signature: 'serial_number',
    call: dateFn((s) => serialToDate(s).month),
  });

  reg.register('DAY', {
    category: 'date',
    description: 'Day of the month of a date.',
    signature: 'serial_number',
    call: dateFn((s) => serialToDate(s).day),
  });

  reg.register('HOUR', {
    category: 'date',
    description: 'Hour of a time (0-23).',
    signature: 'serial_number',
    call: timeFn((t) => t.hour),
  });

  reg.register('MINUTE', {
    category: 'date',
    description: 'Minute of a time.',
    signature: 'serial_number',
    call: timeFn((t) => t.minute),
  });

  reg.register('SECOND', {
    category: 'date',
    description: 'Second of a time.',
    signature: 'serial_number',
    call: timeFn((t) => t.second),
  });

  reg.register('WEEKDAY', {
    category: 'date',
    description: 'Day of the week; return_type picks the numbering (default 1 = Sunday).',
    signature: 'serial_number, [return_type]',
    call: dateFn((s, [t]) => {
      const type = argNumber(t, 1);
      if (isError(type)) return type;
      const spec = WEEKDAY_START[Math.trunc(type)];
      if (!spec) return Errors.NUM;
      const [start, base] = spec;
      return ((dayOfWeek(s) - start + 7) % 7) + base;
    }),
  });

  reg.register('EDATE', {
    category: 'date',
    description: 'Date a number of months before or after a start date.',
    signature: 'start_date, months',
    call: dateFn((s, [m]) => {
      const months = argNumber(m);
      if (isError(months)) return months;
      return addMonths(s, months) ?? Errors.NUM;
    }),
  });

  reg.register('EOMONTH', {
    category: 'date',
    description: 'Last day of the month a number of months away.',
    signature: 'start_date, months',
    call: dateFn((s, [m]) => {
      const months = argNumber(m);
      if (isError(months)) return months;
      const { year, month } = serialToDate(s);
      return dateToSerial(year, month + Math.trunc(months) + 1, 0) ?? Errors.NUM;
    }),
  });

  reg.register('DAYS', {
    category: 'date',
    description: 'Number of days between two dates.',
    signature: 'end_date, start_date',
    call: scalarFn(([e, s]) => {
      const end = serialArg(e);
      if (isError(end)) return end;
      const start = serialArg(s);
      return isError(start) ? start : end - start;
    }),
  });

  reg.register('DATEDIF', {
    category: 'date',
    description: 'Difference between two dates in years, months or days.',
    signature: 'start_date, end_date, unit',
    call: scalarFn(([a, b, u]) => {
      const start = serialArg(a);
      if (isError(start)) return start;
      const end = serialArg(b);
      if (isError(end)) return end;
      const unit = toText(u ?? null);
      return isError(unit) ? unit : datedif(start, end, unit);
    }),
  });

  reg.register('NETWORKDAYS', {
    category: 'date',
    description: 'Working days (Monday-Friday) between two dates, excluding holidays.',
    signature: 'start_date, end_date, [holidays]',
    call: (args, ctx) =>
      scalarFn(([a, b]) => {
        const start = serialArg(a);
        if (isError(start)) return start;
        const end = serialArg(b);
        if (isError(end)) return end;
        const holidays = new Set<number>();
        let err: FormulaError | undefined;
        eachValue(args.slice(2), ctx, (v) => {
          if (isError(v)) err ??= v;
          else if (typeof v === 'number') holidays.add(Math.floor(v));
          else if (typeof v === 'string') {
            const n = toNumber(v);
            if (isError(n)) err ??= n;
            else holidays.add(Math.floor(n));
          }
        });
        if (err) return err;
        const [lo, hi, sign] = start <= end ? [start, end, 1] : [end, start, -1];
        let n = 0;
        for (let d = lo; d <= hi; d++) {
          const w = dayOfWeek(d);
          if (w !== 0 && w !== 6 && !holidays.has(d)) n++;
        }
        return n * sign;
      })(args.slice(0, 2), ctx),
  });
}
