import { describe, expect, it } from 'vitest';
import { dateToSerial, dayOfWeek, jsDateToSerial, serialToDate, serialToTime } from './dates';

describe('1900 date system', () => {
  it('maps known dates to serials', () => {
    expect(dateToSerial(1900, 1, 1)).toBe(1);
    expect(dateToSerial(1900, 2, 28)).toBe(59);
    expect(dateToSerial(1900, 2, 29)).toBe(60);
    expect(dateToSerial(1900, 3, 1)).toBe(61);
    expect(dateToSerial(2024, 1, 1)).toBe(45292);
    expect(dateToSerial(9999, 12, 31)).toBe(2958465);
  });

  it('normalises overflowing months and days like DATE', () => {
    expect(dateToSerial(2024, 13, 1)).toBe(dateToSerial(2025, 1, 1));
    expect(dateToSerial(2024, 3, 0)).toBe(dateToSerial(2024, 2, 29));
    expect(dateToSerial(2024, 0, 1)).toBe(dateToSerial(2023, 12, 1));
    expect(dateToSerial(124, 1, 1)).toBe(dateToSerial(2024, 1, 1));
    expect(dateToSerial(1900, 1, 0)).toBe(0);
  });

  it('rejects out-of-range dates', () => {
    expect(dateToSerial(-1, 1, 1)).toBeUndefined();
    expect(dateToSerial(10000, 1, 1)).toBeUndefined();
    expect(dateToSerial(1900, 1, -1)).toBeUndefined();
  });

  it('splits serials back into dates, including the fake leap day', () => {
    expect(serialToDate(0)).toEqual({ year: 1900, month: 1, day: 0 });
    expect(serialToDate(1)).toEqual({ year: 1900, month: 1, day: 1 });
    expect(serialToDate(59)).toEqual({ year: 1900, month: 2, day: 28 });
    expect(serialToDate(60)).toEqual({ year: 1900, month: 2, day: 29 });
    expect(serialToDate(61)).toEqual({ year: 1900, month: 3, day: 1 });
    expect(serialToDate(45356.75)).toEqual({ year: 2024, month: 3, day: 5 });
  });

  it('computes weekdays with 1900-01-01 as Sunday', () => {
    expect(dayOfWeek(1)).toBe(0);
    expect(dayOfWeek(45356)).toBe(2); // 2024-03-05 is a Tuesday
  });

  it('splits times and converts JS dates', () => {
    expect(serialToTime(0.75)).toEqual({ hour: 18, minute: 0, second: 0 });
    expect(serialToTime(0.999999)).toEqual({ hour: 23, minute: 59, second: 59 });
    expect(jsDateToSerial(new Date(2024, 2, 5, 12, 0, 0))).toBe(45356.5);
  });
});
