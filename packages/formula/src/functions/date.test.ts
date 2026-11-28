import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

describe('current date and time', () => {
  it('TODAY and NOW use the injected clock', () => {
    expect(c('TODAY()')).toBe(45356);
    expect(c('NOW()')).toBeCloseTo(45356 + 14.5 / 24, 8);
  });
});

describe('building and splitting dates', () => {
  it('DATE builds serials and normalises overflow', () => {
    expect(c('DATE(2024,3,5)')).toBe(45356);
    expect(c('DATE(1900,2,29)')).toBe(60);
    expect(c('DATE(2024,14,1)')).toBe(c('DATE(2025,2,1)'));
    expect(c('DATE(2024,1,0)')).toBe(c('DATE(2023,12,31)'));
    expect(c('DATE(10000,1,1)')).toBe('#NUM!');
    expect(c('DATE("x",1,1)')).toBe('#VALUE!');
  });

  it('YEAR, MONTH, DAY, including the fake 1900-02-29', () => {
    expect(c('YEAR(45356)')).toBe(2024);
    expect(c('MONTH(45356)')).toBe(3);
    expect(c('DAY(45356)')).toBe(5);
    expect(c('MONTH(60)')).toBe(2);
    expect(c('DAY(60)')).toBe(29);
    expect(c('DAY(0)')).toBe(0);
    expect(c('YEAR("2021-06-30")')).toBe(2021);
    expect(c('YEAR(-1)')).toBe('#NUM!');
  });

  it('TIME, HOUR, MINUTE, SECOND', () => {
    expect(c('TIME(18,0,0)')).toBe(0.75);
    expect(c('TIME(25,0,0)')).toBeCloseTo(1 / 24);
    expect(c('HOUR(0.75)')).toBe(18);
    expect(c('MINUTE(TIME(1,23,45))')).toBe(23);
    expect(c('SECOND(TIME(1,23,45))')).toBe(45);
    expect(c('HOUR(-1)')).toBe('#NUM!');
  });

  it('WEEKDAY with return types', () => {
    expect(c('WEEKDAY(45356)')).toBe(3); // Tuesday, Sunday = 1
    expect(c('WEEKDAY(45356,2)')).toBe(2); // Monday = 1
    expect(c('WEEKDAY(45356,3)')).toBe(1); // Monday = 0
    expect(c('WEEKDAY(45356,12)')).toBe(1); // Tuesday = 1
    expect(c('WEEKDAY(1)')).toBe(1);
    expect(c('WEEKDAY(45356,9)')).toBe('#NUM!');
  });
});

describe('date arithmetic', () => {
  it('EDATE clamps to month end', () => {
    expect(c('EDATE(DATE(2024,1,31),1)')).toBe(c('DATE(2024,2,29)'));
    expect(c('EDATE(DATE(2024,3,15),-3)')).toBe(c('DATE(2023,12,15)'));
    expect(c('EDATE(DATE(2024,3,15),12.9)')).toBe(c('DATE(2025,3,15)'));
  });

  it('EOMONTH gives the last day of the month', () => {
    expect(c('EOMONTH(DATE(2024,1,15),0)')).toBe(c('DATE(2024,1,31)'));
    expect(c('EOMONTH(DATE(2024,1,15),1)')).toBe(c('DATE(2024,2,29)'));
    expect(c('EOMONTH(DATE(2024,1,15),-2)')).toBe(c('DATE(2023,11,30)'));
  });

  it('DAYS counts days between dates', () => {
    expect(c('DAYS(DATE(2024,3,1),DATE(2024,2,1))')).toBe(29);
  });

  it('DATEDIF in every unit', () => {
    const d = (a: string, b: string, u: string) => c(`DATEDIF(DATE(${a}),DATE(${b}),"${u}")`);
    expect(d('2020,5,15', '2024,3,10', 'Y')).toBe(3);
    expect(d('2020,5,15', '2024,3,10', 'M')).toBe(45);
    expect(d('2024,1,1', '2024,3,1', 'D')).toBe(60);
    expect(d('2020,5,15', '2024,3,10', 'YM')).toBe(9);
    expect(d('2020,5,15', '2024,3,10', 'MD')).toBe(24);
    expect(d('2020,5,15', '2024,3,10', 'YD')).toBe(300);
    expect(d('2024,3,10', '2020,5,15', 'Y')).toBe('#NUM!');
    expect(d('2020,1,1', '2024,1,1', 'Q')).toBe('#NUM!');
  });

  it('NETWORKDAYS skips weekends and holidays', () => {
    expect(c('NETWORKDAYS(DATE(2024,3,4),DATE(2024,3,15))')).toBe(10);
    expect(c('NETWORKDAYS(DATE(2024,3,15),DATE(2024,3,4))')).toBe(-10);
    expect(c('NETWORKDAYS(DATE(2024,3,4),DATE(2024,3,15),A1:A2)', { A1: 45358, A2: 45360 })).toBe(
      9,
    );
    expect(c('NETWORKDAYS(DATE(2024,3,9),DATE(2024,3,10))')).toBe(0);
  });
});
