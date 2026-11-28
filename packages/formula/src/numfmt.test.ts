import { describe, expect, it } from 'vitest';
import { formatNumber, formatText } from './numfmt';

describe('formatNumber', () => {
  it.each([
    [1234.567, '0', '1235'],
    [1234.567, '0.00', '1234.57'],
    [1234.567, '#,##0', '1,235'],
    [1234.567, '#,##0.00', '1,234.57'],
    [5, '000', '005'],
    [0.5, '#.##', '.5'],
    [2.5, '0.0#', '2.5'],
    [2.555, '0.0#', '2.56'],
    [0.256, '0%', '26%'],
    [0.256, '0.0%', '25.6%'],
    [1234567, '0.00E+00', '1.23E+06'],
    [0.000123, '0.0E+0', '1.2E-4'],
    [1500, '$#,##0', '$1,500'],
    [-1500, '$#,##0', '-$1,500'],
    [-5, '0;(0)', '(5)'],
    [0, '0;-0;"zero"', 'zero'],
    [1234567, '#,##0,', '1,235'],
    [12, '0 "units"', '12 units'],
    [3, '\\#0', '#3'],
    [1.5, 'General', '1.5'],
    [-2.5, 'General', '-2.5'],
    [2.5, '[Red]0.0', '2.5'],
  ])('formats %s with %s', (value, fmt, expected) => {
    expect(formatNumber(value, fmt)).toBe(expected);
  });

  it.each([
    [45356, 'yyyy-mm-dd', '2024-03-05'],
    [45356, 'mm/dd/yyyy', '03/05/2024'],
    [45356, 'd-mmm-yy', '5-Mar-24'],
    [45356, 'dddd, mmmm d, yyyy', 'Tuesday, March 5, 2024'],
    [45356, 'ddd mmmmm', 'Tue M'],
    [0.5, 'h:mm AM/PM', '12:00 PM'],
    [0.75, 'hh:mm:ss', '18:00:00'],
    [45356.6041666667, 'yyyy-mm-dd hh:mm', '2024-03-05 14:30'],
    [0.0006944444, 'h:mm', '0:01'],
    [1.25, '[h]:mm', '30:00'],
    [0.500005787, 'hh:mm:ss.00', '12:00:00.50'],
    [0.25, 'h A/P', '6 A'],
  ])('formats date %s with %s', (value, fmt, expected) => {
    expect(formatNumber(value, fmt)).toBe(expected);
  });
});

describe('formatText', () => {
  it('uses the text section or passes text through', () => {
    expect(formatText('abc', '0;0;0;"<"@">"')).toBe('<abc>');
    expect(formatText('abc', '@ "x"')).toBe('abc x');
    expect(formatText('abc', '0.00')).toBe('abc');
  });
});
