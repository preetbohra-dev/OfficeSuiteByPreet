import { describe, expect, it } from 'vitest';
import { isNewerVersion } from './updates';

describe('isNewerVersion', () => {
  it('compares x.y.z numerically', () => {
    expect(isNewerVersion('v0.2.0', '0.1.9')).toBe(true);
    expect(isNewerVersion('1.10.0', '1.9.3')).toBe(true);
    expect(isNewerVersion('v0.1.0', '0.1.0')).toBe(false);
    expect(isNewerVersion('v0.0.9', '0.1.0')).toBe(false);
  });

  it('ignores tags that are not plain versions', () => {
    expect(isNewerVersion('v2.0.0-beta.1', '0.1.0')).toBe(false);
    expect(isNewerVersion('latest', '0.1.0')).toBe(false);
    expect(isNewerVersion('', '0.1.0')).toBe(false);
    expect(isNewerVersion('v9.0.0', 'dev')).toBe(false);
  });
});
