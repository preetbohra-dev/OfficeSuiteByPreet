export const RELEASES_PAGE = 'https://github.com/preetbohra-dev/OfficeSuiteByPreet/releases';

/** A newer Workdeck release. */
export interface UpdateInfo {
  version: string;
  /** Its release page on GitHub. */
  url: string;
  /** Windows: the app downloads it and can restart into it. */
  installable?: boolean;
}

/** True when release tag `latest` (e.g. `v1.2.0`) is a higher x.y.z than `current`. */
export function isNewerVersion(latest: string, current: string): boolean {
  const parse = (v: string) => /^v?(\d+)\.(\d+)\.(\d+)$/.exec(v.trim())?.slice(1).map(Number);
  const a = parse(latest);
  const b = parse(current);
  if (!a || !b) return false;
  for (let i = 0; i < 3; i++) if (a[i] !== b[i]) return a[i]! > b[i]!;
  return false;
}
