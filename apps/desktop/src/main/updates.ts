import { app, net } from 'electron';
import { isNewerVersion, RELEASES_PAGE, type UpdateInfo } from '../shared/updates';

const LATEST = 'https://api.github.com/repos/preetbohra-dev/OfficeSuiteByPreet/releases/latest';

let pending: Promise<UpdateInfo | undefined> | undefined;

/**
 * Asks GitHub once per launch whether a newer release exists. Workdeck never downloads or
 * installs anything itself; Home shows a link to the release page. Dev runs skip the check.
 */
export function checkForUpdate(): Promise<UpdateInfo | undefined> {
  pending ??= latest();
  return pending;
}

async function latest(): Promise<UpdateInfo | undefined> {
  // Tests point this at a local server.
  const url = process.env.WORKDECK_UPDATE_URL ?? (app.isPackaged ? LATEST : undefined);
  if (!url) return undefined;
  try {
    const res = await net.fetch(url, { headers: { Accept: 'application/vnd.github+json' } });
    if (!res.ok) return undefined;
    const body = (await res.json()) as { tag_name?: unknown; html_url?: unknown };
    const tag = typeof body.tag_name === 'string' ? body.tag_name : '';
    if (!isNewerVersion(tag, app.getVersion())) return undefined;
    // Only ever link to this project's GitHub pages.
    const page =
      typeof body.html_url === 'string' && body.html_url.startsWith(RELEASES_PAGE)
        ? body.html_url
        : RELEASES_PAGE;
    return { version: tag.replace(/^v/, ''), url: page };
  } catch {
    // Offline or blocked: say nothing.
    return undefined;
  }
}
