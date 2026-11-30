import { app, net } from 'electron';
import electronUpdater from 'electron-updater';
import { isNewerVersion, RELEASES_PAGE, type UpdateInfo } from '../shared/updates';

const LATEST = 'https://api.github.com/repos/preetbohra-dev/OfficeSuiteByPreet/releases/latest';

let pending: Promise<UpdateInfo | undefined> | undefined;
let download: Promise<unknown> | undefined;

/**
 * Asks GitHub once per launch whether a newer release exists, and Home says so. On Windows
 * the installed app also downloads it in the background so Home can offer to restart into
 * it; elsewhere Home links to the release page (Mac updates need a paid Apple signature).
 * Dev runs skip the check.
 */
export function checkForUpdate(): Promise<UpdateInfo | undefined> {
  pending ??= latest().then((info) => {
    if (!info || process.platform !== 'win32' || !app.isPackaged) return info;
    // Tests serve the download too; a test that fakes only the check gets the link.
    const feed = process.env.WORKDECK_UPDATE_FEED;
    if (process.env.WORKDECK_UPDATE_URL && !feed) return info;
    const { autoUpdater } = electronUpdater;
    if (feed) autoUpdater.setFeedURL({ provider: 'generic', url: feed });
    autoUpdater.autoDownload = false;
    download = autoUpdater.checkForUpdates().then(() => autoUpdater.downloadUpdate());
    download.catch(() => {}); // installUpdate reports it
    return { ...info, installable: true };
  });
  return pending;
}

/** Waits for the downloaded update, then quits and runs its installer, which reopens Workdeck. */
export async function installUpdate(): Promise<void> {
  if (!download) throw new Error('There is no update to install.');
  await download;
  electronUpdater.autoUpdater.quitAndInstall(true, true);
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
