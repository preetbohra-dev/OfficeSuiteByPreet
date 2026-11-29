// Downloads the Electron binary (Electron 45+ no longer does this on npm install).
//
// Electron's own installer unzips with an unsigned native module, which Windows
// Application Control / Smart App Control can block. When that module can't load,
// this falls back to the system `tar` (bsdtar ships with Windows 10+ and macOS).
const { downloadArtifact } = require('@electron/get');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const electronDir = path.dirname(require.resolve('electron/package.json'));
const { version } = require(path.join(electronDir, 'package.json'));
const platform = process.env.ELECTRON_INSTALL_PLATFORM || process.platform;
const arch = process.env.ELECTRON_INSTALL_ARCH || process.arch;
const executable = {
  darwin: 'Electron.app/Contents/MacOS/Electron',
  win32: 'electron.exe',
  linux: 'electron',
}[platform];
const dist = path.join(electronDir, 'dist');

function isInstalled() {
  try {
    return (
      fs.readFileSync(path.join(dist, 'version'), 'utf8').replace(/^v/, '') === version &&
      fs.readFileSync(path.join(electronDir, 'path.txt'), 'utf8') === executable &&
      fs.existsSync(path.join(dist, executable))
    );
  } catch {
    return false;
  }
}

async function extract(zip) {
  try {
    const { extract: native } = await import('@electron-internal/extract-zip');
    await native(zip, { dir: dist });
  } catch (error) {
    console.warn(`Electron's extractor is unavailable (${error.message.split('\n')[0]}).`);
    console.warn('Extracting with the system tar instead.');
    fs.rmSync(dist, { recursive: true, force: true });
    fs.mkdirSync(dist, { recursive: true });
    // On Windows, call bsdtar by path: a GNU tar from Git Bash on PATH reads "C:" as a host.
    const tar =
      process.platform === 'win32'
        ? path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'tar.exe')
        : 'tar';
    execFileSync(tar, ['-xf', zip, '-C', dist], { stdio: 'inherit' });
  }
}

async function main() {
  if (!executable) throw new Error(`Unsupported platform ${platform}`);
  // Electron's own switch: jobs that never start the app (e.g. the fidelity corpus) skip it.
  if (process.env.ELECTRON_SKIP_BINARY_DOWNLOAD || isInstalled()) return;
  const zip = await downloadArtifact({
    version,
    artifactName: 'electron',
    platform,
    arch,
    checksums: require(path.join(electronDir, 'checksums.json')),
  });
  await extract(zip);
  fs.writeFileSync(path.join(electronDir, 'path.txt'), executable);
  if (!isInstalled()) throw new Error('Electron did not install correctly.');
  console.log(`Electron ${version} installed.`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
