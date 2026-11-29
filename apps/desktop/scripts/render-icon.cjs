// Renders an SVG to a transparent square PNG with Electron's Chromium.
// Usage: electron render-icon.cjs <in.svg> <out.png> [size]
const { app, BrowserWindow } = require('electron');
const fs = require('node:fs');

const [input, output, sizeArg] = process.argv.slice(-3);
const size = Number(sizeArg) || 1024;

app.disableHardwareAcceleration();
app.whenReady().then(async () => {
  const svg = fs.readFileSync(input, 'utf8');
  const win = new BrowserWindow({
    width: size,
    height: size,
    show: false,
    frame: false,
    transparent: true,
    useContentSize: true,
    webPreferences: { offscreen: true, zoomFactor: 1 },
  });
  const html = `<html><body style="margin:0;background:transparent">
    <img src="data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}"
      width="${size}" height="${size}" style="display:block"></body></html>`;
  await win.loadURL(`data:text/html;base64,${Buffer.from(html).toString('base64')}`);
  await new Promise((r) => setTimeout(r, 500));
  const image = await win.webContents.capturePage({ x: 0, y: 0, width: size, height: size });
  const resized =
    image.getSize().width === size ? image : image.resize({ width: size, height: size });
  fs.writeFileSync(output, resized.toPNG());
  console.log('wrote', output, resized.getSize());
  app.quit();
});
