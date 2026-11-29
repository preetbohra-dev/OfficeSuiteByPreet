// Office documents name Calibri, Arial, Times New Roman and Courier New. Where those
// aren't installed (any Mac without Office), text would reflow in another font and page counts
// would change. These open fonts have the same letter widths, so registering them under the
// Office names keeps layout identical. An installed original still wins via local().
// shortcut: no Cambria stand-in; @fontsource's Caladea has different widths, so it needs the
// original metric-compatible Caladea vendored as a file.

const FILES = import.meta.glob<string>(
  '../../../../../node_modules/@fontsource/{carlito,arimo,tinos,cousine}/files/*-latin*-{400,700}-{normal,italic}.woff2',
  { query: '?url', import: 'default', eager: true },
);

/** The Office (and common) names each open font stands in for. */
const STANDS_IN_FOR: Record<string, string[]> = {
  carlito: ['Carlito', 'Calibri'],
  arimo: ['Arimo', 'Arial', 'Helvetica'],
  tinos: ['Tinos', 'Times New Roman', 'Times'],
  cousine: ['Cousine', 'Courier New', 'Courier'],
};

// From @fontsource's CSS, so each file only loads for the characters it covers.
const RANGES: Record<string, string> = {
  latin:
    'U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD',
  'latin-ext':
    'U+0100-02BA,U+02BD-02C5,U+02C7-02CC,U+02CE-02D7,U+02DD-02FF,U+0304,U+0308,U+0329,U+1D00-1DBF,U+1E00-1E9F,U+1EF2-1EFF,U+2020,U+20A0-20AB,U+20AD-20C0,U+2113,U+2C60-2C7F,U+A720-A7FF',
};

/** Adds the open fonts under their own names and the names they replace. Returns how many. */
export function registerOfficeFonts(fonts: FontFaceSet = document.fonts): number {
  let added = 0;
  for (const [path, url] of Object.entries(FILES)) {
    const m = /\/([a-z]+)-(latin(?:-ext)?)-(400|700)-(normal|italic)\.woff2$/.exec(path);
    if (!m) continue;
    const [, file, subset, weight, style] = m as unknown as [
      string,
      string,
      string,
      string,
      string,
    ];
    const variant = `${weight === '700' ? ' Bold' : ''}${style === 'italic' ? ' Italic' : ''}`;
    for (const name of STANDS_IN_FOR[file] ?? []) {
      const source = `local("${name}${variant}"), url(${url}) format("woff2")`;
      fonts.add(new FontFace(name, source, { weight, style, unicodeRange: RANGES[subset] }));
      added++;
    }
  }
  return added;
}

/** Loads the default document fonts so the first page layout measures the right glyphs. */
export function loadDefaultFonts(fonts: FontFaceSet = document.fonts): Promise<unknown> {
  return Promise.all(
    ['11pt Calibri', 'bold 11pt Calibri', 'italic 11pt Calibri'].map((f) =>
      fonts.load(f).catch(() => []),
    ),
  );
}
