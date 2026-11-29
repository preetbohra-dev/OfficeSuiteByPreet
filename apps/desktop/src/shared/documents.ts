export type DocumentKind = 'writer' | 'sheets' | 'slides' | 'pdf';

export interface AppInfo {
  name: string;
  kind: DocumentKind;
  label: string;
  newLabel: string;
  extensions: string[];
}

export const APPS: Record<DocumentKind, AppInfo> = {
  writer: {
    name: 'Writer',
    kind: 'writer',
    label: 'Document',
    newLabel: 'Blank document',
    extensions: ['docx', 'odt', 'rtf', 'txt', 'md'],
  },
  sheets: {
    name: 'Sheets',
    kind: 'sheets',
    label: 'Workbook',
    newLabel: 'Blank workbook',
    extensions: ['xlsx', 'ods', 'csv', 'tsv'],
  },
  slides: {
    name: 'Slides',
    kind: 'slides',
    label: 'Presentation',
    newLabel: 'Blank presentation',
    extensions: ['pptx', 'odp'],
  },
  pdf: {
    name: 'PDF',
    kind: 'pdf',
    label: 'PDF',
    newLabel: '',
    extensions: ['pdf'],
  },
};

export const DOCUMENT_KINDS = Object.keys(APPS) as DocumentKind[];
/** Apps that make new documents (the PDF viewer only opens files). */
export const EDITOR_KINDS: DocumentKind[] = ['writer', 'sheets', 'slides'];

export function baseName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path;
}

export function dirName(path: string): string {
  const i = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return i > 0 ? path.slice(0, i) : '';
}

export function extensionOf(path: string): string {
  const name = baseName(path);
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
}

/** Which app opens a file, by extension. Undefined for files Workdeck does not open. */
export function kindFromPath(path: string): DocumentKind | undefined {
  const ext = extensionOf(path);
  return DOCUMENT_KINDS.find((kind) => APPS[kind].extensions.includes(ext));
}

/** Windows and macOS file systems are case-insensitive by default. */
export function samePath(a: string, b: string): boolean {
  return a.replace(/\\/g, '/').toLowerCase() === b.replace(/\\/g, '/').toLowerCase();
}

export interface RecentFile {
  path: string;
  name: string;
  kind: DocumentKind;
  /** Epoch milliseconds. */
  openedAt: number;
  pinned?: boolean;
}

export const RECENT_LIMIT = 50;

/** Moves `path` to the top of the list without duplicates, keeping its pin. */
export function addRecent(list: RecentFile[], path: string, now: number): RecentFile[] {
  const kind = kindFromPath(path);
  if (!kind) return list;
  const existing = list.find((f) => samePath(f.path, path));
  const entry: RecentFile = { path, name: baseName(path), kind, openedAt: now };
  if (existing?.pinned) entry.pinned = true;
  const rest = list.filter((f) => !samePath(f.path, path));
  return [entry, ...rest].slice(0, RECENT_LIMIT);
}

/** Pinned first, then most recently opened. */
export function sortRecent(list: RecentFile[]): RecentFile[] {
  return [...list].sort(
    (a, b) => Number(!!b.pinned) - Number(!!a.pinned) || b.openedAt - a.openedAt,
  );
}

export interface OpenedFile {
  path: string;
  name: string;
  kind: DocumentKind;
  data: Uint8Array;
}

/** What a window shows. `path` is absent for a new, unsaved document. */
export interface WindowTarget {
  view: 'home' | 'notes' | DocumentKind;
  path?: string;
  /** Id of an autosaved copy left by a crash, opened instead of a file. */
  recovered?: string;
  /** Id of an earlier version of a file, opened as an unsaved copy. */
  version?: string;
}

/** An earlier version of a file, kept when a save replaced it. */
export interface FileVersion {
  id: string;
  /** When it was replaced. */
  savedAt: number;
  size: number;
}

/** An autosaved copy of a document whose window did not close normally. */
export interface RecoveredFile {
  id: string;
  kind: DocumentKind;
  /** The document's name when it was autosaved. */
  name: string;
  savedAt: number;
}

export function targetToQuery(target: WindowTarget): Record<string, string> {
  const query: Record<string, string> = { view: target.view };
  if (target.path) query.path = target.path;
  if (target.recovered) query.recovered = target.recovered;
  if (target.version) query.version = target.version;
  return query;
}

export function targetFromSearch(search: string): WindowTarget {
  const params = new URLSearchParams(search);
  const view = params.get('view');
  const path = params.get('path') ?? undefined;
  const recovered = params.get('recovered') ?? undefined;
  const version = params.get('version') ?? undefined;
  if (view === 'writer' || view === 'sheets' || view === 'slides' || view === 'pdf') {
    if (recovered) return { view, recovered };
    if (version) return { view, version };
    return path ? { view, path } : { view };
  }
  return { view: view === 'notes' ? 'notes' : 'home' };
}
