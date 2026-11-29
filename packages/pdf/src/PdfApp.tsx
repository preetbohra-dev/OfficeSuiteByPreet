import { Button, StatusBar, StatusBarItem, TitleBar } from '@workdeck/ui';
import {
  getDocument,
  GlobalWorkerOptions,
  type PDFDocumentProxy,
  type PDFPageProxy,
} from 'pdfjs-dist';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { findMatches, fitWidthZoom, type PdfMatch } from './search';

/** What the desktop shell provides to the PDF viewer. */
export interface PdfHost {
  platform: 'mac' | 'windows';
  save(data: Uint8Array, format: string, opts: { saveAs: boolean }): Promise<string | undefined>;
  setTitle(title: string): void;
  setDirty(dirty: boolean): void;
  print(): void;
}

export interface PdfAppProps {
  file?: { name: string; data: Uint8Array };
  host: PdfHost;
}

/** Where pdf.js loads its worker from (the app bundles it). */
export function setPdfWorker(url: string): void {
  GlobalWorkerOptions.workerSrc = url;
}

/** CSS pixels per PDF point at 100% zoom. */
const PX_PER_PT = 4 / 3;

interface PageSize {
  width: number;
  height: number;
}

function PageView({
  pdf,
  number,
  size,
  scale,
  rotation,
  current,
}: {
  pdf: PDFDocumentProxy;
  number: number;
  size: PageSize;
  scale: number;
  rotation: number;
  current: boolean;
}) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const box = useRef<HTMLDivElement>(null);
  const [visible, setVisible] = useState(false);
  const turned = rotation % 180 !== 0;
  const width = (turned ? size.height : size.width) * scale;
  const height = (turned ? size.width : size.height) * scale;

  // Pages render once they come near the viewport, so long files open quickly.
  useEffect(() => {
    const el = box.current;
    if (!el || typeof IntersectionObserver === 'undefined') {
      setVisible(true);
      return;
    }
    const io = new IntersectionObserver(([e]) => setVisible(!!e?.isIntersecting), {
      rootMargin: '600px 0px',
    });
    io.observe(el);
    return () => io.disconnect();
  }, []);

  useEffect(() => {
    if (!visible) return;
    let cancelled = false;
    let task: ReturnType<PDFPageProxy['render']> | undefined;
    void pdf.getPage(number).then((page) => {
      const el = canvas.current;
      const ctx = el?.getContext('2d');
      if (cancelled || !el || !ctx) return;
      const ratio = window.devicePixelRatio || 1;
      const viewport = page.getViewport({ scale: scale * ratio, rotation });
      el.width = Math.floor(viewport.width);
      el.height = Math.floor(viewport.height);
      task = page.render({ canvasContext: ctx, viewport });
      task.promise.catch(() => {});
    });
    return () => {
      cancelled = true;
      task?.cancel();
    };
  }, [pdf, number, scale, rotation, visible]);

  return (
    <div
      ref={box}
      className={current ? 'wd-pdf-page is-current' : 'wd-pdf-page'}
      data-page={number}
      style={{ width, height }}
      role="img"
      aria-label={`Page ${number}`}
    >
      <canvas ref={canvas} style={{ width, height }} />
    </div>
  );
}

/** A PDF viewer: scrolling pages, zoom, fit width, rotate, find, print and save a copy. */
export function PdfApp({ file, host }: PdfAppProps) {
  const [pdf, setPdf] = useState<PDFDocumentProxy>();
  const [sizes, setSizes] = useState<PageSize[]>([]);
  const [error, setError] = useState<string>();
  const [zoom, setZoom] = useState(100);
  const [rotation, setRotation] = useState(0);
  const [page, setPage] = useState(1);
  const [query, setQuery] = useState('');
  const [texts, setTexts] = useState<string[]>();
  const [match, setMatch] = useState(0);
  const [printing, setPrinting] = useState<string[]>();
  const scroller = useRef<HTMLDivElement>(null);
  const findBox = useRef<HTMLInputElement>(null);
  const name = file?.name ?? 'Document.pdf';
  const scale = (zoom / 100) * PX_PER_PT;

  useEffect(() => host.setTitle(`${name} - Workdeck PDF`), [host, name]);

  useEffect(() => {
    if (!file?.data.length) {
      setError('This PDF is empty.');
      return;
    }
    let done = false;
    // pdf.js takes ownership of the buffer it is given, so it gets a copy.
    const task = getDocument({ data: file.data.slice(), isEvalSupported: false });
    task.promise
      .then(async (doc) => {
        const all: PageSize[] = [];
        for (let i = 1; i <= doc.numPages; i++) {
          const p = await doc.getPage(i);
          const v = p.getViewport({ scale: 1 });
          all.push({ width: v.width, height: v.height });
        }
        if (done) return;
        setSizes(all);
        setPdf(doc);
      })
      .catch((e: unknown) => {
        if (!done)
          setError(
            `Workdeck could not open ${name}: ${e instanceof Error ? e.message : String(e)}`,
          );
      });
    return () => {
      done = true;
      void task.destroy();
    };
  }, [file, name]);

  const goTo = useCallback((n: number) => {
    const el = scroller.current?.querySelector<HTMLElement>(`[data-page="${n}"]`);
    if (el && scroller.current) scroller.current.scrollTop = el.offsetTop - 16;
    setPage(n);
  }, []);

  // The current page is the one crossing the top third of the view.
  const onScroll = () => {
    const root = scroller.current;
    if (!root) return;
    const line = root.scrollTop + root.clientHeight / 3;
    for (const el of root.querySelectorAll<HTMLElement>('[data-page]')) {
      if (el.offsetTop + el.offsetHeight >= line) {
        setPage(Number(el.dataset.page));
        return;
      }
    }
  };

  const fitWidth = () => {
    const width = (rotation % 180 ? sizes[0]?.height : sizes[0]?.width) ?? 612;
    setZoom(fitWidthZoom(width, (scroller.current?.clientWidth ?? 800) - 48));
  };

  /** Text of every page, loaded on the first search. */
  const loadTexts = useCallback(async () => {
    if (!pdf || texts) return texts;
    const all: string[] = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const content = await (await pdf.getPage(i)).getTextContent();
      all.push(content.items.map((it) => ('str' in it ? it.str : '')).join(' '));
    }
    setTexts(all);
    return all;
  }, [pdf, texts]);

  const matches: PdfMatch[] = useMemo(
    () => (texts ? findMatches(texts, query) : []),
    [texts, query],
  );

  const find = async (step: 1 | -1) => {
    const pages = await loadTexts();
    const found = findMatches(pages ?? [], query);
    if (!found.length) return;
    const next = (match + step + found.length) % found.length;
    setMatch(next);
    goTo(found[next]!.page + 1);
  };

  const print = async () => {
    if (!pdf) return;
    const images: string[] = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const p = await pdf.getPage(i);
      const viewport = p.getViewport({ scale: 2, rotation });
      const canvas = document.createElement('canvas');
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await p.render({ canvasContext: canvas.getContext('2d')!, viewport }).promise;
      images.push(canvas.toDataURL('image/png'));
    }
    setPrinting(images);
  };

  useEffect(() => {
    if (!printing) return;
    host.print();
    setPrinting(undefined);
  }, [printing, host]);

  const saveCopy = async () => {
    if (file) await host.save(file.data, 'pdf', { saveAs: true });
  };

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const mod = host.platform === 'mac' ? e.metaKey : e.ctrlKey;
      if (mod && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        findBox.current?.focus();
      } else if (mod && e.key.toLowerCase() === 'p') {
        e.preventDefault();
        void print();
      } else if (mod && (e.key === '=' || e.key === '+')) {
        e.preventDefault();
        setZoom((z) => Math.min(500, z + 10));
      } else if (mod && e.key === '-') {
        e.preventDefault();
        setZoom((z) => Math.max(10, z - 10));
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  const count = pdf?.numPages ?? 0;
  return (
    <div className="wd-app wd-pdf-app">
      <TitleBar documentName={name} appName="Workdeck PDF" />
      <div className="wd-pdf-toolbar" role="toolbar" aria-label="PDF">
        <Button
          icon="chevronLeft"
          aria-label="Previous page"
          disabled={page <= 1}
          onClick={() => goTo(page - 1)}
        />
        <label className="wd-pdf-pageno">
          Page
          <input
            aria-label="Page number"
            value={page}
            inputMode="numeric"
            onChange={(e) => {
              const n = Number(e.target.value);
              if (n >= 1 && n <= count) goTo(n);
            }}
          />
          of {count}
        </label>
        <Button
          icon="chevronRight"
          aria-label="Next page"
          disabled={page >= count}
          onClick={() => goTo(page + 1)}
        />
        <span className="wd-pdf-sep" />
        <Button onClick={fitWidth}>Fit Width</Button>
        <Button onClick={() => setRotation((r) => (r + 90) % 360)}>Rotate</Button>
        <span className="wd-pdf-sep" />
        <input
          ref={findBox}
          className="wd-pdf-find"
          type="search"
          placeholder="Find in document"
          aria-label="Find in document"
          value={query}
          onChange={(e) => {
            setQuery(e.target.value);
            setMatch(-1);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') void find(e.shiftKey ? -1 : 1);
          }}
        />
        <span className="wd-pdf-matches" aria-live="polite">
          {query.trim() && texts
            ? matches.length
              ? `${Math.max(match, 0) + 1} of ${matches.length}`
              : 'No results'
            : ''}
        </span>
        <span className="wd-pdf-spacer" />
        <Button icon="print" onClick={() => void print()} disabled={!pdf}>
          Print
        </Button>
        <Button icon="save" onClick={() => void saveCopy()} disabled={!file}>
          Save a Copy
        </Button>
      </div>
      {error ? (
        <div className="wd-pdf-error" role="alert">
          {error}
        </div>
      ) : (
        <div className="wd-pdf-pages" ref={scroller} onScroll={onScroll} aria-busy={!pdf}>
          {pdf &&
            sizes.map((size, i) => (
              <PageView
                key={i}
                pdf={pdf}
                number={i + 1}
                size={size}
                scale={scale}
                rotation={rotation}
                current={page === i + 1}
              />
            ))}
        </div>
      )}
      <StatusBar
        left={<StatusBarItem>{count ? `Page ${page} of ${count}` : ''}</StatusBarItem>}
        zoom={{ value: zoom, onChange: setZoom }}
      />
      {printing && (
        <div className="wd-pdf-print" aria-hidden="true">
          {printing.map((src, i) => (
            <img key={i} src={src} alt="" />
          ))}
        </div>
      )}
    </div>
  );
}
