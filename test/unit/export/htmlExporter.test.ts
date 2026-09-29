import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  buildHtmlFileName,
  formatSlideHtml,
  buildStandaloneHtmlDocument,
  buildStandaloneHtmlParts,
  exportAndSavePresentationToHtml,
  exportPresentationToHtml,
  formatTimestamp,
  inlineBlobMedia,
  HtmlExportError,
  sanitizeFileBaseName,
  saveHtmlFile,
} from '../../../src/export/htmlExporter';
import { SafeXmlNode } from '../../../src/parser/XmlParser';
import type { RelEntry } from '../../../src/parser/RelParser';
import type { PresentationData } from '../../../src/model/Presentation';
import type { SlideData } from '../../../src/model/Slide';
import type { PicNodeData } from '../../../src/model/nodes/PicNode';
import type { ShapeNodeData, TextBody } from '../../../src/model/nodes/ShapeNode';

const emptyXml = new SafeXmlNode(null);

/** jsdom's Blob lacks .text(); read via FileReader. */
function readBlobText(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsText(blob);
  });
}

function makeTextBody(text: string): TextBody {
  return {
    paragraphs: [
      {
        level: 0,
        runs: [{ text }],
      },
    ],
  };
}

function makeShape(text: string): ShapeNodeData {
  return {
    id: '1',
    name: 'test-shape',
    nodeType: 'shape',
    position: { x: 10, y: 20 },
    size: { w: 200, h: 100 },
    rotation: 0,
    flipH: false,
    flipV: false,
    source: emptyXml,
    presetGeometry: 'rect',
    textBody: makeTextBody(text),
  } as unknown as ShapeNodeData;
}

function makePic(): PicNodeData {
  return {
    id: '2',
    name: 'test-picture',
    nodeType: 'picture',
    position: { x: 0, y: 0 },
    size: { w: 320, h: 240 },
    rotation: 0,
    flipH: false,
    flipV: false,
    source: emptyXml,
    blipEmbed: 'rId1',
  } as unknown as PicNodeData;
}

function makePres(
  slideCount = 2,
  options: {
    nodes?: PicNodeData[];
    rels?: Map<string, RelEntry>;
    media?: Map<string, Uint8Array>;
  } = {},
): PresentationData {
  const slides: SlideData[] = Array.from({ length: slideCount }, (_, i) => ({
    index: i,
    nodes: options.nodes ?? [makeShape(`Slide ${i + 1} content`)],
    rels: options.rels ?? new Map(),
    slidePath: `ppt/slides/slide${i + 1}.xml`,
    showMasterSp: true,
  }));
  return {
    width: 960,
    height: 540,
    slides,
    layouts: new Map(),
    masters: new Map(),
    themes: new Map(),
    slideToLayout: new Map(),
    layoutToMaster: new Map(),
    masterToTheme: new Map(),
    media: options.media ?? new Map(),
    charts: new Map(),
    isWps: false,
  } as unknown as PresentationData;
}

/** Presentation whose first slide contains an embedded PNG picture. */
function makePresWithPicture(pngBytes: Uint8Array): PresentationData {
  const rels = new Map<string, RelEntry>([
    ['rId1', { type: 'image', target: '../media/image1.png' }],
  ]);
  const media = new Map<string, Uint8Array>([['ppt/media/image1.png', pngBytes]]);
  return makePres(1, { nodes: [makePic()], rels, media });
}

/** jsdom's Blob lacks .text() — read via FileReader. */
function blobText(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsText(blob);
  });
}

afterEach(() => {
  vi.restoreAllMocks();
  delete (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker;
});

// ---------------------------------------------------------------------------
// File naming
// ---------------------------------------------------------------------------

describe('buildHtmlFileName', () => {
  it('produces recognizable names: sanitized base + timestamp + 8-hex id', () => {
    const ts = new Date(2026, 8, 6, 14, 30, 5);
    const name = buildHtmlFileName('Q3 Report.pptx', ts, 'seed');
    expect(name).toMatch(/^Q3-Report_20260906-143005_[0-9a-f]{8}\.html$/);
  });

  it('strips extensions and path segments, keeps CJK characters', () => {
    const base = sanitizeFileBaseName('/tmp/deep/dir/年度汇报: 最终版?.pptx');
    expect(base).toBe('年度汇报-最终版');
  });

  it('falls back to a default base for empty or unsafe names', () => {
    expect(sanitizeFileBaseName('')).toBe('presentation');
    expect(sanitizeFileBaseName('???')).toBe('presentation');
    expect(sanitizeFileBaseName(undefined)).toBe('presentation');
  });

  it('caps the base length', () => {
    const long = 'x'.repeat(200);
    const base = sanitizeFileBaseName(long);
    expect(base.length).toBeLessThanOrEqual(60);
  });

  it('is deterministic for identical inputs (name/time/seed) and unique otherwise', () => {
    const ts = new Date(2026, 8, 6, 14, 30, 5);
    const a = buildHtmlFileName('deck.pptx', ts, 'seed-1');
    const b = buildHtmlFileName('deck.pptx', ts, 'seed-1');
    const c = buildHtmlFileName('deck.pptx', ts, 'seed-2');
    expect(a).toBe(b);
    expect(a).not.toBe(c);
  });
});

describe('formatTimestamp', () => {
  it('formats as YYYYMMDD-HHmmss with zero padding', () => {
    expect(formatTimestamp(new Date(2026, 0, 2, 3, 4, 5))).toBe('20260102-030405');
  });
});

// ---------------------------------------------------------------------------
// Document assembly
// ---------------------------------------------------------------------------

describe('buildStandaloneHtmlDocument', () => {
  it('emits a complete, standards-compliant document', () => {
    const html = buildStandaloneHtmlDocument({
      slides: [{ index: 0, html: '<div class="shape">hello</div>' }],
      width: 960,
      height: 540,
      title: 'My Deck',
    });
    expect(html.startsWith('<!DOCTYPE html>')).toBe(true);
    expect(html).toContain('<html lang="en">');
    expect(html).toContain('<meta charset="utf-8">');
    expect(html).toContain('<title>My Deck</title>');
    expect(html).toContain('data-slide-index="0"');
    expect(html).toContain('width:960px;height:540px;');
    expect(html).toContain('<div class="shape">hello</div>');
    expect(html.trim().endsWith('</html>')).toBe(true);
  });

  it('escapes the title', () => {
    const html = buildStandaloneHtmlDocument({
      slides: [],
      width: 100,
      height: 100,
      title: '<script>&</script>',
    });
    expect(html).toContain('<title>&lt;script&gt;&amp;&lt;/script&gt;</title>');
    expect(html).not.toContain('<script>');
  });

  it('emits ordered chunks that join back to the full document', () => {
    const options = {
      slides: [
        { index: 0, html: '<div>a</div>' },
        { index: 1, html: '<div>b</div>' },
      ],
      width: 960,
      height: 540,
      title: 'Deck',
    };
    const parts = buildStandaloneHtmlParts(options);
    // head + one chunk per slide + closing
    expect(parts.length).toBe(options.slides.length + 2);
    expect(parts[0]).toContain('<title>Deck</title>');
    expect(parts[1]).toContain('data-slide-index="0"');
    expect(parts[2]).toContain('data-slide-index="1"');
    expect(parts[parts.length - 1]).toContain('</html>');
    expect(parts.join('')).toBe(buildStandaloneHtmlDocument(options));
  });
});

// ---------------------------------------------------------------------------
// Export pipeline
// ---------------------------------------------------------------------------

describe('exportPresentationToHtml', () => {
  it('renders all slides into one standalone HTML blob', async () => {
    const result = await exportPresentationToHtml(makePres(2), { fileName: 'demo-deck.pptx' });
    expect(result.slideCount).toBe(2);
    expect(result.blob.type).toContain('text/html');
    expect(result.bytes).toBeGreaterThan(0);
    expect(result.fileName).toMatch(/^demo-deck_\d{8}-\d{6}_[0-9a-f]{8}\.html$/);
    expect(result.warnings).toEqual([]);

    const html = await blobText(result.blob);
    expect(html).toContain('Slide 1 content');
    expect(html).toContain('Slide 2 content');
    expect(html).toContain('data-slide-index="1"');
    // No hidden export host leaks into the exported document
    expect(html).not.toContain('data-pptx-html-export-host');
    expect(document.querySelector('[data-pptx-html-export-host]')).toBeNull();
  });

  it('honors slideIndexes subset and reports progress', async () => {
    const progress: Array<[number, number]> = [];
    const result = await exportPresentationToHtml(makePres(3), {
      slideIndexes: [2],
      onProgress: (done, total) => progress.push([done, total]),
    });
    expect(result.slideCount).toBe(1);
    const html = await blobText(result.blob);
    expect(html).toContain('Slide 3 content');
    expect(html).not.toContain('Slide 1 content');
    expect(progress).toEqual([[1, 1]]);
  });

  it('inlines embedded picture media as data: URLs', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
    vi.spyOn(globalThis, 'fetch').mockResolvedValue({
      ok: true,
      blob: async () => new Blob([png], { type: 'image/png' }),
    } as unknown as Response);
    const result = await exportPresentationToHtml(makePresWithPicture(png), {
      fileName: 'with-pic.pptx',
    });
    const html = await blobText(result.blob);
    expect(html).toContain('data:image/png;base64,');
    expect(html).not.toContain('blob:');
    expect(result.warnings).toEqual([]);
  });

  it('inlines media shared across slides only once', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
    const fetchSpy = vi.spyOn(globalThis, 'fetch').mockResolvedValue({
      ok: true,
      blob: async () => new Blob([png], { type: 'image/png' }),
    } as unknown as Response);
    const rels = new Map<string, RelEntry>([
      ['rId1', { type: 'image', target: '../media/image1.png' }],
    ]);
    const media = new Map<string, Uint8Array>([['ppt/media/image1.png', png]]);
    const pres = makePres(3, { nodes: [makePic()], rels, media });

    const result = await exportPresentationToHtml(pres, { fileName: 'shared.pptx' });
    expect(result.slideCount).toBe(3);
    // One shared blob URL -> one inline, instead of one per slide.
    expect(fetchSpy).toHaveBeenCalledTimes(1);

    const html = await blobText(result.blob);
    // Every slide still carries the image, but all point at the same payload.
    expect(html.match(/data:image\/png;base64,/g)).toHaveLength(3);
  });

  it('keeps blob: URLs and warns (non-fatal) when inlining fails', async () => {
    vi.spyOn(globalThis, 'fetch').mockRejectedValue(new Error('offline'));
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
    const result = await exportPresentationToHtml(makePresWithPicture(png));
    const html = await blobText(result.blob);
    expect(html).toContain('blob:mock/');
    expect(result.warnings.length).toBe(1);
    expect(result.warnings[0]).toContain('Failed to inline media');
  });

  it('throws INVALID_PRESENTATION for missing or empty presentations', async () => {
    await expect(exportPresentationToHtml(null)).rejects.toMatchObject({
      name: 'HtmlExportError',
      code: 'INVALID_PRESENTATION',
    });
    await expect(exportPresentationToHtml(makePres(0))).rejects.toMatchObject({
      code: 'INVALID_PRESENTATION',
    });
  });
});

// ---------------------------------------------------------------------------
// Save flow & error handling
// ---------------------------------------------------------------------------

describe('saveHtmlFile', () => {
  const blob = new Blob(['<html></html>'], { type: 'text/html' });

  it('writes the blob through the File System Access API when available', async () => {
    const write = vi.fn().mockResolvedValue(undefined);
    const close = vi.fn().mockResolvedValue(undefined);
    const createWritable = vi.fn().mockResolvedValue({ write, close });
    const picker = vi.fn().mockResolvedValue({ createWritable });
    (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker = picker;
    await saveHtmlFile(blob, 'a.html');
    expect(picker).toHaveBeenCalledWith(
      expect.objectContaining({
        suggestedName: 'a.html',
        types: [{ description: 'HTML document', accept: { 'text/html': ['.html'] } }],
      }),
    );
    expect(createWritable).toHaveBeenCalled();
    expect(write).toHaveBeenCalledWith(blob);
    expect(close).toHaveBeenCalled();
  });

  it('maps NotAllowedError to PERMISSION_DENIED', async () => {
    (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker = async () => {
      throw new DOMException('denied', 'NotAllowedError');
    };
    await expect(saveHtmlFile(blob, 'a.html')).rejects.toMatchObject({
      code: 'PERMISSION_DENIED',
    });
  });

  it('maps AbortError to USER_CANCELLED', async () => {
    (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker = async () => {
      throw new DOMException('cancel', 'AbortError');
    };
    await expect(saveHtmlFile(blob, 'a.html')).rejects.toMatchObject({
      code: 'USER_CANCELLED',
    });
  });

  it('maps write failures to WRITE_FAILED and aborts the writable', async () => {
    const abort = vi.fn().mockResolvedValue(undefined);
    const writable = {
      write: vi.fn().mockRejectedValue(new DOMException('disk full', 'QuotaExceededError')),
      close: vi.fn().mockResolvedValue(undefined),
      abort,
    };
    (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker = async () => ({
      createWritable: async () => writable,
    });
    await expect(saveHtmlFile(blob, 'a.html')).rejects.toMatchObject({ code: 'WRITE_FAILED' });
    expect(abort).toHaveBeenCalled();
  });

  it('wraps unknown picker failures as WRITE_FAILED', async () => {
    (globalThis as { showSaveFilePicker?: unknown }).showSaveFilePicker = async () => {
      throw new Error('io layer exploded');
    };
    await expect(saveHtmlFile(blob, 'a.html')).rejects.toMatchObject({ code: 'WRITE_FAILED' });
  });

  it('falls back to an anchor download without the picker API', async () => {
    const click = vi.fn();
    const original = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click = click;
    try {
      await saveHtmlFile(blob, 'fallback.html');
      expect(click).toHaveBeenCalled();
    } finally {
      HTMLAnchorElement.prototype.click = original;
    }
  });

  it('reports DOWNLOAD_FAILED when the fallback cannot start', async () => {
    const click = vi.fn(() => {
      throw new Error('navigation blocked');
    });
    const original = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click =
      click as unknown as typeof HTMLAnchorElement.prototype.click;
    try {
      await expect(saveHtmlFile(blob, 'fallback.html')).rejects.toMatchObject({
        code: 'DOWNLOAD_FAILED',
      });
    } finally {
      HTMLAnchorElement.prototype.click = original;
    }
  });
});

describe('exportAndSavePresentationToHtml', () => {
  it('runs the full flow and saves with the generated file name', async () => {
    const saved: Array<{ name: string; size: number }> = [];
    const result = await exportAndSavePresentationToHtml(makePres(1), {
      fileName: 'flow-test.pptx',
      save: async (blob, fileName) => {
        saved.push({ name: fileName, size: blob.size });
      },
    });
    expect(saved).toHaveLength(1);
    expect(saved[0].name).toBe(result.fileName);
    expect(saved[0].size).toBe(result.bytes);
    expect(result.slideCount).toBe(1);
  });

  it('propagates save failures', async () => {
    await expect(
      exportAndSavePresentationToHtml(makePres(1), {
        save: async () => {
          throw new HtmlExportError('PERMISSION_DENIED', 'denied');
        },
      }),
    ).rejects.toMatchObject({ code: 'PERMISSION_DENIED' });
  });
});

// ---------------------------------------------------------------------------
// Readable export enhancements (indented markup, background fix, TOC, txt)
// ---------------------------------------------------------------------------

describe('formatSlideHtml', () => {
  it('indents block containers and keeps inline content on one line', () => {
    const root = document.createElement('div');
    root.innerHTML =
      '<div class="a"><div class="b"><span>x &amp; y</span></div><div class="c"></div></div>' +
      '<div class="d">tail</div>';
    const out = formatSlideHtml(root);
    expect(out).toBe(
      [
        '    <div class="a">',
        '      <div class="b"><span>x &amp; y</span></div>',
        '      <div class="c"></div>',
        '    </div>',
        '    <div class="d">tail</div>',
      ].join('\n'),
    );
  });

  it('preserves whitespace and escaping of text content verbatim', () => {
    const root = document.createElement('div');
    root.innerHTML = '<div style="white-space:pre">a\n  b &lt; c</div>';
    expect(formatSlideHtml(root)).toContain('a\n  b &lt; c');
  });

  it('emits void elements without closing tags', () => {
    const root = document.createElement('div');
    root.innerHTML = '<img src="data:image/png;base64,AAA" alt="pic">';
    expect(formatSlideHtml(root)).toBe('    <img src="data:image/png;base64,AAA" alt="pic">');
  });
});

describe('export readability features', () => {
  it('carries the slide root cssText (background) onto the exported section', async () => {
    const result = await exportPresentationToHtml(makePres(1), { fileName: 'bg-deck' });
    const html = await readBlobText(result.blob);
    expect(html).toMatch(/<section class="pptx-slide"[^>]*style="width:960px;height:540px;[^"]*background/);
  });

  it('emits a linked table of contents when slideIndexes are provided', () => {
    const html = buildStandaloneHtmlDocument({
      slides: [
        { index: 0, html: '<div>a</div>' },
        { index: 1, html: '<div>b</div>' },
      ],
      width: 100,
      height: 50,
      title: 'T',
      slideIndexes: [0, 1],
    });
    expect(html).toContain('class="pptx-toc"');
    expect(html).toContain('href="#pptx-slide-1"');
    expect(html).toContain('id="pptx-slide-1"');
  });

  it('omits the table of contents when slideIndexes are not provided', () => {
    const html = buildStandaloneHtmlDocument({
      slides: [{ index: 0, html: '<div>a</div>' }],
      width: 100,
      height: 50,
      title: 'T',
    });
    expect(html).not.toContain('class="pptx-toc"');
  });

  it('produces a plain-text companion when plainText is requested', async () => {
    const result = await exportPresentationToHtml(makePres(2), {
      fileName: 'deck',
      plainText: true,
    });
    expect(result.textBlob).toBeDefined();
    expect(result.textFileName).toMatch(/^deck_\d{8}-\d{6}_[0-9a-f]{8}\.txt$/);
    const text = await readBlobText(result.textBlob!);
    expect(text).toContain('Slide 1');
    expect(text).toContain('Slide 1 content');
  });

  it('does not produce a text artifact by default', async () => {
    const result = await exportPresentationToHtml(makePres(1));
    expect(result.textBlob).toBeUndefined();
    expect(result.textFileName).toBeUndefined();
  });

  it('routes html and text artifacts through save with kind labels', async () => {
    const saved: Array<{ name: string; kind: string }> = [];
    const result = await exportAndSavePresentationToHtml(makePres(1), {
      plainText: true,
      save: async (_blob, fileName, kind) => {
        saved.push({ name: fileName, kind });
      },
    });
    expect(saved.map((entry) => entry.kind)).toEqual(['html', 'text']);
    expect(saved[1].name).toBe(result.textFileName);
  });
});

describe('inlineBlobMedia (css/svg carriers)', () => {
  function stubImageFetch(): void {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue({
      ok: true,
      blob: async () => new Blob([new Uint8Array([1, 2, 3])], { type: 'image/png' }),
    } as unknown as Response);
  }

  it('inlines blob: URLs in inline styles, including on the root element', async () => {
    stubImageFetch();
    const root = document.createElement('div');
    root.style.backgroundImage = 'url("blob:mock-background")';
    const child = document.createElement('div');
    child.style.background = 'url(blob:mock-fill) no-repeat';
    root.appendChild(child);
    const warnings: string[] = [];

    await inlineBlobMedia(root, warnings, new Map());

    expect(root.style.backgroundImage).toContain('data:image/');
    expect(root.style.backgroundImage).not.toContain('blob:');
    expect(child.style.backgroundImage).toContain('data:image/');
    expect(child.style.backgroundImage).not.toContain('blob:');
    expect(warnings).toEqual([]);
  });

  it('inlines svg <image href> carriers', async () => {
    stubImageFetch();
    const root = document.createElement('div');
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    const image = document.createElementNS('http://www.w3.org/2000/svg', 'image');
    image.setAttribute('href', 'blob:mock-svg-image');
    svg.appendChild(image);
    root.appendChild(svg);
    const warnings: string[] = [];

    await inlineBlobMedia(root, warnings, new Map());

    expect(image.getAttribute('href')).toContain('data:image/');
    expect(warnings).toEqual([]);
  });

  it('collects a warning and keeps the blob: URL when fetching fails', async () => {
    vi.spyOn(globalThis, 'fetch').mockRejectedValue(new Error('boom'));
    const root = document.createElement('div');
    root.style.backgroundImage = 'url("blob:mock-fail")';
    const warnings: string[] = [];

    await inlineBlobMedia(root, warnings, new Map());

    expect(root.style.backgroundImage).toContain('blob:mock-fail');
    expect(warnings).toHaveLength(1);
  });
});
