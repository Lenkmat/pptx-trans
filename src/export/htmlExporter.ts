/**
 * HTML export — converts a parsed presentation into a standalone, self-contained
 * HTML document (inline styles, inlined media) and saves it to the file system.
 *
 * Pipeline: render slide (offscreen) → inline blob: media as data: URLs →
 * snapshot <canvas> (charts) → assemble document → save (File System Access API
 * with anchor-download fallback).
 */

import { renderSlide } from '../renderer/SlideRenderer';
import type { SlideHandle } from '../renderer/SlideRenderer';
import type { PresentationData } from '../model/Presentation';

// ---------------------------------------------------------------------------
// Errors
// ---------------------------------------------------------------------------

export type HtmlExportErrorCode =
  | 'INVALID_PRESENTATION'
  | 'RENDER_FAILED'
  | 'SERIALIZE_FAILED'
  | 'BLOB_FAILED'
  | 'PERMISSION_DENIED'
  | 'USER_CANCELLED'
  | 'WRITE_FAILED'
  | 'DOWNLOAD_FAILED';

export class HtmlExportError extends Error {
  readonly code: HtmlExportErrorCode;

  constructor(code: HtmlExportErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'HtmlExportError';
    this.code = code;
    if (cause !== undefined) {
      (this as { cause?: unknown }).cause = cause;
    }
  }
}

// ---------------------------------------------------------------------------
// File naming
// ---------------------------------------------------------------------------

const MAX_BASE_LENGTH = 60;
const DEFAULT_BASE_NAME = 'presentation';
const HTML_EXTENSION = '.html';

/**
 * Sanitize a user-provided base name: strip extensions and unsafe characters,
 * collapse separators, cap length. Empty results fall back to a default.
 */
export function sanitizeFileBaseName(sourceName?: string): string {
  if (!sourceName) return DEFAULT_BASE_NAME;
  // Strip path segments and any trailing extension, then drop unsafe chars.
  // Letters (incl. CJK) and digits are preserved for recognizability.
  const withoutPath = sourceName.split(/[\\/]/).pop() ?? sourceName;
  const base = withoutPath
    .replace(/\.[a-z0-9]{1,8}$/i, '')
    .replace(/[^\p{L}\p{N}_-]+/gu, '-')
    .replace(/-{2,}/g, '-')
    .replace(/^[-_]+|[-_]+$/g, '')
    .slice(0, MAX_BASE_LENGTH)
    .replace(/[-_]+$/g, '');
  return base || DEFAULT_BASE_NAME;
}

/** Format a timestamp as `YYYYMMDD-HHmmss` (local time). */
export function formatTimestamp(date: Date): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  return (
    `${date.getFullYear()}${p(date.getMonth() + 1)}${p(date.getDate())}` +
    `-${p(date.getHours())}${p(date.getMinutes())}${p(date.getSeconds())}`
  );
}

/** FNV-1a 32-bit hash rendered as 8 hex chars. */
function hash8(input: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
}

/**
 * Build a unique and recognizable HTML file name:
 * `{sanitized-base}_{YYYYMMDD-HHmmss}_{8-hex-id}.html`.
 * The trailing id is derived from name/time/seed so exports never collide.
 */
export function buildHtmlFileName(
  sourceName?: string,
  timestamp: Date = new Date(),
  seed?: string,
): string {
  const base = sanitizeFileBaseName(sourceName);
  const id = hash8(
    `${base}|${timestamp.toISOString()}|${seed ?? `${Date.now()}-${Math.random()}`}`,
  );
  return `${base}_${formatTimestamp(timestamp)}_${id}${HTML_EXTENSION}`;
}

// ---------------------------------------------------------------------------
// Media inlining & canvas snapshotting
// ---------------------------------------------------------------------------

/** Convert a Blob to a `data:` URL. Rejects when the runtime lacks FileReader. */
function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined') {
      reject(new HtmlExportError('BLOB_FAILED', 'FileReader is unavailable in this runtime'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () =>
      reject(
        new HtmlExportError('BLOB_FAILED', 'Failed to read media blob for inlining', reader.error),
      );
    reader.readAsDataURL(blob);
  });
}

/**
 * Inline style properties that may carry `blob:` media URLs. Picture fills
 * (slide backgrounds, tiled/cover picture shapes) and crop masks are rendered
 * as CSS — a plain `img[src]` scan misses them entirely, which used to leave
 * image backgrounds dead in the exported file.
 */
const BLOB_MEDIA_SELECTOR =
  'img[src^="blob:"], video[src^="blob:"], audio[src^="blob:"], source[src^="blob:"], image[href^="blob:"]';

/** Fetch a `blob:` URL and return its `data:` URL, or null on failure. */
async function fetchBlobAsDataUrl(
  url: string,
  warnings: string[],
): Promise<string | undefined> {
  try {
    const response = await fetch(url);
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`);
    }
    return await blobToDataUrl(await response.blob());
  } catch (err) {
    warnings.push(`Failed to inline media ${url}: ${err instanceof Error ? err.message : err}`);
    return undefined;
  }
}

/**
 * Replace `blob:` media URLs with self-contained `data:` URLs so the exported
 * file renders without the originating session. Failures are non-fatal and
 * reported as warnings (original URL is kept).
 *
 * Three carriers are handled:
 * 1. element `src`/`href` attributes (`img`, `video`, `audio`, `source`, and
 *    SVG `<image>`), including SVG images used by effects/cropping;
 * 2. inline CSS on any element (`background`, `background-image`,
 *    `-webkit-mask-image`, `mask-image`) — picture backgrounds and masks;
 * 3. anything else that surfaces a `blob:` URL in inline styles, by scanning
 *    every declared property rather than a fixed property list.
 *
 * `cache` maps a blob URL to its data URL and is shared across slides. Media
 * reused on many slides (theme background, logos) resolves to the same blob
 * URL, so inlining it once avoids duplicating a large base64 payload on every
 * slide — without it, a shared background on a 170+ slide deck multiplies the
 * document size by the slide count.
 */
export async function inlineBlobMedia(
  root: HTMLElement,
  warnings: string[],
  cache: Map<string, string>,
): Promise<void> {
  // 1. Element-carried media.
  const media = root.querySelectorAll<HTMLImageElement | HTMLMediaElement | SVGImageElement>(
    BLOB_MEDIA_SELECTOR,
  );
  for (const el of Array.from(media)) {
    const attr = el.hasAttribute('href') ? 'href' : 'src';
    const url = el.getAttribute(attr);
    if (!url) continue;
    let dataUrl = cache.get(url);
    if (dataUrl === undefined) {
      dataUrl = await fetchBlobAsDataUrl(url, warnings);
      if (dataUrl === undefined) continue;
      cache.set(url, dataUrl);
    }
    el.setAttribute(attr, dataUrl);
    // Keep the legacy namespaced attribute in sync for SVG images.
    if (el.hasAttributeNS('http://www.w3.org/1999/xlink', 'href')) {
      el.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', dataUrl);
    }
  }

  // 2 & 3. Inline-style-carried media: scan every declared property so
  // shorthand (`background`) and longhand (`background-image`) forms, plus
  // masks, are all covered. The root itself is included — slide-level
  // picture backgrounds are set directly on it.
  for (const el of [root, ...Array.from(root.querySelectorAll<HTMLElement>('*'))]) {
    const style = (el as HTMLElement).style;
    if (!style || style.length === 0) continue;
    for (const prop of Array.from(style)) {
      const value = style.getPropertyValue(prop);
      if (!value || !value.includes('blob:')) continue;
      let next = value;
      for (const match of value.matchAll(/blob:[^"')\s]+/g)) {
        const url = match[0];
        let dataUrl = cache.get(url);
        if (dataUrl === undefined) {
          dataUrl = await fetchBlobAsDataUrl(url, warnings);
          if (dataUrl === undefined) continue;
          cache.set(url, dataUrl);
        }
        next = next.split(url).join(dataUrl);
      }
      if (next !== value) {
        style.setProperty(prop, next);
      }
    }
  }
}

/**
 * Snapshot `<canvas>` elements (charts) into equivalent `<img data:...>`
 * elements — canvas pixels do not survive HTML serialization.
 */
function snapshotCanvases(root: HTMLElement, warnings: string[]): void {
  const canvases = root.querySelectorAll('canvas');
  for (const canvas of Array.from(canvases)) {
    try {
      const dataUrl = canvas.toDataURL('image/png');
      const img = canvas.ownerDocument.createElement('img');
      for (const prop of Array.from(canvas.style)) {
        img.style.setProperty(prop, canvas.style.getPropertyValue(prop));
      }
      img.style.width = img.style.width || `${canvas.width}px`;
      img.style.height = img.style.height || `${canvas.height}px`;
      img.alt = canvas.getAttribute('aria-label') || 'Chart';
      img.setAttribute('src', dataUrl);
      canvas.replaceWith(img);
    } catch (err) {
      warnings.push(
        `Failed to snapshot canvas (chart): ${err instanceof Error ? err.message : err}`,
      );
    }
  }
}

// ---------------------------------------------------------------------------
// Document assembly
// ---------------------------------------------------------------------------

export interface SlideHtmlFragment {
  index: number;
  html: string;
  /**
   * Inline `style.cssText` of the rendered slide's root element. The export
   * serializes only the root's children (`innerHTML`), so the slide's own
   * background — solid, gradient or picture fill from `<p:bg>` — would be
   * lost. Carrying the root styles onto the wrapping `<section>` keeps the
   * exported slide visually identical to the rendered one.
   */
  rootStyle?: string;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

// ---------------------------------------------------------------------------
// Readable serialization (indented DOM export)
// ---------------------------------------------------------------------------

const VOID_TAGS = new Set([
  'area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta',
  'param', 'source', 'track', 'wbr',
]);

/** Elements whose text spacing matters — kept on a single line, untouched. */
const INLINE_TAGS = new Set([
  'a', 'abbr', 'b', 'bdi', 'bdo', 'br', 'cite', 'code', 'data', 'dfn', 'em',
  'i', 'img', 'ins', 'kbd', 'mark', 'q', 'rp', 'rt', 'ruby', 's', 'samp',
  'small', 'span', 'strong', 'sub', 'sup', 'time', 'u', 'wbr',
  'text', 'tspan', 'altglyph',
]);

function isVoidTag(tag: string): boolean {
  return VOID_TAGS.has(tag.toLowerCase());
}

const HTML_NAMESPACE = 'http://www.w3.org/1999/xhtml';

/**
 * HTML elements report an uppercase `tagName` in some DOM implementations
 * (jsdom); SVG keeps case-sensitive names like `linearGradient`. Normalize
 * HTML names to lowercase and leave SVG names untouched.
 */
function getTagName(el: Element): string {
  return el.namespaceURI === HTML_NAMESPACE ? el.tagName.toLowerCase() : el.tagName;
}

function serializeAttributes(el: Element): string {
  let attrs = '';
  for (const attr of Array.from(el.attributes)) {
    attrs += ` ${attr.name}="${escapeHtml(attr.value)}"`;
  }
  return attrs;
}

/**
 * Serialize an element (and its whole subtree) on one line. Text nodes keep
 * their exact whitespace (only HTML-escaped) so inline text rendering —
 * including `white-space: pre` content — is preserved bit-for-bit.
 */
function serializeInline(el: Element): string {
  const tag = getTagName(el);
  const attrs = serializeAttributes(el);
  if (isVoidTag(tag) || el.childNodes.length === 0) {
    return `<${tag}${attrs}>`;
  }
  let inner = '';
  for (const child of Array.from(el.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE) {
      inner += escapeHtml(child.nodeValue ?? '');
    } else if (child.nodeType === Node.CDATA_SECTION_NODE) {
      inner += (child as CDATASection).data;
    } else if (child.nodeType === Node.ELEMENT_NODE) {
      inner += serializeInline(child as Element);
    }
  }
  return `<${tag}${attrs}>${inner}</${tag}>`;
}

function hasTrimmedText(node: Node): boolean {
  return node.nodeType === Node.TEXT_NODE && (node.nodeValue ?? '').trim() !== '';
}

/**
 * Serialize one element in block position: elements that contain only inline
 * content stay on a single line; containers with element children put each
 * child on its own indented line. Whitespace-only text nodes between block
 * children are formatting artifacts of `innerHTML` and are dropped — adding
 * them back would be a no-op for layout anyway.
 */
function serializeBlockElement(el: Element, indent: string, out: string[]): void {
  const tag = getTagName(el);
  const attrs = serializeAttributes(el);
  if (isVoidTag(tag)) {
    out.push(`${indent}<${tag}${attrs}>`);
    return;
  }
  const children = Array.from(el.childNodes);
  if (children.length === 0) {
    out.push(`${indent}<${tag}${attrs}></${tag}>`);
    return;
  }
  const lowerTag = tag.toLowerCase();
  if (lowerTag === 'style' || lowerTag === 'script') {
    out.push(`${indent}<${tag}${attrs}>${el.textContent ?? ''}</${tag}>`);
    return;
  }
  const elementChildren = children.filter((n) => n.nodeType === Node.ELEMENT_NODE);
  const hasText = children.some(hasTrimmedText);
  const allInline =
    !hasText &&
    elementChildren.length > 0 &&
    elementChildren.every((n) => INLINE_TAGS.has((n as Element).tagName.toLowerCase()));
  if (elementChildren.length === 0 || hasText || allInline) {
    out.push(`${indent}${serializeInline(el)}`);
    return;
  }
  out.push(`${indent}<${tag}${attrs}>`);
  for (const child of children) {
    if (child.nodeType === Node.ELEMENT_NODE) {
      serializeBlockElement(child as Element, `${indent}  `, out);
    }
  }
  out.push(`${indent}</${tag}>`);
}

/**
 * Serialize a rendered slide root into human-readable, indented markup.
 *
 * The slide's absolutely positioned `div` tree makes a flat `innerHTML` dump
 * nearly impossible to read; this walks the DOM and indents one element per
 * line while leaving inline text content untouched.
 */
export function formatSlideHtml(root: HTMLElement): string {
  const out: string[] = [];
  for (const child of Array.from(root.childNodes)) {
    if (child.nodeType === Node.ELEMENT_NODE) {
      serializeBlockElement(child as Element, '    ', out);
    } else if (hasTrimmedText(child)) {
      out.push(`    ${escapeHtml(child.nodeValue ?? '')}`);
    }
  }
  return out.join('\n');
}

/**
 * Opening of the standalone document: doctype, head, styles, `<main>` start,
 * and — when slide indexes are provided — a linked table of contents so human
 * readers can jump between slides. Emitted first so slide markup can be
 * appended incrementally.
 */
function buildDocumentOpen(options: { title: string; slideIndexes?: number[] }): string {
  const { title, slideIndexes } = options;
  const toc =
    slideIndexes && slideIndexes.length > 0
      ? `  <nav class="pptx-toc" aria-label="Slides">\n${slideIndexes
          .map((i) => `    <a href="#pptx-slide-${i}">Slide ${i + 1}</a>`)
          .join('\n')}\n  </nav>\n`
      : '';
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="generator" content="@aiden0z/pptx-renderer">
  <title>${escapeHtml(title)}</title>
  <style>
    html, body { margin: 0; padding: 0; background: #2b2b2b; }
    .pptx-export { display: flex; flex-direction: column; align-items: center; gap: 24px; padding: 24px; }
    .pptx-slide { position: relative; overflow: hidden; background: #ffffff; flex: none; }
    .pptx-toc { display: flex; flex-wrap: wrap; gap: 8px; max-width: 960px; margin: 0 auto; justify-content: center; }
    .pptx-toc a { font: 12px/1.4 system-ui, sans-serif; color: #9ecbff; text-decoration: none; background: #1d1d28; border: 1px solid #34344a; border-radius: 999px; padding: 4px 10px; }
    .pptx-toc a:hover { color: #ffffff; border-color: #5a7bd8; }
  </style>
</head>
<body>
<main class="pptx-export">
${toc}`;
}

/** Closing markup of the standalone document. */
const DOCUMENT_CLOSE = `</main>
</body>
</html>
`;

/** Markup for a single slide section, terminated by a newline. */
function buildSlideSection(slide: SlideHtmlFragment, width: number, height: number): string {
  // The root styles carry the slide's own background (see SlideHtmlFragment);
  // they are appended last so they win over the width/height defaults.
  const style = `width:${width}px;height:${height}px;${slide.rootStyle ?? ''}`;
  return (
    `  <!-- Slide ${slide.index + 1} -->\n` +
    `  <section class="pptx-slide" id="pptx-slide-${slide.index}" data-slide-index="${slide.index}" ` +
    `style="${style}">\n${slide.html}\n  </section>\n`
  );
}

/**
 * Assemble slide fragments as an ordered list of document chunks.
 *
 * The chunks are fed to `new Blob(parts)` directly: the browser concatenates
 * them while encoding, so the full document is never materialized as a single
 * JS string. This matters for large decks — V8 caps strings at 2^29-24
 * (~536.8M chars), and a deck with inlined media can exceed that, throwing
 * `RangeError: Invalid string length`.
 */
export function buildStandaloneHtmlParts(options: {
  slides: SlideHtmlFragment[];
  width: number;
  height: number;
  title: string;
  /** When provided, emits a linked table of contents for these slides. */
  slideIndexes?: number[];
}): string[] {
  const { slides, width, height, title, slideIndexes } = options;
  const parts: string[] = [buildDocumentOpen({ title, slideIndexes })];
  for (const slide of slides) {
    parts.push(buildSlideSection(slide, width, height));
  }
  parts.push(DOCUMENT_CLOSE);
  return parts;
}

/**
 * Assemble slide fragments into a complete, standards-compliant standalone
 * HTML document. All styling is inline/embedded — no external resources.
 *
 * Prefer `buildStandaloneHtmlParts` for large presentations: this joins the
 * chunks into one string and is therefore subject to the engine's maximum
 * string length.
 */
export function buildStandaloneHtmlDocument(options: {
  slides: SlideHtmlFragment[];
  width: number;
  height: number;
  title: string;
}): string {
  return buildStandaloneHtmlParts(options).join('');
}

// ---------------------------------------------------------------------------
// Plain-text extraction
// ---------------------------------------------------------------------------

/**
 * Extract a slide's text content for the plain-text export. Prefers
 * `innerText` (line breaks follow the rendered line boxes) and falls back to
 * `textContent` in runtimes where `innerText` is unavailable (e.g. jsdom).
 */
function extractSlideText(root: HTMLElement): string {
  try {
    if (typeof root.innerText === 'string' && root.innerText.trim()) {
      return root.innerText;
    }
  } catch {
    // Some engines throw on unrendered subtrees — fall through to textContent.
  }
  return root.textContent ?? '';
}

/** Build the `text/plain` companion document: one titled section per slide. */
function buildPlainTextBlob(
  pages: Array<{ index: number; text: string }>,
  title: string,
): Blob | undefined {
  if (pages.length === 0) return undefined;
  const separator = '='.repeat(48);
  const chunks: string[] = [`${title}\n`];
  for (const page of pages) {
    const body = page.text.replace(/\n{3,}/g, '\n\n').trim();
    chunks.push(`\n${separator}\nSlide ${page.index + 1}\n${separator}\n${body}\n`);
  }
  return new Blob(chunks, { type: 'text/plain;charset=utf-8' });
}

// ---------------------------------------------------------------------------
// Export pipeline
// ---------------------------------------------------------------------------

export interface HtmlExportOptions {
  /** Base (or full) file name used to derive the output file name. */
  fileName?: string;
  /** Document `<title>`. Defaults to the sanitized base name. */
  title?: string;
  /** Inline `blob:` media as `data:` URLs. Default `true`. */
  inlineMedia?: boolean;
  /** Restrict export to specific slide indexes (0-based). Default: all slides. */
  slideIndexes?: number[];
  /**
   * Also produce a plain-text version (`<name>.txt`) with one section per
   * slide, for readers who want the deck's text without the markup.
   * Default `false`.
   */
  plainText?: boolean;
  /** Progress callback invoked after each slide is serialized. */
  onProgress?: (done: number, total: number) => void;
  /** Aborts the export between slides. */
  signal?: AbortSignal;
  /**
   * Custom save implementation (defaults to `saveHtmlFile`, then
   * `saveTextFile` for the plain-text artifact). `kind` tells the two files
   * apart so callers can route them to different destinations. Useful for
   * tests.
   */
  save?: (blob: Blob, fileName: string, kind: 'html' | 'text') => Promise<void>;
}

export interface HtmlExportResult {
  fileName: string;
  blob: Blob;
  slideCount: number;
  bytes: number;
  /** Non-fatal issues encountered while serializing media or charts. */
  warnings: string[];
  /** Present when the `plainText` option was requested. */
  textBlob?: Blob;
  textFileName?: string;
}

function createHiddenHost(document: Document): { host: HTMLElement; release(): void } {
  const host = document.createElement('div');
  host.setAttribute('data-pptx-html-export-host', '');
  host.style.position = 'fixed';
  host.style.left = '-10000px';
  host.style.top = '0';
  host.style.width = '1px';
  host.style.height = '1px';
  host.style.overflow = 'hidden';
  host.style.opacity = '0';
  host.style.pointerEvents = 'none';
  document.body.appendChild(host);
  return {
    host,
    release() {
      host.remove();
    },
  };
}

async function renderSlideFragment(
  presentation: PresentationData,
  slideIndex: number,
  host: HTMLElement,
  warnings: string[],
  mediaUrlCache: Map<string, string>,
): Promise<{ index: number; handle: SlideHandle }> {
  const slide = presentation.slides[slideIndex];
  let handle: SlideHandle;
  try {
    handle = renderSlide(presentation, slide, {
      // Shared across slides so the same media always resolves to the same
      // blob URL — this is what lets the data-URL cache below deduplicate.
      mediaUrlCache,
      onNodeError: (_nodeId, error) => {
        warnings.push(
          `Slide ${slideIndex + 1}: node failed to render: ${
            error instanceof Error ? error.message : error
          }`,
        );
      },
    });
  } catch (err) {
    throw new HtmlExportError(
      'RENDER_FAILED',
      `Failed to render slide ${slideIndex + 1}: ${
        err instanceof Error ? err.message : String(err)
      }`,
      err,
    );
  }

  // Charts and async media need a connected, laid-out element.
  host.appendChild(handle.element);
  await handle.ready;
  return { index: slideIndex, handle };
}

/**
 * Convert a parsed presentation into a standalone HTML document blob.
 * Does not save to disk — combine with `saveHtmlFile` or use
 * `exportAndSavePresentationToHtml` for the full flow.
 */
export async function exportPresentationToHtml(
  presentation: PresentationData | null | undefined,
  options: HtmlExportOptions = {},
): Promise<HtmlExportResult> {
  if (
    !presentation ||
    typeof presentation !== 'object' ||
    !Array.isArray(presentation.slides) ||
    presentation.slides.length === 0
  ) {
    throw new HtmlExportError(
      'INVALID_PRESENTATION',
      'Cannot export HTML: no presentation loaded or presentation has no slides',
    );
  }
  const document = (globalThis as { document?: Document }).document;
  if (typeof document === 'undefined' || typeof HTMLElement === 'undefined') {
    throw new HtmlExportError(
      'RENDER_FAILED',
      'HTML export requires a DOM environment (browser or jsdom)',
    );
  }

  const inlineMedia = options.inlineMedia ?? true;
  const slideIndexes = (options.slideIndexes ?? presentation.slides.map((_, i) => i)).filter(
    (i) => Number.isInteger(i) && i >= 0 && i < presentation.slides.length,
  );
  const baseName = sanitizeFileBaseName(options.fileName);
  const title = options.title ?? baseName;

  const warnings: string[] = [];
  // Shared across slides: media reused on many slides (theme background, logos)
  // then resolves to one blob URL, which is inlined to one data URL exactly once.
  const mediaUrlCache = new Map<string, string>();
  const dataUrlCache = new Map<string, string>();
  // Document chunks appended incrementally; never joined into one string.
  const parts: string[] = [buildDocumentOpen({ title, slideIndexes })];
  const textPages: Array<{ index: number; text: string }> = [];
  let serialized = 0;
  const { host, release } = createHiddenHost(document);

  try {
    for (const slideIndex of slideIndexes) {
      if (options.signal?.aborted) {
        throw new HtmlExportError('USER_CANCELLED', 'HTML export aborted');
      }
      const fragment = await renderSlideFragment(
        presentation,
        slideIndex,
        host,
        warnings,
        mediaUrlCache,
      );
      try {
        if (inlineMedia) {
          await inlineBlobMedia(fragment.handle.element, warnings, dataUrlCache);
        }
        snapshotCanvases(fragment.handle.element, warnings);
        if (options.plainText) {
          textPages.push({
            index: slideIndex,
            text: extractSlideText(fragment.handle.element),
          });
        }
        // Capture markup only after transforms (media inlining, canvas snapshots).
        // `rootStyle` keeps the slide's own background on the exported section,
        // and `formatSlideHtml` indents the DOM tree for human readers.
        parts.push(
          buildSlideSection(
            {
              index: slideIndex,
              html: formatSlideHtml(fragment.handle.element),
              rootStyle: fragment.handle.element.style.cssText,
            },
            presentation.width,
            presentation.height,
          ),
        );
        serialized += 1;
      } catch (err) {
        throw new HtmlExportError(
          'SERIALIZE_FAILED',
          `Failed to serialize slide ${slideIndex + 1}: ${
            err instanceof Error ? err.message : String(err)
          }`,
          err,
        );
      } finally {
        fragment.handle.dispose();
        fragment.handle.element.remove();
      }
      options.onProgress?.(serialized, slideIndexes.length);
    }
  } finally {
    release();
    // renderSlide leaves shared-cache URLs alive on dispose, so release them here.
    for (const url of mediaUrlCache.values()) {
      URL.revokeObjectURL(url);
    }
    mediaUrlCache.clear();
    dataUrlCache.clear();
  }

  parts.push(DOCUMENT_CLOSE);

  let blob: Blob;
  try {
    // Chunked: the browser concatenates while encoding, so the document never
    // exists as a single JS string (which would hit V8's ~536.8M char cap).
    blob = new Blob(parts, { type: 'text/html;charset=utf-8' });
  } catch (err) {
    throw new HtmlExportError('BLOB_FAILED', 'Failed to create HTML blob', err);
  }

  const timestamp = new Date();
  const fileName = buildHtmlFileName(
    options.fileName,
    timestamp,
    `${title}|${serialized}|${presentation.width}x${presentation.height}`,
  );

  const textBlob = options.plainText ? buildPlainTextBlob(textPages, title) : undefined;
  const textFileName = textBlob
    ? `${fileName.slice(0, -HTML_EXTENSION.length)}.txt`
    : undefined;

  return {
    fileName,
    blob,
    slideCount: serialized,
    bytes: blob.size,
    warnings,
    textBlob,
    textFileName,
  };
}

// ---------------------------------------------------------------------------
// Save to file system
// ---------------------------------------------------------------------------

/** Map DOM exception names from the save flow to typed export errors. */
function mapSaveError(err: unknown): HtmlExportError {
  const name = err instanceof DOMException ? err.name : undefined;
  switch (name) {
    case 'NotAllowedError':
      return new HtmlExportError(
        'PERMISSION_DENIED',
        'Saving the HTML file was denied: insufficient permission (user dismissed the save prompt)',
        err,
      );
    case 'AbortError':
      return new HtmlExportError('USER_CANCELLED', 'Saving the HTML file was cancelled', err);
    case 'NoModificationAllowedError':
    case 'QuotaExceededError':
      return new HtmlExportError(
        'WRITE_FAILED',
        'Failed to write the HTML file: file is locked or storage quota exceeded',
        err,
      );
    default:
      return new HtmlExportError(
        'WRITE_FAILED',
        `Failed to write the HTML file: ${err instanceof Error ? err.message : String(err)}`,
        err,
      );
  }
}

interface WritableStreamLike {
  write(data: Blob): Promise<void>;
  close(): Promise<void>;
  abort?(reason?: unknown): Promise<void>;
}

interface SaveFilePickerHandleLike {
  createWritable(): Promise<WritableStreamLike>;
}

interface ShowSaveFilePickerLike {
  (options?: {
    suggestedName?: string;
    types?: Array<{ description?: string; accept: Record<string, string[]> }>;
  }): Promise<SaveFilePickerHandleLike>;
}

/**
 * Save a blob to the file system as `fileName`.
 *
 * Uses the File System Access API when available (real write errors such as
 * permission denial, cancellation, quota or IO failures are surfaced as typed
 * `HtmlExportError`s) and falls back to a download anchor otherwise. The
 * anchor fallback cannot observe actual write results — browsers report them
 * via their own download UI.
 */
export async function saveHtmlFile(blob: Blob, fileName: string): Promise<void> {
  if (typeof document === 'undefined') {
    throw new HtmlExportError('DOWNLOAD_FAILED', 'Saving files requires a browser/DOM environment');
  }

  const picker = (globalThis as { showSaveFilePicker?: ShowSaveFilePickerLike }).showSaveFilePicker;
  if (typeof picker === 'function') {
    let writable: WritableStreamLike | undefined;
    try {
      const handle = await picker.call(globalThis, {
        suggestedName: fileName,
        types: [{ description: 'HTML document', accept: { 'text/html': [HTML_EXTENSION] } }],
      });
      writable = await handle.createWritable();
      await writable.write(blob);
      await writable.close();
      writable = undefined;
    } catch (err) {
      if (writable?.abort) {
        try {
          await writable.abort(err);
        } catch {
          // best-effort cleanup
        }
      }
      throw mapSaveError(err);
    }
    return;
  }

  // Fallback: anchor download.
  try {
    if (!(blob instanceof Blob) || blob.size === 0) {
      throw new Error('Empty or invalid blob');
    }
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = fileName;
    anchor.rel = 'noopener';
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    // Revoke later so slower browsers can still start the download.
    globalThis.setTimeout(() => URL.revokeObjectURL(url), 10_000);
  } catch (err) {
    throw new HtmlExportError(
      'DOWNLOAD_FAILED',
      `Failed to start the HTML download: ${err instanceof Error ? err.message : String(err)}`,
      err,
    );
  }
}

/**
 * Save a blob as a plain-text file via an anchor download. Deliberately
 * picker-free: the text export always accompanies an HTML export, and a second
 * native save dialog per export would be hostile UX.
 */
export async function saveTextFile(blob: Blob, fileName: string): Promise<void> {
  if (typeof document === 'undefined') {
    throw new HtmlExportError('DOWNLOAD_FAILED', 'Saving files requires a browser/DOM environment');
  }
  try {
    if (!(blob instanceof Blob) || blob.size === 0) {
      throw new Error('Empty or invalid blob');
    }
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = fileName;
    anchor.rel = 'noopener';
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    // Revoke later so slower browsers can still start the download.
    globalThis.setTimeout(() => URL.revokeObjectURL(url), 10_000);
  } catch (err) {
    throw new HtmlExportError(
      'DOWNLOAD_FAILED',
      `Failed to start the text download: ${err instanceof Error ? err.message : String(err)}`,
      err,
    );
  }
}

/**
 * Full flow: render → build standalone HTML → save to the file system.
 * When the `plainText` option was requested, the `.txt` companion is saved
 * right after the HTML file. A `USER_CANCELLED` error code means the user
 * dismissed the save dialog — safe for callers to ignore.
 */
export async function exportAndSavePresentationToHtml(
  presentation: PresentationData | null | undefined,
  options: HtmlExportOptions = {},
): Promise<HtmlExportResult> {
  const result = await exportPresentationToHtml(presentation, options);
  if (options.save) {
    await options.save(result.blob, result.fileName, 'html');
  } else {
    await saveHtmlFile(result.blob, result.fileName);
  }
  if (result.textBlob && result.textFileName) {
    if (options.save) {
      await options.save(result.textBlob, result.textFileName, 'text');
    } else {
      await saveTextFile(result.textBlob, result.textFileName);
    }
  }
  return result;
}
