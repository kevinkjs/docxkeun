// @vitest-environment happy-dom
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocxEditor } from '../src/api/index.js';
import { BUNDLED_FAMILIES, BUNDLED_FONTS, FontRegistry } from '../src/fonts/index.js';
import type { LayoutCache, TextItem } from '../src/layout/index.js';
import { DocxViewer } from '../src/render/viewer.js';
import { buildDocx, p } from './helpers/docx.js';
import { allInlines, inlineSources } from './helpers/inlines.js';

// The bundled fonts, read by path (happy-dom's URL is not one node:fs takes).
const FONTS_DIR = join(dirname(fileURLToPath(import.meta.url)), '../packages/fonts');
function registry(): FontRegistry {
  const r = new FontRegistry();
  for (const f of BUNDLED_FONTS) r.add(new Uint8Array(readFileSync(join(FONTS_DIR, f.file))), { family: f.family, bold: f.bold, italic: f.italic });
  r.fallbacks = [...BUNDLED_FAMILIES];
  return r;
}
const fonts = registry();

const lorem = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.';
const body = Array.from({ length: 80 }, (_, i) => p(`Paragraph ${i + 1} ${lorem} ${lorem}`)).join('');

// happy-dom's IntersectionObserver never reports: the tests say which pages are near the screen.
let observed: IntersectionObserverCallback | undefined;

beforeEach(() => {
  // happy-dom has no FontFace: the registry's metrics are all layout needs.
  vi.stubGlobal('FontFace', class {
    load() {
      return Promise.resolve(this);
    }
  });
  if (!(document as { fonts?: unknown }).fonts) Object.defineProperty(document, 'fonts', { value: { add() {} }, configurable: true });
  vi.stubGlobal('IntersectionObserver', class {
    constructor(callback: IntersectionObserverCallback) {
      observed = callback;
    }
    observe() {}
    unobserve() {}
    disconnect() {}
  });
});

afterEach(() => {
  document.body.replaceChildren();
  vi.unstubAllGlobals();
  observed = undefined;
});

/** Report pages coming near the screen (on) or leaving it. */
function near(viewer: DocxViewer, pages: number[], on: boolean): void {
  observed!(pages.map((i) => ({ target: viewer.pageElement(i)!.parentElement!, isIntersecting: on }) as unknown as IntersectionObserverEntry), {} as IntersectionObserver);
}

/** A viewer showing 80 long paragraphs (five pages or more), with no page drawn yet. */
async function viewerWithPages(options: { editable?: boolean } = {}): Promise<DocxViewer> {
  const container = document.createElement('div');
  document.body.appendChild(container);
  const viewer = new DocxViewer(container, { fonts, editable: options.editable });
  await viewer.load(await buildDocx({ body }));
  expect(viewer.layout!.pages.length).toBeGreaterThanOrEqual(5);
  return viewer;
}

const sorted = (pages: number[]) => [...pages].sort((a, b) => a - b);

/** Four pages drawn, pages 2 and 3 then far from the screen, and a change drawn. */
async function changedWithFarPages(): Promise<DocxViewer> {
  const viewer = await viewerWithPages();
  near(viewer, [0, 1, 2, 3], true);
  expect(sorted(viewer.mountedPages)).toEqual([0, 1, 2, 3]);
  near(viewer, [2, 3], false);
  const pages = viewer.layout!.pages.length;
  const editor = new DocxEditor(viewer.document!);
  editor.insertText(editor.find('Paragraph 1 ')[0]!.end, 'CHANGED ');
  viewer.relayout();
  // Same page sizes: the viewer redraws in place.
  expect(viewer.layout!.pages.length).toBe(pages);
  return viewer;
}

describe('drawing pages near the screen', () => {
  it('redraws the pages near the screen and empties the others when a change is drawn', async () => {
    const viewer = await changedWithFarPages();
    expect(sorted(viewer.mountedPages)).toEqual([0, 1]);
    expect(viewer.pageElement(2)!.childElementCount).toBe(0);
    expect(viewer.pageElement(3)!.childElementCount).toBe(0);
    expect(viewer.pageElement(0)!.textContent).toContain('CHANGED');
  });

  it('draws an emptied page from the current layout when it comes near again', async () => {
    const viewer = await changedWithFarPages();
    near(viewer, [3], true);
    expect(viewer.mountedPages).toContain(3);
    const first = viewer.layout!.pages[3]!.items.find((i): i is TextItem => i.type === 'text')!;
    expect(viewer.pageElement(3)!.textContent).toContain(first.text);
  });

  it('takes the editing layer off an emptied page and puts it back with the page', async () => {
    const viewer = await viewerWithPages({ editable: true });
    near(viewer, [0, 1, 2, 3], true);
    near(viewer, [3], false);
    viewer.relayout();
    expect(viewer.pageElement(3)!.querySelector('.docxkeun-edit-layer')).toBeNull();
    near(viewer, [3], true);
    expect(viewer.pageElement(3)!.querySelectorAll('.docxkeun-edit-layer')).toHaveLength(1);
    const layers = (viewer.editing as unknown as { layers: Map<number, HTMLElement> }).layers;
    expect(layers.get(3)!.isConnected).toBe(true);
  });
});

describe('loading again', () => {
  it('reuses the layout of a reloaded copy, pointing at the new document', async () => {
    const viewer = await viewerWithPages();
    await viewer.load(await buildDocx({ body }));
    const cache = (viewer as unknown as { layoutCache: LayoutCache }).layoutCache;
    expect(cache.misses).toBe(0);
    expect(cache.hits).toBeGreaterThan(0);
    const mine = allInlines(viewer.document!);
    const sources = inlineSources(viewer.layout!);
    expect(sources.length).toBeGreaterThan(0);
    for (const s of sources) expect(mine.has(s)).toBe(true);
  });

  it('starts a new font provider when the registry has gained faces', async () => {
    // Its own registry: the shared one must not change.
    const own = registry();
    const container = document.createElement('div');
    document.body.appendChild(container);
    const viewer = new DocxViewer(container, { fonts: own });
    const bytes = await buildDocx({ body: p('One paragraph.') });
    await viewer.load(bytes);
    const before = (viewer as unknown as { fonts: unknown }).fonts;
    await viewer.load(bytes);
    expect((viewer as unknown as { fonts: unknown }).fonts).toBe(before);
    const carlito = BUNDLED_FONTS.find((f) => f.family === 'Carlito')!;
    own.add(new Uint8Array(readFileSync(join(FONTS_DIR, carlito.file))), { family: 'Extra' });
    await viewer.load(bytes);
    expect((viewer as unknown as { fonts: unknown }).fonts).not.toBe(before);
  });

  it('starts a new font provider when a face was replaced, an alias set or the fallbacks changed', async () => {
    const own = registry();
    const container = document.createElement('div');
    document.body.appendChild(container);
    const viewer = new DocxViewer(container, { fonts: own });
    const bytes = await buildDocx({ body: p('One paragraph.') });
    const provider = () => (viewer as unknown as { fonts: unknown }).fonts;
    await viewer.load(bytes);
    let before = provider();
    // The same family and style again replaces the face: as many faces as before.
    const caladea = BUNDLED_FONTS.find((f) => f.family === 'Caladea' && !f.bold && !f.italic)!;
    own.add(new Uint8Array(readFileSync(join(FONTS_DIR, caladea.file))), { family: 'Carlito' });
    await viewer.load(bytes);
    expect(provider()).not.toBe(before);
    before = provider();
    own.alias('Some Font', 'Carlito');
    await viewer.load(bytes);
    expect(provider()).not.toBe(before);
    before = provider();
    own.fallbacks = [...own.fallbacks].reverse();
    await viewer.load(bytes);
    expect(provider()).not.toBe(before);
  });

  it('measures with a new canvas each load when there is no font registry (web fonts may have loaded since)', async () => {
    // happy-dom has no 2D canvas: one that measures every character 10 px wide.
    const context = { font: '', measureText: (t: string) => ({ width: [...t].length * 10 }) };
    vi.stubGlobal('OffscreenCanvas', class {
      getContext() {
        return context;
      }
    });
    const container = document.createElement('div');
    document.body.appendChild(container);
    const viewer = new DocxViewer(container);
    const bytes = await buildDocx({ body: p('One paragraph.') });
    await viewer.load(bytes);
    const before = (viewer as unknown as { fonts: unknown }).fonts;
    await viewer.load(bytes);
    expect((viewer as unknown as { fonts: unknown }).fonts).not.toBe(before);
  });
});
