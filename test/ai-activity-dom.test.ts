// @vitest-environment happy-dom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocxEditor, paragraphsOf, paragraphText } from '../src/api/index.js';
import type { Page } from '../src/layout/index.js';
import { DocxDocument } from '../src/model/index.js';
import { findAll, textContent } from '../src/xml/index.js';
import { ACTIVITY_STYLES, AiActivity, DEFAULT_STAGES, type ActivityOptions, type ActivityStages, type ActivityStyle } from '../src/render/activity.js';
import type { DocxViewer } from '../src/render/viewer.js';
import { buildDocx, p } from './helpers/docx.js';
import { EMU, inline, textBoxRun, textBoxShape } from './helpers/drawings.js';

/** Just what AiActivity touches when no document is loaded. */
function host(): { viewer: DocxViewer; root: HTMLDivElement } {
  const root = document.createElement('div');
  root.className = 'docxkeun-viewer';
  document.body.appendChild(root);
  const viewer = { root, scale: 1, document: undefined, on: () => () => {} } as unknown as DocxViewer;
  return { viewer, root };
}

const label = (root: HTMLElement) => root.querySelector('.docxkeun-ai-caret span')!.textContent;
const prop = (root: HTMLElement, name: string) => root.style.getPropertyValue(name);

afterEach(() => document.body.replaceChildren());

describe('AI activity: name and colours', () => {
  it('names the caret from the option and renames it at run time', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer, { name: 'Ada' });
    activity.idle();
    expect(label(root)).toBe('Ada');
    activity.name = 'Helper';
    expect(activity.name).toBe('Helper');
    expect(label(root)).toBe('Helper');
  });

  it('defaults to Claude and the purple-to-orange colours', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer);
    expect(activity.name).toBe('Claude');
    expect(activity.color).toBeUndefined();
    expect(prop(root, '--docxkeun-ai-color-1')).toBe('');
  });

  it('takes one colour for both ends, or two for a gradient', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer, { color: '#0b57d0' });
    expect(prop(root, '--docxkeun-ai-color-1')).toBe('#0b57d0');
    expect(prop(root, '--docxkeun-ai-color-2')).toBe('#0b57d0');
    activity.color = ['#0b57d0', '#34a853'];
    expect(activity.color).toEqual(['#0b57d0', '#34a853']);
    expect(prop(root, '--docxkeun-ai-color-1')).toBe('#0b57d0');
    expect(prop(root, '--docxkeun-ai-color-2')).toBe('#34a853');
  });

  it('goes back to the defaults with undefined', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer, { color: ['#ffeb3b', '#fff59d'] });
    activity.color = undefined;
    expect(activity.color).toBeUndefined();
    for (const name of ['--docxkeun-ai-color-1', '--docxkeun-ai-color-2', '--docxkeun-ai-text']) expect(prop(root, name)).toBe('');
  });

  it('keeps the label readable: dark text on light colours, white on dark ones', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer, { color: ['#ffeb3b', '#fff59d'] });
    expect(prop(root, '--docxkeun-ai-text')).toBe('#1f1f1f');
    activity.color = '#1a237e';
    expect(prop(root, '--docxkeun-ai-text')).toBe('');
    // The default purple-to-orange keeps its white label.
    activity.color = ['#7c5cff', '#d97757'];
    expect(prop(root, '--docxkeun-ai-text')).toBe('');
  });

  it('refuses something that is not a colour and keeps the previous one', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer, { color: '#0b57d0' });
    expect(() => (activity.color = '')).toThrow(TypeError);
    expect(() => (activity.color = ['#0b57d0', ' '])).toThrow(TypeError);
    if (typeof CSS !== 'undefined' && typeof CSS.supports === 'function' && !CSS.supports('color', 'banana')) {
      expect(() => (activity.color = 'banana')).toThrow(/not a CSS colour/);
    }
    expect(activity.color).toBe('#0b57d0');
    expect(prop(root, '--docxkeun-ai-color-1')).toBe('#0b57d0');
  });

  it('sets the name as text, never as markup', () => {
    const { viewer, root } = host();
    const activity = new AiActivity(viewer);
    activity.name = '<img src=x onerror=alert(1)>';
    expect(root.querySelector('.docxkeun-ai-caret img')).toBeNull();
    expect(label(root)).toBe('<img src=x onerror=alert(1)>');
  });
});

/**
 * A real document with a hand-made layout (the font files can't be read here): one line per
 * paragraph, 10 points apart, and a text item per line so word-level marks have positions.
 */
/**
 * A real document with a hand-made layout: one 14-point line per paragraph, 20 points apart, `perPage`
 * paragraphs to a page (all on one by default). Pages sit 800 px apart in the view; `view()` sets
 * where the view is scrolled to and how tall it is.
 */
async function laidOut(texts: string[], setup?: (editor: DocxEditor) => Promise<void>, body = texts.map((t) => p(t)).join(''), options: { perPage?: number } = {}) {
  const doc = await DocxDocument.open(await buildDocx({ body }));
  if (setup) await setup(new DocxEditor(doc));
  const root = document.createElement('div');
  root.className = 'docxkeun-viewer';
  document.body.appendChild(root);
  const pageEls: HTMLElement[] = [];
  const pageEl = (k: number) => {
    while (pageEls.length <= k) {
      const el = document.createElement('div');
      const at = pageEls.length * 800;
      Object.defineProperties(el, { offsetTop: { get: () => at, configurable: true }, offsetLeft: { get: () => 0, configurable: true }, offsetHeight: { get: () => 792 }, offsetWidth: { get: () => 612 } });
      root.appendChild(el);
      pageEls.push(el);
    }
    return pageEls[k]!;
  };
  const scrolled = { top: 0, height: 0 };
  Object.defineProperties(root, {
    scrollTop: { get: () => scrolled.top, set: (v: number) => (scrolled.top = v), configurable: true },
    clientHeight: { get: () => scrolled.height, configurable: true },
  });
  const view = (top: number, height = 600) => {
    scrolled.top = top;
    scrolled.height = height;
  };
  const perPage = options.perPage ?? Infinity;
  const layout = { pages: [] as Page[] };
  /** Lay the document out again, its lines `dy` points lower; `changed()` then tells the activity. */
  const relayout = (dy = 0) => {
    const paras = paragraphsOf(doc.body().blocks);
    const pages: Array<Page & { lines: unknown[]; items: unknown[] }> = [];
    const pageFor = (k: number) => {
      while (pages.length <= k) pages.push({ index: pages.length, width: 612, height: 792, content: { x: 72, y: 72, w: 468, h: 648 }, lines: [], items: [] } as unknown as Page & { lines: unknown[]; items: unknown[] });
      pageEl(k);
      return pages[k]!;
    };
    pageFor(0);
    paras.forEach((para, n) => {
      const page = pageFor(Math.floor(n / perPage));
      const i = perPage === Infinity ? n : n % perPage;
      const y = 72 + dy + i * 20;
      page.lines.push({ paragraph: para.el, x: 72, y, w: 400, h: 14 });
      for (const seg of paragraphText(para).segments) {
        const chars = [...seg.node.children.map((c) => ('value' in c ? c.value : '')).join('')];
        page.items.push({
          type: 'text',
          y: y + 11,
          size: 11,
          font: { ascent: 0.9, descent: 0.25 },
          chars,
          xs: chars.map((_, k) => 72 + (seg.start + k) * 6),
          widths: chars.map(() => 6),
          source: { inline: { node: seg.node }, offsets: chars.map((_, k) => k) },
        });
      }
    });
    layout.pages = pages;
  };
  relayout();
  const viewer = {
    root,
    scale: 1,
    get document() {
      return doc;
    },
    get layout() {
      return layout;
    },
    pageElement: (i: number) => (i < layout.pages.length ? pageEls[i] : undefined),
    on: (name: string, fn: () => void) => {
      if (name === 'layout') listeners.push(fn);
      return () => {};
    },
  } as unknown as DocxViewer;
  const listeners: Array<() => void> = [];
  const changed = () => listeners.forEach((fn) => fn());
  return { doc, root, viewer, relayout, view, changed };
}

/** The pages (from 0) the new text inks in on, in the order it does. */
function inkPages(root: HTMLElement): number[] {
  const inks = [...root.querySelectorAll<HTMLElement>('.docxkeun-ai-ink')].map((el) => ({ page: Math.floor(parseFloat(el.style.top) / 800), t: parseFloat(el.style.getPropertyValue('--t')) }));
  const order: number[] = [];
  for (const { page } of inks.sort((a, b) => a.t - b.t)) if (order[order.length - 1] !== page) order.push(page);
  return order;
}

const SIX = ['Alpha one.', 'Alpha two.', 'Beta one.', 'Beta two.', 'Gamma one.', 'Gamma two.'];
const pointers = (root: HTMLElement) => [...root.querySelectorAll<HTMLElement>('.docxkeun-ai-pointer')];

const CLASSES: Record<ActivityStyle, string> = {
  highlight: 'docxkeun-ai-shimmer',
  words: 'docxkeun-ai-words',
  underline: 'docxkeun-ai-underline',
  edge: 'docxkeun-ai-edge',
  spotlight: 'docxkeun-ai-spot',
  quiet: 'docxkeun-ai-pulse',
  sparkles: 'docxkeun-ai-sparkle',
};
const count = (root: HTMLElement, cls: string) => root.querySelectorAll(`.${cls}`).length;

/** The text items (by index on the page) a paint layer colours. */
function painted(root: HTMLElement, layer: 'work' | 'marks' | 'flash'): number[] {
  const css = root.querySelector(`style[data-docxkeun-ai-paint="${layer}"]`)!.textContent ?? '';
  return [...css.matchAll(/data-i="(\d+)"/g)].map((m) => Number(m[1]));
}

/** Where a gradient's stops in the AI's colours start and end, in page points. */
function colouredSpan(gradient: Element): [number, number] {
  const x1 = Number(gradient.getAttribute('x1'));
  const x2 = Number(gradient.getAttribute('x2'));
  const at = [...gradient.querySelectorAll('stop')].filter((s) => s.getAttribute('style')?.includes('--dk-ai')).map((s) => x1 + Number(s.getAttribute('offset')) * (x2 - x1));
  return [Math.min(...at), Math.max(...at)];
}

describe('AI activity: stages', () => {
  it('has every stage on but finishing, all writes at once, top to bottom, scrolling', () => {
    const activity = new AiActivity(host().viewer);
    const expected: ActivityStages = { start: true, read: true, write: true, writeAtOnce: 'all', writeOrder: 'top', writeGo: 'scroll', writeMaxLag: 10, finish: false, finishGo: 'scroll' };
    expect(DEFAULT_STAGES).toEqual(expected);
    expect(activity.stages).toEqual(expected);
  });

  it('takes stages as an option and changes them at run time, keeping the rest', () => {
    const activity = new AiActivity(host().viewer, { stages: { writeAtOnce: 2, writeGo: 'blink' } });
    expect(activity.stages.writeAtOnce).toBe(2);
    expect(activity.stages.writeGo).toBe('blink');
    expect(activity.stages.read).toBe(true);
    activity.stages = { finish: true };
    expect(activity.stages.finish).toBe(true);
    expect(activity.stages.writeAtOnce).toBe(2);
    const copy = activity.stages;
    copy.read = false;
    expect(activity.stages.read).toBe(true);
  });

  it('ignores stage values it does not know', () => {
    const activity = new AiActivity(host().viewer, { stages: { writeAtOnce: 3 } });
    activity.stages = { writeAtOnce: 0, writeOrder: 'random', writeGo: 'jump', writeMaxLag: -1, read: 'yes', finishGo: 1 } as never;
    expect(activity.stages).toEqual({ ...DEFAULT_STAGES, writeAtOnce: 3 });
    activity.stages = { writeAtOnce: 1.5 } as never;
    expect(activity.stages.writeAtOnce).toBe(3);
    activity.stages = { writeAtOnce: 'all', writeMaxLag: 4 };
    expect(activity.stages.writeAtOnce).toBe('all');
    expect(activity.stages.writeMaxLag).toBe(4);
  });

  it('leaves out the scan line when start is off, keeping the caret', async () => {
    const on = await laidOut(['One.', 'Two.']);
    new AiActivity(on.viewer).work([], { mode: 'read' });
    expect(count(on.root, 'docxkeun-ai-scan')).toBe(1);
    const off = await laidOut(['One.', 'Two.']);
    new AiActivity(off.viewer, { stages: { start: false } }).work([], { mode: 'read' });
    expect(count(off.root, 'docxkeun-ai-scan')).toBe(0);
    expect(label(off.root)).toBe('Claude is reading…');
  });

  it('leaves out the reading shimmer when reading is off, and does not scroll', async () => {
    const t = await laidOut(['One.', 'Two.', 'Three.']);
    const scrollTo = vi.fn();
    t.root.scrollTo = scrollTo as never;
    const activity = new AiActivity(t.viewer, { stages: { read: false } });
    activity.work([2], { mode: 'read' });
    expect(count(t.root, 'docxkeun-ai-shimmer')).toBe(0);
    expect(label(t.root)).toBe('Claude is reading…');
    expect(scrollTo).not.toHaveBeenCalled();
    activity.work([2]);
    expect(count(t.root, 'docxkeun-ai-shimmer')).toBeGreaterThan(0);
  });

  it('shows changes without the writing effects when writing is off, marks still on', async () => {
    const t = await laidOut(['First paragraph.', 'Second paragraph.', 'Third paragraph.']);
    const scrollTo = vi.fn();
    t.root.scrollTo = scrollTo as never;
    const activity = new AiActivity(t.viewer, { stages: { write: false } });
    activity.work([2]);
    expect(count(t.root, 'docxkeun-ai-shimmer')).toBe(0);
    expect(label(t.root)).toBe('Claude is editing…');
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Second', 'Middle');
    t.relayout();
    await activity.reveal(before);
    for (const cls of ['docxkeun-ai-ink', 'docxkeun-ai-glow', 'docxkeun-ai-pen', 'docxkeun-ai-ghost', 'docxkeun-ai-cut']) expect(count(t.root, cls), cls).toBe(0);
    expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(1);
    expect(scrollTo).not.toHaveBeenCalled();
  });
});

describe('AI activity: where writing goes', () => {
  it('writes the page in view first when asked, then the nearest pages', async () => {
    for (const [writeOrder, expected] of [['page', [1, 2, 0]], ['top', [0, 1, 2]]] as const) {
      const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
      t.view(800);
      const activity = new AiActivity(t.viewer, { stages: { writeOrder } });
      const before = activity.snapshot();
      new DocxEditor(t.doc).replaceAll(/ one\./g, ' changed.');
      t.relayout();
      await activity.reveal(before, { scroll: false });
      expect(inkPages(t.root), writeOrder).toEqual(expected);
    }
  });

  it('points at a change out of view instead of scrolling, and goes there on click', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(0);
    const scrollTo = vi.fn();
    t.root.scrollTo = scrollTo as never;
    const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
    activity.work([5]);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ Claude is writing · page 3']);
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Gamma one', 'Gamma changed');
    t.relayout();
    await activity.reveal(before);
    expect(scrollTo).not.toHaveBeenCalled();
    const [pointer, ...more] = pointers(t.root);
    expect(more).toEqual([]);
    expect(pointer!.textContent).toBe('↓ Claude is writing · page 3');
    pointer!.click();
    expect(scrollTo).toHaveBeenCalledTimes(1);
    expect(pointers(t.root)).toEqual([]);
  });

  it('points up at a change above the view', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(1600);
    const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Alpha one', 'Alpha changed');
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↑ Claude is writing · page 1']);
  });

  it('shows no pointer for a change in view, and hides it once the change is scrolled to', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(0);
    t.root.scrollTo = vi.fn() as never;
    const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
    let before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Alpha one', 'Alpha changed');
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root)).toEqual([]);
    before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Gamma one', 'Gamma changed');
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root).length).toBe(1);
    t.view(1600);
    t.root.dispatchEvent(new Event('scroll'));
    expect(pointers(t.root)).toEqual([]);
  });

  it('takes the pointer away when a jump goes past its change', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(0);
    const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Gamma one', 'Gamma changed');
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ Claude is writing · page 3']);
    // An outline click, say: the change is now above the view, so a pointer down is wrong.
    t.view(2400);
    t.root.dispatchEvent(new Event('scroll'));
    expect(pointers(t.root)).toEqual([]);
  });

  it('takes the writing pointer away when the writing ends, or the effects are switched off', async () => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
    try {
      const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
      t.view(0);
      const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
      activity.work([5]);
      expect(pointers(t.root).length).toBe(1);
      activity.idle();
      vi.advanceTimersByTime(5000);
      expect(pointers(t.root)).toEqual([]);
      activity.work([5]);
      expect(pointers(t.root).length).toBe(1);
      activity.enabled = false;
      expect(pointers(t.root)).toEqual([]);
    } finally {
      vi.useRealTimers();
    }
  });

  it('drops the pointer when a later change deletes its paragraph', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(0);
    const activity = new AiActivity(t.viewer, { stages: { writeGo: 'blink' } });
    let before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Gamma one', 'Gamma changed');
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root).length).toBe(1);
    before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    editor.deleteParagraph(paragraphsOf(t.doc.body().blocks)[4]!.el);
    t.relayout();
    await activity.reveal(before);
    expect(pointers(t.root)).toEqual([]);
  });
});

describe('AI activity: writing at reading pace', () => {
  beforeEach(() => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] });
    vi.stubGlobal('requestAnimationFrame', (fn: FrameRequestCallback) => {
      queueMicrotask(() => fn(0));
      return 0;
    });
  });
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });

  /** The paragraphs (from 1, on a one-page layout) the elements of a class sit on, each once. */
  const on = (root: HTMLElement, cls: string) => [...new Set([...root.querySelectorAll<HTMLElement>(`.${cls}`)].map((el) => Math.floor((parseFloat(el.style.top) - 67) / 20) + 1))].sort((a, b) => a - b);
  /** How long the ink takes on paragraph `n` (ms). */
  const inkTime = (root: HTMLElement, n: number) =>
    [...root.querySelectorAll<HTMLElement>('.docxkeun-ai-ink')].filter((el) => Math.floor((parseFloat(el.style.top) - 67) / 20) + 1 === n).reduce((sum, el) => sum + parseFloat(el.style.getPropertyValue('--d')), 0);
  const flush = async () => {
    for (let i = 0; i < 5; i++) await Promise.resolve();
  };
  /** Paragraphs 1 and 3 get 20 and 40 new characters: 0.5 s and 1 s at reading pace. */
  async function twoChanges(stages: Partial<ActivityStages> = { writeAtOnce: 1 }, options: ActivityOptions = {}) {
    const t = await laidOut(['First aaa.', 'Middle.', 'Third ccc.']);
    t.root.scrollTo = vi.fn() as never;
    const activity = new AiActivity(t.viewer, { ...options, stages });
    const before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    editor.replaceAll('aaa', 'b'.repeat(20));
    editor.replaceAll('ccc', 'd'.repeat(40));
    t.relayout();
    const reveal = activity.reveal(before);
    await flush();
    await reveal;
    return { ...t, activity, editor };
  }
  async function reveal(t: Awaited<ReturnType<typeof twoChanges>>, edit: () => void) {
    const before = t.activity.snapshot();
    edit();
    t.relayout();
    const done = t.activity.reveal(before);
    await flush();
    await done;
  }

  it('writes changed paragraphs one at a time at reading pace', async () => {
    const t = await twoChanges();
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([1]);
    expect(inkTime(t.root, 1)).toBeCloseTo(500);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([3]);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([]);
    vi.advanceTimersByTime(500);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1]);
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([3]);
    expect(inkTime(t.root, 3)).toBeCloseTo(1000);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([]);
    vi.advanceTimersByTime(1000);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 3]);
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([]);
  });

  it('lets the writes lead the view while they are still to show', async () => {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(0);
    const scrollTo = vi.fn();
    t.root.scrollTo = scrollTo as never;
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1 } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Alpha one.', `Alpha one ${'x'.repeat(80)}.`);
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    // The AI moves on to page 3 while paragraph 1 is still being written: the view stays with the writing.
    activity.work([5]);
    expect(scrollTo).not.toHaveBeenCalled();
    vi.advanceTimersByTime(3000);
    activity.work([5]);
    expect(scrollTo).toHaveBeenCalledTimes(1);
  });

  it('leaves the other waiting covers and the earlier marks as they are when a write ends', async () => {
    const t = await laidOut(['P aaa.', 'Q bbb.', 'R ccc.']);
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1 } });
    const before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    for (const [from, to] of [['aaa', 'x'], ['bbb', 'y'], ['ccc', 'z']] as const) editor.replaceAll(from, to.repeat(20));
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    const els = (cls: string, n: number) => [...t.root.querySelectorAll<HTMLElement>(`.${cls}`)].filter((el) => Math.floor((parseFloat(el.style.top) - 67) / 20) + 1 === n);
    const waiting = els('docxkeun-ai-queued', 3);
    expect(waiting.length).toBeGreaterThan(0);
    vi.advanceTimersByTime(500);
    // Paragraph 1 is done, 2 is being written: 3's cover keeps its shimmer going.
    expect(waiting.every((el) => el.isConnected)).toBe(true);
    const mark = els('docxkeun-ai-mark-tint', 1);
    expect(mark.length).toBeGreaterThan(0);
    vi.advanceTimersByTime(500);
    // And 1's mark keeps fading in, rather than being drawn again.
    expect(mark.every((el) => el.isConnected)).toBe(true);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 2]);
  });

  it('lets the caret fade when a new request clears the writes still to show', async () => {
    const t = await twoChanges();
    const caret = t.root.querySelector<HTMLElement>('.docxkeun-ai-caret')!;
    expect(caret.style.opacity).toBe('1');
    t.activity.clearMarks();
    vi.advanceTimersByTime(3000);
    expect(caret.style.opacity).toBe('0');
  });

  it('writes as many at once as chosen', async () => {
    const t = await laidOut(['P aaa.', 'Q bbb.', 'R ccc.']);
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 2 } });
    const before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    editor.replaceAll('aaa', 'x'.repeat(40));
    editor.replaceAll('bbb', 'y'.repeat(80));
    editor.replaceAll('ccc', 'z'.repeat(40));
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([1, 2]);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([3]);
    vi.advanceTimersByTime(1000);
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([2, 3]);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1]);
    vi.advanceTimersByTime(1000);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 2, 3]);
  });

  it('speeds up to stay within the lag limit', async () => {
    const t = await laidOut(Array.from({ length: 20 }, (_, i) => `Line ${i} xxx.`));
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1 } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll(/xxx/g, 'y'.repeat(200));
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    vi.advanceTimersByTime(9000);
    expect(count(t.root, 'docxkeun-ai-mark-tint')).toBeLessThan(20);
    vi.advanceTimersByTime(1000);
    expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(20);
  });

  it('takes 0.4 seconds for a formatting change', async () => {
    const t = await laidOut(['One.', 'Two.']);
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1 } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).formatParagraph(paragraphsOf(t.doc.body().blocks)[1]!.el, { align: 'center' });
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    vi.advanceTimersByTime(399);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([]);
    vi.advanceTimersByTime(1);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([2]);
  });

  it('keeps writes on their paragraphs when a paragraph is added above', async () => {
    const t = await twoChanges();
    vi.advanceTimersByTime(100);
    await reveal(t, () => t.editor.insertParagraph('start', 'New.'));
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([2]);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([1, 4]);
    vi.advanceTimersByTime(400);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([2]);
  });

  it('makes one write of a paragraph changed twice', async () => {
    const t = await twoChanges();
    vi.advanceTimersByTime(100);
    await reveal(t, () => t.editor.replaceAll('d'.repeat(40), 'e'.repeat(40)));
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([1]);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([3]);
    vi.advanceTimersByTime(400);
    expect(inkTime(t.root, 3)).toBeCloseTo(1000);
    vi.advanceTimersByTime(1000);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 3]);
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([]);
  });

  it('writes a paragraph again when it changes while being written', async () => {
    const t = await twoChanges();
    vi.advanceTimersByTime(100);
    await reveal(t, () => t.editor.replaceAll('b'.repeat(20), 'c'.repeat(40)));
    // Its first write stops; the paragraph waits its turn again, after the third (top to bottom: first).
    expect(on(t.root, 'docxkeun-ai-ink')).toEqual([1]);
    expect(inkTime(t.root, 1)).toBeCloseTo(1000);
    expect(on(t.root, 'docxkeun-ai-queued')).toEqual([3]);
  });

  it('redraws writes where their paragraphs moved after the layout changes', async () => {
    const t = await twoChanges();
    const tops = (cls: string) => [...t.root.querySelectorAll<HTMLElement>(`.${cls}`)].map((el) => parseFloat(el.style.top));
    const [queued] = tops('docxkeun-ai-queued');
    const [ink] = tops('docxkeun-ai-ink');
    vi.advanceTimersByTime(200);
    t.relayout(10);
    t.changed();
    await flush();
    expect(tops('docxkeun-ai-queued')).toEqual([queued! + 10]);
    expect(tops('docxkeun-ai-ink')).toEqual([ink! + 10]);
    // The ink carries on where it was: 200 ms in.
    expect(parseFloat(t.root.querySelector<HTMLElement>('.docxkeun-ai-ink')!.style.getPropertyValue('--t'))).toBeCloseTo(-200);
    vi.advanceTimersByTime(300);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1]);
  });

  it('clears waiting writes on clearMarks, Off and destroy, and fires nothing later', async () => {
    for (const act of ['clearMarks', 'off', 'destroy'] as const) {
      const t = await twoChanges();
      if (act === 'clearMarks') t.activity.clearMarks();
      if (act === 'off') t.activity.enabled = false;
      if (act === 'destroy') t.activity.destroy();
      expect(count(t.root, 'docxkeun-ai-ink'), act).toBe(0);
      expect(count(t.root, 'docxkeun-ai-queued'), act).toBe(0);
      vi.advanceTimersByTime(60_000);
      expect(count(t.root, 'docxkeun-ai-mark-tint'), act).toBe(0);
      expect(count(t.root, 'docxkeun-ai-ink'), act).toBe(0);
    }
  });

  it('shows everything at once without motion', async () => {
    const t = await twoChanges({ writeAtOnce: 1 }, { animate: false });
    expect(count(t.root, 'docxkeun-ai-queued')).toBe(0);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 3]);
  });

  it('shows the waiting writes at once when switched to all at once', async () => {
    const t = await twoChanges();
    t.activity.stages = { writeAtOnce: 'all' };
    expect(count(t.root, 'docxkeun-ai-queued')).toBe(0);
    expect(count(t.root, 'docxkeun-ai-ink')).toBe(0);
    expect(on(t.root, 'docxkeun-ai-mark-tint')).toEqual([1, 3]);
  });

  it('keeps the writing pointer while writes are still to come, even when the AI goes idle', async () => {
    const t = await laidOut(['Alpha aaa.', 'Alpha two.', 'Beta one.', 'Beta two.', 'Gamma ccc.', 'Gamma two.'], undefined, undefined, { perPage: 2 });
    t.view(0);
    const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1, writeGo: 'blink' } });
    const before = activity.snapshot();
    // One long write out of view: 200 characters, 5 seconds.
    new DocxEditor(t.doc).replaceAll('ccc', 'd'.repeat(200));
    t.relayout();
    const done = activity.reveal(before);
    await flush();
    await done;
    expect(pointers(t.root).length).toBe(1);
    vi.advanceTimersByTime(100);
    activity.idle();
    vi.advanceTimersByTime(4000);
    expect(pointers(t.root).length).toBe(1);
    vi.advanceTimersByTime(3500);
    expect(pointers(t.root)).toEqual([]);
  });

  it('follows each paragraph as it starts: scroll, or the pointer', async () => {
    for (const writeGo of ['scroll', 'blink'] as const) {
      const t = await laidOut(['Alpha aaa.', 'Alpha two.', 'Beta one.', 'Beta two.', 'Gamma ccc.', 'Gamma two.'], undefined, undefined, { perPage: 2 });
      t.view(0);
      const scrollTo = vi.fn();
      t.root.scrollTo = scrollTo as never;
      const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1, writeGo } });
      const before = activity.snapshot();
      const editor = new DocxEditor(t.doc);
      editor.replaceAll('aaa', 'b'.repeat(20));
      editor.replaceAll('ccc', 'd'.repeat(20));
      t.relayout();
      const done = activity.reveal(before);
      await flush();
      await done;
      expect(scrollTo, writeGo).not.toHaveBeenCalled();
      expect(pointers(t.root), writeGo).toEqual([]);
      vi.advanceTimersByTime(500);
      if (writeGo === 'scroll') expect(scrollTo).toHaveBeenCalledTimes(1);
      else expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ Claude is writing · page 3']);
    }
  });
});

describe('AI activity: finishing', () => {
  beforeEach(() => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] });
    vi.stubGlobal('requestAnimationFrame', (fn: FrameRequestCallback) => {
      queueMicrotask(() => fn(0));
      return 0;
    });
  });
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });
  const flush = async () => {
    for (let i = 0; i < 5; i++) await Promise.resolve();
  };
  /** The reply ends; the changes' ink has had time to finish. */
  const finish = (activity: AiActivity, options?: { scroll?: boolean }) => {
    activity.finish(options);
    vi.advanceTimersByTime(2500);
  };
  const pages = (root: HTMLElement, cls: string) => [...root.querySelectorAll<HTMLElement>(`.${cls}`)].map((el) => Math.floor(parseFloat(el.style.top) / 800));
  /** Six paragraphs, two to a page; the view on `page` (from 0); the paragraphs `paras` (from 1) changed. */
  async function changed(stages: Partial<ActivityStages>, page: number, paras: number[], options: ActivityOptions = {}) {
    const t = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    t.view(page * 800);
    const scrollTo = vi.fn();
    t.root.scrollTo = scrollTo as never;
    const activity = new AiActivity(t.viewer, { ...options, stages });
    const before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    for (const n of paras) editor.replaceAll(SIX[n - 1]!, SIX[n - 1]!.replace('.', ' changed.'));
    t.relayout();
    const shown = activity.reveal(before, { scroll: false });
    await flush();
    await shown;
    return { ...t, activity, scrollTo };
  }

  it("glows and counts only what changed since the last finish, not the earlier replies' changes", async () => {
    const t = await changed({ finish: true, finishGo: 'blink' }, 0, [3]);
    finish(t.activity);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ 1 change below']);
    // The next reply, with the marks of the first still there (the live preview keeps them).
    const before = t.activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Gamma one.', 'Gamma one changed.');
    t.relayout();
    const shown = t.activity.reveal(before, { scroll: false });
    await flush();
    await shown;
    finish(t.activity);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ 1 change below']);
    // Only the new change glows (paragraph 5, on page 3), not paragraph 3 from the first reply.
    expect(pages(t.root, 'docxkeun-ai-finish')).toEqual([2]);
  });

  it("takes the last finish's arrows away, even when this reply's changes are all in view", async () => {
    const t = await changed({ finish: true, finishGo: 'blink' }, 0, [5]);
    finish(t.activity);
    expect(pointers(t.root).map((el) => el.textContent)).toEqual(['↓ 1 change below']);
    // A change made in Word, say: no work() in between.
    const before = t.activity.snapshot();
    new DocxEditor(t.doc).replaceAll('Alpha two.', 'Alpha two changed.');
    t.relayout();
    const shown = t.activity.reveal(before, { scroll: false });
    await flush();
    await shown;
    finish(t.activity);
    expect(pointers(t.root)).toEqual([]);
  });

  it('does nothing at the end by default', async () => {
    const t = await changed({}, 2, [1, 3]);
    finish(t.activity);
    expect(count(t.root, 'docxkeun-ai-finish')).toBe(0);
    expect(t.scrollTo).not.toHaveBeenCalled();
  });

  it('glows everything changed and goes to the first change', async () => {
    const t = await changed({ finish: true }, 2, [1, 3]);
    finish(t.activity);
    expect(pages(t.root, 'docxkeun-ai-finish')).toEqual([0, 1]);
    expect(t.scrollTo).toHaveBeenCalledTimes(1);
    expect(t.scrollTo.mock.calls[0]![0].top).toBeLessThan(800);
    const still = await changed({ finish: true }, 2, [1, 3]);
    finish(still.activity, { scroll: false });
    expect(count(still.root, 'docxkeun-ai-finish')).toBe(2);
    expect(still.scrollTo).not.toHaveBeenCalled();
  });

  it('points both ways at the changes out of view, with counts', async () => {
    const t = await changed({ finish: true, finishGo: 'blink' }, 1, [1, 5, 6]);
    finish(t.activity);
    expect(t.scrollTo).not.toHaveBeenCalled();
    expect(pointers(t.root).map((el) => el.textContent).sort()).toEqual(['↑ 1 change above', '↓ 2 changes below']);
    t.activity.work([1]);
    expect(pointers(t.root)).toEqual([]);
  });

  it('takes the finishing pointers away when a new request starts', async () => {
    const t = await changed({ finish: true, finishGo: 'blink' }, 1, [1, 5]);
    finish(t.activity);
    expect(pointers(t.root).length).toBe(2);
    t.activity.clearMarks();
    expect(pointers(t.root)).toEqual([]);
  });

  it('waits for the last write before finishing', async () => {
    {
      const t = await laidOut(['First aaa.', 'Middle.', 'Third ccc.']);
      t.root.scrollTo = vi.fn() as never;
      const activity = new AiActivity(t.viewer, { stages: { writeAtOnce: 1, finish: true } });
      const before = activity.snapshot();
      const editor = new DocxEditor(t.doc);
      editor.replaceAll('aaa', 'b'.repeat(20));
      editor.replaceAll('ccc', 'd'.repeat(40));
      t.relayout();
      const done = activity.reveal(before);
      for (let i = 0; i < 5; i++) await Promise.resolve();
      await done;
      activity.finish();
      expect(count(t.root, 'docxkeun-ai-finish')).toBe(0);
      vi.advanceTimersByTime(1499);
      expect(count(t.root, 'docxkeun-ai-finish')).toBe(0);
      vi.advanceTimersByTime(1);
      expect(count(t.root, 'docxkeun-ai-finish')).toBe(2);
      // Switched to all at once while the finish waits: everything shows, then it finishes.
      const again = await laidOut(['First aaa.', 'Middle.', 'Third ccc.']);
      again.root.scrollTo = vi.fn() as never;
      const other = new AiActivity(again.viewer, { stages: { writeAtOnce: 1, finish: true } });
      const was = other.snapshot();
      new DocxEditor(again.doc).replaceAll('ccc', 'd'.repeat(40));
      again.relayout();
      const shown = other.reveal(was);
      for (let i = 0; i < 5; i++) await Promise.resolve();
      await shown;
      other.finish();
      other.stages = { writeAtOnce: 'all' };
      expect(count(again.root, 'docxkeun-ai-finish')).toBe(1);
    }
  });

  it('waits for a change still being shown before finishing', async () => {
    const t = await laidOut(['First aaa.', 'Middle.', 'Third ccc.']);
    t.root.scrollTo = vi.fn() as never;
    const activity = new AiActivity(t.viewer, { stages: { finish: true } });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('ccc', 'd'.repeat(40));
    t.relayout();
    // The app doesn't wait for the change to show before the reply ends.
    const shown = activity.reveal(before);
    activity.finish();
    expect(count(t.root, 'docxkeun-ai-finish')).toBe(0);
    await flush();
    await shown;
    expect(count(t.root, 'docxkeun-ai-ink')).toBeGreaterThan(0);
    expect(count(t.root, 'docxkeun-ai-finish')).toBe(0);
    vi.advanceTimersByTime(2400);
    expect(count(t.root, 'docxkeun-ai-finish')).toBe(1);
  });

  it('glows even when marks are hidden, and does nothing when nothing changed', async () => {
    const t = await changed({ finish: true }, 0, [1], { marks: false });
    finish(t.activity);
    expect(count(t.root, 'docxkeun-ai-finish')).toBe(1);
    const none = await laidOut(SIX, undefined, undefined, { perPage: 2 });
    const scrollTo = vi.fn();
    none.root.scrollTo = scrollTo as never;
    finish(new AiActivity(none.viewer, { stages: { finish: true } }));
    expect(count(none.root, 'docxkeun-ai-finish')).toBe(0);
    expect(scrollTo).not.toHaveBeenCalled();
  });
});

describe('AI activity: effect styles', () => {
  it('lists every style once, highlight first, each with a label and a line', () => {
    expect(ACTIVITY_STYLES.map((s) => s.style)).toEqual(['highlight', 'words', 'underline', 'edge', 'spotlight', 'quiet', 'sparkles']);
    for (const s of ACTIVITY_STYLES) expect(s.label && s.description).toBeTruthy();
  });

  it('draws each style while working, and only that style, with the named caret', async () => {
    const { viewer, root } = await laidOut(['First paragraph.', 'Second paragraph being changed.', 'Third.']);
    const activity = new AiActivity(viewer);
    expect(activity.style).toBe('highlight');
    activity.work([2], { scroll: false });
    for (const { style } of ACTIVITY_STYLES) {
      activity.style = style;
      for (const [other, cls] of Object.entries(CLASSES)) {
        if (other === style) expect(count(root, cls), style).toBeGreaterThan(0);
        else expect(count(root, cls), `${style} left ${other}`).toBe(0);
      }
      expect(root.querySelector('.docxkeun-ai-caret span')!.textContent).toBe('Claude is editing…');
    }
    activity.idle();
    for (const cls of Object.values(CLASSES)) expect(count(root, cls)).toBe(0);
  });

  it('shimmers the letters of the word style and lays nothing over the page', async () => {
    const { viewer, root } = await laidOut(['First paragraph.', 'Second paragraph being changed.', 'Third.']);
    const activity = new AiActivity(viewer, { style: 'words' });
    activity.work([2], { scroll: false });
    // Only the second paragraph's text (item 1) takes the gradient; no box covers the paper or shading.
    expect(painted(root, 'work')).toEqual([1]);
    expect([...root.querySelector('.docxkeun-ai-layer')!.children].every((el) => el.classList.contains('docxkeun-ai-caret'))).toBe(true);
    const defs = () => root.querySelector('svg[data-paint="work"]')!.innerHTML;
    expect(defs()).toMatch(/animateTransform/i);
    // Held still: the letters keep the colours without the sweep.
    activity.animate = false;
    expect(painted(root, 'work')).toEqual([1]);
    expect(defs()).not.toMatch(/animateTransform/i);
    activity.idle();
    expect(painted(root, 'work')).toEqual([]);
  });

  it('takes the style as an option and refuses unknown ones', async () => {
    const { viewer } = await laidOut(['Only paragraph.']);
    const activity = new AiActivity(viewer, { style: 'words' });
    expect(activity.style).toBe('words');
    expect(() => (activity.style = 'glitter' as ActivityStyle)).toThrow(/Unknown AI effect style "glitter"/);
    expect(activity.style).toBe('words');
    expect(() => new AiActivity(viewer, { style: 'nope' as ActivityStyle })).toThrow(TypeError);
  });

  it('leaves the mark of the style after a change: tint, coloured letters, underline, or the margin bar', async () => {
    const { viewer, root, doc, relayout } = await laidOut(['Payment is due within thirty days.', 'Unchanged.']);
    const activity = new AiActivity(viewer, { style: 'highlight', animate: false });
    const before = ['Payment is due within twenty days.', 'Unchanged.'];
    // The document already says "thirty": reveal compares it with the text before.
    expect(paragraphText(paragraphsOf(doc.body().blocks)[0]!).text).toContain('thirty');
    relayout();
    const diff = await activity.reveal(before, { scroll: false });
    expect(diff.changes).toHaveLength(1);
    const marks = () => ({
      tint: count(root, 'docxkeun-ai-mark-tint'),
      words: count(root, 'docxkeun-ai-mark-words'),
      underline: count(root, 'docxkeun-ai-mark-underline'),
      bar: count(root, 'docxkeun-ai-bar'),
    });
    expect(marks()).toEqual({ tint: 1, words: 0, underline: 0, bar: 0 });
    activity.style = 'words';
    expect(marks()).toEqual({ tint: 0, words: 1, underline: 0, bar: 0 });
    // Only the letters of "thirty" (characters 22-28, 6 points each from x = 72) take the colours.
    expect(painted(root, 'marks')).toEqual([0]);
    const [from, to] = colouredSpan(root.querySelector('.docxkeun-ai-mark-words')!);
    expect(from).toBeCloseTo(72 + 22 * 6, 1);
    expect(to).toBeCloseTo(72 + 28 * 6, 1);
    activity.style = 'underline';
    expect(marks()).toEqual({ tint: 0, words: 0, underline: 1, bar: 0 });
    expect(painted(root, 'marks')).toEqual([]);
    for (const style of ['edge', 'spotlight', 'quiet', 'sparkles'] as const) {
      activity.style = style;
      expect(marks(), style).toEqual({ tint: 0, words: 0, underline: 0, bar: 1 });
    }
    // The change map's tick says what was there before, whatever the style.
    expect(root.querySelector<HTMLElement>('.docxkeun-ai-map i')!.title).toBe('Changed by Claude. Before: Payment is due within twenty days.');
    activity.marksShown = false;
    expect(marks()).toEqual({ tint: 0, words: 0, underline: 0, bar: 0 });
    expect(root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(0);
  });

  it('lights up the changed letters for a moment when the word style keeps no marks', async () => {
    const t = await laidOut(['Payment is due within thirty days.']);
    const activity = new AiActivity(t.viewer, { style: 'words', marks: false });
    const before = activity.snapshot();
    new DocxEditor(t.doc).replaceAll('thirty', 'forty');
    t.relayout();
    await activity.reveal(before, { scroll: false });
    // No tinted glow over the page, no mark that stays: the letters of "forty" flash instead.
    expect(count(t.root, 'docxkeun-ai-glow')).toBe(0);
    expect(count(t.root, 'docxkeun-ai-mark-words')).toBe(0);
    expect(count(t.root, 'docxkeun-ai-flash-words')).toBeGreaterThan(0);
    expect(t.root.querySelector('.docxkeun-ai-flash')!.getAttribute('style')).toContain('--from:#000');
  });

  it('marks a paragraph with only deletions with the margin bar, even in a word style', async () => {
    const { viewer, root, relayout } = await laidOut(['Payment is due within thirty days.']);
    const activity = new AiActivity(viewer, { style: 'words', animate: false });
    relayout();
    await activity.reveal(['Payment is due within thirty calendar days.'], { scroll: false });
    expect(count(root, 'docxkeun-ai-mark-words')).toBe(0);
    expect(count(root, 'docxkeun-ai-bar')).toBe(1);
  });

  it('follows the page rows when the viewer rebuilds them (zoom)', async () => {
    const { viewer, root, relayout } = await laidOut(['Payment is due within thirty days.']);
    const activity = new AiActivity(viewer, { style: 'highlight', animate: false });
    relayout();
    await activity.reveal(['Payment is due within twenty days.'], { scroll: false });
    const tint = () => root.querySelector<HTMLElement>('.docxkeun-ai-mark-tint')!;
    const before = parseFloat(tint().style.width);
    (viewer as unknown as { scale: number }).scale = 2;
    activity.rowsBuilt();
    await new Promise((ok) => requestAnimationFrame(() => ok(undefined)));
    // The tint is the line plus 1.5 points each side, so it doubles with the scale.
    expect(parseFloat(tint().style.width)).toBeCloseTo(before * 2, 0);
  });
});

describe('AI activity: marks over a run of changes', () => {
  /** Make a change with the editor, lay out again, and reveal it as the AI's. */
  async function change(t: Awaited<ReturnType<typeof laidOut>>, activity: AiActivity, edit: (e: DocxEditor) => void) {
    const before = activity.snapshot();
    edit(new DocxEditor(t.doc));
    t.relayout();
    return activity.reveal(before, { scroll: false });
  }
  // Lines are 20 points apart from y = 72; marks sit up to 2 points above their line (padding).
  const lineOf = (el: HTMLElement) => Math.round((parseFloat(el.style.top) - 70) / 20);
  /** The lines whose letters the marks colour (text baselines are 11 points below the line's top). */
  const markedLines = (t: Awaited<ReturnType<typeof laidOut>>) => painted(t.root, 'marks').map((i) => Math.round(((t.viewer.layout!.pages[0]!.items[i] as { y: number }).y - 83) / 20));

  it('keeps the marks of every change, not only the last one', async () => {
    const t = await laidOut(['First paragraph.', 'Second paragraph.', 'Third paragraph.']);
    const activity = new AiActivity(t.viewer, { style: 'highlight' });
    await change(t, activity, (e) => e.replaceAll('First', 'Opening'));
    await change(t, activity, (e) => e.replaceAll('Third', 'Closing'));
    const tints = [...t.root.querySelectorAll<HTMLElement>('.docxkeun-ai-mark-tint')];
    expect(tints.map(lineOf)).toEqual([0, 2]);
    // Only the latest change's mark plays its entrance; the earlier one just stays.
    expect(tints.map((el) => el.classList.contains('docxkeun-ai-intro'))).toEqual([false, true]);
    expect(t.root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(2);
  });

  it('fades in only the latest change\'s coloured letters', async () => {
    const t = await laidOut(['First paragraph.', 'Second paragraph.', 'Third paragraph.']);
    const activity = new AiActivity(t.viewer, { style: 'words' });
    await change(t, activity, (e) => e.replaceAll('First', 'Opening'));
    await change(t, activity, (e) => e.replaceAll('Third', 'Closing'));
    const marks = [...t.root.querySelectorAll('.docxkeun-ai-mark-words')];
    expect(markedLines(t)).toEqual([0, 2]);
    expect(marks.map((g) => g.querySelectorAll('stop.docxkeun-ai-in').length > 0)).toEqual([false, true]);
  });

  it('moves earlier marks with their paragraphs when paragraphs are added or removed', async () => {
    const t = await laidOut(['Alpha.', 'Payment is due within thirty days.', 'Omega.']);
    const activity = new AiActivity(t.viewer, { style: 'words', animate: false });
    await change(t, activity, (e) => e.replaceAll('thirty', 'forty'));
    await change(t, activity, (e) => void e.insertParagraph('start', 'A new opening paragraph.'));
    // The new paragraph (line 0) and "forty", now on line 2.
    expect(markedLines(t).sort()).toEqual([0, 2]);
    await change(t, activity, (e) => e.deleteParagraph(paragraphsOf(t.doc.body().blocks)[0]!.el));
    expect(markedLines(t)).toEqual([1]);
  });

  it('marks a paragraph changed twice against its text before the first change', async () => {
    const t = await laidOut(['Payment is due within thirty days.']);
    const activity = new AiActivity(t.viewer, { style: 'words', animate: false });
    await change(t, activity, (e) => e.replaceAll('thirty', 'forty'));
    await change(t, activity, (e) => e.replaceAll('Payment', 'The fee'));
    // Both edits stay marked: "The fee" and "forty".
    expect(t.root.querySelectorAll('.docxkeun-ai-mark-words')).toHaveLength(2);
    expect(t.root.querySelector<HTMLElement>('.docxkeun-ai-map i')!.title).toBe('Changed by Claude. Before: Payment is due within thirty days.');
  });

  it('drops the mark when a later change puts the text back', async () => {
    const t = await laidOut(['Payment is due within thirty days.', 'Other.']);
    const activity = new AiActivity(t.viewer, { style: 'underline', animate: false });
    await change(t, activity, (e) => e.replaceAll('thirty', 'forty'));
    expect(t.root.querySelectorAll('.docxkeun-ai-mark-underline')).toHaveLength(1);
    await change(t, activity, (e) => e.replaceAll('forty', 'thirty'));
    expect(t.root.querySelectorAll('.docxkeun-ai-mark-underline')).toHaveLength(0);
    expect(t.root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(0);
  });

  it('starts over after clearMarks()', async () => {
    const t = await laidOut(['One.', 'Two.']);
    const activity = new AiActivity(t.viewer, { style: 'edge', animate: false });
    await change(t, activity, (e) => e.replaceAll('One', 'First'));
    activity.clearMarks();
    await change(t, activity, (e) => e.replaceAll('Two', 'Second'));
    expect([...t.root.querySelectorAll<HTMLElement>('.docxkeun-ai-bar')].map(lineOf)).toEqual([1]);
  });

  // Reading a page's offsetTop right after adding a mark makes the browser lay out the whole page again:
  // with a mark per changed line that is one full layout per mark, and a long AI review freezes the page.
  describe('reads page positions once per drawing pass', () => {
    const WORDS = ['alpha', 'beta', 'gamma', 'delta', 'epsilon'];
    /** Count reads of the page element's position from now on. */
    function countReads(t: Awaited<ReturnType<typeof laidOut>>): { reads: number } {
      const counter = { reads: 0 };
      const pageEl = t.viewer.pageElement(0)!;
      for (const name of ['offsetTop', 'offsetLeft'] as const) {
        Object.defineProperty(pageEl, name, { configurable: true, get: () => (counter.reads++, 0) });
      }
      return counter;
    }

    it('when the marks are redrawn', async () => {
      const t = await laidOut(WORDS.map((w) => `The ${w} clause.`));
      const activity = new AiActivity(t.viewer, { style: 'highlight', animate: false });
      await change(t, activity, (e) => WORDS.forEach((w) => e.replaceAll(w, w.toUpperCase())));
      expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(5);
      const counter = countReads(t);
      activity.rowsBuilt();
      await new Promise((ok) => requestAnimationFrame(() => ok(undefined)));
      // Five tints and five ticks on the change map, all on page 0: its offsetLeft and offsetTop, once each.
      expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(5);
      expect(t.root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(5);
      expect(counter.reads).toBe(2);
    });

    it("and the viewer's size once when the change map is drawn", async () => {
      const t = await laidOut(WORDS.map((w) => `The ${w} clause.`));
      const activity = new AiActivity(t.viewer, { style: 'highlight', animate: false });
      await change(t, activity, (e) => WORDS.forEach((w) => e.replaceAll(w, w.toUpperCase())));
      const reads: Record<string, number> = { clientHeight: 0, scrollHeight: 0 };
      for (const name of Object.keys(reads)) {
        Object.defineProperty(t.root, name, { configurable: true, get: () => (reads[name]!++, 1000) });
      }
      activity.rowsBuilt();
      await new Promise((ok) => requestAnimationFrame(() => ok(undefined)));
      expect(t.root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(5);
      expect(reads).toEqual({ clientHeight: 1, scrollHeight: 1 });
    });

    it('when a change is revealed', async () => {
      const t = await laidOut(WORDS.map((w) => `The ${w} clause.`));
      const activity = new AiActivity(t.viewer, { style: 'highlight' });
      const counter = countReads(t);
      await change(t, activity, (e) => WORDS.forEach((w) => e.replaceAll(w, w.toUpperCase())));
      // Ink, glow and pen for every changed word, the tints and the map: still one read of each.
      expect(count(t.root, 'docxkeun-ai-ink')).toBeGreaterThan(0);
      expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(5);
      expect(counter.reads).toBe(2);
    });
  });
});

describe('AI activity: changed objects', () => {
  const endOfText = (editor: DocxEditor) => {
    const t = findAll(editor.paragraphs()[0]!.el, 'w:t').at(-1)!;
    return { node: t, offset: textContent(t).length };
  };
  const PICTURE = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const withPicture = `<w:p><w:r><w:t>Logo</w:t></w:r><w:r>${inline('', 100, 50, PICTURE)}</w:r></w:p>${p('Unchanged.')}`;

  it('marks a paragraph whose chart changed', async () => {
    const t = await laidOut(['Sales by quarter', 'Unchanged.'], async (e) => {
      await e.insertChart(endOfText(e), { type: 'column', categories: ['Q1', 'Q2'], series: [{ name: 'Sales', values: [1, 2] }] });
    });
    const activity = new AiActivity(t.viewer, { style: 'highlight', animate: false });
    const before = activity.snapshot();
    const editor = new DocxEditor(t.doc);
    await editor.updateChart(editor.objects()[0]!, { series: [{ name: 'Sales', values: [5, 9] }] });
    t.relayout();
    const diff = await activity.reveal(before, { scroll: false });
    expect(diff.changes).toMatchObject([{ para: 0, kind: 'changed', formatting: true }]);
    expect(count(t.root, 'docxkeun-ai-mark-tint')).toBe(1);
    expect(t.root.querySelectorAll('.docxkeun-ai-map i')).toHaveLength(1);
  });

  it('marks a paragraph whose picture changed in size or alt text, and none when nothing changed', async () => {
    const t = await laidOut(['Logo', 'Unchanged.'], undefined, withPicture);
    const activity = new AiActivity(t.viewer, { style: 'highlight', animate: false });
    const editor = new DocxEditor(t.doc);
    let before = activity.snapshot();
    t.relayout();
    expect((await activity.reveal(before, { scroll: false })).changes).toEqual([]);
    editor.resizeObject(editor.objects()[0]!, { width: 200 });
    t.relayout();
    expect((await activity.reveal(before, { scroll: false })).changes).toMatchObject([{ para: 0, formatting: true }]);
    before = activity.snapshot();
    editor.setObjectAlt(editor.objects()[0]!, 'A logo');
    t.relayout();
    expect((await activity.reveal(before, { scroll: false })).changes).toMatchObject([{ para: 0, formatting: true }]);
  });

  it("marks the paragraph holding a text box whose text changed, a group's boxes too", async () => {
    const group =
      `<wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${400 * EMU}" cy="${80 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${400 * EMU}" cy="${80 * EMU}"/></a:xfrm></wpg:grpSpPr>` +
      `<wpg:grpSp><wpg:grpSpPr/>${textBoxShape('Grouped')}</wpg:grpSp></wpg:wgp>`;
    const body = `<w:p>${textBoxRun('Inside the box')}</w:p><w:p><w:r>${inline(group, 400, 80, 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')}</w:r></w:p>${p('Unchanged.')}`;
    const t = await laidOut(['', '', 'Unchanged.'], undefined, body);
    const activity = new AiActivity(t.viewer, { style: 'highlight', animate: false });
    const editor = new DocxEditor(t.doc);
    for (const [word, para] of [
      ['Inside', 0],
      ['Grouped', 1],
    ] as const) {
      const before = activity.snapshot();
      editor.replaceRange(editor.find(word)[0]!, 'Changed');
      t.relayout();
      expect((await activity.reveal(before, { scroll: false })).changes).toMatchObject([{ para, kind: 'changed', formatting: true }]);
    }
  });
});
