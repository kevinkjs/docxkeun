/**
 * Showing an AI assistant at work on the pages:
 * - a shimmer over the paragraphs it is working on, and its own named caret gliding there;
 * - a scan line while it reads;
 * - after a change, new text "inked in" left to right with a spark at the pen tip and a fading
 *   glow, removed paragraphs floating away struck through, and red ticks where words were cut;
 * - change bars with a ✦ in the margin (hover: what the text was) and a change map on the
 *   scroll bar's edge, until the next change or `clearMarks()`.
 * Everything respects prefers-reduced-motion (static highlights instead of motion).
 */
import { paragraphsOf, paragraphText } from '../api/editor.js';
import type { Page, Rect, TextItem } from '../layout/types.js';
import type { DocParagraph, DrawingContent, ImageInline } from '../model/content.js';
import type { DocxDocument } from '../model/index.js';
import { serializeXml, type XmlElement } from '../xml/index.js';
import type { DocxViewer } from './viewer.js';

// ---- diff ------------------------------------------------------------------------------------------

export interface ParagraphChange {
  /** Index (0-based) of the paragraph in the new text. */
  para: number;
  /** A new paragraph, or one whose text changed. */
  kind: 'inserted' | 'changed';
  /** Ranges of new text in it, [from, to) (the whole paragraph for an inserted one). */
  ranges: Array<[number, number]>;
  /** Offsets where text was removed without new text in its place. */
  cuts: number[];
  /** The paragraph's text before (changed paragraphs). */
  before?: string;
  /** Index (0-based) of the paragraph in the old text (changed paragraphs). */
  from?: number;
  /** Only the formatting changed (bold, style, alignment, list). */
  formatting?: boolean;
}

export interface ParagraphDiff {
  changes: ParagraphChange[];
  /** Removed paragraphs: their text, and the index of the new paragraph they were before (or the count, at the end). */
  deleted: Array<{ at: number; text: string }>;
  /** Paragraphs whose text did not change: [old index, new index]. */
  same: Array<[number, number]>;
}

/** A document's paragraphs at one moment: text, and formatting (to notice bold, styles, alignment…). */
export interface ParagraphSnapshot {
  texts: string[];
  formats: string[];
}

/** Longest common subsequence pairs of two sequences (indices), with a size limit (then: none). */
function lcs<T>(a: T[], b: T[], eq: (x: T, y: T) => boolean, limit = 360_000): Array<[number, number]> {
  const n = a.length;
  const m = b.length;
  if (!n || !m || n * m > limit) return [];
  const w = m + 1;
  const t = new Uint32Array((n + 1) * w);
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) t[i * w + j] = eq(a[i]!, b[j]!) ? t[(i + 1) * w + j + 1]! + 1 : Math.max(t[(i + 1) * w + j]!, t[i * w + j + 1]!);
  const out: Array<[number, number]> = [];
  for (let i = 0, j = 0; i < n && j < m; ) {
    if (eq(a[i]!, b[j]!)) {
      out.push([i, j]);
      i++;
      j++;
    } else if (t[(i + 1) * w + j]! >= t[i * w + j + 1]!) i++;
    else j++;
  }
  return out;
}

const tokens = (s: string) => s.match(/\s+|[\p{L}\p{N}_]+|[^\s\p{L}\p{N}_]/gu) ?? [];

/** What changed inside one paragraph: ranges of new text and points where text was cut. */
export function diffText(before: string, after: string): { ranges: Array<[number, number]>; cuts: number[] } {
  if (before === after) return { ranges: [], cuts: [] };
  const a = tokens(before);
  const b = tokens(after);
  // Common prefix and suffix first, then a token LCS on the middle.
  let p = 0;
  while (p < a.length && p < b.length && a[p] === b[p]) p++;
  let s = 0;
  while (s < a.length - p && s < b.length - p && a[a.length - 1 - s] === b[b.length - 1 - s]) s++;
  const am = a.slice(p, a.length - s);
  const bm = b.slice(p, b.length - s);
  const pairs = lcs(am, bm, (x, y) => x === y);
  const keptB = new Set(pairs.map(([, j]) => j + p));
  const keptA = new Set(pairs.map(([i]) => i + p));
  const offsets: number[] = [];
  let o = 0;
  for (const t of b) {
    offsets.push(o);
    o += t.length;
  }
  offsets.push(o);
  const ranges: Array<[number, number]> = [];
  for (let j = p; j < b.length - s; j++) {
    if (keptB.has(j) || /^\s+$/.test(b[j]!)) continue;
    const from = offsets[j]!;
    const to = offsets[j + 1]!;
    const last = ranges[ranges.length - 1];
    // Join ranges separated only by spaces.
    if (last && after.slice(last[1], from).trim() === '') last[1] = to;
    else ranges.push([from, to]);
  }
  // Removed tokens with nothing new next to them: a cut at the following kept token.
  const cuts: number[] = [];
  let bi = p;
  for (let i = p; i < a.length - s; i++) {
    if (keptA.has(i)) {
      const pair = pairs.find(([x]) => x + p === i)!;
      bi = pair[1] + p + 1;
      continue;
    }
    if (/^\s+$/.test(a[i]!)) continue;
    const at = offsets[Math.min(bi, b.length)]!;
    if (!ranges.some(([f, t]) => at >= f && at <= t) && !cuts.includes(at)) cuts.push(at);
  }
  return { ranges, cuts };
}

function similarity(a: string, b: string): number {
  const wa = new Set(a.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
  const wb = new Set(b.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
  if (!wa.size && !wb.size) return 1;
  let common = 0;
  for (const w of wa) if (wb.has(w)) common++;
  return common / Math.max(wa.size, wb.size);
}

/** Paragraph-level changes between two versions of a document's paragraph texts. */
export function diffParagraphs(before: string[], after: string[]): ParagraphDiff {
  const changes: ParagraphChange[] = [];
  const deleted: ParagraphDiff['deleted'] = [];
  const same: ParagraphDiff['same'] = [];
  let p = 0;
  while (p < before.length && p < after.length && before[p] === after[p]) p++;
  let s = 0;
  while (s < before.length - p && s < after.length - p && before[before.length - 1 - s] === after[after.length - 1 - s]) s++;
  for (let i = 0; i < p; i++) same.push([i, i]);
  for (let k = 1; k <= s; k++) same.push([before.length - k, after.length - k]);
  const a = before.slice(p, before.length - s);
  const b = after.slice(p, after.length - s);
  const anchors = [...lcs(a, b, (x, y) => x === y && x.trim() !== ''), [a.length, b.length] as [number, number]];
  let ai = 0;
  let bi = 0;
  for (const [ae, be] of anchors) {
    // A gap between unchanged paragraphs: pair similar ones as changes, the rest are inserts and deletes.
    const oldGap = a.slice(ai, ae);
    const newGap = b.slice(bi, be);
    let k = 0;
    for (let j = 0; j < newGap.length; j++) {
      const para = p + bi + j;
      const text = newGap[j]!;
      // Find the next old paragraph that is similar enough to count as this one changed.
      let match = -1;
      for (let i = k; i < oldGap.length && match < 0; i++) if (similarity(oldGap[i]!, text) >= 0.34) match = i;
      if (match < 0 && oldGap.length === newGap.length && k < oldGap.length) match = k;
      if (match >= 0) {
        for (let i = k; i < match; i++) deleted.push({ at: para, text: oldGap[i]! });
        // The same text (a blank paragraph between changed ones, say) is unchanged; its formatting is still compared.
        if (oldGap[match] === text) same.push([p + ai + match, para]);
        else {
          const d = diffText(oldGap[match]!, text);
          changes.push({ para, kind: 'changed', ranges: d.ranges, cuts: d.cuts, before: oldGap[match]!, from: p + ai + match });
        }
        k = match + 1;
      } else {
        changes.push({ para, kind: 'inserted', ranges: text ? [[0, text.length]] : [], cuts: [] });
      }
    }
    for (let i = k; i < oldGap.length; i++) deleted.push({ at: p + be, text: oldGap[i]! });
    if (ae < a.length) same.push([p + ae, p + be]);
    ai = ae + 1;
    bi = be + 1;
  }
  same.sort((x, y) => x[1] - y[1]);
  return { changes, deleted, same };
}

/** A short checksum of a string (FNV-1a), enough to tell a chart's XML before from after. */
function checksum(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 0x01000193);
  return (h >>> 0).toString(36);
}

/** An object's size, place, wrap and alt text, a checksum of a chart's XML, and one of the text in a text box or shape. */
function imageSignature(i: ImageInline, doc: DocxDocument | undefined): string {
  const chartPart = i.content?.type === 'chart' ? i.content.part : undefined;
  const xml = chartPart && doc ? doc.xmlSync(chartPart) : undefined;
  const chart = xml ? checksum(serializeXml(xml)) : '';
  const text = i.content ? boxText(i.content, doc) : '';
  return `image:${i.width},${i.height},${i.float ? JSON.stringify(i.float) : ''},${i.alt ?? ''},${chart},${text ? checksum(text) : ''}`;
}

/**
 * The text and formatting of the paragraphs in a text box or shape (a group's, child by child),
 * so a change inside a box marks the paragraph holding it.
 */
function boxText(content: DrawingContent, doc: DocxDocument | undefined): string {
  if (content.type === 'shape') {
    return content.shape.text ? paragraphsOf(content.shape.text.blocks).map((p) => `${paragraphText(p, { objects: true }).text}|${formatSignature(p, doc)}`).join('\n') : '';
  }
  return content.type === 'group' ? content.children.map((c) => boxText(c.content, doc)).join('\u0001') : '';
}

/** A paragraph's formatting as a string: style, alignment, list, each run's properties, and its objects. */
function formatSignature(p: DocParagraph, doc?: DocxDocument): string {
  const runs = p.inlines.map((i) => (i.kind === 'text' ? JSON.stringify(i.props) : i.kind === 'image' ? imageSignature(i, doc) : i.kind));
  return `${p.styleId ?? ''}|${p.props.jc ?? ''}|${p.props.bidi ? 'rtl' : ''}|${p.numbering ? `${p.numbering.numId}.${p.numbering.ilvl}` : ''}|${runs.join(';')}`;
}

// ---- drawing ---------------------------------------------------------------------------------------

const STYLE_ID = 'docxkeun-ai-style';

/** Highlights without motion: for prefers-reduced-motion, and for `animate: false` (scoped by `prefix`). */
function still(prefix: string): string {
  return [
    `${prefix}.docxkeun-ai-shimmer{animation:none;background-image:none;background-color:color-mix(in srgb,var(--dk-ai-1) 14%,transparent)}`,
    `${prefix}.docxkeun-ai-scan,${prefix}.docxkeun-ai-ink,${prefix}.docxkeun-ai-pen{display:none}`,
    `${prefix}.docxkeun-ai-glow{animation:docxkeun-ai-fade 3s ease-out both}`,
    `${prefix}.docxkeun-ai-caret{transition:none;animation:none}`,
    `${prefix}.docxkeun-ai-ghost,${prefix}.docxkeun-ai-cut,${prefix}.docxkeun-ai-finish{animation:docxkeun-ai-fade 2.4s both}`,
    `${prefix}.docxkeun-ai-bar,${prefix}.docxkeun-ai-spark{animation:none}`,
    // The other working styles, held still.
    `${prefix}.docxkeun-ai-in,${prefix}.docxkeun-ai-flash{animation:none}`,
    `${prefix}.docxkeun-ai-underline{animation:none;background-image:linear-gradient(90deg,var(--dk-ai-1),var(--dk-ai-2));background-size:100% 100%}`,
    `${prefix}.docxkeun-ai-edge{animation:none;box-shadow:0 0 0 1.5px color-mix(in srgb,var(--dk-ai-1) 70%,transparent),0 0 10px color-mix(in srgb,var(--dk-ai-1) 30%,transparent)}`,
    `${prefix}.docxkeun-ai-spot,${prefix}.docxkeun-ai-pulse,${prefix}.docxkeun-ai-intro{animation:none}`,
    `${prefix}.docxkeun-ai-sparkle{animation:none;opacity:.75}`,
    `${prefix}.docxkeun-ai-pointer,${prefix}.docxkeun-ai-queued{animation:none}`,
  ].join('\n');
}
const CSS = `
.docxkeun-viewer{--dk-ai-1:var(--docxkeun-ai-color-1,#7c5cff);--dk-ai-2:var(--docxkeun-ai-color-2,var(--docxkeun-ai-color-1,#d97757));--dk-ai-text:var(--docxkeun-ai-text,#fff);--docxkeun-ai-page:#fff}
.docxkeun-ai-layer{position:absolute;left:0;top:0;width:0;height:0;pointer-events:none}
.docxkeun-ai-layer>*{position:absolute;pointer-events:none}
.docxkeun-ai-paint{position:absolute;left:0;top:0;width:0;height:0;overflow:hidden;pointer-events:none}
.docxkeun-ai-in{animation:docxkeun-ai-stop-in .9s ease-out var(--t,0ms) both}
@keyframes docxkeun-ai-stop-in{from{stop-color:var(--from)}}
.docxkeun-ai-flash{animation:docxkeun-ai-stop-flash 3.2s ease-in-out var(--t,0ms) both}
@keyframes docxkeun-ai-stop-flash{from,to{stop-color:var(--from)}20%,65%{stop-color:var(--to)}}
.docxkeun-ai-underline{border-radius:1px;background-color:color-mix(in srgb,var(--dk-ai-1) 18%,transparent);background-image:linear-gradient(90deg,transparent,var(--dk-ai-1),var(--dk-ai-2),transparent);background-size:35% 100%;background-repeat:no-repeat;animation:docxkeun-ai-wave 1.4s ease-in-out infinite}
@keyframes docxkeun-ai-wave{from{background-position:-40% 0}to{background-position:140% 0}}
.docxkeun-ai-edge{border-radius:6px;animation:docxkeun-ai-aura 2.2s ease-in-out infinite}
@keyframes docxkeun-ai-aura{0%,100%{box-shadow:0 0 0 1.5px color-mix(in srgb,var(--dk-ai-1) 70%,transparent),0 0 12px color-mix(in srgb,var(--dk-ai-1) 35%,transparent)}50%{box-shadow:0 0 0 1.5px color-mix(in srgb,var(--dk-ai-2) 70%,transparent),0 0 16px color-mix(in srgb,var(--dk-ai-2) 40%,transparent)}}
.docxkeun-ai-spot{border-radius:4px;box-shadow:0 0 0 4000px rgba(255,255,255,.55);animation:docxkeun-ai-in .4s ease-out both}
.docxkeun-ai-pulse{width:3px;border-radius:2px;background:linear-gradient(var(--dk-ai-1),var(--dk-ai-2));animation:docxkeun-ai-pulse 1.2s ease-in-out infinite}
@keyframes docxkeun-ai-pulse{0%,100%{opacity:.35;transform:scaleY(.85)}50%{opacity:1;transform:none}}
.docxkeun-ai-sparkle{width:12px;height:12px;margin:-6px 0 0 -6px;font:11px/12px system-ui,sans-serif;text-align:center;animation:docxkeun-ai-float 2.4s ease-in-out var(--t) infinite both}
@keyframes docxkeun-ai-float{0%{opacity:0;transform:translateY(4px) scale(.4) rotate(-40deg)}30%{opacity:1;transform:translateY(-2px) scale(1)}to{opacity:0;transform:translateY(-14px) scale(.6) rotate(40deg)}}
.docxkeun-ai-mark-tint{border-radius:3px;background:linear-gradient(90deg,color-mix(in srgb,var(--dk-ai-1) 14%,transparent),color-mix(in srgb,var(--dk-ai-2) 14%,transparent));mix-blend-mode:multiply}
.docxkeun-ai-mark-underline{border-radius:1px;background:linear-gradient(90deg,var(--dk-ai-1),var(--dk-ai-2))}
.docxkeun-ai-intro{animation:docxkeun-ai-in .9s ease-out var(--t,0ms) both}
.docxkeun-ai-mark-underline.docxkeun-ai-intro{transform-origin:left;animation-name:docxkeun-ai-draw}
@keyframes docxkeun-ai-in{from{opacity:0}}
@keyframes docxkeun-ai-draw{from{transform:scaleX(0)}}
.docxkeun-ai-shimmer{border-radius:3px;background-color:color-mix(in srgb,var(--dk-ai-1) 7%,transparent);background-image:linear-gradient(100deg,color-mix(in srgb,var(--dk-ai-1) 0%,transparent) 25%,color-mix(in srgb,var(--dk-ai-1) 30%,transparent) 42%,color-mix(in srgb,var(--dk-ai-2) 30%,transparent) 58%,color-mix(in srgb,var(--dk-ai-2) 0%,transparent) 75%);background-size:300% 100%;mix-blend-mode:multiply;animation:docxkeun-ai-shimmer 1.6s ease-in-out infinite}
@keyframes docxkeun-ai-shimmer{from{background-position:100% 0}to{background-position:0 0}}
.docxkeun-ai-scan{height:46px;background:linear-gradient(180deg,color-mix(in srgb,var(--dk-ai-1) 0%,transparent),color-mix(in srgb,var(--dk-ai-1) 16%,transparent) 60%,color-mix(in srgb,var(--dk-ai-2) 45%,transparent) 96%,color-mix(in srgb,var(--dk-ai-2) 0%,transparent));mix-blend-mode:multiply;animation:docxkeun-ai-scan 1.3s cubic-bezier(.4,0,.2,1) forwards}
@keyframes docxkeun-ai-scan{from{transform:translateY(0);opacity:0}12%{opacity:1}85%{opacity:1}to{transform:translateY(var(--travel));opacity:0}}
.docxkeun-ai-caret{z-index:2;width:2px;border-radius:1px;background:linear-gradient(var(--dk-ai-1),var(--dk-ai-2));transition:left .45s cubic-bezier(.3,.7,.2,1),top .45s cubic-bezier(.3,.7,.2,1),height .2s,opacity .4s;box-shadow:0 0 6px color-mix(in srgb,var(--dk-ai-1) 60%,transparent)}
.docxkeun-ai-caret.working{animation:docxkeun-ai-blink 1s steps(2,jump-none) infinite}
@keyframes docxkeun-ai-blink{50%{opacity:.35}}
.docxkeun-ai-caret span{position:absolute;left:0;bottom:100%;margin-bottom:2px;white-space:nowrap;font:600 11px/1 system-ui,sans-serif;color:var(--dk-ai-text);padding:3px 6px;border-radius:4px 4px 4px 0;background:linear-gradient(90deg,var(--dk-ai-1),var(--dk-ai-2));box-shadow:0 1px 3px rgba(0,0,0,.2)}
.docxkeun-ai-ink{background:var(--docxkeun-ai-page);animation:docxkeun-ai-wipe var(--d) cubic-bezier(.45,.05,.55,.95) var(--t) both}
@keyframes docxkeun-ai-wipe{from{clip-path:inset(0 0 0 0)}to{clip-path:inset(0 0 0 100%)}}
.docxkeun-ai-glow{border-radius:2px;background:linear-gradient(90deg,color-mix(in srgb,var(--dk-ai-1) 26%,transparent),color-mix(in srgb,var(--dk-ai-2) 26%,transparent));mix-blend-mode:multiply;animation:docxkeun-ai-glow calc(var(--d) + 2.6s) ease-out var(--t) both}
@keyframes docxkeun-ai-glow{0%{clip-path:inset(0 100% 0 0);opacity:1}25%{clip-path:inset(0 0 0 0);opacity:1}to{clip-path:inset(0 0 0 0);opacity:0}}
.docxkeun-ai-pen{width:9px;height:9px;margin:-4px 0 0 -4px;background:radial-gradient(circle,#fff 0,var(--dk-ai-2) 35%,color-mix(in srgb,var(--dk-ai-1) 0%,transparent) 70%);border-radius:50%;animation:docxkeun-ai-pen var(--d) cubic-bezier(.45,.05,.55,.95) var(--t) both}
@keyframes docxkeun-ai-pen{from{transform:translateX(0);opacity:1}95%{opacity:1}to{transform:translateX(var(--w));opacity:0}}
.docxkeun-ai-ghost{font:12px/1.4 system-ui,sans-serif;color:#c5221f;text-decoration:line-through;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;background:rgba(252,232,230,.9);border-left:2px solid #c5221f;padding:1px 6px;border-radius:2px;animation:docxkeun-ai-ghost 2.2s ease-in both}
@keyframes docxkeun-ai-ghost{0%{opacity:0;transform:translateY(4px)}15%{opacity:1;transform:none}70%{opacity:.9;transform:translateY(-2px)}to{opacity:0;transform:translateY(-14px)}}
.docxkeun-ai-cut{width:2px;background:#c5221f;border-radius:1px;animation:docxkeun-ai-cut 1.8s ease-out both}
@keyframes docxkeun-ai-cut{0%{opacity:0;transform:scaleY(.2)}15%{opacity:1;transform:none}to{opacity:0}}
.docxkeun-ai-bar{width:3px;border-radius:2px;background:linear-gradient(var(--dk-ai-1),var(--dk-ai-2));pointer-events:auto;cursor:help;animation:docxkeun-ai-bar .5s ease-out both}
@keyframes docxkeun-ai-bar{from{transform:scaleY(0)}}
.docxkeun-ai-spark{width:12px;height:12px;margin:-6px 0 0 -5px;color:var(--dk-ai-2);font:12px/12px system-ui,sans-serif;text-align:center;animation:docxkeun-ai-spark 1.4s ease-out both}
@keyframes docxkeun-ai-spark{0%{transform:scale(0) rotate(-90deg);opacity:0}40%{transform:scale(1.5) rotate(0);opacity:1}to{transform:scale(1);opacity:.9}}
.docxkeun-ai-map{position:sticky;top:0;float:right;width:8px;margin-right:2px;z-index:6;pointer-events:none}
.docxkeun-ai-dock{position:sticky;top:0;height:0;z-index:7;pointer-events:none}
.docxkeun-ai-pointer{position:absolute;top:12px;left:50%;transform:translateX(-50%);pointer-events:auto;cursor:pointer;border:0;margin:0;white-space:nowrap;font:600 12px/1.2 system-ui,sans-serif;color:var(--dk-ai-text);padding:6px 12px;border-radius:999px;background:linear-gradient(90deg,var(--dk-ai-1),var(--dk-ai-2));box-shadow:0 2px 8px rgba(0,0,0,.25);animation:docxkeun-ai-beckon 1.4s ease-in-out infinite}
.docxkeun-ai-pointer.below{transform:translate(-50%,-100%)}
.docxkeun-ai-pointer:focus-visible{outline:2px solid var(--dk-ai-1);outline-offset:2px}
@keyframes docxkeun-ai-beckon{0%,100%{opacity:1}50%{opacity:.55}}
.docxkeun-ai-queued{border-radius:2px;background:linear-gradient(90deg,transparent 30%,color-mix(in srgb,var(--dk-ai-1) 16%,transparent) 50%,transparent 70%) 0 0/250% 100% var(--docxkeun-ai-page);animation:docxkeun-ai-queued 1.8s linear infinite}
.docxkeun-ai-queued-soft{background-color:transparent}
.docxkeun-ai-finish{border-radius:3px;background:color-mix(in srgb,var(--dk-ai-1) 12%,transparent);box-shadow:0 0 0 1.5px color-mix(in srgb,var(--dk-ai-1) 60%,transparent),0 0 14px color-mix(in srgb,var(--dk-ai-2) 40%,transparent);animation:docxkeun-ai-finish 2.4s ease-out var(--t) both}
@keyframes docxkeun-ai-finish{0%{opacity:0;transform:scale(.98)}18%{opacity:1;transform:none}60%{opacity:1}to{opacity:0}}
@keyframes docxkeun-ai-queued{from{background-position:100% 0}to{background-position:-150% 0}}
.docxkeun-ai-map i{position:absolute;right:0;width:8px;height:4px;border-radius:2px;background:linear-gradient(90deg,var(--dk-ai-1),var(--dk-ai-2));pointer-events:auto;cursor:pointer;opacity:.85}
.docxkeun-ai-map i:hover{opacity:1;height:6px}
@keyframes docxkeun-ai-fade{0%,40%{opacity:1}to{opacity:0}}
@media (prefers-reduced-motion:reduce){${still('')}}
${still('.docxkeun-ai-still ')}`;

function ensureStyle(): void {
  if (typeof document === 'undefined' || document.getElementById(STYLE_ID)) return;
  const style = document.createElement('style');
  style.id = STYLE_ID;
  style.textContent = CSS;
  document.head.appendChild(style);
}

/** Whether the browser accepts this as a colour (no check where `CSS.supports` is missing). */
function isCssColor(value: string): boolean {
  if (!value.trim()) return false;
  // `CSS` is this module's style sheet; the browser's CSS namespace is on globalThis.
  const css = (globalThis as { CSS?: { supports?: (property: string, value: string) => boolean } }).CSS;
  return typeof css?.supports !== 'function' || css.supports('color', value);
}

/** sRGB channels (0-255) of a colour as the browser resolves it, when it can be read. */
function resolveRgb(color: string, host: HTMLElement): [number, number, number] | undefined {
  const probe = document.createElement('span');
  probe.style.color = color;
  probe.style.display = 'none';
  host.appendChild(probe);
  const resolved = getComputedStyle(probe).color || probe.style.color || color;
  probe.remove();
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(resolved.trim());
  if (hex) {
    const h = hex[1]!.length === 3 ? [...hex[1]!].map((d) => d + d).join('') : hex[1]!;
    return [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)) as [number, number, number];
  }
  const rgb = /rgba?\(\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)/i.exec(resolved);
  return rgb ? [Number(rgb[1]), Number(rgb[2]), Number(rgb[3])] : undefined;
}

function luminance([r, g, b]: [number, number, number]): number {
  const lin = (c: number) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
}

const DARK_TEXT = '#1f1f1f';

/**
 * The caret label's text colour on `colors`: the default white (`undefined`) while it keeps a
 * 3:1 contrast (WCAG's bar for bold UI text) on every colour, else `DARK_TEXT` when that reads
 * better. White stays when a colour can't be read.
 */
function labelText(colors: string[], host: HTMLElement): string | undefined {
  const lums = colors.map((c) => resolveRgb(c, host)).map((rgb) => (rgb ? luminance(rgb) : undefined));
  if (lums.some((l) => l === undefined)) return undefined;
  const darkL = luminance([31, 31, 31]);
  const onWhite = Math.min(...lums.map((l) => 1.05 / (l! + 0.05)));
  const onDark = Math.min(...lums.map((l) => (l! + 0.05) / (darkL + 0.05)));
  return onWhite < 3 && onDark > onWhite ? DARK_TEXT : undefined;
}

/** The bounding box of some lines on each page they are on. */
function boxesByPage(lines: Array<{ page: Page } & Rect>): Array<{ page: Page } & Rect> {
  const byPage = new Map<Page, Array<{ page: Page } & Rect>>();
  for (const l of lines) byPage.set(l.page, [...(byPage.get(l.page) ?? []), l]);
  return [...byPage].map(([page, ls]) => {
    const x = Math.min(...ls.map((l) => l.x));
    const y = Math.min(...ls.map((l) => l.y));
    return { page, x, y, w: Math.max(...ls.map((l) => l.x + l.w)) - x, h: Math.max(...ls.map((l) => l.y + l.h)) - y };
  });
}

/** A fixed, even-looking spread in [0.1, 0.9) for the i-th item (no randomness: redraws match). */
function spread(i: number, axis: number): number {
  const golden = axis === 1 ? 0.6180339887 : 0.7548776662;
  return 0.1 + (((i + 1) * golden) % 1) * 0.8;
}

const reducedMotion = () => typeof matchMedia !== 'undefined' && matchMedia('(prefers-reduced-motion: reduce)').matches;
const nextFrame = () => new Promise<void>((ok) => requestAnimationFrame(() => requestAnimationFrame(() => ok())));

// ---- painting the letters ------------------------------------------------------------------------

const SVG_NS = 'http://www.w3.org/2000/svg';
let paintScopes = 0;
let paintLayers = 0;

/** A text item's colour as the page draws it (see svg.ts). */
const inkOf = (t: TextItem): string => (/^[0-9a-f]{6}$/i.test(t.color) ? `#${t.color}` : '#000');
const offset = (v: number): string => String(Math.round(Math.min(1, Math.max(0, v)) * 10000) / 10000);

/** A gradient stop; `var(...)` colours go in a style so the custom property resolves. */
function stop(at: number, color: string, extra: { cls?: string; vars?: Record<string, string> } = {}): string {
  const style = [...(color.startsWith('var(') ? [`stop-color:${color}`] : []), ...Object.entries(extra.vars ?? {}).map(([k, v]) => `${k}:${v}`)].join(';');
  return `<stop offset="${offset(at)}"${color.startsWith('var(') ? '' : ` stop-color="${color}"`}${extra.cls ? ` class="${extra.cls}"` : ''}${style ? ` style="${style}"` : ''}/>`;
}

/** The text items of a paragraph on a page: the SVG <text> elements to paint (by `data-i`). */
interface Glyphs {
  page: Page;
  index: number;
  item: TextItem;
  /** Spans [from, to) of character indexes to colour (all of the item when painting whole items). */
  spans: Array<[number, number]>;
}

/** One gradient and the glyphs it paints. */
interface PaintGroup {
  gradient: (id: string) => string;
  glyphs: Glyphs[];
}

/**
 * Colours chosen letters on the pages with SVG gradients: a style sheet points their <text>
 * elements at gradients defined beside it. Only the glyphs change, never the paper, shading,
 * highlights or pictures behind them, and pages drawn later (scrolling) pick the rules up too.
 */
class GlyphPaint {
  private readonly sheet: HTMLStyleElement;
  private readonly defs: SVGSVGElement;
  private readonly scope: string;
  private readonly id: string;

  constructor(root: HTMLElement, name: string) {
    this.scope = root.getAttribute('data-docxkeun-ai') ?? String(++paintScopes);
    root.setAttribute('data-docxkeun-ai', this.scope);
    this.id = `docxkeun-ai-${this.scope}-${name}-${++paintLayers}`;
    this.sheet = document.createElement('style');
    this.sheet.setAttribute('data-docxkeun-ai-paint', name);
    this.defs = document.createElementNS(SVG_NS, 'svg') as SVGSVGElement;
    this.defs.setAttribute('class', 'docxkeun-ai-paint');
    this.defs.setAttribute('aria-hidden', 'true');
    this.defs.setAttribute('data-paint', name);
    root.append(this.sheet, this.defs);
  }

  paint(groups: PaintGroup[]): void {
    const rules: string[] = [];
    const defs: string[] = [];
    groups.forEach((g, k) => {
      if (!g.glyphs.length) return;
      const id = `${this.id}-${k}`;
      defs.push(g.gradient(id));
      const sel = (x: Glyphs) => `[data-docxkeun-ai="${this.scope}"] .docxkeun-page[data-page="${x.page.index}"] svg>text[data-i="${x.index}"]`;
      rules.push(`${g.glyphs.map(sel).join(',')}{fill:url(#${id})}`);
      // Synthetic bold strokes the outline in the text colour: it takes the gradient too.
      const stroked = g.glyphs.filter((x) => x.item.font.syntheticBold);
      if (stroked.length) rules.push(`${stroked.map(sel).join(',')}{stroke:url(#${id})}`);
    });
    this.defs.innerHTML = defs.join('');
    this.sheet.textContent = rules.join('\n');
  }

  clear(): void {
    if (this.sheet.textContent) this.sheet.textContent = '';
    if (this.defs.firstChild) this.defs.replaceChildren();
  }

  remove(): void {
    this.sheet.remove();
    this.defs.remove();
  }
}

/**
 * The working shimmer: the letters keep their own colour (`ink`) and a band of the AI's colours
 * sweeps across the page, slightly slanted so lower lines follow on. `width`: the widest page.
 */
function sweepGradient(id: string, ink: string, width: number): string {
  return (
    `<linearGradient id="${id}" class="docxkeun-ai-words" gradientUnits="userSpaceOnUse" x1="-400" y1="-60" x2="400" y2="60">` +
    stop(0, ink) +
    stop(0.3, ink) +
    stop(0.44, 'var(--dk-ai-1)') +
    stop(0.56, 'var(--dk-ai-2)') +
    stop(0.7, ink) +
    stop(1, ink) +
    `<animateTransform attributeName="gradientTransform" type="translate" values="-220 0;${Math.round(width + 220)} 0" dur="2s" repeatCount="indefinite"/>` +
    `</linearGradient>`
  );
}

/** The shimmer held still (no motion): the letters take the AI's colours across the page. */
function stillGradient(id: string, width: number): string {
  return `<linearGradient id="${id}" class="docxkeun-ai-words" gradientUnits="userSpaceOnUse" x1="0" y1="0" x2="${Math.round(width)}" y2="0">${stop(0, 'var(--dk-ai-1)')}${stop(1, 'var(--dk-ai-2)')}</linearGradient>`;
}

/**
 * Changed words in the AI's colours and the rest of the item in its own: hard stops at the
 * edges of each span. `cls` animates the coloured stops from the ink (`docxkeun-ai-in` fades
 * them in, `docxkeun-ai-flash` in and out again), starting after `delay`.
 */
function spanGradient(id: string, kind: string, g: Glyphs, cls?: string, delay = '0ms'): string {
  const t = g.item;
  const ink = inkOf(t);
  const lefts = t.xs;
  const rights = t.xs.map((x, i) => x + (t.widths[i] ?? 0));
  const left = Math.min(...lefts);
  const right = Math.max(...rights, left + 0.01);
  const at = (x: number) => (x - left) / (right - left);
  const colour = (c: string) => (cls ? { cls, vars: { '--from': ink, '--to': c, '--t': delay } } : {});
  const stops: string[] = [];
  for (const [from, to] of g.spans) {
    const a = at(lefts[from]!);
    const b = at(rights[to - 1]!);
    // A span at the item's edge runs on past it (pad), so overhanging glyph ink is coloured too.
    if (from > 0) stops.push(stop(a, ink));
    stops.push(stop(a, 'var(--dk-ai-1)', colour('var(--dk-ai-1)')), stop(b, 'var(--dk-ai-2)', colour('var(--dk-ai-2)')));
    if (to < t.chars.length) stops.push(stop(b, ink));
  }
  return `<linearGradient id="${id}" class="${kind}" gradientUnits="userSpaceOnUse" x1="${left}" y1="0" x2="${right}" y2="0">${stops.join('')}</linearGradient>`;
}

/** How the AI's work shows on the paragraphs it is changing (see `ACTIVITY_STYLES`). */
export type ActivityStyle = 'highlight' | 'words' | 'underline' | 'edge' | 'spotlight' | 'quiet' | 'sparkles';

/** The styles, with a label and a line to show in a picker, in the order to show them. */
export const ACTIVITY_STYLES: ReadonlyArray<{ style: ActivityStyle; label: string; description: string }> = [
  { style: 'highlight', label: 'Highlight band', description: 'A tinted band sweeps over the lines; the changed paragraph keeps a soft tint.' },
  { style: 'words', label: 'Word shimmer', description: 'The letters themselves shimmer; the changed words stay coloured.' },
  { style: 'underline', label: 'Underline wave', description: 'A streak runs under each line; the changed words stay underlined.' },
  { style: 'edge', label: 'Edge glow', description: 'A soft glow breathes around the paragraph.' },
  { style: 'spotlight', label: 'Spotlight', description: 'The rest of the page dims while the paragraph is changed.' },
  { style: 'quiet', label: 'Quiet', description: 'Only the named caret and a pulsing bar in the margin.' },
  { style: 'sparkles', label: 'Sparkles', description: 'Small ✦ drift over the paragraph.' },
];

/** Styles whose own mark stays on the changed text; the others leave the ✦ margin bar. */
const OWN_MARK: ReadonlySet<ActivityStyle> = new Set(['highlight', 'words', 'underline']);

export interface ActivityOptions {
  /** The name on the caret and in the change marks' tooltips (default "Claude"). */
  name?: string;
  /**
   * How the AI's work shows (default `'highlight'`), and so which mark stays after a change:
   * highlight → a still tint on the changed paragraph, words → the changed words' letters stay in the AI's colours,
   * underline → the changed words stay underlined, the others → the ✦ margin bar.
   */
  style?: ActivityStyle;
  /**
   * Colour of the caret, shimmer, glow and change marks: one CSS colour, or two for a gradient
   * (default `['#7c5cff', '#d97757']`). The caret's label text turns dark on light colours.
   */
  color?: string | [string, string];
  /** Show anything at all (default true). Off: calls do nothing on screen; `reveal` still returns the diff. */
  enabled?: boolean;
  /** Motion: shimmer sweep, ink, ghosts, scan line, the gliding caret (default true). Off: static highlights. */
  animate?: boolean;
  /** The marks that stay after a change, and the change map on the right edge (default true). */
  marks?: boolean;
  /** Which stages of the AI's work show, and how (see `ActivityStages`; unset ones keep their defaults). */
  stages?: Partial<ActivityStages>;
}

/** Which stages of the AI's work show, and how. */
export interface ActivityStages {
  /** The scan line when the AI reads the whole document. */
  start: boolean;
  /** The shimmer on the paragraphs the AI reads. */
  read: boolean;
  /** The shimmer where the AI is about to write, and the new text inking in. */
  write: boolean;
  /**
   * How many changed paragraphs are written at the same moment. `'all'`: the whole change inks in within
   * a few seconds. A number: that many at a time at reading pace, the rest waiting their turn.
   */
  writeAtOnce: number | 'all';
  /** Which changed paragraphs are written first: the lowest numbers (`'top'`) or the page in view (`'page'`). */
  writeOrder: 'top' | 'page';
  /** Reaching a change out of view: scroll to it, or `'blink'` an arrow on the edge of the view (click to go). */
  writeGo: 'scroll' | 'blink';
  /** Seconds the paced writing may run behind the AI: past that it speeds up. */
  writeMaxLag: number;
  /** When the AI's reply ends (`finish()`), everything it changed glows once. */
  finish: boolean;
  /** Then: scroll to the first change, or `'blink'` arrows toward the changes out of view. */
  finishGo: 'scroll' | 'blink';
}

/** Today's look: every stage but finishing, the whole change at once, top to bottom, scrolling. */
export const DEFAULT_STAGES: Readonly<ActivityStages> = Object.freeze({
  start: true,
  read: true,
  write: true,
  writeAtOnce: 'all',
  writeOrder: 'top',
  writeGo: 'scroll',
  writeMaxLag: 10,
  finish: false,
  finishGo: 'scroll',
});

/** A changed paragraph written at reading pace (`writeAtOnce` a number). */
interface WriteJob {
  /** The paragraph (from 0, in the document as it is now). */
  para: number;
  /** Its text before the change being written; undefined for a new paragraph. */
  before?: string;
  /** The new text in it, [from, to); none when only its formatting changed. */
  ranges: Array<[number, number]>;
  /** How long it takes: at reading pace (`base`), then sped up to keep within `writeMaxLag` (`ms`). */
  base: number;
  ms: number;
  /** When it started (Date.now()); undefined while it waits its turn. */
  startedAt?: number;
  timer?: ReturnType<typeof setTimeout>;
  /** Its ink and pen while it is written. */
  els: HTMLElement[];
  /** The cover over its new text while it waits its turn. */
  covers?: HTMLElement[];
}

/** Reading pace: characters a second. */
const WRITE_PACE = 40;
/** A change of formatting alone, or an empty new paragraph (ms). */
const FORMAT_WRITE_MS = 400;
/** The shortest write once sped up (ms). */
const MIN_WRITE_MS = 60;

function writeTime(ranges: Array<[number, number]>): number {
  const chars = ranges.reduce((sum, [from, to]) => sum + (to - from), 0);
  return chars ? (chars / WRITE_PACE) * 1000 : FORMAT_WRITE_MS;
}

/** Where a pointer sits: `write` follows the latest write; `up` and `down` point at the changes past each edge. */
type PointerSlot = 'write' | 'up' | 'down';

/** `current` with the valid values of `change` (unknown keys and invalid values are left out). */
function mergeStages(current: ActivityStages, change: Partial<ActivityStages> | undefined): ActivityStages {
  const out = { ...current };
  if (!change || typeof change !== 'object') return out;
  for (const key of ['start', 'read', 'write', 'finish'] as const) if (typeof change[key] === 'boolean') out[key] = change[key];
  const n = change.writeAtOnce;
  if (n === 'all' || (typeof n === 'number' && Number.isInteger(n) && n >= 1)) out.writeAtOnce = n;
  if (change.writeOrder === 'top' || change.writeOrder === 'page') out.writeOrder = change.writeOrder;
  for (const key of ['writeGo', 'finishGo'] as const) if (change[key] === 'scroll' || change[key] === 'blink') out[key] = change[key];
  const lag = change.writeMaxLag;
  if (typeof lag === 'number' && Number.isFinite(lag) && lag > 0) out.writeMaxLag = lag;
  return out;
}

interface Mark {
  para: number;
  /** Character ranges of the new text (none: formatting only, or only deletions). */
  ranges: Array<[number, number]>;
  before?: string;
  formatting?: boolean;
}

const isStyle = (value: unknown): value is ActivityStyle => ACTIVITY_STYLES.some((s) => s.style === value);

/** The AI's presence on the pages: see the module comment. Get it from `viewer.activity`. */
export class AiActivity {
  private aiName: string;
  private aiColor: string | [string, string] | undefined;
  private aiStyle: ActivityStyle = 'highlight';
  private readonly layer: HTMLDivElement;
  private readonly map: HTMLDivElement;
  private readonly caret: HTMLDivElement;
  private readonly label: HTMLSpanElement;
  /** What the AI is working on; `quiet` when its stage is off (the caret's label only). */
  private working: { paras: number[]; mode: 'edit' | 'read'; label?: string; quiet?: boolean } | undefined;
  private shimmers: HTMLElement[] = [];
  private marks: Mark[] = [];
  private markEls: HTMLElement[] = [];
  /** Page positions during a drawing pass (see `pass`). */
  private pagePositions: Map<number, { left: number; top: number }> | undefined;
  /** The body's paragraphs, each paragraph's lines and each run's text items, found once per pass. */
  private passParas: DocParagraph[] | undefined;
  private passLines: Map<XmlElement, Array<{ page: Page } & Rect>> | undefined;
  private passItems: Map<XmlElement, Array<{ page: Page; item: TextItem }>> | undefined;
  /** The paragraphs (from 0) changed since the last `finish()` drew: what the next one glows. */
  private recent = new Set<number>();
  /** The letters the marks colour (the word shimmer's marks). */
  private markGroups: PaintGroup[] = [];
  /** Letters coloured by the marks, the passing flash of a change, and the working shimmer (later wins). */
  private readonly markPaint: GlyphPaint;
  private readonly flashPaint: GlyphPaint;
  private readonly workPaint: GlyphPaint;
  private flashTimer: ReturnType<typeof setTimeout> | undefined;
  private hideTimer: ReturnType<typeof setTimeout> | undefined;
  private readonly cleanup: Array<() => void> = [];
  private on: boolean;
  private motion: boolean;
  private keepMarks: boolean;
  private stageSet: ActivityStages;
  /** The arrows on the edge of the view pointing at changes out of view (`write`: the latest write). */
  private readonly dock: HTMLElement;
  private readonly pointers = new Map<PointerSlot, { el: HTMLButtonElement; para: number }>();
  /** Changes still being written at reading pace: running ones first started, then those waiting. */
  private queue: WriteJob[] = [];
  /** Whether the paced writes may scroll the view (reveal's `scroll`). */
  private writeScroll = true;
  /** `finish()` came while changes were still to show: it runs once they have. */
  private finishLater: { scroll?: boolean } | undefined;
  private finishTimer: ReturnType<typeof setTimeout> | undefined;
  /** reveal() calls waiting for the new layout to draw. */
  private revealing = 0;
  /** When the ink of the last change shown all at once is done (Date.now()). */
  private inkUntil = 0;

  constructor(private readonly viewer: DocxViewer, options: ActivityOptions = {}) {
    ensureStyle();
    this.aiName = options.name ?? 'Claude';
    this.on = options.enabled ?? true;
    this.motion = options.animate ?? true;
    this.keepMarks = options.marks ?? true;
    this.stageSet = mergeStages(DEFAULT_STAGES, options.stages);
    viewer.root.classList.toggle('docxkeun-ai-still', !this.motion);
    const root = viewer.root;
    this.map = document.createElement('div');
    this.map.className = 'docxkeun-ai-map';
    this.map.setAttribute('aria-hidden', 'true');
    root.prepend(this.map);
    this.dock = document.createElement('div');
    this.dock.className = 'docxkeun-ai-dock';
    root.prepend(this.dock);
    this.layer = document.createElement('div');
    this.layer.className = 'docxkeun-ai-layer';
    root.appendChild(this.layer);
    this.caret = document.createElement('div');
    this.caret.className = 'docxkeun-ai-caret';
    this.caret.style.opacity = '0';
    this.label = document.createElement('span');
    this.caret.appendChild(this.label);
    this.layer.appendChild(this.caret);
    this.markPaint = new GlyphPaint(root, 'marks');
    this.flashPaint = new GlyphPaint(root, 'flash');
    this.workPaint = new GlyphPaint(root, 'work');
    if (options.color !== undefined) this.color = options.color;
    if (options.style !== undefined) this.style = options.style;
    // Positions depend on the layout and zoom: redraw what lasts.
    this.cleanup.push(viewer.on('layout', () => requestAnimationFrame(() => this.redraw())));
    const onScroll = () => {
      this.drawMap();
      this.checkPointers();
    };
    root.addEventListener('scroll', onScroll, { passive: true });
    this.cleanup.push(() => root.removeEventListener('scroll', onScroll));
  }

  // ---- options ----

  /** The name on the caret ("Claude is editing…") and in the change marks' tooltips. */
  get name(): string {
    return this.aiName;
  }

  set name(name: string) {
    this.aiName = name;
    this.label.textContent = this.working ? this.workingText(this.working) : name;
    // The change marks' tooltips name the AI too.
    if (this.marks.length) this.drawMarks();
  }

  /**
   * Colour of the caret, shimmer, glow and change marks: one CSS colour, or two for a gradient.
   * `undefined` goes back to the defaults (or to the `--docxkeun-ai-color-1` / `-2` CSS
   * variables when the page sets them). Throws a TypeError for something that isn't a CSS colour.
   */
  get color(): string | [string, string] | undefined {
    return this.aiColor;
  }

  set color(value: string | [string, string] | undefined) {
    const style = this.viewer.root.style;
    if (value === undefined) {
      this.aiColor = undefined;
      for (const name of ['--docxkeun-ai-color-1', '--docxkeun-ai-color-2', '--docxkeun-ai-text']) style.removeProperty(name);
      return;
    }
    const [first, second] = typeof value === 'string' ? [value, value] : value;
    for (const c of [first, second]) {
      if (typeof c !== 'string' || !isCssColor(c)) throw new TypeError(`"${String(c)}" is not a CSS colour`);
    }
    this.aiColor = typeof value === 'string' ? value : [first, second];
    style.setProperty('--docxkeun-ai-color-1', first);
    style.setProperty('--docxkeun-ai-color-2', second);
    // Keep the caret's label readable: dark text on light colours.
    const text = labelText([first, second], this.viewer.root);
    if (text) style.setProperty('--docxkeun-ai-text', text);
    else style.removeProperty('--docxkeun-ai-text');
  }

  /**
   * How the AI's work shows, and so which mark stays after a change (see `ActivityOptions.style`).
   * Changing it redraws the work in progress and the marks. Throws a TypeError for an unknown style.
   */
  get style(): ActivityStyle {
    return this.aiStyle;
  }

  set style(style: ActivityStyle) {
    if (!isStyle(style)) throw new TypeError(`Unknown AI effect style "${String(style)}" (use ${ACTIVITY_STYLES.map((s) => s.style).join(', ')})`);
    this.aiStyle = style;
    if (this.working) this.drawWorking(false);
    if (this.marks.length) this.drawMarks();
  }

  /** Show the AI's activity at all. Turning it off clears everything on screen. */
  get enabled(): boolean {
    return this.on;
  }

  set enabled(on: boolean) {
    this.on = on;
    if (on) return;
    this.flushWrites();
    this.cancelFinish();
    this.working = undefined;
    for (const el of [...this.layer.children]) if (el !== this.caret) el.remove();
    this.shimmers = [];
    this.markEls = [];
    this.marks = [];
    for (const paint of [this.workPaint, this.markPaint, this.flashPaint]) paint.clear();
    this.caret.style.opacity = '0';
    for (const slot of [...this.pointers.keys()]) this.point(slot);
    this.drawMap();
  }

  /** Motion (sweeps, ink, ghosts, gliding caret); off leaves static highlights. */
  get animate(): boolean {
    return this.motion;
  }

  set animate(on: boolean) {
    this.motion = on;
    this.viewer.root.classList.toggle('docxkeun-ai-still', !on);
    this.unpace();
    // The word shimmer's sweep is an SVG animation, which the still style sheet cannot stop.
    if (this.working && this.aiStyle === 'words') this.drawWorking(false);
  }

  /** Change bars and the change map after a change. */
  get marksShown(): boolean {
    return this.keepMarks;
  }

  set marksShown(on: boolean) {
    this.keepMarks = on;
    this.drawMarks();
  }

  // ---- geometry ----

  /** Which stages of the AI's work show, and how (a copy: set `stages` to change it). */
  get stages(): ActivityStages {
    return { ...this.stageSet };
  }

  /** Change some stages, keeping the rest; values it doesn't know are ignored. */
  set stages(change: Partial<ActivityStages>) {
    this.stageSet = mergeStages(this.stageSet, change);
    this.unpace();
  }

  /** Writing a few at a time only with motion: otherwise the waiting writes show at once. */
  private get pacing(): boolean {
    const st = this.stageSet;
    return st.write && typeof st.writeAtOnce === 'number' && this.motion && !reducedMotion();
  }

  /** No longer pacing (stages or motion changed): what was still to be written shows now. */
  private unpace(): void {
    if (this.pacing || !this.queue.length) return;
    this.pass(() => {
      this.drawMarks(new Set(this.flushWrites()));
      this.planWrites();
    });
  }

  private paragraphs(): DocParagraph[] {
    if (this.pagePositions && this.passParas) return this.passParas;
    const doc = this.viewer.document;
    const paras = doc ? paragraphsOf(doc.body().blocks) : [];
    if (this.pagePositions) this.passParas = paras;
    return paras;
  }

  /** Where a page point is in the scroll container. */
  private at(page: number, x: number, y: number): { left: number; top: number } | undefined {
    let pos = this.pagePositions?.get(page);
    if (!pos) {
      const el = this.viewer.pageElement(page);
      if (!el) return undefined;
      pos = { left: el.offsetLeft, top: el.offsetTop };
      this.pagePositions?.set(page, pos);
    }
    const s = this.viewer.scale;
    return { left: pos.left + x * s, top: pos.top + y * s };
  }

  /**
   * Draw as one pass: each page's position is read once and reused. Reading offsetTop right after
   * adding an element makes the browser lay out the whole page again, so reading it per mark costs
   * one full layout per mark (a long AI review froze the page). Marks never move the pages. The
   * paragraphs, their lines and their text are looked up once per pass too: a long queue of paced
   * writes asks for them per paragraph each time a write ends.
   */
  private pass<T>(draw: () => T): T {
    if (this.pagePositions) return draw();
    this.pagePositions = new Map();
    try {
      return draw();
    } finally {
      this.pagePositions = undefined;
      this.passParas = undefined;
      this.passLines = undefined;
      this.passItems = undefined;
    }
  }

  private lineRects(el: XmlElement): Array<{ page: Page } & Rect> {
    if (this.pagePositions) {
      if (!this.passLines) {
        this.passLines = new Map();
        for (const page of this.viewer.layout?.pages ?? []) {
          for (const l of page.lines) {
            if (!l.paragraph) continue;
            const lines = this.passLines.get(l.paragraph) ?? [];
            lines.push({ page, x: l.x, y: l.y, w: l.w, h: l.h });
            this.passLines.set(l.paragraph, lines);
          }
        }
      }
      return (this.passLines.get(el) ?? []).map((r) => ({ ...r }));
    }
    const out: Array<{ page: Page } & Rect> = [];
    for (const page of this.viewer.layout?.pages ?? []) for (const l of page.lines) if (l.paragraph === el) out.push({ page, x: l.x, y: l.y, w: l.w, h: l.h });
    return out;
  }

  /** The text items drawn from these runs' text, with their pages. */
  private textItems(nodes: ReadonlySet<XmlElement>): Array<{ page: Page; item: TextItem }> {
    if (!this.pagePositions) {
      const out: Array<{ page: Page; item: TextItem }> = [];
      for (const page of this.viewer.layout?.pages ?? []) for (const item of page.items) if (item.type === 'text' && item.source && nodes.has(item.source.inline.node)) out.push({ page, item: item as TextItem });
      return out;
    }
    if (!this.passItems) {
      this.passItems = new Map();
      for (const page of this.viewer.layout?.pages ?? []) {
        for (const item of page.items) {
          if (item.type !== 'text' || !item.source) continue;
          const found = this.passItems.get(item.source.inline.node) ?? [];
          found.push({ page, item: item as TextItem });
          this.passItems.set(item.source.inline.node, found);
        }
      }
    }
    return [...nodes].flatMap((n) => this.passItems!.get(n) ?? []);
  }

  /** Rectangles (one per line piece) covering characters [from, to) of a paragraph. */
  private charRects(para: DocParagraph, from: number, to: number): Array<{ page: Page } & Rect> {
    const starts = new Map<XmlElement, number>();
    for (const seg of paragraphText(para, { objects: true }).segments) starts.set(seg.node, seg.start);
    const out: Array<{ page: Page } & Rect> = [];
    for (const { page, item: t } of this.textItems(new Set(starts.keys()))) {
      const source = t.source!;
      const start = starts.get(source.inline.node)!;
      const isText = source.inline.node.name === 'w:t';
      let run: Rect | undefined;
      const flush = () => {
        if (run) out.push({ page, ...run });
        run = undefined;
      };
      for (let i = 0; i < t.chars.length; i++) {
        const off = start + (isText ? source.offsets[i]! : 0);
        if (off < from || off >= to) {
          flush();
          continue;
        }
        const top = t.y - t.font.ascent * t.size;
        const h = (t.font.ascent + t.font.descent) * t.size;
        const x = t.xs[i]!;
        const w = t.widths[i]!;
        if (run && Math.abs(run.x + run.w - x) < 1.5) run.w = x + w - run.x;
        else {
          flush();
          run = { x, y: top, w, h };
        }
      }
      flush();
    }
    // Merge pieces on the same line (items split by formatting).
    out.sort((a, b) => a.page.index - b.page.index || a.y - b.y || a.x - b.x);
    const merged: typeof out = [];
    for (const r of out) {
      const last = merged[merged.length - 1];
      if (last && last.page === r.page && Math.abs(last.y - r.y) < 2 && r.x - (last.x + last.w) < 4) {
        last.w = Math.max(last.w, r.x + r.w - last.x);
        last.h = Math.max(last.h, r.h);
      } else merged.push({ ...r });
    }
    return merged;
  }

  /**
   * A paragraph's text items, with the characters in `ranges` (all of them, list labels too, when
   * `ranges` is omitted). Items of other paragraphs on the same lines (table cells) are left out.
   */
  private glyphs(para: DocParagraph, ranges?: Array<[number, number]>): Glyphs[] {
    const starts = new Map<XmlElement, number>();
    for (const seg of paragraphText(para, { objects: true }).segments) starts.set(seg.node, seg.start);
    const out: Glyphs[] = [];
    for (const page of this.viewer.layout?.pages ?? []) {
      const lines = page.lines.filter((l) => l.paragraph === para.el);
      if (!lines.length) continue;
      page.items.forEach((item, index) => {
        if (item.type !== 'text' || !item.chars.length) return;
        const t = item as TextItem;
        if (!t.source) {
          // A list label or a field result: no source, so take it when it sits on one of the lines.
          if (!ranges && lines.some((l) => t.y >= l.y && t.y <= l.y + l.h && t.x >= l.x - 72 && t.x < l.x + l.w)) out.push({ page, index, item: t, spans: [[0, t.chars.length]] });
          return;
        }
        const start = starts.get(t.source.inline.node);
        if (start === undefined) return;
        if (!ranges) {
          out.push({ page, index, item: t, spans: [[0, t.chars.length]] });
          return;
        }
        const isText = t.source.inline.node.name === 'w:t';
        const spans: Array<[number, number]> = [];
        for (let i = 0; i < t.chars.length; i++) {
          const off = start + (isText ? t.source.offsets[i]! : 0);
          if (!ranges.some(([from, to]) => off >= from && off < to)) continue;
          const last = spans[spans.length - 1];
          if (last && last[1] === i) last[1] = i + 1;
          else spans.push([i, i + 1]);
        }
        if (spans.length) out.push({ page, index, item: t, spans });
      });
    }
    return out;
  }

  /** The working shimmer on the paragraphs' letters: one gradient per text colour. */
  private shimmerPaint(paras: DocParagraph[]): PaintGroup[] {
    const still = !this.motion || reducedMotion();
    const width = Math.max(612, ...(this.viewer.layout?.pages ?? []).map((p) => p.width));
    const byInk = new Map<string, Glyphs[]>();
    for (const para of paras) {
      for (const g of this.glyphs(para)) {
        const key = still ? '' : inkOf(g.item);
        byInk.set(key, [...(byInk.get(key) ?? []), g]);
      }
    }
    return [...byInk].map(([ink, glyphs]) => ({ glyphs, gradient: (id: string) => (still ? stillGradient(id, width) : sweepGradient(id, ink, width)) }));
  }

  private place(el: HTMLElement, r: { page: Page } & Rect, pad = 0): boolean {
    const p = this.at(r.page.index, r.x - pad, r.y - pad);
    if (!p) return false;
    const s = this.viewer.scale;
    el.style.left = `${p.left}px`;
    el.style.top = `${p.top}px`;
    el.style.width = `${(r.w + pad * 2) * s}px`;
    el.style.height = `${(r.h + pad * 2) * s}px`;
    return true;
  }

  /**
   * Add an overlay. `life` (ms): remove it then (animation events are not dispatched reliably for
   * pages in background tabs, so a timer does it); without it, it stays until redrawn.
   */
  private add(className: string, r: { page: Page } & Rect, pad = 0, vars: Record<string, string> = {}, life?: number): HTMLDivElement | undefined {
    const el = document.createElement('div');
    el.className = className;
    if (!this.place(el, r, pad)) return undefined;
    for (const [k, v] of Object.entries(vars)) el.style.setProperty(k, v);
    if (life !== undefined) setTimeout(() => el.remove(), life + 100);
    this.layer.appendChild(el);
    return el;
  }

  // ---- working ----

  /**
   * Show the AI working on paragraphs (numbers from 1, as read_document counts them): a shimmer
   * over them and its caret at the first. `mode: 'read'` sweeps a scan line over the view instead
   * when no paragraphs are given. Lasts until `idle()` or `reveal()`.
   */
  work(paragraphs: number[], options: { mode?: 'edit' | 'read'; label?: string; scroll?: boolean } = {}): void {
    if (!this.on) return;
    const paras = [...new Set(paragraphs)].filter((n) => n >= 1).sort((a, b) => a - b);
    const mode = options.mode ?? 'edit';
    // Working again: the end of the last reply is over.
    this.cancelFinish();
    this.point('up');
    this.point('down');
    // Its stage: a read of the whole document is the start, other reads are reading, the rest writing.
    const st = this.stageSet;
    const shown = mode === 'read' ? (paras.length ? st.read : st.start) : st.write;
    this.working = { paras, mode, ...(options.label ? { label: options.label } : {}), ...(shown ? {} : { quiet: true }) };
    clearTimeout(this.hideTimer);
    this.drawWorking(shown && (options.scroll ?? true), shown);
    if (!paras.length && mode === 'read' && shown) this.scan();
  }

  /** The AI finished (without a change to show). */
  idle(): void {
    if (!this.on) return;
    this.working = undefined;
    this.clearWorking();
    this.settleCaret(0);
  }

  private clearWorking(): void {
    for (const el of this.shimmers) el.remove();
    this.shimmers = [];
    this.workPaint.clear();
  }

  /**
   * Draw what the AI is working on. `scroll`: bring it into view (a write may point at it instead,
   * see `writeGo`); `point`: a write out of view may get the pointer even when the view mustn't move.
   */
  private drawWorking(scroll: boolean, point = scroll): void {
    this.pass(() => {
      this.clearWorking();
      const w = this.working;
      if (!w) return;
      const all = this.paragraphs();
      const paras = w.paras.map((n) => all[n - 1]).filter((p): p is DocParagraph => !!p);
      // The lines of each paragraph being worked on.
      const groups = paras.map((p) => this.lineRects(p.el));
      const first = groups.flat()[0];
      if (!w.quiet) this.drawStyle(groups, first, paras);
      this.label.textContent = this.workingText(w);
      if (first) {
        this.moveCaret(first.page, first.x, first.y, first.h, true);
        // Writes still to show at reading pace lead the view; going to the AI's next paragraph would
        // pull it away from them and back again.
        const writing = this.pacing && this.queue.length > 0;
        if (w.mode === 'edit' && this.stageSet.writeGo === 'blink') {
          if (point && !writing) this.pointAtWrite(w.paras[0]! - 1);
        } else if (scroll && !writing) this.ensureVisible(first);
      } else if (w.mode === 'read') this.parkCaret();
    });
  }

  /** The working effect of the current style over each paragraph's lines. */
  private drawStyle(groups: Array<Array<{ page: Page } & Rect>>, first: ({ page: Page } & Rect) | undefined, paras: DocParagraph[]): void {
    const keep = (el: HTMLElement | undefined): HTMLElement | undefined => {
      if (el) this.shimmers.push(el);
      return el;
    };
    // Ripple down the lines.
    let line = 0;
    const ripple = (el: HTMLElement | undefined) => {
      if (el) el.style.animationDelay = `${(line++ % 12) * 70}ms`;
    };
    const lines = groups.flat();
    switch (this.aiStyle) {
      case 'highlight':
        for (const r of lines) ripple(keep(this.add('docxkeun-ai-shimmer', r, 1.5)));
        break;
      case 'words':
        // The letters themselves take the colours; the paper, shading and pictures stay as they are.
        this.workPaint.paint(this.shimmerPaint(paras));
        break;
      case 'underline':
        for (const r of lines) ripple(keep(this.add('docxkeun-ai-underline', { ...r, y: r.y + r.h - 0.4, h: 1.6 })));
        break;
      case 'edge':
        for (const g of groups) for (const box of boxesByPage(g)) keep(this.add('docxkeun-ai-edge', box, 3));
        break;
      case 'spotlight': {
        // One clear window around the lines on the caret's page; the rest of the view dims.
        const box = first ? boxesByPage(lines).find((b) => b.page === first.page) : undefined;
        if (box) keep(this.add('docxkeun-ai-spot', box, 4));
        break;
      }
      case 'quiet':
        for (const g of groups) {
          for (const box of boxesByPage(g)) keep(this.add('docxkeun-ai-pulse', { page: box.page, x: Math.max(4, box.page.content.x - 12), y: box.y, w: 3, h: box.h }));
        }
        break;
      case 'sparkles': {
        let i = 0;
        for (const r of lines) {
          for (let k = 0, n = Math.min(6, Math.max(1, Math.round(r.w / 70))); k < n && i < 40; k++, i++) {
            const el = keep(this.add('docxkeun-ai-sparkle', { page: r.page, x: r.x + spread(i, 1) * r.w, y: r.y + spread(i, 2) * r.h, w: 0, h: 0 }));
            if (!el) continue;
            el.textContent = '✦';
            el.style.width = el.style.height = '12px';
            el.style.color = i % 2 ? 'var(--dk-ai-1)' : 'var(--dk-ai-2)';
            el.style.setProperty('--t', `${(i * 370) % 2400}ms`);
          }
        }
        break;
      }
    }
  }

  private workingText(w: { mode: 'edit' | 'read'; label?: string }): string {
    const verb = w.label ?? (w.mode === 'read' ? 'reading' : 'editing');
    return `${this.aiName} is ${verb}…`;
  }

  private moveCaret(page: Page, x: number, y: number, h: number, working: boolean): void {
    const p = this.at(page.index, x, y);
    if (!p) return;
    this.caret.style.left = `${p.left - 2}px`;
    this.caret.style.top = `${p.top}px`;
    this.caret.style.height = `${h * this.viewer.scale}px`;
    this.caret.style.opacity = '1';
    this.caret.classList.toggle('working', working);
  }

  /**
   * The AI is no longer working: its caret shows its name, then fades `after` ms later plus 2.5 s,
   * and the pointer to where it was writing goes with it.
   */
  private settleCaret(after: number): void {
    this.caret.classList.remove('working');
    this.label.textContent = this.name;
    clearTimeout(this.hideTimer);
    this.hideTimer = setTimeout(() => {
      // Writes still to show: the last of them settles the caret.
      if (this.queue.length) return;
      this.caret.style.opacity = '0';
      this.point('write');
    }, after + 2500);
  }

  /** The caret near the top of the view (reading the whole document). */
  private parkCaret(): void {
    const root = this.viewer.root;
    const page = (this.viewer.layout?.pages ?? []).find((pg) => {
      const el = this.viewer.pageElement(pg.index);
      return el && el.offsetTop + el.offsetHeight > root.scrollTop;
    });
    if (!page) return;
    const el = this.viewer.pageElement(page.index)!;
    const y = Math.max(page.content.y, (root.scrollTop - el.offsetTop) / this.viewer.scale + 24);
    this.moveCaret(page, page.content.x, y, 14, true);
  }

  // ---- where things are ----

  /** The page under the middle of the view (from 0). */
  private pageInView(): number {
    const root = this.viewer.root;
    const mid = root.scrollTop + root.clientHeight / 2;
    let best = 0;
    let bestDist = Infinity;
    for (const page of this.viewer.layout?.pages ?? []) {
      const top = this.at(page.index, 0, 0)?.top;
      if (top === undefined) continue;
      const bottom = top + page.height * this.viewer.scale;
      const dist = mid < top ? top - mid : mid > bottom ? mid - bottom : 0;
      if (dist < bestDist) [best, bestDist] = [page.index, dist];
    }
    return best;
  }

  /**
   * Paragraphs (from 0) in the order they are written: top to bottom, or the page in view first, then
   * the pages nearest to it (the one below before the one above), top to bottom on each.
   */
  private orderParas(paras: number[], order: 'top' | 'page'): number[] {
    const sorted = [...paras].sort((a, b) => a - b);
    if (order === 'top') return sorted;
    const all = this.paragraphs();
    const here = this.pageInView();
    const rank = (n: number): number => {
      const el = all[n]?.el;
      const page = el ? this.lineRects(el)[0]?.page.index : undefined;
      if (page === undefined) return Infinity;
      const d = page - here;
      return d >= 0 ? 2 * d : 1 - 2 * d;
    };
    const ranks = new Map(sorted.map((n) => [n, rank(n)]));
    return sorted.sort((a, b) => ranks.get(a)! - ranks.get(b)! || a - b);
  }

  /** Whether paragraph `para` (from 0) is above, below or in the view; undefined when it isn't laid out. */
  private side(para: number): 'above' | 'below' | 'in' | undefined {
    const el = this.paragraphs()[para]?.el;
    const r = el ? this.lineRects(el)[0] : undefined;
    const p = r && this.at(r.page.index, r.x, r.y);
    if (!r || !p) return undefined;
    const root = this.viewer.root;
    if (p.top < root.scrollTop) return 'above';
    if (p.top + r.h * this.viewer.scale > root.scrollTop + root.clientHeight) return 'below';
    return 'in';
  }

  /** Scroll paragraph `para` (from 0) to a third of the way down the view. */
  private goTo(para: number): void {
    const el = this.paragraphs()[para]?.el;
    const r = el ? this.lineRects(el)[0] : undefined;
    const p = r && this.at(r.page.index, r.x, r.y);
    if (!p) return;
    const root = this.viewer.root;
    root.scrollTo({ top: Math.max(0, p.top - root.clientHeight / 3), behavior: reducedMotion() ? 'auto' : 'smooth' });
  }

  /** Point at the paragraph being written (from 0) from the edge of the view, unless it's in view. */
  private pointAtWrite(para: number): void {
    const side = this.side(para);
    if (side !== 'above' && side !== 'below') return this.point('write');
    const el = this.paragraphs()[para]!.el;
    const page = this.lineRects(el)[0]!.page.index + 1;
    this.point('write', para, `${side === 'above' ? '↑' : '↓'} ${this.name} is writing · page ${page}`, side);
  }

  /**
   * Show the pointer in `slot` toward paragraph `para` (from 0) on the top (`above`) or bottom edge;
   * without `para`, remove it. A click scrolls there; scrolling it into view removes it.
   */
  private point(slot: PointerSlot, para?: number, text = '', side: 'above' | 'below' = 'below'): void {
    const old = this.pointers.get(slot);
    if (para === undefined) {
      old?.el.remove();
      this.pointers.delete(slot);
      return;
    }
    const el = old?.el ?? document.createElement('button');
    if (!old) {
      el.type = 'button';
      el.className = 'docxkeun-ai-pointer';
      el.addEventListener('click', () => {
        const at = this.pointers.get(slot);
        this.point(slot);
        if (at) this.pass(() => this.goTo(at.para));
      });
      this.dock.appendChild(el);
    }
    el.textContent = text;
    el.classList.toggle('below', side === 'below');
    el.style.top = side === 'below' ? `${this.viewer.root.clientHeight - 12}px` : '';
    this.pointers.set(slot, { el, para });
  }

  /** Remove the pointers whose paragraph is now in view, and keep the bottom ones on the bottom edge. */
  private checkPointers(): void {
    if (!this.pointers.size) return;
    this.pass(() => {
      for (const [slot, { el, para }] of [...this.pointers]) {
        // In view, or jumped past (an outline click, say): the pointer has done its job.
        const below = el.classList.contains('below');
        if (this.side(para) !== (below ? 'below' : 'above')) this.point(slot);
        else if (below) el.style.top = `${this.viewer.root.clientHeight - 12}px`;
      }
    });
  }

  /** The pointers after a change: each follows its paragraph, and goes with it when it was deleted. */
  private followPointers(diff: ParagraphDiff): void {
    if (!this.pointers.size) return;
    const moved = new Map<number, number>();
    for (const [o, n] of diff.same) moved.set(o, n);
    for (const c of diff.changes) if (c.from !== undefined) moved.set(c.from, c.para);
    for (const [slot, ptr] of [...this.pointers]) {
      const to = moved.get(ptr.para);
      if (to === undefined) this.point(slot);
      else ptr.para = to;
    }
  }

  private scan(): void {
    const root = this.viewer.root;
    const el = document.createElement('div');
    el.className = 'docxkeun-ai-scan';
    const first = this.viewer.pageElement(0);
    el.style.left = `${first ? first.offsetLeft : 0}px`;
    el.style.width = `${first ? first.offsetWidth : root.clientWidth}px`;
    el.style.top = `${root.scrollTop}px`;
    el.style.setProperty('--travel', `${Math.max(0, root.clientHeight - 46)}px`);
    setTimeout(() => el.remove(), 1400);
    this.layer.appendChild(el);
  }

  private ensureVisible(r: { page: Page } & Rect): void {
    const p = this.at(r.page.index, r.x, r.y);
    if (!p) return;
    const root = this.viewer.root;
    const h = r.h * this.viewer.scale;
    if (p.top < root.scrollTop + 40 || p.top + h > root.scrollTop + root.clientHeight - 40) {
      root.scrollTo({ top: Math.max(0, p.top - root.clientHeight / 3), behavior: reducedMotion() ? 'auto' : 'smooth' });
    }
  }

  // ---- changes ----

  /** The body's paragraphs now (text and formatting): pass to `reveal()` after the document changed. */
  snapshot(): ParagraphSnapshot {
    const paras = this.paragraphs();
    return { texts: paras.map((p) => paragraphText(p, { objects: true }).text), formats: paras.map((p) => formatSignature(p, this.viewer.document)) };
  }

  /**
   * Show what changed since `before` (from `snapshot()`), once the viewer has laid out the new
   * version: ink, glow, ghosts and cuts now, change bars and the change map until the next change.
   */
  async reveal(before: ParagraphSnapshot | string[], options: { scroll?: boolean } = {}): Promise<ParagraphDiff> {
    this.revealing++;
    try {
      await nextFrame();
    } finally {
      this.revealing--;
    }
    const paras = this.paragraphs();
    const after = paras.map((p) => paragraphText(p, { objects: true }).text);
    const old = Array.isArray(before) ? { texts: before, formats: [] } : before;
    const diff = diffParagraphs(old.texts, after);
    // Same text, other formatting (bold, a style, alignment, a list): the whole paragraph glows.
    if (old.formats.length) {
      for (const [o, n] of diff.same) {
        if (old.formats[o] !== undefined && old.formats[o] !== formatSignature(paras[n]!, this.viewer.document)) diff.changes.push({ para: n, kind: 'changed', ranges: [], cuts: [], formatting: true, before: old.texts[o]!, from: o });
      }
      diff.changes.sort((x, y) => x.para - y.para);
    }
    if (!this.on) return diff;
    return this.pass(() => {
      this.working = undefined;
      this.clearWorking();
      // The marks of earlier changes stay (following their paragraphs); this change's join them.
      this.marks = this.mergeMarks(diff, after);
      this.recent = this.followRecent(diff);
      this.followPointers(diff);
      // Writes still to show follow their paragraphs; this change's join them (at reading pace).
      const ended = this.followWrites(diff);
      const pacing = this.pacing;
      if (pacing) for (const c of diff.changes) this.addWrite(c, after[c.para] ?? '');
      this.drawMarks(new Set([...diff.changes.map((c) => c.para), ...ended]));
      // Writing off: the change just appears (with its mark); the view stays where it is.
      if (!this.stageSet.write) {
        this.settleCaret(0);
        this.finishIfDue();
        return diff;
      }
      // A style with its own mark lets the mark fade in; the others get the passing glow. The word
      // shimmer never tints the paper: without marks, the changed letters light up for a moment.
      const glow = this.glows;
      if (this.aiStyle === 'words' && !this.keepMarks) this.flash(diff, paras);
      if (pacing) {
        this.drawRemovals(diff, paras);
        this.writeScroll = options.scroll ?? true;
        // Writes under way carry on where their paragraphs are now.
        for (const job of this.queue) if (job.startedAt !== undefined) this.drawWrite(job);
        this.planWrites(true);
        return diff;
      }

      // Ink in the new text, line after line, as if written (about 2.5 s at most), in the order chosen.
      const byPara = new Map(diff.changes.map((c) => [c.para, c]));
      const ordered = this.orderParas([...byPara.keys()], this.stageSet.writeOrder).map((n) => byPara.get(n)!);
      const pieces: Array<{ r: { page: Page } & Rect; para: number }> = [];
      for (const c of ordered) {
        const para = paras[c.para];
        if (!para) continue;
        for (const [from, to] of c.ranges) for (const r of this.charRects(para, from, to)) pieces.push({ r, para: c.para });
        if (!c.ranges.length && !c.cuts.length) for (const r of this.lineRects(para.el)) pieces.push({ r, para: c.para });
      }
      const total = pieces.reduce((s, p) => s + p.r.w, 0);
      const speed = Math.max(500, total / 2.4); // points per second
      let t = 0;
      for (const { r } of pieces) {
        const d = Math.min(900, Math.max(140, (r.w / speed) * 1000));
        const vars = { '--d': `${d}ms`, '--t': `${t}ms`, '--w': `${r.w * this.viewer.scale}px` };
        if (glow) this.add('docxkeun-ai-glow', r, 1, vars, t + d + 2600);
        this.add('docxkeun-ai-ink', r, 0.5, vars, t + d);
        const pen = this.add('docxkeun-ai-pen', { ...r, w: 0, h: 0, y: r.y + r.h / 2 }, 0, vars, t + d);
        if (pen) pen.style.width = pen.style.height = '9px';
        t += d * 0.85;
      }
      this.drawRemovals(diff, paras);
      // The caret ends after the last change, then fades.
      const lastChange = ordered[ordered.length - 1];
      const end = lastChange ? (lastChange.ranges.length ? this.charRects(paras[lastChange.para]!, lastChange.ranges[lastChange.ranges.length - 1]![0], lastChange.ranges[lastChange.ranges.length - 1]![1]).pop() : this.lineRects(paras[lastChange.para]!.el).pop()) : undefined;
      if (end) {
        setTimeout(() => this.moveCaret(end.page, end.x + end.w, end.y, end.h, false), Math.min(t, 2400));
        const firstChange = ordered[0];
        if (firstChange && this.stageSet.writeGo === 'blink') this.pointAtWrite(firstChange.para);
        else if (options.scroll ?? true) {
          const first = firstChange ? this.lineRects(paras[firstChange.para]!.el)[0] : undefined;
          if (first) this.ensureVisible(first);
        }
      }
      this.settleCaret(Math.min(t, 2400));
      this.inkUntil = Date.now() + Math.min(t, 2400);
      this.finishIfDue();
      return diff;
    });
  }

  /**
   * Remove every mark and the change map. Marks build up over a run of changes (each follows its
   * paragraph as others are added or removed) until this is called, e.g. when a new request starts.
   */
  clearMarks(): void {
    const stopped = this.flushWrites();
    this.cancelFinish();
    for (const slot of [...this.pointers.keys()]) this.point(slot);
    this.marks = [];
    this.recent = new Set();
    this.drawMarks();
    // The caret stayed for the writes still to show: with them gone, it settles.
    if (stopped.length && !this.working) this.settleCaret(0);
  }

  /**
   * The AI's reply ended: with the `finish` stage on, everything it changed since `clearMarks()`
   * glows once, then the view goes to the first change (`scroll: false`: it stays) or, with
   * `finishGo: 'blink'`, arrows on the edges point at the changes out of view. Waits for writes still
   * to show at reading pace. Only this reply's changes count: those since the last `finish()`.
   */
  finish(options: { scroll?: boolean } = {}): void {
    if (!this.on || !this.stageSet.finish) {
      this.recent = new Set();
      return;
    }
    this.finishLater = options;
    this.finishIfDue();
  }

  /** Run a `finish()` that waited, once no change is still being revealed, written or inked in. */
  private finishIfDue(): void {
    const later = this.finishLater;
    if (!later || this.revealing || this.queue.length) return;
    clearTimeout(this.finishTimer);
    const wait = this.inkUntil - Date.now();
    if (wait > 0) {
      this.finishTimer = setTimeout(() => this.finishIfDue(), wait);
      return;
    }
    this.finishLater = undefined;
    this.pass(() => this.drawFinish(later.scroll ?? true));
    this.recent = new Set();
  }

  /** The end of the last reply is over (a new request, more work, Off). */
  private cancelFinish(): void {
    this.finishLater = undefined;
    clearTimeout(this.finishTimer);
  }

  /** The paragraphs changed since the last finish, following them through `diff`, with its changes. */
  private followRecent(diff: ParagraphDiff): Set<number> {
    const out = new Set<number>();
    for (const [o, n] of diff.same) if (this.recent.has(o)) out.add(n);
    for (const c of diff.changes) out.add(c.para);
    return out;
  }

  private drawFinish(scroll: boolean): void {
    const paras = this.paragraphs();
    // This reply's changes that still differ from before it (a paragraph changed back has no mark).
    const marked = new Set(this.marks.map((m) => m.para));
    const changed = [...this.recent].filter((n) => marked.has(n) && paras[n]).sort((a, b) => a - b);
    // The last finish's arrows were about its own reply.
    this.point('up');
    this.point('down');
    if (!changed.length) return;
    this.point('write');
    let k = 0;
    for (const n of changed) {
      for (const r of this.lineRects(paras[n]!.el)) {
        const t = Math.min(k++ * 60, 1200);
        this.add('docxkeun-ai-finish', r, 2, { '--t': `${t}ms` }, t + 2400);
      }
    }
    if (this.stageSet.finishGo === 'blink') {
      const above = changed.filter((n) => this.side(n) === 'above');
      const below = changed.filter((n) => this.side(n) === 'below');
      const changes = (count: number) => `${count} change${count === 1 ? '' : 's'}`;
      if (above.length) this.point('up', above[above.length - 1]!, `↑ ${changes(above.length)} above`, 'above');
      if (below.length) this.point('down', below[0]!, `↓ ${changes(below.length)} below`, 'below');
    } else if (scroll) {
      const first = this.lineRects(paras[changed[0]!]!.el)[0];
      if (first) this.ensureVisible(first);
    }
  }

  /** Cuts (a red tick where words were removed) and removed paragraphs floating away where they were. */
  private drawRemovals(diff: ParagraphDiff, paras: DocParagraph[]): void {
    for (const c of diff.changes) {
      const para = paras[c.para];
      if (!para) continue;
      for (const at of c.cuts) {
        const r = this.charRects(para, Math.max(0, at - 1), at)[0] ?? this.charRects(para, at, at + 1)[0];
        if (r) this.add('docxkeun-ai-cut', { ...r, x: at > 0 ? r.x + r.w : r.x, w: 0 }, 1, {}, 1800);
      }
    }
    for (const d of diff.deleted) {
      const next = paras[d.at];
      const line = next ? this.lineRects(next.el)[0] : undefined;
      const prev = !line && d.at > 0 ? this.lineRects(paras[d.at - 1]!.el).pop() : undefined;
      const r = line ?? (prev ? { ...prev, y: prev.y + prev.h } : undefined);
      if (!r) continue;
      const el = this.add('docxkeun-ai-ghost', { ...r, y: r.y - 9, h: 16, w: Math.min(r.page.content.w, 360) }, 0, {}, 2200);
      if (el) {
        el.textContent = d.text.replace(/￼/g, '').slice(0, 160) || '(empty paragraph)';
        el.style.height = 'auto';
      }
    }
  }

  /** A style with its own mark lets the mark fade in; the others get the passing glow (not the word shimmer). */
  private get glows(): boolean {
    return !(OWN_MARK.has(this.aiStyle) && this.keepMarks) && this.aiStyle !== 'words';
  }

  // ---- writing at reading pace ----

  /**
   * After a change: the writes follow their paragraphs; one whose paragraph was removed is dropped,
   * and one being written whose paragraph changed again stops (its text shows) — the new change is
   * written next. Without pacing, all of them stop. Returns the paragraphs whose writes stopped.
   */
  private followWrites(diff: ParagraphDiff): number[] {
    if (!this.queue.length) return [];
    if (!this.pacing) return this.flushWrites();
    const moved = new Map<number, number>();
    for (const [o, n] of diff.same) moved.set(o, n);
    for (const c of diff.changes) if (c.from !== undefined) moved.set(c.from, c.para);
    const changed = new Set(diff.changes.map((c) => c.para));
    const ended: number[] = [];
    const keep: WriteJob[] = [];
    for (const job of this.queue) {
      const to = moved.get(job.para);
      if (to !== undefined && !(job.startedAt !== undefined && changed.has(to))) {
        job.para = to;
        keep.push(job);
        continue;
      }
      this.stopWrite(job);
      if (to !== undefined) ended.push(to);
    }
    this.queue = keep;
    return ended;
  }

  /** Queue the write of a change (or fold it into the write already waiting for its paragraph). */
  private addWrite(c: ParagraphChange, text: string): void {
    const waiting = this.queue.find((j) => j.para === c.para);
    if (waiting) {
      // Everything new since the text the page last showed for it.
      waiting.ranges = waiting.before === undefined ? (text ? [[0, text.length]] : []) : diffText(waiting.before, text).ranges;
      waiting.ms = waiting.base = writeTime(waiting.ranges);
      return;
    }
    // Only text removed: nothing to write (its cut shows).
    if (!c.ranges.length && c.cuts.length && !c.formatting) return;
    const base = writeTime(c.ranges);
    this.queue.push({ para: c.para, ...(c.before !== undefined ? { before: c.before } : {}), ranges: c.ranges, base, ms: base, els: [] });
  }

  /**
   * Start the next writes (up to `writeAtOnce` at a time, in the order chosen) and cover the new text
   * of the rest. `rescale`: new writes joined, so speed the waiting ones up if they would run more
   * than `writeMaxLag` seconds behind.
   */
  private planWrites(rescale = false, full = true): void {
    const st = this.stageSet;
    const n = typeof st.writeAtOnce === 'number' ? st.writeAtOnce : Infinity;
    const waiting = this.queue.filter((j) => j.startedAt === undefined);
    if (rescale && waiting.length) {
      const now = Date.now();
      const running = this.queue.reduce((sum, j) => (j.startedAt === undefined ? sum : sum + Math.max(0, j.startedAt + j.ms - now)), 0);
      const total = waiting.reduce((sum, j) => sum + j.base, 0);
      const f = Math.min(1, Math.max(0, st.writeMaxLag * 1000 * n - running) / total);
      for (const j of waiting) j.ms = Math.max(MIN_WRITE_MS, j.base * f);
    }
    const free = n - (this.queue.length - waiting.length);
    if (free > 0 && waiting.length) {
      for (const para of this.orderParas(waiting.map((j) => j.para), st.writeOrder).slice(0, free)) {
        this.startWrite(waiting.find((j) => j.para === para)!);
      }
    }
    this.drawQueued(full);
    if (this.queue.length) return;
    if (!this.working) this.settleCaret(0);
    this.finishIfDue();
  }

  private startWrite(job: WriteJob): void {
    job.startedAt = Date.now();
    job.timer = setTimeout(() => this.endWrite(job), job.ms);
    const first = this.drawWrite(job);
    if (!first) return;
    if (!this.working) this.moveCaret(first.page, first.x, first.y, first.h, false);
    if (this.stageSet.writeGo === 'blink') this.pointAtWrite(job.para);
    else if (this.writeScroll) this.ensureVisible(first);
  }

  /** A write is done: its mark shows and the next one starts. */
  private endWrite(job: WriteJob): void {
    if (!this.queue.includes(job)) return;
    this.pass(() => {
      this.stopWrite(job);
      this.queue = this.queue.filter((j) => j !== job);
      // Only this paragraph's mark and the next write's cover change: the rest keep their animations.
      this.addMark(job.para);
      this.planWrites(false, false);
    });
  }

  private stopWrite(job: WriteJob): void {
    clearTimeout(job.timer);
    for (const el of [...job.els, ...(job.covers ?? [])]) el.remove();
    job.els = [];
    job.covers = undefined;
  }

  /** Every write stops at once (its text shows); returns their paragraphs. */
  private flushWrites(): number[] {
    const paras = this.queue.map((j) => j.para);
    for (const job of this.queue) this.stopWrite(job);
    this.queue = [];
    return paras;
  }

  /** Where a write's text is: its new text, or the whole paragraph's lines when only its formatting changed. */
  private writePieces(job: WriteJob): Array<{ page: Page } & Rect> {
    const para = this.paragraphs()[job.para];
    if (!para) return [];
    return job.ranges.length ? job.ranges.flatMap(([from, to]) => this.charRects(para, from, to)) : this.lineRects(para.el);
  }

  /** Ink in a running write's text over its time, from where it is now; returns where it starts. */
  private drawWrite(job: WriteJob): ({ page: Page } & Rect) | undefined {
    for (const el of job.els) el.remove();
    job.els = [];
    const pieces = this.writePieces(job);
    const total = pieces.reduce((sum, r) => sum + r.w, 0) || 1;
    const elapsed = Date.now() - (job.startedAt ?? Date.now());
    const glow = this.glows;
    let t = 0;
    for (const r of pieces) {
      const d = (job.ms * r.w) / total;
      const left = t + d - elapsed;
      if (left > 0) {
        const vars = { '--d': `${d}ms`, '--t': `${t - elapsed}ms`, '--w': `${r.w * this.viewer.scale}px` };
        if (glow) this.add('docxkeun-ai-glow', r, 1, vars, left + 2600);
        const ink = this.add('docxkeun-ai-ink', r, 0.5, vars, left);
        const pen = this.add('docxkeun-ai-pen', { ...r, w: 0, h: 0, y: r.y + r.h / 2 }, 0, vars, left);
        if (pen) pen.style.width = pen.style.height = '9px';
        for (const el of [ink, pen]) if (el) job.els.push(el);
      }
      t += d;
    }
    return pieces[0];
  }

  /**
   * Cover the new text of the writes waiting their turn (a soft shimmer only when only formatting
   * changed). `full`: draw every cover again (the paragraphs moved); otherwise only the covers of
   * writes that started go.
   */
  private drawQueued(full = true): void {
    for (const job of this.queue) {
      if (full || job.startedAt !== undefined) {
        for (const el of job.covers ?? []) el.remove();
        job.covers = undefined;
      }
      if (job.startedAt !== undefined || job.covers) continue;
      const cls = job.ranges.length ? 'docxkeun-ai-queued' : 'docxkeun-ai-queued docxkeun-ai-queued-soft';
      job.covers = [];
      for (const r of this.writePieces(job)) {
        const el = this.add(cls, r, 0.5);
        if (el) job.covers.push(el);
      }
    }
  }

  /**
   * The marks after a change: earlier marks follow their paragraphs (and go with deleted ones), a
   * paragraph changed again is marked against its text before the first change, and new ones join.
   */
  private mergeMarks(diff: ParagraphDiff, after: string[]): Mark[] {
    const earlier = new Map(this.marks.map((m) => [m.para, m]));
    const out = new Map<number, Mark>();
    for (const [o, n] of diff.same) {
      const m = earlier.get(o);
      if (m) out.set(n, { ...m, para: n });
    }
    for (const c of diff.changes) {
      const prev = c.from !== undefined ? earlier.get(c.from) : undefined;
      if (!prev) {
        out.set(c.para, { para: c.para, ranges: c.ranges, ...(c.before !== undefined ? { before: c.before } : {}), ...(c.formatting ? { formatting: true } : {}) });
        continue;
      }
      const text = after[c.para] ?? '';
      const formatting = !!(prev.formatting || c.formatting);
      // A paragraph the AI added stays added; otherwise compare with the text before the first change.
      const d = prev.before === undefined ? { ranges: text ? ([[0, text.length]] as Array<[number, number]>) : [], cuts: [] } : diffText(prev.before, text);
      if (!d.ranges.length && !d.cuts.length && !formatting) {
        // Changed back to how it was: no mark.
        out.delete(c.para);
        continue;
      }
      out.set(c.para, { para: c.para, ranges: d.ranges, ...(prev.before !== undefined ? { before: prev.before } : {}), ...(formatting ? { formatting: true } : {}) });
    }
    return [...out.values()].sort((a, b) => a.para - b.para);
  }

  /** What a mark's tooltip says. */
  private markTitle(m: Mark): string {
    if (m.formatting && !m.ranges.length) return `Formatting changed by ${this.name}`;
    if (m.before !== undefined) return `Changed by ${this.name}. Before: ${m.before.replace(/￼/g, '').slice(0, 300) || '(empty)'}`;
    return `Added by ${this.name}`;
  }

  /** Draw the marks; those of the paragraphs in `fresh` (just changed) appear with a short animation. */
  private drawMarks(fresh: ReadonlySet<number> = new Set()): void {
    this.pass(() => {
      for (const el of this.markEls) el.remove();
      this.markEls = [];
      this.markGroups = [];
      const paras = this.paragraphs();
      let n = 0;
      // A paragraph still being written gets its mark when its write is done.
      const pending = new Set(this.queue.map((j) => j.para));
      for (const m of this.keepMarks ? this.marks : []) {
        const para = paras[m.para];
        if (pending.has(m.para) || !para) continue;
        n = this.drawMark(m, para, fresh.has(m.para), n);
      }
      this.markPaint.paint(this.markGroups);
      this.drawMap();
    });
  }

  /** A write is done: its paragraph's mark appears; the other marks stay as they are. */
  private addMark(para: number): void {
    this.pass(() => {
      const m = this.marks.find((mark) => mark.para === para);
      const p = this.paragraphs()[para];
      if (m && p && this.keepMarks) {
        const glyphs = this.markGroups.length;
        this.drawMark(m, p, true, 0);
        if (this.markGroups.length !== glyphs) this.markPaint.paint(this.markGroups);
      }
      this.drawMap();
    });
  }

  /**
   * Draw one paragraph's mark (`animate`: it just changed, so it appears with a short animation;
   * `n` staggers the animations) and return the stagger after it. Letters to colour join `markGroups`.
   */
  private drawMark(m: Mark, para: DocParagraph, animate: boolean, n: number): number {
    // Marks of the style's own kind fade (or draw) in one after another.
    const intro = (el: HTMLElement | undefined) => {
      if (!el) return;
      if (animate) {
        el.classList.add('docxkeun-ai-intro');
        el.style.setProperty('--t', `${Math.min(n++ * 90, 1500)}ms`);
      }
      this.markEls.push(el);
    };
    const lines = this.lineRects(para.el);
    const style = this.aiStyle;
    if (style === 'highlight') {
      // The changed paragraph keeps a still tint.
      for (const r of lines) intro(this.add('docxkeun-ai-mark-tint', r, 1.5));
      return n;
    }
    if (style === 'words') {
      // The changed words' letters keep the colours (the whole paragraph when only its formatting changed).
      const glyphs = m.ranges.length ? this.glyphs(para, m.ranges) : m.formatting ? this.glyphs(para) : [];
      const cls = animate ? 'docxkeun-ai-in' : undefined;
      for (const g of glyphs) {
        const delay = `${Math.min(n++ * 90, 1500)}ms`;
        this.markGroups.push({ glyphs: [g], gradient: (id) => spanGradient(id, 'docxkeun-ai-mark-words', g, cls, delay) });
      }
      if (glyphs.length) return n;
      // Only deletions in this paragraph: nothing to colour, so the margin bar marks it.
    }
    if (style === 'underline') {
      // The changed words; the whole paragraph when only its formatting changed.
      const rects = m.ranges.length ? m.ranges.flatMap(([from, to]) => this.charRects(para, from, to)) : m.formatting ? lines : [];
      for (const r of rects) intro(this.add('docxkeun-ai-mark-underline', { ...r, y: r.y + r.h - 0.2, h: 1.4 }));
      if (rects.length) return n;
      // Only deletions in this paragraph: nothing to underline, so the margin bar marks it.
    }
    // One bar per page the paragraph is on, in the left margin.
    const byPage = new Map<Page, Array<{ page: Page } & Rect>>();
    for (const l of lines) byPage.set(l.page, [...(byPage.get(l.page) ?? []), l]);
    let firstBar = true;
    for (const [page, ls] of byPage) {
      const top = Math.min(...ls.map((l) => l.y));
      const bottom = Math.max(...ls.map((l) => l.y + l.h));
      const x = Math.max(4, page.content.x - 12);
      const bar = this.add('docxkeun-ai-bar', { page, x, y: top, w: 3, h: bottom - top });
      if (!bar) continue;
      if (!animate) bar.style.animation = 'none';
      bar.title = this.markTitle(m);
      this.markEls.push(bar);
      if (firstBar && animate) {
        const spark = this.add('docxkeun-ai-spark', { page, x: x + 1.5, y: top, w: 0, h: 0 });
        if (spark) {
          spark.textContent = '✦';
          spark.style.width = spark.style.height = '12px';
          this.markEls.push(spark);
        }
      }
      firstBar = false;
    }
    return n;
  }

  /** The changed letters light up in the AI's colours for a moment (the word shimmer without marks). */
  private flash(diff: ParagraphDiff, paras: DocParagraph[]): void {
    const groups: PaintGroup[] = [];
    let n = 0;
    for (const c of diff.changes) {
      const para = paras[c.para];
      if (!para) continue;
      const glyphs = c.ranges.length ? this.glyphs(para, c.ranges) : c.cuts.length ? [] : this.glyphs(para);
      for (const g of glyphs) {
        const delay = `${Math.min(n++ * 90, 1500)}ms`;
        groups.push({ glyphs: [g], gradient: (id) => spanGradient(id, 'docxkeun-ai-flash-words', g, 'docxkeun-ai-flash', delay) });
      }
    }
    clearTimeout(this.flashTimer);
    this.flashPaint.paint(groups);
    this.flashTimer = setTimeout(() => this.flashPaint.clear(), 3200 + Math.min(n * 90, 1500) + 100);
  }

  /** Ticks on the right edge for every change, scaled to the scroll height; click to jump. */
  private drawMap(): void {
    const root = this.viewer.root;
    // Read the sizes once: reading them after adding a tick would lay out the page again per tick.
    const viewport = root.clientHeight;
    this.map.replaceChildren();
    this.map.style.height = `${viewport}px`;
    this.map.style.marginBottom = `-${viewport}px`;
    if (!this.marks.length || !this.keepMarks) return;
    const paras = this.paragraphs();
    const height = Math.max(root.scrollHeight, 1);
    const pending = new Set(this.queue.map((j) => j.para));
    for (const m of this.marks) {
      if (pending.has(m.para)) continue;
      const para = paras[m.para];
      const r = para ? this.lineRects(para.el)[0] : undefined;
      const p = r && this.at(r.page.index, r.x, r.y);
      if (!r || !p) continue;
      const tick = document.createElement('i');
      tick.style.top = `${(p.top / height) * viewport}px`;
      tick.title = this.markTitle(m);
      tick.addEventListener('click', () => root.scrollTo({ top: Math.max(0, p.top - root.clientHeight / 3), behavior: reducedMotion() ? 'auto' : 'smooth' }));
      this.map.appendChild(tick);
    }
  }

  /**
   * The viewer rebuilt its page rows (zoom, the comment column's width): redraw at the new positions.
   * @internal
   */
  rowsBuilt(): void {
    requestAnimationFrame(() => this.redraw());
  }

  private redraw(): void {
    this.pass(() => {
      // Transient animations are tied to the old positions: drop them; redraw what lasts.
      for (const el of [...this.layer.children]) {
        if (el !== this.caret && !this.markEls.includes(el as HTMLElement) && !this.shimmers.includes(el as HTMLElement)) el.remove();
      }
      this.flashPaint.clear();
      this.drawMarks();
      // Writes carry on where they were, at their paragraphs' new places.
      for (const job of this.queue) if (job.startedAt !== undefined) this.drawWrite(job);
      this.drawQueued();
      if (this.working) this.drawWorking(false);
    });
  }

  destroy(): void {
    this.flushWrites();
    this.cancelFinish();
    for (const fn of this.cleanup) fn();
    clearTimeout(this.hideTimer);
    clearTimeout(this.flashTimer);
    for (const paint of [this.workPaint, this.markPaint, this.flashPaint]) paint.remove();
    this.layer.remove();
    this.map.remove();
    this.dock.remove();
  }
}
