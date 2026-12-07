/**
 * Re-using paragraph layout between runs. Measuring characters and breaking lines is most of
 * layout's time; a paragraph whose content, width and surroundings are unchanged since the last
 * run gets its previous atoms and lines back, so typing re-measures only the paragraph typed in.
 *
 * A paragraph is found by its XML element, or else by its content: a document opened again (the
 * live preview reloading a file the AI changed) has new elements for the same paragraphs.
 */
import type { DocParagraph, Inline } from '../model/content.js';
import type { XmlElement } from '../xml/index.js';
import { shareBidi } from './bidi.js';
import type { Atom, Fragment, Line } from './lines.js';

/** @internal */
export interface CachedParagraph {
  atoms: Atom[];
  lines: Line[];
  /** The range tracker's state after the paragraph. */
  trackerAfter: unknown;
}

/** @internal What a run's layout depends on besides each paragraph's own content. */
export interface CacheOwners {
  fonts: unknown;
  faceCount: number;
  /** Theme, styles and numbering: compared by identity, then by `fingerprint()` when they are new objects. */
  definitions: readonly unknown[];
  fingerprint: () => string;
}

interface Entry {
  key: string;
  value: CachedParagraph;
  /** The inlines the value's atoms and lines point at. */
  inlines: readonly Inline[];
  /** May be reused by content for another paragraph (no link involved: links are tied to their element). */
  portable: boolean;
}

/** Keep one per document and pass it to every `layoutDocument` call (the viewer does). */
export class LayoutCache {
  private paragraphs = new WeakMap<XmlElement, Entry>();
  /** Portable entries of the previous run, by content key. */
  private previous = new Map<string, Entry>();
  /** Portable entries used or made in this run. */
  private current = new Map<string, Entry>();
  private fonts: unknown;
  private faceCount = -1;
  private definitions: readonly unknown[] = [];
  private fingerprint: string | undefined;
  hits = 0;
  misses = 0;

  /** @internal Start a run: anything resolved against other fonts, theme, styles or numbering is dropped. */
  begin(owners: CacheOwners): void {
    let drop = owners.fonts !== this.fonts || owners.faceCount !== this.faceCount;
    if (owners.definitions.length !== this.definitions.length || owners.definitions.some((d, i) => d !== this.definitions[i])) {
      // New objects (a document opened again, or definitions re-read after an edit): compare what they say.
      const fingerprint = owners.fingerprint();
      if (fingerprint !== this.fingerprint) drop = true;
      this.fingerprint = fingerprint;
      this.definitions = owners.definitions;
    }
    this.fonts = owners.fonts;
    this.faceCount = owners.faceCount;
    if (drop) this.clear();
    this.previous = this.current;
    this.current = new Map();
    this.hits = 0;
    this.misses = 0;
  }

  /** @internal */
  get(para: DocParagraph, key: string): CachedParagraph | undefined {
    const own = this.paragraphs.get(para.el);
    let entry = own && own.key === key ? own : undefined;
    if (!entry) {
      const other = this.previous.get(key);
      if (other && other.inlines.length === para.inlines.length) {
        entry = rebind(other, para);
        this.paragraphs.set(para.el, entry);
      }
    }
    if (!entry) {
      this.misses++;
      return undefined;
    }
    this.hits++;
    if (entry.portable) this.current.set(key, entry);
    return entry.value;
  }

  /** @internal */
  set(para: DocParagraph, key: string, value: CachedParagraph, portable: boolean): void {
    const entry: Entry = { key, value, inlines: para.inlines, portable };
    this.paragraphs.set(para.el, entry);
    if (portable) this.current.set(key, entry);
  }

  clear(): void {
    this.paragraphs = new WeakMap();
    this.previous = new Map();
    this.current = new Map();
  }
}

/**
 * The entry's layout for another paragraph with the same content: atoms and fragments that point
 * at an inline are copied to point at the paragraph's own (equal keys mean the inlines line up
 * one for one). The cached arrays are left as they are; they may be used again.
 */
function rebind(entry: Entry, para: DocParagraph): Entry {
  const map = new Map<Inline, Inline>();
  entry.inlines.forEach((inline, i) => map.set(inline, para.inlines[i]!));
  const to = <T extends { inline?: Inline }>(x: T): T => (x.inline ? { ...x, inline: map.get(x.inline) ?? x.inline } : x);
  const atoms = entry.value.atoms.map((a) => (a.kind === 'char' || a.kind === 'image' || a.kind === 'float' ? to(a) : a));
  shareBidi(entry.value.atoms, atoms);
  const fragment = (f: Fragment): Fragment => (f.kind === 'text' || f.kind === 'image' || f.kind === 'float' ? to(f) : f);
  const lines = entry.value.lines.map((l) => ({ ...l, fragments: l.fragments.map(fragment) }));
  return { key: entry.key, value: { atoms, lines, trackerAfter: entry.value.trackerAfter }, inlines: para.inlines, portable: entry.portable };
}

const isXml = (v: unknown): boolean => !!v && typeof v === 'object' && (v as { type?: unknown }).type === 'element' && Array.isArray((v as { children?: unknown }).children);

/** Everything about a paragraph that its atoms and lines depend on (XML nodes left out: their content is in the model). */
export function paragraphKey(para: DocParagraph, parts: unknown[]): string {
  return JSON.stringify(parts) + JSON.stringify(para, (_k, v: unknown) => (isXml(v) ? undefined : v));
}
