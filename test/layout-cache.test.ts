import { describe, expect, it } from 'vitest';
import { DocxEditor } from '../src/api/index.js';
import { LayoutCache, layoutDocument, type LayoutResult, type TextItem } from '../src/layout/index.js';
import type { DocParagraph, LinkStartInline } from '../src/model/content.js';
import { linkSource } from '../src/model/fields.js';
import { DocxDocument } from '../src/model/index.js';
import { buildDocx, p } from './helpers/docx.js';
import { floating } from './helpers/drawings.js';
import { testRegistry } from './helpers/fonts.js';
import { allInlines, inlineSources } from './helpers/inlines.js';

const fonts = testRegistry();

/** Page items reduced to what a reader sees. */
function snapshot(result: LayoutResult) {
  return result.pages.map((page) => ({
    items: page.items.map((i) => (i.type === 'text' ? `${i.text}@${i.x.toFixed(2)},${i.y.toFixed(2)}` : i.type)),
    comments: page.comments.map((c) => `${c.id}@${c.x.toFixed(1)},${c.y.toFixed(1)}`),
  }));
}

const lorem = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.';
const numbering =
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
const item = (text: string) => p(text, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');

describe('layout cache', () => {
  it('gives the same pages as a fresh layout after edits', async () => {
    const body =
      p(`Intro ${lorem}`) +
      '<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>Commented start. </w:t></w:r></w:p>' +
      p(lorem) +
      '<w:p><w:r><w:t>Commented end.</w:t></w:r><w:commentRangeEnd w:id="7"/></w:p>' +
      Array.from({ length: 30 }, (_, i) => item(`Item ${i} ${lorem}`)).join('') +
      Array.from({ length: 30 }, (_, i) => p(`Tail ${i} ${lorem}`)).join('');
    const doc = await DocxDocument.open(await buildDocx({ body, numbering }));
    const cache = new LayoutCache();
    layoutDocument(doc, { fonts, cache });
    const editor = new DocxEditor(doc);
    // A new list item shifts every later number; a longer paragraph pushes the rest down.
    editor.splitParagraph(editor.find('Item 2 ')[0]!.end);
    editor.insertText(editor.find('Tail 3 ')[0]!.end, `${lorem} ${lorem} `);
    const cached = layoutDocument(doc, { fonts, cache });
    // Items after the split get new numbers, so only they and the two edited paragraphs are laid out again.
    expect(cache.misses).toBe(30);
    expect(cache.hits).toBe(35);
    expect(snapshot(cached)).toEqual(snapshot(layoutDocument(doc, { fonts })));
  });

  it('starts over when styles change', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>';
    const doc = await DocxDocument.open(await buildDocx({ body: p(lorem) + p(lorem), styles }));
    const cache = new LayoutCache();
    layoutDocument(doc, { fonts, cache });
    const sz = doc.xmlSync(doc.parts.styles!)!;
    const szEl = JSON.stringify(sz).includes('"w:sz"');
    expect(szEl).toBe(true);
    // Make the default size bigger.
    const walk = (n: { name?: string; attrs?: Record<string, string>; children?: unknown[] }): void => {
      if (n.name === 'w:sz') n.attrs!['w:val'] = '40';
      for (const c of n.children ?? []) walk(c as never);
    };
    walk(sz.root as never);
    doc.touch(doc.parts.styles!);
    const after = layoutDocument(doc, { fonts, cache });
    expect(cache.hits).toBe(0);
    expect(snapshot(after)).toEqual(snapshot(layoutDocument(doc, { fonts })));
  });
});

const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
const table = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('Cell A')}${cell('Cell B')}</w:tr></w:tbl>`;
const paras = (change?: number) => Array.from({ length: 12 }, (_, i) => p(i === change ? `Para ${i} changed ${lorem}` : `Para ${i} ${lorem}`)).join('');
const reloadBody = (change?: number) => paras(change) + p('Same') + p('Same') + table + p('After the table');

/** Lay out `first` with a new cache, then `second` with the same cache. */
async function twice(first: Uint8Array, second: Uint8Array) {
  const cache = new LayoutCache();
  layoutDocument(await DocxDocument.open(first), { fonts, cache });
  const laidOut = cache.misses;
  const copy = await DocxDocument.open(second);
  const result = layoutDocument(copy, { fonts, cache });
  return { cache, laidOut, copy, result };
}

describe('layout cache across documents', () => {
  it('reuses every paragraph of a reloaded copy, pointing at the new document', async () => {
    const bytes = await buildDocx({ body: reloadBody() });
    const { cache, laidOut, copy, result } = await twice(bytes, bytes);
    expect(cache.misses).toBe(0);
    expect(cache.hits).toBe(laidOut);
    expect(snapshot(result)).toEqual(snapshot(layoutDocument(copy, { fonts })));
    const mine = allInlines(copy);
    const sources = inlineSources(result);
    expect(sources.length).toBeGreaterThan(0);
    for (const s of sources) expect(mine.has(s)).toBe(true);
    // Two paragraphs with the same text each point at their own inlines.
    const same = result.pages.flatMap((pg) => pg.items).filter((i): i is TextItem => i.type === 'text' && i.text.startsWith('Same'));
    expect(same).toHaveLength(2);
    expect(new Set(same.map((i) => i.source!.inline)).size).toBe(2);
  });

  it('lays out again only the paragraph that changed in a reloaded copy', async () => {
    const { cache, laidOut } = await twice(await buildDocx({ body: reloadBody() }), await buildDocx({ body: reloadBody(5) }));
    expect(cache.misses).toBe(1);
    expect(cache.hits).toBe(laidOut - 1);
  });

  it('starts over when a reloaded copy has other styles', async () => {
    const styles = (sz: number) => `<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="${sz}"/></w:rPr></w:rPrDefault></w:docDefaults>`;
    const { cache } = await twice(await buildDocx({ body: reloadBody(), styles: styles(22) }), await buildDocx({ body: reloadBody(), styles: styles(40) }));
    expect(cache.hits).toBe(0);
  });

  it('keeps paragraphs for reuse by content only from the last run', async () => {
    const a = await buildDocx({ body: reloadBody() });
    const b = await buildDocx({ body: Array.from({ length: 12 }, (_, i) => p(`Other ${i} ${lorem}`)).join('') });
    const cache = new LayoutCache();
    layoutDocument(await DocxDocument.open(a), { fonts, cache });
    layoutDocument(await DocxDocument.open(b), { fonts, cache });
    layoutDocument(await DocxDocument.open(a), { fonts, cache });
    expect(cache.hits).toBe(0);
  });

  it('lays out a paragraph with a hyperlink again after a reload, tied to the new link', async () => {
    const body = p('Before') + '<w:p><w:hyperlink w:anchor="end"><w:r><w:t>Go to the end</w:t></w:r></w:hyperlink></w:p>' + p('After');
    const bytes = await buildDocx({ body });
    const { cache, copy, result } = await twice(bytes, bytes);
    expect(cache.misses).toBe(1);
    const area = result.pages[0]!.links[0]!;
    const start = (copy.body().blocks[1] as DocParagraph).inlines.find((i): i is LinkStartInline => i.kind === 'linkStart')!;
    expect(linkSource(area.target)).toBe(start.el);
  });

  it('breaks a reused right-to-left paragraph around a floating picture as a fresh layout does', async () => {
    const body = `<w:p><w:pPr><w:bidi/></w:pPr>${floating({ wrap: '<wp:wrapSquare wrapText="bothSides"/>' })}<w:r><w:rPr><w:rtl/></w:rPr><w:t>${'سلام عليكم '.repeat(60)}</w:t></w:r></w:p>`;
    const bytes = await buildDocx({ body });
    const { cache, copy, result } = await twice(bytes, bytes);
    expect(cache.misses).toBe(0);
    expect(snapshot(result)).toEqual(snapshot(layoutDocument(copy, { fonts })));
  });

  it('lays out equations again after a reload: how they look is in their XML, not their key', async () => {
    const equation = (jc: string, color: string) =>
      `<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr><m:oMath><m:r><w:rPr><w:color w:val="${color}"/></w:rPr><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara></w:p>`;
    const bytes = await buildDocx({ body: equation('left', 'FF0000') + equation('right', '000000') });
    const { copy, result } = await twice(bytes, bytes);
    const items = (r: LayoutResult) => r.pages[0]!.items.map((i) => JSON.stringify(i, (k, v: unknown) => (k === 'source' || k === 'inline' ? undefined : v)));
    expect(items(result)).toEqual(items(layoutDocument(copy, { fonts })));
  });
});
