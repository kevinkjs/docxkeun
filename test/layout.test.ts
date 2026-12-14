import { describe, expect, it } from 'vitest';
import { layoutDocument, type Page, type TextItem } from '../src/layout/index.js';
import { DocxDocument } from '../src/model/index.js';
import { buildDocx, p } from './helpers/docx.js';
import { testRegistry } from './helpers/fonts.js';

const STYLES = `
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr></w:style>`;

const LOREM = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.';

async function layout(body: string, extra: Parameters<typeof buildDocx>[0] extends infer T ? Partial<T> : never = {}) {
  const doc = await DocxDocument.open(await buildDocx({ styles: STYLES, body, ...extra }));
  return { doc, result: layoutDocument(doc, { fonts: testRegistry() }) };
}

function texts(page: Page): TextItem[] {
  return page.items.filter((i): i is TextItem => i.type === 'text');
}

function lineYs(page: Page): number[] {
  return [...new Set(texts(page).map((t) => Math.round(t.y * 100) / 100))].sort((a, b) => a - b);
}

describe('layout', () => {
  it('places the first baseline at the top margin plus the ascent', async () => {
    const { result } = await layout(p('Hello world'));
    expect(result.pages).toHaveLength(1);
    const [t] = texts(result.pages[0]!);
    expect(t!.text).toBe('Hello world');
    expect(t!.x).toBeCloseTo(72, 5);
    // Arial winAscent 1854/2048 at 11pt.
    expect(t!.y).toBeCloseTo(72 + (1854 / 2048) * 11, 3);
    expect(t!.glyphs.every((g) => g > 0)).toBe(true);
  });

  it('wraps long paragraphs within the margins and justifies', async () => {
    const { result } = await layout(p(LOREM.repeat(3), '<w:jc w:val="both"/>'));
    const page = result.pages[0]!;
    const ys = lineYs(page);
    expect(ys.length).toBeGreaterThan(5);
    // Line pitch = (winAscent + winDescent) / upem * 11pt.
    expect(ys[1]! - ys[0]!).toBeCloseTo(((1854 + 434) / 2048) * 11, 1);
    const right = 612 - 72;
    for (const y of ys.slice(0, -1)) {
      const items = texts(page).filter((t) => Math.abs(t.y - y) < 0.01);
      let end = 0;
      for (const t of items) {
        const visible = t.chars.map((c, i) => (c === ' ' ? 0 : t.xs[i]! + t.widths[i]!));
        end = Math.max(end, ...visible);
      }
      expect(end).toBeCloseTo(right, 1);
    }
  });

  it('paginates long documents and resolves page-number fields in footers', async () => {
    const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> of </w:t></w:r><w:fldSimple w:instr="NUMPAGES"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>`;
    const body = Array.from({ length: 60 }, (_, i) => p(`${i + 1}. ${LOREM}`)).join('');
    const sect = '<w:sectPr><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
    const { result } = await layout(body, {
      sectPr: sect,
      rels: [['rIdF', 'footer', 'footer1.xml']],
      parts: { 'word/footer1.xml': { data: footer, contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml' } },
    });
    const n = result.pages.length;
    expect(n).toBeGreaterThan(3);
    result.pages.forEach((page, i) => {
      const footerText = texts(page).filter((t) => t.y > 720).map((t) => t.text).join('');
      expect(footerText).toBe(`Page ${i + 1} of ${n}`);
      // Body text stays above the bottom margin.
      for (const t of texts(page).filter((t) => t.y < 700)) expect(t.y).toBeLessThanOrEqual(792 - 72);
    });
  });

  it('keeps a heading with the next paragraph', async () => {
    // Fill the page so the heading lands at the very bottom.
    const filler = Array.from({ length: 52 }, () => p('filler')).join('');
    const { result } = await layout(filler + p('Heading', '<w:pStyle w:val="Heading1"/>') + p('Body after heading'));
    expect(result.pages.length).toBe(2);
    const second = texts(result.pages[1]!).map((t) => t.text);
    expect(second).toEqual(['Heading', 'Body after heading']);
  });

  it('honours page breaks and section page sizes', async () => {
    const body = p('One') + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + p('Two', '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>') + p('Landscape');
    const sect = '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>';
    const { result } = await layout(body, { sectPr: sect });
    expect(result.pages.map((pg) => [pg.width, pg.height])).toEqual([
      [612, 792],
      [612, 792],
      [792, 612],
    ]);
    expect(texts(result.pages[2]!)[0]!.x).toBeCloseTo(36, 3);
  });

  it('records link areas, bookmark anchors, comment areas and permission ranges', async () => {
    const body =
      '<w:p><w:bookmarkStart w:id="0" w:name="target"/><w:r><w:t>Anchor</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>' +
      '<w:p><w:hyperlink r:id="rIdL"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>External</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> and </w:t></w:r><w:hyperlink w:anchor="target"><w:r><w:t>internal</w:t></w:r></w:hyperlink></w:p>' +
      '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>commented</w:t></w:r><w:commentRangeEnd w:id="1"/><w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t xml:space="preserve"> editable</w:t></w:r><w:permEnd w:id="5"/></w:p>';
    const { result } = await layout(body, { rels: [['rIdL', 'hyperlink', 'https://example.com', true]] });
    const page = result.pages[0]!;
    expect(page.links.map((l) => l.target)).toEqual([{ url: 'https://example.com', anchor: undefined, tooltip: undefined }, { url: undefined, anchor: 'target', tooltip: undefined }]);
    expect(page.links[0]!.w).toBeGreaterThan(30);
    expect(result.anchors.get('target')).toMatchObject({ page: 0, y: 72 });
    const comment = page.comments.filter((c) => c.w > 0);
    expect(comment).toHaveLength(1);
    expect(result.commentAnchors.get('1')?.page).toBe(0);
    expect(page.perms).toHaveLength(1);
    expect(page.perms[0]).toMatchObject({ id: '5', group: 'everyone' });
    // The underline of the hyperlink is drawn.
    expect(page.items.some((i) => i.type === 'line' && i.color === '0563C1')).toBe(true);
  });

  it('lays out tables with borders, spans and repeated header rows', async () => {
    const row = (a: string, b: string, header = false) => `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}<w:tc>${p(a)}</w:tc><w:tc>${p(b)}</w:tc></w:tr>`;
    const rows = Array.from({ length: 70 }, (_, i) => row(`r${i}`, `value ${i}`)).join('');
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${row('Name', 'Value', true)}${rows}</w:tbl><w:p/>`;
    const { result } = await layout(tbl);
    expect(result.pages.length).toBe(2);
    const first = texts(result.pages[0]!).map((t) => t.text);
    const second = texts(result.pages[1]!).map((t) => t.text);
    expect(first.slice(0, 2)).toEqual(['Name', 'Value']);
    expect(second.slice(0, 2)).toEqual(['Name', 'Value']);
    const cellText = texts(result.pages[0]!).find((t) => t.text === 'r0')!;
    expect(cellText.x).toBeCloseTo(72 + 5.4, 3);
    const lines = result.pages[0]!.items.filter((i) => i.type === 'line');
    expect(lines.length).toBeGreaterThan(100);
  });

  it('numbers list items and aligns text at the hanging indent', async () => {
    const numbering = `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`;
    const item = (t: string) => p(t, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    const { result } = await layout(item('First') + item('Second'), { numbering });
    const t = texts(result.pages[0]!);
    expect(t.map((x) => x.text)).toEqual(['1.', 'First', '2.', 'Second']);
    expect(t[0]!.x).toBeCloseTo(72 + 18, 3);
    expect(t[1]!.x).toBeCloseTo(72 + 36, 3);
  });

  it('applies tab stops with leaders', async () => {
    const body = p('Chapter\tText', '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs>').replace('Chapter\tText', 'Chapter</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>12');
    const { result } = await layout(body);
    const t = texts(result.pages[0]!);
    const num = t.find((x) => x.text === '12')!;
    expect(num.xs[1]! + num.widths[1]!).toBeCloseTo(72 + 468, 3);
    expect(t.some((x) => /^\.+$/.test(x.text))).toBe(true);
  });
});

describe('characters no registered font has', () => {
  // The bundled fonts have no Chinese, Japanese or Korean glyphs. The viewer draws those with a font
  // installed on the system, a full em wide (half for halfwidth forms); measuring them as the missing-glyph
  // box of the run's font (Carlito: 0.507 em) made them overlap.
  it('measures CJK characters as wide as a CJK font draws them', async () => {
    const { result } = await layout(p('股东名册あア，１한ｱA', '', '<w:rFonts w:eastAsia="Calibri"/>'));
    const widths = new Map(texts(result.pages[0]!).flatMap((t) => t.chars.map((c, i) => [c, t.widths[i]!] as const)));
    for (const c of '股东名册あア，１한') expect(widths.get(c), c).toBeCloseTo(11, 5);
    expect(widths.get('ｱ')).toBeCloseTo(5.5, 5);
    // Text the font has keeps its own width: Liberation Sans (for Arial) 'A' is 1366/2048 em.
    expect(widths.get('A')).toBeCloseTo((1366 / 2048) * 11, 3);
  });
});

describe('justified Chinese and Japanese text', () => {
  // Word fills a justified line of East Asian text by spreading the extra room over the gaps after its
  // characters as well as over its spaces, so the few spaces don't open up and lines without one fill too.
  const RIGHT = 612 - 72;
  const SPACE = (569 / 2048) * 11; // Liberation Sans space at 11pt
  const KANA = 'あいうえおかきくけこ';
  const isCjk = (c: string) => c.codePointAt(0)! >= 0x3000;
  const arial = testRegistry().resolve('Arial', false, false)!.face.font;
  const natural = (c: string) => (arial.advance(arial.glyphId(c.codePointAt(0)!)) / arial.unitsPerEm) * 11;

  function lines(page: Page) {
    return lineYs(page).map((y) =>
      texts(page)
        .filter((t) => Math.abs(t.y - y) < 0.01)
        .flatMap((t) => t.chars.map((c, i) => ({ c, x: t.xs[i]!, width: t.widths[i]! }))),
    );
  }

  it('fills each full line, spreading the room evenly over the gaps after the characters and the space', async () => {
    // 100 kana of 11pt and one space: 42 kana and the space fill the first line, 42 kana the second.
    const text = `${KANA.repeat(3)} ${KANA.repeat(7)}`;
    const { result } = await layout(p(text, '<w:jc w:val="both"/>', '<w:rFonts w:eastAsia="Calibri"/>'));
    const [first, second, last] = lines(result.pages[0]!);
    expect([first!.length, second!.length]).toEqual([43, 42]);
    for (const line of [first!, second!]) {
      const end = line.at(-1)!;
      expect(end.x + end.width).toBeCloseTo(RIGHT, 3);
      // Every gap gets the same share: after each character but the last, and at the space.
      const added = line.slice(0, -1).map((g) => g.width - (g.c === ' ' ? SPACE : 11));
      for (const a of added) expect(a).toBeCloseTo((468 - 42 * 11 - (line.length === 43 ? SPACE : 0)) / (line.length - 1), 5);
      expect(end.width).toBeCloseTo(11, 5);
    }
    // The last line keeps its natural spacing.
    for (const g of last!) expect(g.width).toBeCloseTo(11, 5);
  });

  it('keeps Latin words in a Japanese line tight, adding room only after East Asian characters and at spaces', async () => {
    const text = `${KANA.repeat(2)}5,000 Kcal/Kg${KANA.repeat(5)}`;
    const { result } = await layout(p(text, '<w:jc w:val="both"/>', '<w:rFonts w:eastAsia="Calibri"/>'));
    const [first] = lines(result.pages[0]!);
    const end = first!.at(-1)!;
    expect(end.x + end.width).toBeCloseTo(RIGHT, 3);
    for (const g of first!) if (!isCjk(g.c) && g.c !== ' ') expect(g.width, g.c).toBeCloseTo(natural(g.c), 5);
    const space = first!.find((g) => g.c === ' ')!;
    const kana = first!.filter((g) => isCjk(g.c)).slice(0, -1);
    expect(space.width - SPACE).toBeCloseTo(kana[0]!.width - 11, 5);
    expect(kana[0]!.width).toBeGreaterThan(11);
  });

  it('leaves justified Latin text spreading its room over the spaces only', async () => {
    const { result } = await layout(p(LOREM, '<w:jc w:val="both"/>'));
    const [first] = lines(result.pages[0]!);
    const letters = first!.filter((g) => g.c !== ' ');
    for (const g of letters) expect(g.width, g.c).toBeCloseTo(natural(g.c), 5);
  });
});
