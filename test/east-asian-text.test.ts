import { describe, expect, it } from 'vitest';
import { DocxEditor } from '../src/api/index.js';
import { DocxDocument, type DocParagraph } from '../src/model/index.js';
import { attr, findAll, firstChild, type XmlElement } from '../src/xml/index.js';
import { buildDocx } from './helpers/docx.js';

// Office's theme: no single East Asian font, one per script (as Word writes it).
const THEME =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:fontScheme name="Office">' +
  '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="游ゴシック Light"/><a:font script="Hans" typeface="等线 Light"/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="游明朝"/><a:font script="Hans" typeface="等线"/></a:minorFont>' +
  '</a:fontScheme></a:themeElements></a:theme>';

const LATIN = '<w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>';

async function open(body: string, options: { theme?: boolean; styles?: string; trackChanges?: boolean } = {}) {
  const doc = await DocxDocument.open(
    await buildDocx({
      body,
      styles: options.styles,
      ...(options.theme === false
        ? {}
        : { parts: { 'word/theme/theme1.xml': { data: THEME, contentType: 'application/vnd.openxmlformats-officedocument.theme+xml' } }, rels: [['rIdTheme', 'theme', 'theme/theme1.xml']] }),
    }),
  );
  return { doc, editor: new DocxEditor(doc, undefined, { trackChanges: options.trackChanges, author: 'Claude' }) };
}

/** The runs with visible text after saving and opening again: their text, East Asian font and language, and Latin font. */
async function runs(doc: DocxDocument) {
  const reopened = await DocxDocument.open(await doc.save());
  return findAll(reopened.xmlSync('word/document.xml')!.root, 'w:r')
    .filter((r) => findAll(r, 'w:t').length > 0)
    .map((r: XmlElement) => {
      const rPr = firstChild(r, 'w:rPr');
      const fonts = firstChild(rPr, 'w:rFonts');
      return {
        text: findAll(r, 'w:t').map((t) => (t.children[0] as { value: string } | undefined)?.value ?? '').join(''),
        eastAsia: attr(fonts, 'w:eastAsia'),
        ascii: attr(fonts, 'w:ascii'),
        lang: attr(firstChild(rPr, 'w:lang'), 'w:eastAsia'),
        bold: !!firstChild(rPr, 'w:b'),
      };
    });
}

const firstParagraph = (doc: DocxDocument) => doc.body().blocks[0] as DocParagraph;

// LibreOffice shows Chinese and Japanese text in a run whose East Asian font is a Latin one (Calibri)
// as boxes, or not at all in PDF; Word picks fonts for it by the run's East Asian language.
describe('East Asian text written over Latin formatting', () => {
  for (const trackChanges of [false, true]) {
    it(`gets the theme's font for its language and the language itself${trackChanges ? ' (tracked)' : ''}`, async () => {
      const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}<w:b/></w:rPr><w:t>DERIVATIVE CONTRACT</w:t></w:r></w:p>`, { trackChanges });
      editor.replaceRange(editor.paragraphRange(firstParagraph(doc))!, '個別契約書（デリバティブ契約）');
      expect(await runs(doc)).toEqual([{ text: '個別契約書（デリバティブ契約）', eastAsia: '游明朝', ascii: 'Calibri', lang: 'ja-JP', bold: true }]);
    });
  }

  it('takes the language from the whole edit, so words of Chinese characters alone stay Japanese', async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t xml:space="preserve">(the </w:t></w:r><w:r><w:rPr>${LATIN}<w:b/></w:rPr><w:t>Seller</w:t></w:r><w:r><w:rPr>${LATIN}</w:rPr><w:t>)</w:t></w:r></w:p>`);
    const [plain, bold] = firstParagraph(doc).inlines.flatMap((i) => (i.kind === 'text' ? [i.run] : []));
    editor.replaceRange(editor.paragraphRange(firstParagraph(doc))!, [
      { text: '以下「', like: plain },
      { text: '売主', like: bold },
      { text: '」という。', like: plain },
    ]);
    expect((await runs(doc)).map((r) => [r.text, r.eastAsia, r.lang, r.bold])).toEqual([
      ['以下「', '游明朝', 'ja-JP', false],
      ['売主', '游明朝', 'ja-JP', true],
      ['」という。', '游明朝', 'ja-JP', false],
    ]);
  });

  it('makes text of Chinese characters alone Chinese', async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Register of Shareholders</w:t></w:r></w:p>`);
    editor.replaceRange(editor.paragraphRange(firstParagraph(doc))!, '股东名册');
    expect(await runs(doc)).toMatchObject([{ text: '股东名册', eastAsia: '等线', lang: 'zh-CN' }]);
  });

  it("uses Office's font when the theme names none for the language", async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Agreement</w:t></w:r></w:p><w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Contract</w:t></w:r></w:p>`, { theme: false });
    const [one, two] = doc.body().blocks as DocParagraph[];
    editor.replaceRange(editor.paragraphRange(one!)!, '계약서');
    editor.replaceRange(editor.paragraphRange(two!)!, '契約書です');
    expect((await runs(doc)).map((r) => [r.text, r.eastAsia, r.lang])).toEqual([
      ['계약서', '맑은 고딕', 'ko-KR'],
      ['契約書です', '游明朝', 'ja-JP'],
    ]);
  });

  it('keeps an East Asian font the run already gets, from itself or the document defaults', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="DengXian" w:hAnsi="Times New Roman"/></w:rPr></w:rPrDefault></w:docDefaults>';
    const { doc, editor } = await open(
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>One</w:t></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="MS Mincho" w:hAnsi="Calibri"/></w:rPr><w:t>Two</w:t></w:r></w:p>`,
      { styles },
    );
    const [one, two] = doc.body().blocks as DocParagraph[];
    editor.replaceRange(editor.paragraphRange(one!)!, '売主');
    editor.replaceRange(editor.paragraphRange(two!)!, '買主です');
    expect((await runs(doc)).map((r) => [r.text, r.eastAsia, r.lang])).toEqual([
      ['売主', undefined, 'zh-CN'],
      ['買主です', 'MS Mincho', 'ja-JP'],
    ]);
  });

  it('makes Chinese characters alone Japanese in a document with Japanese text, over an English language', async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:t>契約書です</w:t></w:r></w:p><w:p><w:r><w:rPr>${LATIN}<w:lang w:val="en-US" w:eastAsia="en-US"/></w:rPr><w:t>Quantity</w:t></w:r></w:p>`);
    editor.replaceRange(editor.paragraphRange(doc.body().blocks[1] as DocParagraph)!, '数量');
    expect((await runs(doc)).at(-1)).toMatchObject({ text: '数量', eastAsia: '游明朝', lang: 'ja-JP' });
  });

  it("puts the run's own Latin East Asian font right even when a style picks the theme's", async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults>';
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Seller</w:t></w:r></w:p>`, { styles });
    editor.replaceRange(editor.paragraphRange(firstParagraph(doc))!, '売主です');
    expect(await runs(doc)).toMatchObject([{ text: '売主です', eastAsia: '游明朝', lang: 'ja-JP' }]);
  });

  it('applies to typed text too', async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Hello</w:t></w:r></w:p>`);
    const range = editor.paragraphRange(firstParagraph(doc))!;
    editor.insertText(range.end, 'こんにちは');
    expect((await runs(doc)).map((r) => [r.text, r.eastAsia, r.lang])).toEqual([
      ['Hello', 'Calibri', undefined],
      ['こんにちは', '游明朝', 'ja-JP'],
    ]);
  });

  it('leaves Latin text as it was', async () => {
    const { doc, editor } = await open(`<w:p><w:r><w:rPr>${LATIN}</w:rPr><w:t>Seller</w:t></w:r></w:p>`);
    editor.replaceRange(editor.paragraphRange(firstParagraph(doc))!, 'Buyer');
    expect(await runs(doc)).toEqual([{ text: 'Buyer', eastAsia: 'Calibri', ascii: 'Calibri', lang: undefined, bold: false }]);
  });
});
