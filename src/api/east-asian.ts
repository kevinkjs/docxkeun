/**
 * Chinese, Japanese and Korean text in edits. New text copies the formatting of the text it
 * replaces, and text written in Latin letters often names a Latin font (Calibri) for East Asian
 * text too, with an English language. LibreOffice then shows the new text as boxes, or leaves it out
 * of PDFs, and Word picks the wrong fonts. So a new run of East Asian text gets the text's East Asian
 * language, and a font for it when its own East Asian font is not one, as Word does when someone
 * types with an East Asian input method.
 */
import { parseRunProps } from '../model/props.js';
import type { StyleSheet } from '../model/styles.js';
import type { Theme } from '../model/theme.js';
import { attr, el, firstChild, insertOrdered, type XmlElement } from '../xml/index.js';
import { RPR_ORDER } from './positions.js';

const EAST_ASIAN = /[ᄀ-ᇿ⺀-鿿ꥠ-꥿가-퟿豈-﫿︰-﹏＀-￯\u{20000}-\u{3fffd}]/u;
const KANA = /[぀-ヿㇰ-ㇿｦ-ﾟ]/;
const HANGUL = /[ᄀ-ᇿ㄰-㆏ꥠ-꥿가-퟿ﾠ-ￜ]/;

/** Whether text has Chinese, Japanese or Korean characters (including their punctuation and fullwidth forms). */
export function hasEastAsianText(text: string): boolean {
  return EAST_ASIAN.test(text);
}

/**
 * The East Asian language of text, from its script: kana makes it Japanese, Hangul Korean. Text of
 * Chinese characters alone (Japanese and Korean use them too) keeps `current` when that is a Chinese,
 * Japanese or Korean language, and is otherwise Chinese. Undefined for text without East Asian characters.
 */
export function eastAsianLanguage(text: string, current?: string): string | undefined {
  if (!EAST_ASIAN.test(text)) return undefined;
  const lang = current?.toLowerCase();
  if (KANA.test(text)) return lang?.startsWith('ja') ? current : 'ja-JP';
  if (HANGUL.test(text)) return lang?.startsWith('ko') ? current : 'ko-KR';
  return lang && /^(ja|ko|zh)\b/.test(lang) ? current : 'zh-CN';
}

/** The script a theme lists fonts by (`<a:font script>`), for a language. */
function scriptOf(lang: string): string {
  const l = lang.toLowerCase();
  if (l.startsWith('ja')) return 'Jpan';
  if (l.startsWith('ko')) return 'Hang';
  return /^zh-(tw|hk|mo|hant)/.test(l) ? 'Hant' : 'Hans';
}

/** The fonts Office's own theme lists for each script, for themes that list none. */
const OFFICE_FONTS: Record<string, { minor: string; major: string }> = {
  Jpan: { minor: '游明朝', major: '游ゴシック Light' },
  Hans: { minor: '等线', major: '等线 Light' },
  Hant: { minor: '新細明體', major: '新細明體' },
  Hang: { minor: '맑은 고딕', major: '맑은 고딕' },
};

const EAST_ASIAN_FONT =
  /^(ms (p|ui )?(mincho|gothic)|yu (mincho|gothic)|meiryo|hiragino|osaka|biz ud|hg|ipa|simsun|nsimsun|simhei|simkai|kaiti|fangsong|microsoft (yahei|jhenghei)|dengxian|p?mingliu|dfkai|st(song|heiti|kaiti|fangsong|xihei|zhongsong)|pingfang|heiti|songti|lisong|biaukai|malgun|batang|gulim|dotum|gungsuh|nanum|apple ?sd|applemyungjo|arial unicode|source han|noto (sans|serif) (cjk|jp|sc|tc|hk|kr))/i;

/** Whether a font is one made for Chinese, Japanese or Korean text (by its name). */
export function isEastAsianFont(name: string): boolean {
  return EAST_ASIAN.test(name) || EAST_ASIAN_FONT.test(name.trim());
}

export interface EastAsianRunContext {
  styles: StyleSheet;
  theme: Theme;
  /** Style of the paragraph the run goes in. */
  paragraphStyle?: string;
  /** The text's East Asian language (see `eastAsianLanguage`). */
  language: string;
}

/**
 * Give a new run of East Asian text its language, and a font for it from the theme (or Office's)
 * when the East Asian font it gets from its formatting and styles is not one. A font from the theme
 * by reference (`w:eastAsiaTheme`) is left to Word, which picks it by the language. Returns whether
 * the run changed.
 */
export function fitEastAsianRun(run: XmlElement, ctx: EastAsianRunContext): boolean {
  let rPr = firstChild(run, 'w:rPr');
  const direct = parseRunProps(rPr);
  // The run's own East Asian font, when it names one, comes before any the styles give (by name or theme).
  const own = direct.fonts?.eastAsia || direct.fonts?.eastAsiaTheme;
  const fonts = (own ? direct : ctx.styles.resolveRun(ctx.paragraphStyle, direct)).fonts ?? {};
  const needsFont = !fonts.eastAsiaTheme && !(fonts.eastAsia && isEastAsianFont(fonts.eastAsia));
  const lang = firstChild(rPr, 'w:lang');
  if (!needsFont && attr(lang, 'w:eastAsia') === ctx.language) return false;
  if (!rPr) {
    rPr = el('w:rPr');
    run.children.unshift(rPr);
  }
  if (needsFont) {
    const script = scriptOf(ctx.language);
    const major = /^major/.test(fonts.asciiTheme ?? fonts.hAnsiTheme ?? '');
    const scheme = major ? ctx.theme.major : ctx.theme.minor;
    const font = scheme.scripts?.[script] ?? OFFICE_FONTS[script]![major ? 'major' : 'minor'];
    const rFonts = firstChild(rPr, 'w:rFonts');
    if (rFonts) {
      delete rFonts.attrs['w:eastAsiaTheme'];
      rFonts.attrs['w:eastAsia'] = font;
    } else {
      insertOrdered(rPr, el('w:rFonts', { 'w:eastAsia': font }), RPR_ORDER);
    }
  }
  if (lang) lang.attrs['w:eastAsia'] = ctx.language;
  else insertOrdered(rPr, el('w:lang', { 'w:eastAsia': ctx.language }), RPR_ORDER);
  return true;
}
