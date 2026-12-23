import {
	isAscii,
	resolveFontForScript,
	segmentByScript,
} from '../../text/unicode-script-detection';
import { resolveThemeFontReference } from '../default-theme';
import type { RunFormatting } from '../run-style-model';
import type { ThemeCatalog } from '../theme-model';
import type { LayoutRun } from './input';
import { DEFAULT_FONT_FAMILY } from './units';

/**
 * The font Word draws the characters of the `w:hAnsi` range with (U+0080 and above that are not
 * East Asian or complex script, private use included, ECMA-376 17.3.2.26): the run's hAnsi font,
 * else its ASCII one.
 */
export function hAnsiFont(
	latin: string,
	formatting: RunFormatting,
	theme: ThemeCatalog | undefined,
): string {
	const ref = formatting.fontTheme?.hAnsi ?? formatting.fontHAnsiTheme;
	return resolveThemeFontReference(theme, ref, 'hAnsi') || formatting.fontFamilyHAnsi || latin;
}

/** `segmentByScript` with the `w:hAnsi` font told apart from the ASCII one in the Latin groups. */
export function segmentByFontSlot(
	text: string,
	fonts: Parameters<typeof resolveFontForScript>[1] & { hAnsi: string },
): { text: string; fontFamily: string; script: string }[] {
	const pieces: { text: string; fontFamily: string; script: string }[] = [];
	// ASCII is one Latin piece in the ASCII font (the common case, measured per keystroke).
	if (text && isAscii(text)) {
		const fontFamily = resolveFontForScript('latin', fonts) ?? fonts.latin ?? fonts.hAnsi;
		return [{ text, fontFamily, script: 'latin' }];
	}
	for (const piece of segmentByScript(text)) {
		const wide = piece.script === 'latin' || piece.script === 'symbol';
		for (const char of piece.text) {
			const fontFamily =
				(wide && char.codePointAt(0)! > 0x7f
					? fonts.hAnsi
					: resolveFontForScript(piece.script, fonts)) ??
				fonts.latin ??
				fonts.hAnsi;
			const last = pieces.at(-1);
			if (last && last.fontFamily === fontFamily && last.script === piece.script) last.text += char;
			else pieces.push({ text: char, fontFamily, script: piece.script });
		}
	}
	return pieces;
}

/**
 * The English names of the East Asian Office fonts a theme lists by their localized names (M-74's
 * theme: Jpan "ＭＳ 明朝", which Word draws as MS Mincho).
 */
const LOCALIZED_EAST_ASIAN_NAMES: ReadonlyMap<string, string> = new Map([
	['ＭＳ 明朝', 'MS Mincho'],
	['ＭＳ Ｐ明朝', 'MS PMincho'],
	['ＭＳ ゴシック', 'MS Gothic'],
	['ＭＳ Ｐゴシック', 'MS PGothic'],
	['游明朝', 'Yu Mincho'],
	['游ゴシック', 'Yu Gothic'],
	['メイリオ', 'Meiryo'],
	['宋体', 'SimSun'],
	['新宋体', 'NSimSun'],
	['黑体', 'SimHei'],
	['等线', 'DengXian'],
	['微软雅黑', 'Microsoft YaHei'],
	['新細明體', 'PMingLiU'],
	['細明體', 'MingLiU'],
	['맑은 고딕', 'Malgun Gothic'],
	['바탕', 'Batang'],
	['굴림', 'Gulim'],
]);

/** The East Asian font Word takes for a `w:hint="eastAsia"` run that names none (M-74, R-hint-ea). */
const HINTED_EAST_ASIAN_FALLBACK = 'MS Mincho';

/**
 * The characters `w:hint="eastAsia"` sends to the East Asian font: the blocks from General
 * Punctuation to Dingbats (U+2000-U+27BF: punctuation, super- and subscripts, currency, letterlike
 * symbols, number forms, arrows, mathematical operators, technical symbols, enclosed
 * alphanumerics, box drawing, block elements, geometric shapes, miscellaneous symbols, dingbats),
 * the range ECMA-376 Part 1 (17.3.2.26, `rFonts`) lists as taking the `eastAsia` font under the
 * hint. Later blocks keep their usual slot.
 */
const isHintedEastAsian = (code: number) => code >= 0x2000 && code <= 0x27bf;
const HINTED_EAST_ASIAN_CHARACTER = /[\u2000-\u27bf]/u;

/**
 * `segmentByFontSlot` for a run with `w:hint="eastAsia"`: the characters {@link isHintedEastAsian}
 * accepts take the East Asian font, the others their usual slot. R-hint-ea (Word, Calibri runs): "U+2014 “ € → ✓ ■ ☐" are drawn in the East Asian
 * font (MS Mincho when the run and its theme name none), "Hx é" stay in Calibri.
 */
function hintedSegments(
	text: string,
	fonts: Parameters<typeof segmentByFontSlot>[1],
	eastAsian: string,
): { text: string; fontFamily: string; script: string }[] {
	const pieces: { text: string; fontFamily: string; script: string }[] = [];
	let rest = '';
	const flush = () => {
		if (rest) pieces.push(...segmentByFontSlot(rest, fonts));
		rest = '';
	};
	for (const char of text) {
		const code = char.codePointAt(0)!;
		if (!isHintedEastAsian(code)) {
			rest += char;
			continue;
		}
		flush();
		const last = pieces.at(-1);
		if (last?.fontFamily === eastAsian && last.script === 'eastAsia') last.text += char;
		else pieces.push({ text: char, fontFamily: eastAsian, script: 'eastAsia' });
	}
	flush();
	return pieces;
}

/** The font of each script slot of a run whose ASCII font is `latin`. */
export function scriptFonts(
	latin: string,
	formatting: RunFormatting,
	theme: ThemeCatalog | undefined,
) {
	return {
		latin,
		eastAsia:
			formatting.fontFamilyEastAsia ||
			resolveThemeFontReference(theme, formatting.fontTheme?.eastAsia, 'eastAsia') ||
			latin,
		complexScript:
			formatting.fontFamilyComplexScript ||
			resolveThemeFontReference(theme, formatting.fontTheme?.cs, 'cs') ||
			latin,
		symbol: latin,
		hAnsi: hAnsiFont(latin, formatting, theme),
	};
}

/** Split only literal source text; generated fields and objects keep their source mapping. */
export function scriptLayoutRuns(
	run: LayoutRun,
	formatting: RunFormatting,
	theme: ThemeCatalog | undefined,
): LayoutRun[] {
	if (
		formatting.forceComplexScript ||
		!run.text ||
		run.hidden ||
		run.object ||
		run.footnoteReferenceId ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length)
	)
		return [run];
	const latin = run.fontFamily || DEFAULT_FONT_FAMILY;
	const fonts = scriptFonts(latin, formatting, theme);
	const complexSize = formatting.fontSizeComplexScript ?? run.fontSizePt;
	// A right-to-left run takes its complex script font, whatever the hint (a `w:cs` run returned
	// above).
	const hinted =
		formatting.fontHint === 'eastAsia' && !run.rtl && HINTED_EAST_ASIAN_CHARACTER.test(run.text);
	if (
		!hinted &&
		fonts.hAnsi === latin &&
		fonts.eastAsia === latin &&
		fonts.complexScript === latin &&
		complexSize === run.fontSizePt
	)
		return [run];
	const { breakAfter, ...style } = run;
	const pieces: LayoutRun[] = [];
	const named = hinted
		? formatting.fontFamilyEastAsia ||
			resolveThemeFontReference(theme, formatting.fontTheme?.eastAsia, 'eastAsia')
		: undefined;
	const eastAsian = hinted
		? (named && (LOCALIZED_EAST_ASIAN_NAMES.get(named.trim()) ?? named)) ||
			HINTED_EAST_ASIAN_FALLBACK
		: undefined;
	for (const piece of eastAsian
		? hintedSegments(run.text, fonts, eastAsian)
		: segmentByFontSlot(run.text, fonts)) {
		const fontFamily = piece.fontFamily;
		const fontSizePt = piece.script === 'complexScript' ? complexSize : run.fontSizePt;
		const previous = pieces.at(-1);
		if (previous && previous.fontFamily === fontFamily && previous.fontSizePt === fontSizePt) {
			previous.text += piece.text;
			previous.sourceLength = previous.text.length;
		} else {
			pieces.push({
				...style,
				text: piece.text,
				fontFamily,
				sourceLength: piece.text.length,
				...(fontSizePt !== undefined && { fontSizePt }),
			});
		}
	}
	const last = pieces.at(-1);
	if (pieces.length === 1 && last?.fontFamily === latin && last.fontSizePt === run.fontSizePt)
		return [run];
	if (last && breakAfter) last.breakAfter = breakAfter;
	return pieces;
}
