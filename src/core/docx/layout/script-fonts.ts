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
	const fonts = {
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
	const complexSize = formatting.fontSizeComplexScript ?? run.fontSizePt;
	if (
		fonts.hAnsi === latin &&
		fonts.eastAsia === latin &&
		fonts.complexScript === latin &&
		complexSize === run.fontSizePt
	)
		return [run];
	const { breakAfter, ...style } = run;
	const pieces: LayoutRun[] = [];
	for (const piece of segmentByFontSlot(run.text, fonts)) {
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
