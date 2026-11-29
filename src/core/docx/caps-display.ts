/**
 * The text Word draws for All caps (`w:caps`) and Small caps (`w:smallCaps`). Word 16 drops the
 * accents of the letters the formatting capitalises when the run's language is French (France):
 * "Procédure" in All caps reads PROCEDURE in fr-FR but PROCÉDURE in fr-CA and en-US, and capitals
 * typed as such keep theirs. Print Layout and the PDF export share this projection. DOM-free.
 */

const withoutAccents = (text: string): string =>
	text
		.normalize('NFD')
		.replace(/\p{M}+/gu, '')
		.normalize('NFC');

/** Whether capitals made by caps formatting lose their accents in `language` (only fr-FR). */
const dropsAccents = (language: string | undefined) => language?.toLowerCase() === 'fr-fr';

/** `text` in All caps for a run in `language`. */
export function allCapsText(text: string, language: string | undefined): string {
	// A lowercase letter, with any combining accents after it, loses them as it is capitalised.
	return (
		dropsAccents(language) ? text.replace(/\p{Ll}\p{M}*/gu, withoutAccents) : text
	).toUpperCase();
}

/**
 * `text` for a Small caps run in `language`: unchanged, except that in fr-FR an accented lowercase
 * letter (which small caps draws as a capital) loses its accent. Only precomposed letters change,
 * one character for one, so source offsets are kept.
 */
export function smallCapsText(text: string, language: string | undefined): string {
	return dropsAccents(language)
		? text.replace(/\p{Ll}/gu, (char) => {
				const base = withoutAccents(char);
				return base.length === char.length ? base : char;
			})
		: text;
}

/** Word draws small caps at 0.8 of the run's size, rounded to a half point (measured, Word 16). */
export const SMALL_CAPS_SCALE = 0.8;

/**
 * The size (pt) Word draws the lowercase letters of a small-caps run of `pt` at: 0.8 of it, on a
 * whole half point (Word 16's PDFs for 8 to 72 pt in half-point steps: 11 pt gives 9 pt, not 8.8;
 * 9 pt gives 7 pt, 12 pt gives 9.5 pt; checked in Arial, Times New Roman and Calibri).
 */
export function smallCapsSizePt(pt: number): number {
	return Math.round(pt * SMALL_CAPS_SCALE * 2) / 2;
}

/**
 * Splits `text` for drawing in small caps at `sizePx`: lowercase letters and the spaces among them
 * are capitalised and drawn at {@link smallCapsSizePt} (`small`); capitals and other characters
 * keep the full size. Word draws a space like a lowercase letter, at the reduced size, even
 * between capitals (a space is 2.23 pt in 11 pt Times New Roman bold small caps, 2.75 pt without).
 * `from` and `to` are the piece's offsets in `text`, which its capitals may be longer than.
 */
export function smallCapsRuns(
	text: string,
	sizePx: number,
): { text: string; sizePx: number; small: boolean; from: number; to: number }[] {
	return [...text.matchAll(/(?<small>(?:[\p{Ll} ]\p{M}*)+)|[^\p{Ll} ]+/gu)].map((m) => {
		const small = m.groups!.small !== undefined;
		return {
			text: m[0].toUpperCase(),
			sizePx: small ? (smallCapsSizePt(sizePx * 0.75) * 4) / 3 : sizePx,
			small,
			from: m.index,
			to: m.index + m[0].length,
		};
	});
}
