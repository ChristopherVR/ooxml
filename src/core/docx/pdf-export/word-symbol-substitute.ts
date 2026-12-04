/**
 * The installed symbol font Word 16 draws a symbol font (`w:charset` 02) with when it does not
 * have the font, chosen by the PANOSE the font table gives it (#734). Measured from Word's PDFs
 * of generated documents, each a `w:sym` in a made-up font listed with charset 02 and a PANOSE:
 * 7,058 classifications, random and swept, which the table below reproduces without a miss (a fit
 * of the first 6,058 predicted 994 of the last 1,000, so expect about one choice in a hundred of
 * an unseen PANOSE to differ). Numbers only. DOM-free.
 *
 * - No PANOSE, or one of zeros (or not 20 hex digits): Wingdings, Symbol when the font table
 *   classes the font as roman.
 * - A PANOSE whose family is not Latin Symbol (5), or with a digit outside its range: no symbol
 *   font, Word's default text face (Calibri) draws it.
 * - Otherwise the candidate with the smallest sum of per-digit penalties. Only the kind and the
 *   last five digits tell the candidates apart (their weight, spacing and contrast are equal).
 *   Wingdings is never chosen this way, even for its own PANOSE (05 00 00...), nor are Bookshelf
 *   Symbol 7, MS Outlook and MS Reference Specialty.
 *
 * The penalties are a fit (small whole numbers that reproduce every measured choice), not Word's
 * own values.
 */
import { parsePanoseString } from '../../text/index';

/** The symbol fonts Word substitutes, each with its PANOSE. */
const CANDIDATES = [
	['Symbol', [5, 5, 1, 2, 1, 7, 6, 2, 5, 7]],
	['Wingdings 2', [5, 2, 1, 2, 1, 5, 7, 7, 7, 7]],
	['Wingdings 3', [5, 4, 1, 2, 1, 8, 7, 7, 7, 7]],
	['Webdings', [5, 3, 1, 2, 1, 5, 9, 6, 7, 3]],
	['MT Extra', [5, 5, 1, 2, 1, 2, 5, 2, 2, 2]],
] as const;

/** The largest valid value of each digit of a Latin Symbol PANOSE; a larger one makes it invalid. */
const LIMITS = [5, 12, 11, 3, 7, 9, 9, 9, 9, 9];

/**
 * The penalties of the digits that differ between the candidates: for each digit's index, the
 * candidate's value of that digit, then the penalty of each requested value (0 first).
 */
const PENALTIES: ReadonlyMap<number, ReadonlyMap<number, readonly number[]>> = new Map([
	[
		1,
		new Map([
			[2, [0, 0, 0, 31, 51, 64, 38, 0, 0, 0, 0, 0, 0]],
			[3, [0, 0, 36, 0, 29, 64, 38, 0, 0, 0, 0, 0, 0]],
			[4, [0, 0, 34, 18, 0, 30, 40, 0, 0, 0, 0, 0, 0]],
			[5, [0, 0, 57, 56, 28, 0, 0, 0, 0, 0, 0, 0, 0]],
		]),
	],
	[
		5,
		new Map([
			[2, [0, 0, 0, 6, 37, 56, 8, 9, 24, 41]],
			[5, [0, 0, 0, 0, 0, 0, 0, 44, 33, 27]],
			[7, [0, 0, 0, 0, 32, 50, 0, 0, 18, 37]],
			[8, [4, 4, 6, 4, 32, 51, 35, 18, 0, 0]],
		]),
	],
	[
		6,
		new Map([
			[5, [4, 4, 4, 4, 0, 0, 4, 10, 14, 17]],
			[6, [0, 0, 0, 0, 5, 2, 0, 6, 10, 13]],
			[7, [0, 0, 0, 0, 5, 11, 4, 0, 0, 13]],
			[9, [0, 0, 0, 0, 5, 11, 13, 11, 0, 0]],
		]),
	],
	[
		7,
		new Map([
			[2, [0, 0, 0, 1, 1, 11, 14, 15, 11, 2]],
			[6, [2, 2, 2, 0, 0, 0, 0, 3, 9, 0]],
			[7, [2, 2, 2, 0, 0, 9, 3, 0, 0, 0]],
		]),
	],
	[
		8,
		new Map([
			[2, [0, 0, 0, 0, 8, 8, 8, 15, 9, 1]],
			[5, [1, 1, 0, 0, 0, 0, 0, 15, 9, 0]],
			[7, [1, 1, 0, 0, 10, 13, 0, 0, 0, 0]],
		]),
	],
	[
		9,
		new Map([
			[2, [0, 0, 0, 13, 10, 1, 7, 7, 6, 0]],
			[3, [1, 1, 0, 0, 0, 0, 7, 12, 7, 0]],
			[7, [2, 2, 1, 13, 10, 1, 0, 0, 0, 1]],
		]),
	],
]);

/**
 * The installed symbol font Word draws a symbol font it lacks with, from the font table's
 * `panose` (`w:panose1`) and `familyClass` (`w:family`), or `undefined` when Word draws it with
 * its default text face instead.
 */
export function wordSymbolSubstitute(panose?: string, familyClass?: string): string | undefined {
	const digits = parsePanoseString(panose);
	if (!digits || digits.every((digit) => digit === 0))
		return familyClass === 'roman' ? 'Symbol' : 'Wingdings';
	if (digits[0] !== 5 || digits.some((digit, index) => digit > LIMITS[index]!)) return undefined;
	let best: string | undefined;
	let lowest = Infinity;
	for (const [name, own] of CANDIDATES) {
		let penalty = 0;
		for (const [index, columns] of PENALTIES)
			penalty += columns.get(own[index]!)?.[digits[index]!] ?? 0;
		if (penalty < lowest) [best, lowest] = [name, penalty];
	}
	return best;
}
