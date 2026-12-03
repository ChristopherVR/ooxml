// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word list-format numeral conversions (WordprocessingML ST_NumberFormat).

/**
 * Roman numeral conversion. Adapted from
 * pptx-viewer-new packages/core/src/core/utils/auto-number-format.ts (romanNumeral),
 * which documents the same clamp-to-[1,3999] behavior verified against real output.
 */
export function romanNumeral(n: number): string {
	const values: readonly number[] = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
	const numerals: readonly string[] = [
		'M',
		'CM',
		'D',
		'CD',
		'C',
		'XC',
		'L',
		'XL',
		'X',
		'IX',
		'V',
		'IV',
		'I',
	];
	let remaining = Math.max(1, Math.min(Math.trunc(n), 3999));
	let result = '';
	for (const [i, value] of values.entries()) {
		while (remaining >= value) {
			result += numerals[i] ?? '';
			remaining -= value;
		}
	}
	return result;
}

const LATIN_LOWER = Array.from('abcdefghijklmnopqrstuvwxyz');
/** Longest alphabetic label produced; a hostile counter must not build a multi-kilobyte marker. */
const MAX_LETTER_LABEL = 64;
/**
 * Word's alphabetic label (lower-case): past `z` the letter repeats rather than
 * counting spreadsheet-style. Adapted from the `repeatedLabel` rule in
 * pptx-viewer-new packages/core/src/core/utils/auto-number-alphabets.ts
 * (1 -> "a", 26 -> "z", 27 -> "aa", 52 -> "zz", 53 -> "aaa").
 */
export function letterLabel(n: number): string {
	const index = Math.max(0, Math.trunc(n) - 1);
	const letter = LATIN_LOWER[index % LATIN_LOWER.length] ?? 'a';
	const repeats = Math.min(Math.floor(index / LATIN_LOWER.length) + 1, MAX_LETTER_LABEL);
	return letter.repeat(repeats);
}
