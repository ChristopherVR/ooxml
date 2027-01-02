/**
 * The letters of MathML's `mathvariant` as characters of their own (Unicode's Mathematical
 * Alphanumeric Symbols), which every reader of an equation shows alike.
 *
 * @module math/mathml-letters
 */

/** Where the capital A, the small a and the digit 0 of an alphabet are; 0 for none. */
const ALPHABETS: Readonly<
	Record<string, readonly [capital: number, small: number, digit: number]>
> = {
	bold: [0x1d400, 0x1d41a, 0x1d7ce],
	'bold-italic': [0x1d468, 0x1d482, 0x1d7ce],
	script: [0x1d49c, 0x1d4b6, 0],
	'bold-script': [0x1d4d0, 0x1d4ea, 0],
	fraktur: [0x1d504, 0x1d51e, 0],
	'double-struck': [0x1d538, 0x1d552, 0x1d7d8],
	'bold-fraktur': [0x1d56c, 0x1d586, 0],
	'sans-serif': [0x1d5a0, 0x1d5ba, 0x1d7e2],
	'bold-sans-serif': [0x1d5d4, 0x1d5ee, 0x1d7ec],
	'sans-serif-italic': [0x1d608, 0x1d622, 0x1d7e2],
	'sans-serif-bold-italic': [0x1d63c, 0x1d656, 0x1d7ec],
	monospace: [0x1d670, 0x1d68a, 0x1d7f6],
};

/** Capital alpha and small alpha of the bold Greek alphabets. */
const GREEK: Readonly<Record<string, readonly [number, number]>> = {
	bold: [0x1d6a8, 0x1d6c2],
	'bold-italic': [0x1d71c, 0x1d736],
};

/** Letters that had a character before the block was made, so their place in it is empty. */
const ELSEWHERE: Readonly<Record<string, string>> = {
	'script B': 'ℬ',
	'script E': 'ℰ',
	'script F': 'ℱ',
	'script H': 'ℋ',
	'script I': 'ℐ',
	'script L': 'ℒ',
	'script M': 'ℳ',
	'script R': 'ℛ',
	'script e': 'ℯ',
	'script g': 'ℊ',
	'script o': 'ℴ',
	'fraktur C': 'ℭ',
	'fraktur H': 'ℌ',
	'fraktur I': 'ℑ',
	'fraktur R': 'ℜ',
	'fraktur Z': 'ℨ',
	'double-struck C': 'ℂ',
	'double-struck H': 'ℍ',
	'double-struck N': 'ℕ',
	'double-struck P': 'ℙ',
	'double-struck Q': 'ℚ',
	'double-struck R': 'ℝ',
	'double-struck Z': 'ℤ',
};

/** `text` in the alphabet `variant`; characters that alphabet does not have stay as they are. */
export function mathLetters(text: string, variant: string): string {
	if (!Object.hasOwn(ALPHABETS, variant)) return text;
	const [capital, small, digit] = ALPHABETS[variant]!;
	const greek = Object.hasOwn(GREEK, variant) ? GREEK[variant] : undefined;
	return Array.from(text, (letter) => {
		if (Object.hasOwn(ELSEWHERE, `${variant} ${letter}`)) return ELSEWHERE[`${variant} ${letter}`];
		const code = letter.codePointAt(0)!;
		if (letter >= 'A' && letter <= 'Z') return String.fromCodePoint(capital + code - 65);
		if (letter >= 'a' && letter <= 'z') return String.fromCodePoint(small + code - 97);
		if (digit && letter >= '0' && letter <= '9') return String.fromCodePoint(digit + code - 48);
		if (greek && letter >= 'Α' && letter <= 'Ω')
			return String.fromCodePoint(greek[0] + code - 0x391);
		if (greek && letter >= 'α' && letter <= 'ω')
			return String.fromCodePoint(greek[1] + code - 0x3b1);
		return letter;
	}).join('');
}
