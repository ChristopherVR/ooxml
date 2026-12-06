// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// `w:numFmt w:val="custom"` levels (MS-DOCX 2.4, numFmt Extensions): the `w:format` string names
// a sequence. Word recognises exactly the strings of MS-DOCX's two tables; any other string draws
// decimal numbers and an empty one draws nothing (checked against Word 16's list strings).
import { formatListNumber } from './numbering-list-format';

/** MS-DOCX 2.4 first table: format strings that select an ST_NumberFormat value. */
const NAMED_SEQUENCES: ReadonlyMap<string, string> = new Map([
	['\uff71, \uff72, \uff73, ...', 'aiueo'],
	['\u30a2, \u30a4, \u30a6, ...', 'aiueoFullWidth'],
	['\u0623, \u0628, \u062c, ...', 'arabicAbjad'],
	['\u0623, \u0628, \u062a, ...', 'arabicAlpha'],
	['One, Two, Three, ...', 'cardinalText'],
	['*, \u2020, \u2021, ...', 'chicago'],
	['\u4e00, \u5341, \u4e00\u25cb\u25cb(\u7b80), ...', 'chineseCounting'],
	['\u4e00, \u5341, \u4e00\u767e(\u7b80), ...', 'chineseCountingThousand'],
	['\u58f9, \u8d30, \u53c1, ...', 'chineseLegalSimplified'],
	['\u3131, \u3134, \u3137, ...', 'chosung'],
	['1', 'decimal'],
	['\u2460, \u2461, \u2462, ...', 'decimalEnclosedCircle'],
	['\u2488, \u2489, \u248a, ...', 'decimalEnclosedFullstop'],
	['\u2474, \u2475, \u2476, ...', 'decimalEnclosedParen'],
	['\uff11, \uff12, \uff13, ...', 'decimalFullWidth'],
	['01, 02, 03, ...', 'decimalZero'],
	['\uac00, \ub098, \ub2e4, ...', 'ganada'],
	['\u05d0, \u05d9, \u05e7, ...', 'hebrew1'],
	['\u05d0, \u05d1, \u05d2, ...', 'hebrew2'],
	['1, A, B, ...', 'hex'],
	['\u0905, \u0906, \u0907, ...', 'hindiConsonants'],
	['\u090f\u0915, \u0926\u094b, \u0924\u0940\u0928, ...', 'hindiCounting'],
	['\u0967, \u0968, \u0969, ...', 'hindiNumbers'],
	['\u0915, \u0916, \u0917, ...', 'hindiVowels'],
	['\u4e00, \u4e00\u3007, \u4e00\u3007\u3007, ...', 'ideographDigital'],
	['\u3220, \u3221, \u3222, ...', 'ideographEnclosedCircle'],
	['\u58f9, \u8cb3, \u53c3, ...', 'ideographLegalTraditional'],
	['\u7532, \u4e59, \u4e19, ...', 'ideographTraditional'],
	['\u5b50, \u4e11, \u5bc5, ...', 'ideographZodiac'],
	['\u7532\u5b50, \u4e59\u4e11, \u4e19\u5bc5, ...', 'ideographZodiacTraditional'],
	['\uff72, \uff9b, \uff8a, ...', 'iroha'],
	['\u30a4, \u30ed, \u30cf, ...', 'irohaFullWidth'],
	['\u4e00, \u4e8c, \u4e09, ...', 'japaneseCounting'],
	['\u4e00, \u4e8c, \u4e09, \u4e07, ...', 'japaneseDigitalTenThousand'],
	['\u58f1, \u5f10, \u53c2, ...', 'japaneseLegal'],
	['\uc77c, \uc774, \uc0bc, ...', 'koreanCounting'],
	['\uc77c, \uc77c\uc601, \uc77c\uc601\uc601, ...', 'koreanDigital'],
	['\u4e00, \u4e00\u96f6, \u4e00\u96f6\u96f6, ...', 'koreanDigital2'],
	['\ud558\ub098, \ub458, \uc14b, ...', 'koreanLegal'],
	['a', 'lowerLetter'],
	['i', 'lowerRoman'],
	['- 1 -, - 2 -, - 3 -, ...', 'numberInDash'],
	['1st, 2nd, 3rd, ...', 'ordinal'],
	['First, Second, Third, ...', 'ordinalText'],
	['\u0430, \u0431, \u0432, ...', 'russianLower'],
	['\u0410, \u0411, \u0412, ...', 'russianUpper'],
	['\u4e00, \u5341, \u4e00\u25cb\u25cb(\u7e41), ...', 'taiwaneseCounting'],
	['\u4e00, \u5341, \u4e00\u767e(\u7e41), ...', 'taiwaneseCountingThousand'],
	['\u4e00, \u4e00\u25cb, \u4e00\u25cb\u25cb(\u7e41), ...', 'taiwaneseDigital'],
	['\u0e2b\u0e19\u0e36\u0e48\u0e07, \u0e2a\u0e2d\u0e07, \u0e2a\u0e32\u0e21, ...', 'thaiCounting'],
	['\u0e01, \u0e02, \u0e04, ...', 'thaiLetters'],
	['\u0e51, \u0e52, \u0e53, ...', 'thaiNumbers'],
	['A', 'upperLetter'],
	['I', 'upperRoman'],
	['m\u00f4\u0323t, hai, ba, ...', 'vietnameseCounting'],
	['A, Ç, Ĝ, ...', 'turkishUpper'],
	['a, ç, ĝ, ...', 'turkishLower'],
	['А, Й, К, ...', 'bulgarianUpper'],
	['а, й, к, ...', 'bulgarianLower'],
	['Α, Β, Γ, ...', 'greekUpper'],
	['α, β, γ, ...', 'greekLower'],
]);

const GREEK_ONES = ['', 'α', 'β', 'γ', 'δ', 'ε', 'στ', 'ζ', 'η', 'θ'];
const GREEK_TENS = ['', 'ι', 'κ', 'λ', 'μ', 'ν', 'ξ', 'ο', 'π', 'ϟ'];
const GREEK_HUNDREDS = ['', 'ρ', 'σ', 'τ', 'υ', 'φ', 'χ', 'ψ', 'ω', 'ϡ'];

/** Greek alphabetic numerals: thousands after a comma, larger values less multiples of 9999. */
function greekNumeral(value: number, upper: boolean): string {
	if (value <= 0) return ' ';
	const n = value > 9999 ? value % 9999 : value;
	const thousands = Math.floor(n / 1000);
	const text =
		(thousands ? `,${GREEK_ONES[thousands]}` : '') +
		GREEK_HUNDREDS[Math.floor(n / 100) % 10] +
		GREEK_TENS[Math.floor(n / 10) % 10] +
		GREEK_ONES[n % 10];
	return upper ? text.toUpperCase() : text;
}

/**
 * The label of `value` for custom format string `format` (not a padded one, which
 * `formatListNumber` draws): the named sequence's label, a Greek numeral, else decimal.
 */
export function customListNumber(format: string, value: number): string {
	const numFmt = NAMED_SEQUENCES.get(format) ?? 'decimal';
	if (numFmt === 'greekUpper' || numFmt === 'greekLower')
		return greekNumeral(value, numFmt === 'greekUpper');
	return formatListNumber(numFmt, value);
}
