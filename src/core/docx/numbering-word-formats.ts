// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The list number formats beyond the Western ones (`numbering-list-format.ts`), loaded on demand:
// every other ST_NumberFormat value Word 16 draws and the MS-DOCX `custom` sequences, as its list
// strings show them. Field `\*` formats keep their own rules in `field-format.ts`.
import { alphabeticListNumber } from './numbering-alphabets';
import { cjkListNumber } from './numbering-cjk';
import { customListNumber } from './numbering-custom';
import { wrappedListValue } from './numbering-list-format';
import { wordsListNumber } from './numbering-words';

const digitsIn = (value: number, zero: number): string =>
	String(value).replace(/[0-9]/g, (digit) => String.fromCodePoint(zero + Number(digit)));

/** A number in a circled, parenthesised or full-stop form for 1 to 20, else in decimal digits. */
function enclosed(value: number, first: number): string {
	return value >= 1 && value <= 20 ? String.fromCodePoint(first + value - 1) : String(value);
}

function digitListNumber(numFmt: string, value: number): string | undefined {
	switch (numFmt) {
		case 'decimalHalfWidth':
		case 'bahtText':
		case 'dollarText':
			return String(value);
		case 'numberInDash':
			return `- ${value} -`;
		case 'decimalFullWidth':
		case 'decimalFullWidth2':
			return digitsIn(value, 0xff10);
		case 'decimalEnclosedCircle':
			return enclosed(value, 0x2460);
		case 'decimalEnclosedParen':
			return enclosed(value, 0x2474);
		case 'decimalEnclosedFullstop':
			return enclosed(value, 0x2488);
		case 'hindiNumbers':
			return digitsIn(wrappedListValue(value), 0x0966);
		case 'thaiNumbers':
			return digitsIn(wrappedListValue(value), 0x0e50);
		default:
			return undefined;
	}
}

/** The label of `value` in a format other than the Western ones, or undefined for an unknown one. */
export function extendedListNumber(
	numFmt: string,
	value: number,
	customFormat?: string,
): string | undefined {
	if (numFmt === 'custom')
		return customFormat === undefined ? undefined : customListNumber(customFormat, value);
	return (
		digitListNumber(numFmt, value) ??
		alphabeticListNumber(numFmt, value) ??
		cjkListNumber(numFmt, value) ??
		wordsListNumber(numFmt, value)
	);
}
