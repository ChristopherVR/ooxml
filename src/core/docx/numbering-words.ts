// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// List numbering spelled out in words (ST_NumberFormat vietnameseCounting, thaiCounting,
// hindiCounting) as Word 16's list strings show it. English words are in `numbering-list-format.ts`.

// Word writes Vietnamese tone marks as combining characters (as Windows code page 1258 does).
const VIETNAMESE = [
	'không',
	'm\u00f4\u0323t',
	'hai',
	'ba',
	'b\u00f4\u0301n',
	'năm',
	'sa\u0301u',
	'ba\u0309y',
	'ta\u0301m',
	'chi\u0301n',
];
const MUOI = 'mươi';

/** Vietnamese words below one thousand. */
function vietnameseBelowThousand(value: number): string {
	const hundreds = Math.floor(value / 100);
	const rest = value % 100;
	const tens = Math.floor(rest / 10);
	const ones = rest % 10;
	const words: string[] = [];
	if (hundreds) words.push(VIETNAMESE[hundreds]!, 'trăm');
	if (tens === 1) words.push('m\u01b0\u01a1\u0300i');
	else if (tens) words.push(VIETNAMESE[tens]!, MUOI);
	else if (hundreds && ones) words.push('le\u0309');
	if (ones) {
		const word =
			ones === 5 && tens ? 'lăm' : ones === 1 && tens > 1 ? 'm\u00f4\u0301t' : VIETNAMESE[ones]!;
		words.push(word);
	}
	return words.length ? words.join(' ') : VIETNAMESE[0]!;
}

/** Word spells only the last three digits of a larger value, and "một ngàn" for whole thousands. */
function vietnameseCounting(value: number): string {
	if (value < 1000) return vietnameseBelowThousand(value);
	const rest = value % 1000;
	return rest ? vietnameseBelowThousand(rest) : `${VIETNAMESE[1]} nga\u0300n`;
}

const THAI = ['', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const THAI_UNITS = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];

function thaiBelowMillion(value: number): string {
	let text = '';
	const digits = Array.from(String(value), Number);
	for (const [index, digit] of digits.entries()) {
		const place = digits.length - index - 1;
		if (!digit) continue;
		const name = THAI[digit]!;
		if (place === 1) text += `${digit === 1 ? '' : digit === 2 ? 'ยี่' : name}${THAI_UNITS[1]}`;
		else if (place === 0) text += digit === 1 && value > 10 ? 'เอ็ด' : name;
		else text += name + THAI_UNITS[place]!;
	}
	return text;
}

function thaiCounting(value: number): string {
	if (value === 0) return 'ศูนย์';
	const millions = Math.floor(value / 1_000_000);
	const rest = value % 1_000_000;
	return (millions ? `${thaiCounting(millions)}ล้าน` : '') + (rest ? thaiBelowMillion(rest) : '');
}

// Hindi number names 0 to 99 as Word writes them.
const HINDI = (
	'शून्य एक दो तीन चार पाँच छः सात आठ नौ दस ग्यारह बारह तेरह चौदह पंद्रह सोलह सत्रह अठ्ठारह उन्नीस ' +
	'बीस इक्कीस बाईस तेईस चौबीस पच्चीस छब्बीस सत्ताईस अठ्ठाईस उन्तीस तीस इक्तीस बत्तीस तैंतीस चौंतीस ' +
	'पैंतीस छतीस सैंतीस अड़तीस उन्तालीस चालीस इक्तालीस बयालीस तैतालीस चवालीस पैंतालीस छियालीस ' +
	'सत्तालीस अ\u095cतालीस उन्चास पचास इकावन बावन तिरपन चौवन पचपन छप्पन सत्तावन अठ्ठावन उनसठ साठ इकसठ ' +
	'बासठ तिरसठ चौंसठ पैंसठ छियासठ स\u095cसठ अ\u095cसठ उनहत्तर सत्तर एकहत्तर बहत्तर तिहत्तर चौहत्तर पछत्तर ' +
	'छिहत्तर सतहत्तर अठहत्तर उन्नासी अस्सी इक्यासी बयासी तिरासी चौरासी पचासी छियासी सत्तासी अठ्ठासी ' +
	'नवासी नब्बे इक्यानवे बानवे तिरानवे चौरानवे पछानवे छ्यानवे सत्तानवे अठ्ठानवे निन्यानवे'
).split(' ');

/** Hindi words up to 9,999; Word wraps larger values (`value mod 9999`). */
function hindiCounting(value: number): string {
	const n = value > 9999 ? value % 9999 : value;
	if (n < 100) return HINDI[n]!;
	const words: string[] = [];
	const thousands = Math.floor(n / 1000);
	const hundreds = Math.floor(n / 100) % 10;
	if (thousands) words.push(HINDI[thousands]!, 'हजार');
	if (hundreds) words.push(HINDI[hundreds]!, 'सौ');
	if (n % 100) words.push(HINDI[n % 100]!);
	return words.join(' ');
}

/** The label of `value` in a spelled-out format, or undefined for another format. */
export function wordsListNumber(numFmt: string, value: number): string | undefined {
	if (!Number.isSafeInteger(value)) return undefined;
	switch (numFmt) {
		case 'vietnameseCounting':
			return value < 0 ? String(value) : vietnameseCounting(value);
		case 'thaiCounting':
			return value < 0 ? String(value) : thaiCounting(value);
		case 'hindiCounting':
			return value < 0 ? String(value) : hindiCounting(value);
		default:
			return undefined;
	}
}
