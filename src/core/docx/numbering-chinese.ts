// Numbering format names and example labels: MS-DOCX, numFmt Extensions.
const DIGITS = '零一二三四五六七八九';
const TRADITIONAL_LEGAL = '零壹貳參肆伍陸柒捌玖';
const SIMPLIFIED_LEGAL = '零壹贰叁肆伍陆柒捌玖';
const STEMS = '甲乙丙丁戊己庚辛壬癸';
const BRANCHES = '子丑寅卯辰巳午未申酉戌亥';

function digitByDigit(value: number, zero: string): string {
	return Array.from(String(value), (digit) => (digit === '0' ? zero : DIGITS[Number(digit)])).join(
		'',
	);
}

function spellNumber(value: number, traditional: boolean, legal: boolean): string {
	const digits = legal ? (traditional ? TRADITIONAL_LEGAL : SIMPLIFIED_LEGAL) : DIGITS;
	if (value === 0) return digits[0]!;
	const units = legal ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千'];
	const largeUnits = traditional ? ['', '萬', '億', '兆'] : ['', '万', '亿', '兆'];
	const positions = Array.from(String(value), Number);
	let text = '';
	let zero = false;
	for (const [index, digit] of positions.entries()) {
		const position = positions.length - index - 1;
		const place = position % 4;
		if (digit) {
			if (zero) text += digits[0];
			if (text || digit !== 1 || place !== 1 || legal) text += digits[digit];
			text += units[place];
			zero = false;
		} else if (text) zero = true;
		if (place === 0 && position && positions.slice(Math.max(0, index - 3), index + 1).some(Boolean))
			text += largeUnits[position / 4];
	}
	return text;
}

/** Formats the Chinese numbering formats used in list levels, or lets the caller fall back. */
export function chineseListNumber(format: string, value: number): string | undefined {
	if (!Number.isSafeInteger(value) || value < 0) return undefined;
	switch (format) {
		case 'ideographDigital':
			return digitByDigit(value, '〇');
		case 'taiwaneseDigital':
			return digitByDigit(value, '○');
		case 'ideographTraditional':
			return STEMS[value - 1];
		case 'ideographZodiac':
			return BRANCHES[value - 1];
		case 'ideographZodiacTraditional':
			return value > 0 && value <= 60
				? STEMS[(value - 1) % 10]! + BRANCHES[(value - 1) % 12]!
				: undefined;
		case 'chineseCounting':
		case 'taiwaneseCounting':
			return value < 100
				? spellNumber(value, format === 'taiwaneseCounting', false)
				: digitByDigit(value, '○');
		case 'chineseCountingThousand':
			return spellNumber(value, false, false);
		case 'taiwaneseCountingThousand':
			return spellNumber(value, true, false);
		case 'chineseLegalSimplified':
			return spellNumber(value, false, true);
		case 'ideographLegalTraditional':
			return spellNumber(value, true, true);
		default:
			return undefined;
	}
}
