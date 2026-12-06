// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Chinese, Japanese and Korean list numbering (ST_NumberFormat, MS-DOCX numFmt extensions) as
// Word 16 draws it, read from its list strings for values 0 to 1,000,000: which formats spell a
// number with place units, which write it digit by digit, where a zero is written and where a
// format stops (an empty label past 999,999).

const IDEOGRAPHS = '〇一二三四五六七八九';
const STEMS = '甲乙丙丁戊己庚辛壬癸';
// Word draws the eleventh earthly branch with U+620D, not U+620C.
const BRANCHES = '子丑寅卯辰巳午未申酉戍亥';
const MAX_SPELLED = 999_999;

/** How a format spells a number with place units. */
interface Spelling {
	/** Digits zero to nine. */
	digits: string;
	/** Tens, hundreds and thousands. */
	units: readonly [string, string, string];
	/** Ten thousands. */
	tenThousand: string;
	/** Write the digit one before a unit (`一十`), except where `leadingTen` says otherwise. */
	explicitOne: boolean;
	/** With `explicitOne`, still drop it when the whole value is 10 to 19 (`十二`). */
	leadingTen?: boolean;
	/** Mark skipped places with one zero digit (`一百〇一`). */
	zeros: boolean;
	/** Values above 999,999 have an empty label. */
	limited: boolean;
	/** Ten thousand alone is its unit, without a digit one (Korean `만`). */
	bareTenThousand?: boolean;
}

function spellGroup(value: number, spelling: Spelling, needsZero: boolean): string {
	let text = '';
	let pending = needsZero;
	for (let place = 3; place >= 0; place--) {
		const digit = Math.floor(value / 10 ** place) % 10;
		if (!digit) {
			if (text) pending = true;
			continue;
		}
		if (pending && spelling.zeros) text += spelling.digits[0];
		pending = false;
		const unit = place ? spelling.units[place - 1]! : '';
		text += (digit === 1 && place && !spelling.explicitOne ? '' : spelling.digits[digit]) + unit;
	}
	return text;
}

function spell(value: number, spelling: Spelling): string {
	if (value === 0) return spelling.digits[0]!;
	if (spelling.limited && value > MAX_SPELLED) return '';
	const high = Math.floor(value / 10_000);
	const low = value % 10_000;
	const multiple = high === 1 && spelling.bareTenThousand ? '' : spellGroup(high, spelling, false);
	let text = high ? multiple + spelling.tenThousand : '';
	if (low) text += spellGroup(low, spelling, Boolean(high) && low < 1000);
	if (spelling.leadingTen && value >= 10 && value <= 19) text = text.slice(1);
	return text;
}

const digitByDigit = (value: number, digits: string): string =>
	Array.from(String(value), (digit) => digits[Number(digit)]).join('');

const JAPANESE: Spelling = {
	digits: IDEOGRAPHS,
	units: ['十', '百', '千'],
	tenThousand: '万',
	explicitOne: false,
	zeros: false,
	limited: true,
};
const JAPANESE_LEGAL: Spelling = {
	digits: '〇壱弐参四伍六七八九',
	units: ['拾', '百', '阡'],
	tenThousand: '萬',
	explicitOne: true,
	zeros: false,
	limited: false,
};
const KOREAN: Spelling = {
	digits: '영일이삼사오육칠팔구',
	units: ['십', '백', '천'],
	tenThousand: '만',
	explicitOne: false,
	zeros: false,
	limited: true,
	bareTenThousand: true,
};
const CHINESE_COUNTING: Spelling = { ...JAPANESE, digits: '○一二三四五六七八九' };
const CHINESE_THOUSAND: Spelling = {
	digits: IDEOGRAPHS,
	units: ['十', '百', '千'],
	tenThousand: '万',
	explicitOne: true,
	leadingTen: true,
	zeros: true,
	limited: true,
};
const TAIWANESE_THOUSAND: Spelling = {
	...CHINESE_THOUSAND,
	digits: '零一二三四五六七八九',
	tenThousand: '萬',
};
const LEGAL_SIMPLIFIED: Spelling = {
	digits: '零壹贰叁肆伍陆柒捌玖',
	units: ['拾', '佰', '仟'],
	tenThousand: '萬',
	explicitOne: true,
	zeros: true,
	limited: true,
};
const LEGAL_TRADITIONAL: Spelling = { ...LEGAL_SIMPLIFIED, digits: '零壹貳參肆伍陸柒捌玖' };

const NATIVE_KOREAN_ONES = ['', '하나', '둘', '셋', '넷', '다섯', '여섯', '일곱', '여덟', '아홉'];
const NATIVE_KOREAN_TENS = ['', '열', '스물', '서른', '마흔', '쉰', '예순', '일흔', '여든', '아흔'];

/** Formats spelled with place units, by `w:numFmt` name. */
const SPELLED: Readonly<Record<string, Spelling>> = {
	japaneseCounting: JAPANESE,
	japaneseLegal: JAPANESE_LEGAL,
	koreanCounting: KOREAN,
	chineseCountingThousand: CHINESE_THOUSAND,
	taiwaneseCountingThousand: TAIWANESE_THOUSAND,
	chineseLegalSimplified: LEGAL_SIMPLIFIED,
	ideographLegalTraditional: LEGAL_TRADITIONAL,
};

/** A label drawn from a short list (1 to its length), else the decimal number. */
function listed(list: string, value: number): string {
	return value >= 1 && value <= list.length ? list[value - 1]! : String(value);
}

/** The label of `value` in a CJK format, or undefined for another format. */
export function cjkListNumber(numFmt: string, value: number): string | undefined {
	if (!Number.isSafeInteger(value)) return undefined;
	if (value < 0) return String(value);
	const spelling = Object.hasOwn(SPELLED, numFmt) ? SPELLED[numFmt] : undefined;
	if (spelling) return spell(value, spelling);
	switch (numFmt) {
		case 'ideographDigital':
			return digitByDigit(value, IDEOGRAPHS);
		case 'japaneseDigitalTenThousand':
			return value < 10_000 ? digitByDigit(value, IDEOGRAPHS) : '';
		case 'taiwaneseDigital':
			return digitByDigit(value, CHINESE_COUNTING.digits);
		case 'chineseCounting':
		case 'taiwaneseCounting':
			return value < 100
				? spell(value, CHINESE_COUNTING)
				: digitByDigit(value, CHINESE_COUNTING.digits);
		case 'koreanDigital':
			return digitByDigit(value, KOREAN.digits);
		case 'koreanDigital2':
			// Word writes the value zero as the compatibility ideograph U+F9B2, other zeros as U+96F6.
			if (value === 0) return '\uf9b2';
			return value > MAX_SPELLED ? '' : digitByDigit(value, '零一二三四五六七八九');
		case 'koreanLegal':
			if (value === 0) return '0';
			return value < 100
				? NATIVE_KOREAN_TENS[Math.floor(value / 10)]! + NATIVE_KOREAN_ONES[value % 10]!
				: spell(value, { ...KOREAN, limited: false });
		case 'ideographTraditional':
			return listed(STEMS, value);
		case 'ideographZodiac':
			return listed(BRANCHES, value);
		case 'ideographZodiacTraditional':
			return value === 0 ? '0' : STEMS[(value - 1) % 10]! + BRANCHES[(value - 1) % 12]!;
		case 'decimalEnclosedCircleChinese':
			return value >= 1 && value <= 10 ? String.fromCodePoint(0x2460 + value - 1) : String(value);
		case 'ideographEnclosedCircle':
			return value >= 1 && value <= 10 ? String.fromCodePoint(0x3220 + value - 1) : String(value);
		default:
			return undefined;
	}
}
