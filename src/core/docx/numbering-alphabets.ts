// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Alphabetic list numbering (ST_NumberFormat) as Word 16 draws it: each value picks a letter of
// the format's alphabet and repeats it once for every pass through the alphabet, and the counter
// wraps after a fixed number of labels per format. The alphabets, zero labels and wrap points were
// read from Word's own list strings (Range.ListFormat.ListString) for values 0 to 1,000,000.

interface Alphabet {
	/** One label unit per letter; a unit may carry a joiner Word adds to every letter. */
	readonly units: readonly string[];
	/** Values wrap after this many labels: `((value - 1) mod wrap) + 1`. */
	readonly wrap: number;
	/** The label of zero (and of negative values). */
	readonly zero: string;
}

const letters = (text: string, joiner = '', before = false): string[] =>
	Array.from(text, (letter) => (before ? joiner + letter : letter + joiner));

const RUSSIAN = 'АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ';
const ZWNJ = '‌';
// MS-DOCX 2.4 custom sequences: the Turkish and Bulgarian alphabets of 29 letters.
const TURKISH = 'ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ';
const BULGARIAN = 'АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЮЯ';

/** Repeating alphabets (Latin is in `numbering-list-format.ts`): Cyrillic, Thai, Arabic, Devanagari and Chicago Manual marks. */
const ALPHABETS: Readonly<Record<string, Alphabet>> = {
	russianUpper: { units: letters(RUSSIAN), wrap: 870, zero: ' ' },
	russianLower: { units: letters(RUSSIAN.toLowerCase()), wrap: 870, zero: ' ' },
	turkishUpper: { units: letters(TURKISH), wrap: 870, zero: ' ' },
	turkishLower: { units: letters('abcçdefgğhıijklmnoöprsştuüvyz'), wrap: 870, zero: ' ' },
	bulgarianUpper: { units: letters(BULGARIAN), wrap: 870, zero: ' ' },
	bulgarianLower: { units: letters(BULGARIAN.toLowerCase()), wrap: 870, zero: ' ' },
	thaiLetters: {
		units: letters('กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ'),
		wrap: 1230,
		zero: ' ',
	},
	chicago: { units: letters('*†‡§'), wrap: 120, zero: '' },
	arabicAlpha: {
		units: letters('أبتثجحخدذرزسشصضطظعغفقكلمنهوي', ZWNJ),
		wrap: 392,
		zero: '',
	},
	arabicAbjad: {
		units: letters('أبجدهوزحطيكلمنسعفصقرشتثخذضظغ', ZWNJ, true),
		wrap: 392,
		zero: '',
	},
	hindiVowels: {
		units: letters('कखगघङचछजझञटठडढणतथदधनऩपफबभमयरऱलळऴवशषसह'),
		wrap: 304,
		zero: ' ',
	},
	hindiConsonants: {
		units: [...letters('अआइईउऊऋऌऍऎएऐऑऒओऔ'), 'अं', 'अः'],
		wrap: 304,
		zero: ' ',
	},
};

/** Cyclic alphabets that never repeat a letter (Japanese kana, Korean syllables and jamo). */
const CYCLES: Readonly<Record<string, readonly string[]>> = {
	aiueo: letters('ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ'),
	aiueoFullWidth: letters(
		'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン',
	),
	// Half-width katakana has no forms of wi and we, so Word keeps the full-width letters.
	iroha: letters('ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ'),
	irohaFullWidth: letters(
		'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン',
	),
	ganada: letters('가나다라마바사아자차카타파하'),
	chosung: letters('ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'),
};

const HEBREW = letters('אבגדהוזחטיכלמנסעפצקרשת');
const RLM = '‏';

/** Repeats a letter per pass through `alphabet`, as Word's alphabetic list formats do. */
function repeated(alphabet: Alphabet, value: number): string {
	if (value <= 0) return alphabet.zero;
	const n = ((value - 1) % alphabet.wrap) + 1;
	const { units } = alphabet;
	return units[(n - 1) % units.length]!.repeat(Math.floor((n - 1) / units.length) + 1);
}

/** `hebrew1`: Hebrew numerals (gematria) for 1 to 391, then wrapping; 15 and 16 as tet-vav, tet-zayin. */
function hebrewNumerals(value: number): string {
	if (value <= 0) return '';
	let n = value % 392;
	let text = '';
	for (const [amount, letter] of [
		[300, 'ש'],
		[200, 'ר'],
		[100, 'ק'],
	] as const)
		if (n >= amount) {
			text += letter;
			n -= amount;
		}
	if (n === 15 || n === 16) return `${text}ט${HEBREW[n - 10]}`;
	if (n >= 10) {
		text += letters('יכלמנסעפצ')[Math.floor(n / 10) - 1];
		n %= 10;
	}
	return n ? text + HEBREW[n - 1] : text;
}

/** `hebrew2`: the alphabet in order, with a tav for every 22 letters passed, after a right-to-left mark. */
function hebrewAlphabet(value: number): string {
	if (value <= 0) return '';
	const n = ((value - 1) % 392) + 1;
	const remainder = n % 22;
	return `${RLM}${'ת'.repeat(Math.floor(n / 22))}${remainder ? HEBREW[remainder - 1] : ''}`;
}

/** The label of `value` in an alphabetic or cyclic format, or undefined for another format. */
export function alphabeticListNumber(numFmt: string, value: number): string | undefined {
	const alphabet = Object.hasOwn(ALPHABETS, numFmt) ? ALPHABETS[numFmt] : undefined;
	if (alphabet) return repeated(alphabet, value);
	const cycle = Object.hasOwn(CYCLES, numFmt) ? CYCLES[numFmt] : undefined;
	if (cycle) return value <= 0 ? '0' : cycle[(value - 1) % cycle.length];
	if (numFmt === 'hebrew1') return hebrewNumerals(value);
	if (numFmt === 'hebrew2') return hebrewAlphabet(value);
	return undefined;
}
