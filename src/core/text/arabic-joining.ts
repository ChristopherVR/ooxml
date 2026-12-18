// How Arabic letters join: which of its four forms each letter of a word takes (Unicode's Arabic
// cursive joining), and the presentation-form characters that stand for those forms, for a font
// that has them in its character map instead of in OpenType features.

export type ArabicForm = 'isol' | 'init' | 'medi' | 'fina';

/** Letters that join only to the one before them (to their right): alef, dal, reh, waw... */
const RIGHT_JOINING =
	/[\u0622-\u0625\u0627\u0629\u062f-\u0632\u0648\u0671-\u0673\u0675-\u0677\u0688-\u0699\u06c0\u06c3-\u06cb\u06cd\u06cf\u06d2\u06d3\u06d5\u06ee\u06ef\u0759-\u075b\u076b\u076c\u0771\u0773\u0774\u0778\u0779\u08aa-\u08ac\u08ae\u08b1\u08b2\u08b9]/;
/** Letters that never join: hamza, high hamza, small waw and yeh. */
const NOT_JOINING = /[\u0621\u0674\u06e5\u06e6\u08ad]/;
const LETTER = /[\u0620-\u064a\u066e-\u06d5\u06ee\u06ef\u06fa-\u06ff\u0750-\u077f\u08a0-\u08c7]/;
/** Marks and format characters a join passes through. */
const TRANSPARENT = /[\p{Mn}\p{Me}\u061c\u200b\u200e\u200f\u202a-\u202e\u2066-\u2069]/u;

/** Whether `text` has letters whose shape depends on their neighbours. */
export const hasArabicLetters = (text: string): boolean => LETTER.test(text);

/** The form of each character of `chars`; `undefined` for a character that does not join. */
export function arabicForms(chars: readonly string[]): (ArabicForm | undefined)[] {
	const forms: (ArabicForm | undefined)[] = chars.map(() => undefined);
	/** The nearest character before that can join to what follows it. */
	let joinsOn: { at: number; letter: boolean } | undefined;
	for (const [index, char] of chars.entries()) {
		if (TRANSPARENT.test(char)) continue;
		// A tatweel and a zero width joiner join on both sides without a shape of their own.
		const causing = char === '\u0640' || char === '\u200d';
		const letter = !causing && LETTER.test(char) && !NOT_JOINING.test(char);
		if (!causing && !letter) {
			if (LETTER.test(char)) forms[index] = 'isol';
			joinsOn = undefined;
			continue;
		}
		if (joinsOn?.letter) forms[joinsOn.at] = forms[joinsOn.at] === 'fina' ? 'medi' : 'init';
		if (letter) forms[index] = joinsOn ? 'fina' : 'isol';
		joinsOn = letter && RIGHT_JOINING.test(char) ? undefined : { at: index, letter };
	}
	return forms;
}

const FORM_ORDER: readonly ArabicForm[] = ['isol', 'fina', 'init', 'medi'];

/** Runs of letters in presentation-form order: first letter, first form, forms of each letter. */
const PRESENTATION: readonly [letter: number, form: number, counts: string][] = [
	[0x621, 0xfe80, '12222424244444222244444444'],
	[0x641, 0xfe89 + 0x48, '4444444224'],
	[0x67e, 0xfb56, '4'],
	[0x686, 0xfb7a, '4'],
	[0x698, 0xfb8a, '2'],
	[0x6a9, 0xfb8e, '4'],
	[0x6af, 0xfb92, '4'],
	[0x6cc, 0xfbfc, '4'],
];

let presentation: Map<number, { first: number; count: number }> | undefined;

function presentationForms() {
	if (presentation) return presentation;
	presentation = new Map();
	for (const [letter, form, counts] of PRESENTATION) {
		let first = form;
		for (const [index, digit] of [...counts].entries()) {
			presentation.set(letter + index, { first, count: Number(digit) });
			first += Number(digit);
		}
	}
	return presentation;
}

/** The presentation-form character of `letter` in `form`, when Unicode has one. */
export function arabicPresentationForm(letter: number, form: ArabicForm): number | undefined {
	const entry = presentationForms().get(letter);
	const index = FORM_ORDER.indexOf(form);
	return entry && index < entry.count ? entry.first + index : undefined;
}

/** Alef with madda, hamza above, hamza below, and alone, after a lam (U+FEF5 to U+FEFC). */
const LAM_ALEFS = [0x622, 0x623, 0x625, 0x627];

/** The lam-alef ligature character of `alef`, joined to a letter before the lam or not. */
export function lamAlefForm(alef: number, joined: boolean): number | undefined {
	const index = LAM_ALEFS.indexOf(alef);
	return index < 0 ? undefined : 0xfef5 + index * 2 + (joined ? 1 : 0);
}
