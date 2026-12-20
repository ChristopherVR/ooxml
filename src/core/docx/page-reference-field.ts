import { fieldTokens } from './field-instruction';

/** A page reference the layout can show: its bookmark (lower case) and whether `\p` is set. */
export interface PageReference {
	bookmark: string;
	/** `\p`: "above" or "below" on the bookmark's page, else "on page N". */
	relative: boolean;
}

/** The page reference of a PAGEREF field with `\h`, `\p` and `\* MERGEFORMAT` switches only. */
export function pageReference(instr: string): PageReference | undefined {
	const [name, bookmark, ...switches] = fieldTokens(instr);
	if (
		name?.kind !== 'text' ||
		name.value.toUpperCase() !== 'PAGEREF' ||
		bookmark?.kind !== 'text' ||
		!bookmark.value
	)
		return undefined;
	let relative = false;
	for (let i = 0; i < switches.length; i++) {
		const token = switches[i]!;
		if (token.kind !== 'switch') return undefined;
		if (token.value === 'h') continue;
		if (token.value === 'p') {
			relative = true;
			continue;
		}
		if (token.value !== '*') return undefined;
		const format = switches[++i];
		if (format?.kind !== 'text' || format.value.toLowerCase() !== 'mergeformat') return undefined;
	}
	return { bookmark: bookmark.value.toLowerCase(), relative };
}

/**
 * The key of a `\p` page reference's result in the layout's page reference results: the field's
 * paragraph and first run, which no bookmark name (lower case, without NUL) can equal.
 */
export const relativePageReferenceKey = (paragraphId: string, from: number): string =>
	`\u0000${paragraphId}\u0000${from}`;

/** The words of a `\p` page reference: on another page (`#` is its label), above and below. */
type RelativeWords = readonly [onPage: string, above: string, below: string];

/**
 * Word 16 shows these words in its own display language, whatever the field's `w:lang`: an
 * English Word showed the English words for result runs in 24 languages (measured December
 * 2026). The other entries are the words the localized Microsoft support article "Field codes:
 * PageRef field" gives for `\p` (support.microsoft.com/<language>/office/
 * bbda448f-7233-4aaa-b061-55ca4664c4d7), not measured in a Word with that display language. The
 * German, French, Portuguese, Russian, Chinese and Korean articles keep the English "on page #"
 * (the German, French and Chinese ones also contradict their own examples) and the Japanese one
 * is English throughout, so those languages show English.
 */
const RELATIVE_WORDS: Readonly<Record<string, RelativeWords>> = {
	en: ['on page #', 'above', 'below'],
	es: ['en la página #', 'por encima', 'por debajo'],
	nl: ['op pagina #', 'boven', 'onder'],
	it: ['nella pagina #', 'sopra', 'sotto'],
};

function relativeWords(language = 'en'): RelativeWords {
	const primary = language.toLowerCase().split(/[-_]/)[0]!;
	return Object.hasOwn(RELATIVE_WORDS, primary) ? RELATIVE_WORDS[primary]! : RELATIVE_WORDS.en!;
}

/** Word names the page for references across pages or from a header or footer into the body. */
export function onPageReferenceText(label: string, language?: string): string {
	return relativeWords(language)[0].replace('#', () => label);
}

/**
 * What a `\p` page reference shows, from where it and its bookmark fall, in Word's display
 * `language` (English by default and for a language without words).
 */
export function relativePageReferenceText(
	field: { page: number; order: number; offset: number },
	target: { page: number; order: number; offset: number; label: string },
	language = 'en',
): string {
	if (field.page !== target.page) return onPageReferenceText(target.label, language);
	const [, above, below] = relativeWords(language);
	const before =
		target.order < field.order || (target.order === field.order && target.offset <= field.offset);
	return before ? above : below;
}
