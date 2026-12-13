// Word 16 treats these typographic spaces as characters in a word. In particular, thin
// and narrow no-break spaces differ from a regular no-break space in Word Count.
const TYPOGRAPHIC_SPACE = String.raw`\u1680\u2000-\u2004\u2006-\u200a\u202f\u205f`;
const TYPOGRAPHIC_SPACES = new RegExp(`[${TYPOGRAPHIC_SPACE}]`, 'gu');

export const wordCountSeparators = new RegExp(`[^\\S${TYPOGRAPHIC_SPACE}]+`, 'gu');

export function countCharactersWithoutSpaces(text: string): number {
	return [...text.replace(wordCountSeparators, '')].length;
}

/** Preserve ICU's language segmentation, treating these characters as within-word spaces. */
export function joinTypographicSpacesForCounting(text: string): string {
	return text.replace(TYPOGRAPHIC_SPACES, '\u2060');
}
