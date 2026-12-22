/** Invisible characters, apart from the joiners that Arabic, Indic scripts and emoji need. */
const INVISIBLE = /(?![\u200c\u200d])[\p{Cc}\p{Cf}]/gu;
/** White space, and letters that draw nothing. */
const BLANK = /[\s\u115f\u1160\u2800\u3164\uffa0]+/g;

/**
 * A name or value from the message as one line for the page: without characters that turn text
 * around, white space made single spaces, and cut at `max` characters. The rest of the page is the
 * exporter's own words, which such a value must not be able to imitate or reorder.
 */
export function oneLine(text: string, max: number): string {
	// Cut first: the work must not follow the length of a hostile name.
	const line = text
		.slice(0, max * 8)
		.replace(BLANK, ' ')
		.replace(INVISIBLE, '')
		.replace(/ {2,}/g, ' ')
		.trim();
	if (line.length <= max && text.length <= max * 8) return line;
	return `${line.slice(0, max).replace(/[\ud800-\udbff]$/, '')}\u2026`;
}

/**
 * `text` without the `char` characters it ends with. A loop: a pattern anchored at the end tries
 * again at every run of them, which takes quadratic time.
 */
export function trimEndOf(text: string, char: string): string {
	let end = text.length;
	while (end && text[end - 1] === char) end--;
	return text.slice(0, end);
}
