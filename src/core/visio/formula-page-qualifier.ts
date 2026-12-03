/** Longest page name a qualifier may carry; Visio page names are far shorter. */
const MAX_PAGE_NAME = 256;

const isSpace = (code: number) => code === 32 || code === 9 || code === 10 || code === 13;

/**
 * Reads `Pages[name]!` at `start`: the name may be bare, or quoted with ' or " (a doubled quote
 * stands for one). Linear in the text read; `end` is just after the `!` and the spaces that follow.
 */
export function readPageQualifier(
	text: string,
	start: number,
): { name: string; end: number } | undefined {
	if (text.slice(start, start + 5).toLowerCase() !== 'pages') return undefined;
	let i = start + 5;
	while (isSpace(text.charCodeAt(i))) i++;
	if (text.charCodeAt(i++) !== 91) return undefined;
	while (isSpace(text.charCodeAt(i))) i++;
	const quote = text[i] === '"' || text[i] === "'" ? text[i]! : '';
	let name = '';
	if (quote) {
		i++;
		for (;;) {
			if (i >= text.length || name.length > MAX_PAGE_NAME) return undefined;
			if (text[i] === quote) {
				if (text[i + 1] !== quote) break;
				i++;
			}
			name += text[i++];
		}
		i++;
		while (isSpace(text.charCodeAt(i))) i++;
		if (text.charCodeAt(i++) !== 93) return undefined;
	} else {
		// Bounded, so a long text of unclosed qualifiers is read in linear time.
		let close = -1;
		for (let j = i, stop = Math.min(text.length, i + MAX_PAGE_NAME + 1); j < stop; j++)
			if (text.charCodeAt(j) === 93) {
				close = j;
				break;
			}
		if (close < 0) return undefined;
		name = text.slice(i, close).trim();
		i = close + 1;
	}
	while (isSpace(text.charCodeAt(i))) i++;
	if (text.charCodeAt(i++) !== 33) return undefined;
	while (isSpace(text.charCodeAt(i))) i++;
	return { name, end: i };
}
