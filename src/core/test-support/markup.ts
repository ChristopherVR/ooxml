/**
 * `text` without the matches of `tag`, removed again until nothing changes, so what one pass
 * leaves can never join into a new tag. For tests that reduce saved XML to a readable shape; it
 * is not a sanitiser for markup anyone renders.
 */
export function stripTags(text: string, tag: RegExp = /<[^>]+>/gu): string {
	let previous: string;
	do {
		previous = text;
		text = text.replace(tag, '');
	} while (text !== previous);
	return text;
}
