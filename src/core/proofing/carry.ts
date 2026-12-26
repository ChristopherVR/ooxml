// Ranges of a text that was edited since: what the edit did not touch moves along.

interface Range {
	readonly start: number;
	readonly end: number;
}

const inWord = (char: string | undefined): boolean =>
	char !== undefined && /[\p{L}\p{M}\p{N}'’]/u.test(char);

/** Whether `index` stands inside a word, or against one when `touching`. */
export function atWord(text: string, index: number, touching: boolean): boolean {
	const before = inWord(text[index - 1]);
	const after = inWord(text[index]);
	return touching ? before || after : before && after;
}

/**
 * `ranges` of `before` in the edited text `after`. One that the edit changed is dropped, and one
 * whose first or last word it made longer.
 */
export function carryRanges<T extends Range>(
	before: string,
	after: string,
	ranges: readonly T[],
): T[] {
	if (before === after) return [...ranges];
	const shortest = Math.min(before.length, after.length);
	let head = 0;
	while (head < shortest && before[head] === after[head]) head++;
	let tail = 0;
	while (
		tail < shortest - head &&
		before[before.length - 1 - tail] === after[after.length - 1 - tail]
	)
		tail++;
	const shift = after.length - before.length;
	return ranges.flatMap((range) => {
		if (range.end <= head) return atWord(after, range.end, false) ? [] : [range];
		if (range.start < before.length - tail) return [];
		const start = range.start + shift;
		return atWord(after, start, false) ? [] : [{ ...range, start, end: range.end + shift }];
	});
}
