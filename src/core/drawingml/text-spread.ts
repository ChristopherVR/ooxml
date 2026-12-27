const isHigh = (text: string, at: number) => /[\uD800-\uDBFF]/.test(text[at - 1] ?? '');

/** What an edit of `before` to `next` replaces: from `start` up to `end` characters from the end. */
export function changedText(before: string, next: string): { start: number; end: number } {
	const most = Math.min(before.length, next.length);
	let start = 0;
	while (start < most && before[start] === next[start]) start++;
	let end = 0;
	while (end < most - start && before.at(-1 - end) === next.at(-1 - end)) end++;
	// Never between the two halves of one character.
	if (isHigh(before, start) || isHigh(next, start)) start--;
	if (isHigh(before, before.length - end) || isHigh(next, next.length - end)) end--;
	return { start, end };
}

/**
 * The text of each of `parts` (the runs of a line) when the line becomes `next`: what did not change
 * at either end stays in its run, and what is new goes into the run where the change starts, as
 * typed text takes the look of the text before it.
 */
export function spreadText(parts: readonly string[], next: string): string[] {
	const before = parts.join('');
	const { start, end } = changedText(before, next);
	const stop = before.length - end;
	const added = next.slice(start, next.length - end);
	let at = 0;
	let placed = false;
	return parts.map((part, index) => {
		const from = at;
		at += part.length;
		const here = !placed && (start < at || (start === stop && start === at && at > 0));
		const takes = here || (!placed && index === parts.length - 1);
		placed ||= takes;
		const head = part.slice(0, Math.max(0, start - from));
		return head + (takes ? added : '') + part.slice(Math.max(0, stop - from));
	});
}
