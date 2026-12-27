/**
 * For each of `lines`, the line of `before` whose look it keeps. Lines that did not change are
 * matched from both ends, so taking a line out or adding one leaves the others their own look; a
 * changed line takes that of the line in its place, and an added one that of the line above it.
 * Undefined when there was no line before.
 */
export function lineSources(
	lines: readonly string[],
	before: readonly string[],
): (number | undefined)[] {
	const most = Math.min(lines.length, before.length);
	let start = 0;
	while (start < most && lines[start] === before[start]) start++;
	let end = 0;
	while (end < most - start && lines.at(-1 - end) === before.at(-1 - end)) end++;
	return lines.map((_line, index) => {
		if (!before.length) return undefined;
		if (index >= lines.length - end) return index - lines.length + before.length;
		// Past the changed lines: the last of them, or the line above when none was there.
		return Math.max(0, Math.min(index, before.length - end - 1));
	});
}

const isHigh = (text: string, at: number) => /[\uD800-\uDBFF]/.test(text[at - 1] ?? '');

/**
 * The text of each of `parts` (the runs of a line) when the line becomes `next`: what did not change
 * at either end stays in its run, and what is new goes into the run where the change starts, as
 * typed text takes the look of the text before it.
 */
export function spreadText(parts: readonly string[], next: string): string[] {
	const before = parts.join('');
	const most = Math.min(before.length, next.length);
	let start = 0;
	while (start < most && before[start] === next[start]) start++;
	let end = 0;
	while (end < most - start && before.at(-1 - end) === next.at(-1 - end)) end++;
	// Never between the two halves of one character.
	if (isHigh(before, start) || isHigh(next, start)) start--;
	if (isHigh(before, before.length - end) || isHigh(next, next.length - end)) end--;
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
