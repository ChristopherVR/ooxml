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
