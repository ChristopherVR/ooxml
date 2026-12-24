/**
 * Where a range of a text is after that text was changed by somebody else, or by an undo.
 *
 * The range stands for the lines it touches. It follows them past lines that came, went or changed
 * around them, and through typing in them. Where it is not certain which lines they are now (they
 * were deleted, split, joined or rewritten, or one like them came beside them) there is no answer.
 *
 * Selected characters are stricter: they are the same ones only while nothing in them changed.
 *
 * @module editor/render/held-text-range
 */

export interface TextRange {
	start: number;
	end: number;
}

const lineAt = (text: string, position: number): number =>
	text.slice(0, position).split('\n').length - 1;

/** The lines a range touches. One that ends before the first character of a line leaves it out. */
function touchedLines(text: string, { start, end }: TextRange): { first: number; last: number } {
	const next = text[end];
	const isBeforeLine = end > start && text[end - 1] === '\n' && next !== undefined && next !== '\n';
	return { first: lineAt(text, start), last: lineAt(text, isBeforeLine ? end - 1 : end) };
}

/** Whether `after` is `before` with something typed or deleted in it, not another line. */
function isSameLineEdited(before: string, after: string): boolean {
	const most = Math.min(before.length, after.length);
	let head = 0;
	while (head < most && before[head] === after[head]) head++;
	let tail = 0;
	while (head + tail < most && before.at(-1 - tail) === after.at(-1 - tail)) tail++;
	return (head + tail) * 2 >= most;
}

/** The place of each line that is there only once. */
function singleLines(lines: readonly string[]): Map<string, number | undefined> {
	const places = new Map<string, number | undefined>();
	lines.forEach((line, index) => places.set(line, places.has(line) ? undefined : index));
	return places;
}

/**
 * Finds the lines of `before` in `after`: those above and below what changed, matched from the end
 * first or from the start, then those in between that are there once or are the only one edited.
 */
function followLines(before: readonly string[], after: readonly string[], fromEnd: boolean) {
	const most = Math.min(before.length, after.length);
	let head = 0;
	let tail = 0;
	const matchHead = () => {
		while (head + tail < most && before[head] === after[head]) head++;
	};
	const matchTail = () => {
		while (head + tail < most && before.at(-1 - tail) === after.at(-1 - tail)) tail++;
	};
	for (const match of fromEnd ? [matchTail, matchHead] : [matchHead, matchTail]) match();
	const old = before.slice(head, before.length - tail);
	const now = after.slice(head, after.length - tail);
	const isEdited = old.length === 1 && now.length === 1 && isSameLineEdited(old[0]!, now[0]!);
	const [oldPlaces, places] = [singleLines(old), singleLines(now)];
	return (line: number): number | undefined => {
		if (line >= before.length - tail) return line + after.length - before.length;
		if (line < head || isEdited) return line;
		const text = before[line]!;
		const place = oldPlaces.get(text) === undefined ? undefined : places.get(text);
		return place === undefined ? undefined : head + place;
	};
}

/** The range in `after` of the lines that `range` touches in `before`; undefined if not certain. */
export function followTextRange(
	before: string,
	after: string,
	range: TextRange,
): TextRange | undefined {
	if (before === after) {
		return { start: range.start, end: range.end };
	}
	return followLineRange(before, after, touchedLines(before, range));
}

/** {@link followTextRange} for the lines `first` to `last` of `before`. */
function followLineRange(
	before: string,
	after: string,
	{ first, last }: { first: number; last: number },
): TextRange | undefined {
	const [old, now] = [before.split('\n'), after.split('\n')];
	// Of lines that are the same, either can be the new one: then the two ways do not agree.
	const [found, other] = [false, true].map((fromEnd) => {
		const follow = followLines(old, now, fromEnd);
		const line = follow(first);
		for (let next = first + 1; next <= last; next++) {
			if (line === undefined || follow(next) !== line + next - first) return undefined;
		}
		return line;
	});
	if (found === undefined || found !== other) {
		return undefined;
	}
	const start = now.slice(0, found).reduce((length, line) => length + line.length + 1, 0);
	return { start, end: start + now.slice(found, found + last - first + 1).join('\n').length };
}

/** Where `range` of `before` is in `after`, matching from the start or from the end first. */
function shiftRange(
	before: string,
	after: string,
	{ start, end }: TextRange,
	fromEnd: boolean,
): TextRange | undefined {
	const most = Math.min(before.length, after.length);
	let head = 0;
	let tail = 0;
	const matchHead = () => {
		while (head + tail < most && before[head] === after[head]) head++;
	};
	const matchTail = () => {
		while (head + tail < most && before.at(-1 - tail) === after.at(-1 - tail)) tail++;
	};
	for (const match of fromEnd ? [matchTail, matchHead] : [matchHead, matchTail]) match();
	if (end <= head) {
		return { start, end };
	}
	const shift = after.length - before.length;
	return start >= before.length - tail ? { start: start + shift, end: end + shift } : undefined;
}

/**
 * The selected characters `range` of `before` in `after`; undefined when any of them changed, or
 * when it is not certain which they are now.
 */
export function followCharacters(
	before: string,
	after: string,
	range: TextRange,
): TextRange | undefined {
	if (before === after) {
		return { start: range.start, end: range.end };
	}
	const lines = {
		first: lineAt(before, range.start),
		last: lineAt(before, range.end),
	};
	const now = followLineRange(before, after, lines);
	if (!now) {
		return undefined;
	}
	const old = before.split('\n');
	const from = old.slice(0, lines.first).reduce((length, line) => length + line.length + 1, 0);
	const text = old.slice(lines.first, lines.last + 1).join('\n');
	const inLines = { start: range.start - from, end: range.end - from };
	const [found, other] = [false, true].map((fromEnd) =>
		shiftRange(text, after.slice(now.start, now.end), inLines, fromEnd),
	);
	return found && found.start === other?.start
		? { start: now.start + found.start, end: now.start + found.end }
		: undefined;
}
