import { Mapping, type StepMap } from 'prosemirror-transform';

/** A range of positions in a document. */
export interface ChangedRange {
	from: number;
	to: number;
}

/**
 * The ranges of the document after `maps` that their steps inserted or replaced content in. Each
 * step's ranges are mapped once, through the steps after it, rather than every range so far being
 * mapped again at every step. `points` are positions at a step (by its index in `maps`) that a
 * step changed without a map (an attribute step), mapped the same way.
 */
export function changedRanges(
	maps: readonly StepMap[],
	points: readonly { step: number; from: number; to: number }[] = [],
): ChangedRange[] {
	const mapping = new Mapping([...maps]);
	const ranges: ChangedRange[] = [];
	maps.forEach((map, index) => {
		const after = mapping.slice(index + 1);
		map.forEach((_oldStart, _oldEnd, from, to) =>
			ranges.push({ from: after.map(from, -1), to: after.map(to, 1) }),
		);
	});
	for (const { step, from, to } of points) {
		const after = mapping.slice(step + 1);
		ranges.push({ from: after.map(from, -1), to: after.map(to, 1) });
	}
	return ranges;
}

/** A range of the new document with the range it replaced in the old one. */
export interface Replaced extends ChangedRange {
	old: ChangedRange;
}

/**
 * What steps replaced in all, in order; ranges that touch are one. Unlike {@link changedRanges} it
 * maps no range through the later steps, so it stays fast for an edit of thousands of steps.
 */
export function replacedRanges(maps: readonly StepMap[]): Replaced[] {
	const spans: Replaced[] = [];
	for (const map of maps)
		// Each range of a step is in the positions the ranges before it in the step left.
		map.forEach((start, end, from, to) => {
			const first = { from, to: from + end - start };
			let low = 0;
			for (let high = spans.length; low < high;) {
				const middle = (low + high) >> 1;
				if (spans[middle]!.to < first.from) low = middle + 1;
				else high = middle;
			}
			let next = low;
			while (next < spans.length && spans[next]!.from <= first.to) next++;
			const [head, tail, before] = [spans[low], spans[next - 1], spans[low - 1]];
			const span: Replaced = { from, to, old: { from: 0, to: 0 } };
			if (next > low && head && tail) {
				span.from = Math.min(first.from, head.from);
				span.to = Math.max(first.to, tail.to);
				span.old = {
					from: head.old.from - (head.from - span.from),
					to: tail.old.to + (span.to - tail.to),
				};
			} else {
				const shift = before ? before.old.to - before.to : 0;
				span.to = first.to;
				span.old = { from: first.from + shift, to: first.to + shift };
			}
			const delta = to - first.to;
			span.to += delta;
			spans.splice(low, next - low, span);
			if (delta)
				for (let index = low + 1; index < spans.length; index++) {
					spans[index]!.from += delta;
					spans[index]!.to += delta;
				}
		});
	return spans;
}
