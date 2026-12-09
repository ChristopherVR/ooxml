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
