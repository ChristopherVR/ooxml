import { type CellRange, MAX_COL, MAX_ROW } from '../address';
import { type AxisShift, splitRangeInBand } from './range-math';
import type { Band } from './shift-sheet';

export interface RuleArea {
	source: CellRange;
	pieces: CellRange[];
	inherited?: CellRange;
	/** Whether the shift reaches into the range, so that its extent changes. */
	resized: boolean;
}

/** Excel copies the rule from the left (above for a vertical insertion)
 * into a gap inside the rule's extent. A partial band copies only the
 * intersecting strip. Keep it with its donor when formulas split. */
export function ruleAreas(ranges: CellRange[], shift: AxisShift, band: Band): RuleArea[] {
	const { at, axis, count } = shift;
	const cross = axis === 'row' ? 'col' : 'row';
	const inside = count > 0 && ranges.some((r) => r.end[axis] >= at);
	const areas: RuleArea[] = [];
	for (const source of ranges) {
		const { start, end } = source;
		const pieces = splitRangeInBand(source, shift, band.lo, band.hi);
		if (!pieces.length) continue;
		const lo = Math.max(start[cross], band.lo);
		const hi = Math.min(end[cross], band.hi);
		const split =
			start[axis] < at
				? end[axis] >= at
				: count < 0 && start[axis] < at - count && end[axis] >= at - count;
		const area: RuleArea = { source, pieces, resized: lo <= hi && split };
		if (lo <= hi && inside && end[axis] === at - 1) {
			area.inherited = {
				start: { ...start, [axis]: at, [cross]: lo },
				end: {
					...end,
					[axis]: Math.min(axis === 'row' ? MAX_ROW : MAX_COL, at + count - 1),
					[cross]: hi,
				},
			};
		}
		areas.push(area);
	}
	return areas;
}

/** The pieces of a range a band cuts, the one inside the band before the last of those it leaves
 * where they were. This is the order in which Excel lists them for a validation. */
function cutPieces({ source, pieces }: RuleArea, shift: AxisShift, band: Band): CellRange[] {
	const cross = shift.axis === 'row' ? 'col' : 'row';
	const lo = Math.max(source.start[cross], band.lo);
	const hi = Math.min(source.end[cross], band.hi);
	const inBand = ({ start, end }: CellRange) => start[cross] >= lo && end[cross] <= hi;
	const outside = pieces
		.filter((piece) => !inBand(piece))
		.sort((x, y) => x.start[cross] - y.start[cross]);
	outside.splice(Math.max(0, outside.length - 1), 0, ...pieces.filter(inBand));
	return outside;
}

/** The ranges of a rule after the shift, in the order Excel stores them: the ranges it moves or
 * leaves whole, those it stretches or shrinks, then the pieces of those it cuts. Validations list
 * the last two groups backwards. A conditional format joins two pieces that meet along the shift
 * axis when they form an exact rectangle; joining partial edges would extend it to other cells. */
export function joinRuleAreas(
	areas: RuleArea[],
	shift: AxisShift,
	validation: boolean,
	band: Band,
): CellRange[] {
	const { axis, at } = shift;
	const cross = axis === 'row' ? 'col' : 'row';
	if (areas.length < 2 && !areas[0]?.inherited) return areas.flatMap(({ pieces }) => pieces);
	const whole = areas.filter(({ pieces }) => pieces.length === 1);
	const resized = whole.filter(({ resized }) => resized);
	if (validation) resized.reverse();
	const ranges = [...whole.filter((area) => !area.resized), ...resized].map(
		({ pieces }) => pieces[0]!,
	);
	const cut = areas.flatMap((area) => area.inherited ?? []);
	for (const area of areas) if (area.pieces.length > 1) cut.push(...cutPieces(area, shift, band));
	if (!validation) cut.reverse();
	for (const range of cut) ranges.push(range);
	if (shift.count < 0 ? validation : !cut.length) return ranges;
	const ends = new Map<string, number>();
	const starts = new Map<string, number>();
	ranges.forEach(({ start, end }, i) => {
		const key = `${start[cross]}:${end[cross]}`;
		if (end[axis] === at - 1) ends.set(key, i);
		if (start[axis] === at) starts.set(key, i);
	});
	const joined = new Set<number>();
	const combined: CellRange[] = [];
	for (const [key, i] of ends) {
		const j = starts.get(key);
		if (j === undefined) continue;
		joined.add(i);
		joined.add(j);
		combined.push({ start: ranges[i]!.start, end: ranges[j]!.end });
	}
	return joined.size ? ranges.filter((_, i) => !joined.has(i)).concat(combined) : ranges;
}
