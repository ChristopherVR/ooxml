// The ends of a Visio line with arrowheads: rows that repeat the end point, and moves beside the line,
// are passed over in one go, however many a small drawing has.
import {
	layoutVisioArrowPath,
	visioArrowApart,
	visioArrowPlacement,
	visioDrawsArrowheads,
	visioFilledArrow,
} from '../../../visio';
import type { SecurityCase } from '../case';

export const cases: SecurityCase[] = [
	{
		name: 'a Visio line whose end points are repeated very often is laid out in linear time',
		limits: { ms: 3_000, heapMb: 512 },
		run() {
			const count = 160_000;
			const arrow = visioFilledArrow(4, 2, 0.01);
			const path = `M 0 0${' L 0 0'.repeat(count)} L 4 0${' L 4 0'.repeat(count)}`;
			const line = layoutVisioArrowPath(path, arrow, arrow);
			const strays = `${'M 0 1 '.repeat(count)}M 0 0 L 4 0`;
			return {
				drawn: visioDrawsArrowheads({ path, fill: false }),
				same: line?.path === layoutVisioArrowPath('M 0 0 L 4 0', arrow, arrow)?.path,
				apart: visioArrowApart(strays, 'start'),
				at: visioArrowPlacement(strays, 'start', 0)?.slice(4),
			};
		},
		expected: { drawn: true, same: true, apart: true, at: [0, 1] },
	},
];
