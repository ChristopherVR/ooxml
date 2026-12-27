import { floatExclusion, lineBoxesFor } from '../../../docx/layout/wrap';
import type { SecurityCase } from '../case';

const FLOAT = {
	xPx: 0,
	yPx: 0,
	widthPx: 200,
	heightPx: 200,
	wrap: 'tight',
	wrapText: 'bothSides',
} as const;

export const cases: readonly SecurityCase[] = [
	{
		// A blocked line looked for room a line height at a time, down to the lowest point.
		name: 'a wrap point far below the page does not hold up the text beside it',
		limits: { ms: 5_000, heapMb: 256 },
		run() {
			const far = 9e15 / 21_600;
			const vertices = [
				{ x: -far, y: -far },
				{ x: far, y: -far },
				{ x: far, y: far },
				{ x: -far, y: far },
			];
			const float = { ...FLOAT, wrapPolygon: { vertices, leftPx: 12, rightPx: 12 } };
			const lines = lineBoxesFor([floatExclusion(float)], 0, 0, 600);
			return { moved: lines(0, 20, true, 20).gapBeforePx > 0 };
		},
		expected: { moved: true },
	},
	{
		// The points were the arguments of one call, which has room for some hundred thousand.
		name: 'an outline of very many wrap points does not exhaust the stack',
		limits: { ms: 10_000, heapMb: 512 },
		run() {
			const count = 1_000_000;
			const vertices = Array.from({ length: count }, (_, at) => ({ x: at % 2, y: at / count }));
			const float = {
				...FLOAT,
				widthPx: 600,
				wrapPolygon: { vertices, leftPx: 12, rightPx: 12 },
			};
			const lines = lineBoxesFor([floatExclusion(float)], 0, 0, 600);
			return { moved: lines(0, 20, true, 20).gapBeforePx };
		},
		expected: { moved: 200 },
	},
];
