import { vmlPathPolylines } from '../../../docx/vml-ink';
import { scalePathAbout } from '../../../drawingml/shape-path-gradient';
import type { SecurityCase } from '../case';

// Path-number tokenisers written as `-?(?:\d*\.)?\d+` let a search starting in a long digit run
// spend the rest of the run in the optional group's `\d*` before its dot fails (js/polynomial-redos,
// "many repetitions of '0'"). In these tokenisers the plain `\d+` that follows always matched, so
// the old code also stayed linear here; the digits now start outside the optional piece, and these
// cases hold path data of long digit runs, with and without dots, to a linear time budget.
const RUN = 200_000;

export const cases: readonly SecurityCase[] = [
	{
		name: 'a gradient path with long digit runs is scaled in proportion to its length',
		limits: { ms: 1_000, heapMb: 256 },
		run() {
			const digits = scalePathAbout(`M${'0'.repeat(RUN)} 1`, 2, 0, 0);
			const dots = scalePathAbout(`M${'0.'.repeat(RUN / 2)}x`, 2, 0, 0);
			return { digits: digits?.length ?? -1, dots: dots === undefined };
		},
		expected: { digits: 5, dots: true },
	},
	{
		name: 'a VML ink path with long digit runs is read in proportion to its length',
		limits: { ms: 1_000, heapMb: 256 },
		run() {
			const digits = vmlPathPolylines(`m${'0'.repeat(RUN)},1l2,2e`);
			const dots = vmlPathPolylines(`m${'0.'.repeat(RUN / 2)}e`);
			return { digits: digits.map((line) => line.length), dots: dots.length };
		},
		expected: { digits: [2], dots: 1 },
	},
];
