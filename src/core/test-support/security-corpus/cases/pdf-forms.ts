import { openPdf } from '../../../pdf/index';
import { formTreePdf } from '../../../pdf/test-support/form-tree';
import type { SecurityCase } from '../case';

// Each form draws the next ten times: the tree is 10^11 rectangles in a few kilobytes, and
// a reader that only checked depth and cycles ran it for as long as it took to draw them.
export const cases: readonly SecurityCase[] = [
	{
		name: 'forms that each draw the next many times are cut off at a run budget',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const page = await (await openPdf(formTreePdf(10, 12))).page(0);
			return {
				stopped: page.notes?.includes('The page draws too many groups; the rest were not read.'),
				read: page.rules.length > 0,
			};
		},
		expected: { stopped: true, read: true },
	},
];
