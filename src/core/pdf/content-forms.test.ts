import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { formTreePdf } from './test-support/form-tree';

const TOO_MANY = 'The page draws too many groups; the rest were not read.';

describe('forms drawn by forms', () => {
	it('reads every draw of a form tree within the run budget', async () => {
		const page = await (await openPdf(formTreePdf(3, 6))).page(0);
		expect(page.rules).toHaveLength(3 ** 5);
		expect(page.notes ?? []).not.toContain(TOO_MANY);
	});

	it('stops a form tree that multiplies past the run budget and says so', async () => {
		// 10 draws per level over 12 levels is 10^11 rectangles; the budget ends it long before.
		const page = await (await openPdf(formTreePdf(10, 12))).page(0);
		expect(page.notes).toContain(TOO_MANY);
		expect(page.rules.length).toBeLessThanOrEqual(20_000);
		expect(page.rules.length).toBeGreaterThan(0);
	});
});
