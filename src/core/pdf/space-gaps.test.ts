import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { simplePdf } from './test-support/build';

const page = async (content: string) => (await openPdf(simplePdf(content))).page(0);

describe('space gaps', () => {
	it('keeps on each span how wide its spaces were drawn, across spans and text objects', async () => {
		// "a " then "b " 1.5 pt farther (one span: TJ), then "c" at the next space's own width (new Tm).
		const result = await page(
			'BT /F1 10 Tf 72 700 Td [(a )-150 (b )] TJ ET BT /F1 10 Tf 1 0 0 1 98.40 700 Tm (c) Tj ET',
		);
		const [first, second] = result.spans;
		expect(first!.text).toBe('a b ');
		expect([...first!.spaceGaps!.keys()]).toEqual([1, 3]);
		expect(first!.spaceGaps!.get(1)).toBeCloseTo(1.5, 5);
		// a 5.56 + space 2.78 + 1.5 + b 5.56 + space 2.78 = 18.18 from 72: c 8.22 farther.
		expect(first!.spaceGaps!.get(3)).toBeCloseTo(8.22, 5);
		expect(second!.spaceGaps).toBeUndefined();
	});

	it('records no gap for a space drawn by an invisible text render mode', async () => {
		const result = await page('BT /F1 10 Tf 3 Tr 72 700 Td [(a )-150 (b)] TJ ET');
		expect(result.spans[0]!.spaceGaps).toBeUndefined();
	});
});
