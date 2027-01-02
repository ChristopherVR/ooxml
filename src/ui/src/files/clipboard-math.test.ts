import { describe, expect, it } from 'vitest';

import { clipboardMath, readClipboardMath } from './clipboard-math';

const math = '<math><mi>x</mi></math>';
const transfer = (mathml: string) =>
	({
		getData: (type: string) => (type === 'application/mathml+xml' ? mathml : ''),
	}) as DataTransfer;

describe('readClipboardMath', () => {
	it('finds formulas in HTML, in their own format and as a text that is one', async () => {
		for (const [html, text, mathml] of [
			[`<p>a ${math}</p>`, 'a x', ''],
			['', 'x', math],
			['', ` <?xml version="1.0"?>\n${math}\n`, ''],
			['', '<m:math xmlns:m="m"><m:mi>x</m:mi></m:math>', ''],
		] as const) {
			const read = await readClipboardMath(html, text, mathml);
			expect(read?.html).toContain('math');
			expect(read?.math).toBeDefined();
		}
	});

	it('leaves everything else alone: no formula, text around one, or several', () => {
		expect(readClipboardMath('<p>maths</p>', 'maths')).toBeUndefined();
		expect(readClipboardMath('', `see ${math}`)).toBeUndefined();
		expect(readClipboardMath('', math + math)).toBeUndefined();
	});

	it('is not asked for text only', () => {
		expect(clipboardMath(transfer(math), '', '', true)).toBeUndefined();
		expect(clipboardMath(transfer(math), '', '')).toBeDefined();
	});
});
