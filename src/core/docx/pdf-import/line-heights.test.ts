import { describe, expect, it } from 'vitest';
import { a4Pdf, documentXml, pdfText as text } from './test-support/helpers';

describe('space between lines of different heights', () => {
	it('puts the descent of the line before and the ascent of the next between their baselines', async () => {
		// An 11 pt line, then a 16 pt line 30 pt lower: Helvetica lines are 1.15 em high, and 80 % of
		// a line is above its baseline, so 30 - 12.65 - 0.8 * (18.4 - 12.65) = 12.75 pt remain.
		const pdf = a4Pdf([
			text(70.8, 760, 'A short opening line ends here.') +
				text(70.8, 730, 'A larger line follows.', 16) +
				text(70.8, 700, 'Then the body goes on as before.'),
		]);
		const xml = await documentXml(pdf);
		const at = xml.indexOf('A larger line follows.');
		expect(xml.slice(xml.lastIndexOf('<w:p>', at), at)).toContain('w:before="255"');
	});
});
