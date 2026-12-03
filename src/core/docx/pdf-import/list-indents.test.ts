import { describe, expect, it } from 'vitest';
import { a4Pdf, documentXml, pdfText as text } from './test-support/helpers';

describe('PDF import: list items whose next lines go back under the marker', () => {
	it('writes them without a hanging indent, with a tab stop after the marker', async () => {
		const item = (y: number, first: string, next: string) =>
			text(70.8, y, '-') + text(88.8, y, first) + text(70.8, y - 14.5, next);
		const pdf = a4Pdf([
			item(
				760,
				'Item 1 of the list, lorem ipsum dolor sit amet',
				'and its second line under the dash',
			) +
				item(
					720,
					'Item 2 of the list, lorem ipsum dolor sit amet',
					'and its second line under the dash',
				) +
				item(
					680,
					'Item 3 of the list, lorem ipsum dolor sit amet',
					'and its second line under the dash',
				),
		]);
		const xml = await documentXml(pdf);
		const items = xml.split('<w:p>').filter((p) => p.includes('<w:numPr>'));
		expect(items.length).toBeGreaterThan(1);
		for (const p of items) {
			expect(p).not.toContain('w:hanging');
			expect(p).toMatch(/w:firstLine="0"/);
			expect(p).toContain('<w:tabs>');
		}
	});
});
