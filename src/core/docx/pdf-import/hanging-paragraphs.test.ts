import { describe, expect, it } from 'vitest';
import { pageLines } from './lines';
import { buildParagraphs } from './paragraphs';
import { AREA, importedParagraphs, PITCH, span } from './test-support/helpers';

describe('hanging paragraphs', () => {
	it('keeps a paragraph whose next lines start under the text after its label', () => {
		const { lines } = pageLines(0, [
			span('Item 1:', 70, 100),
			span('Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed', 141, 100, false, 379),
			span('do eiusmod tempor incididunt ut labore et dolore magna.', 141, 100 + PITCH, false, 300),
		]);
		const blocks = buildParagraphs(lines, AREA, 11);
		expect(blocks).toHaveLength(1);
		expect(blocks[0]!.indentLeft).toBeCloseTo(71, 0);
		expect(blocks[0]!.firstLine).toBeCloseTo(-71, 0);
	});

	it('starts a new paragraph at a line indented under nothing of a full line', () => {
		const { lines } = pageLines(0, [
			span(
				'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod',
				70,
				100,
				false,
				450,
			),
			span('A quotation set in from the left.', 120, 100 + PITCH, false, 170),
		]);
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(2);
	});

	it('keeps the hanging paragraphs of a Word PDF whole (hanging-label-paragraph.pdf)', async () => {
		const texts = (await importedParagraphs('hanging-label-paragraph.pdf'))
			.map((paragraph) => paragraph.text)
			.filter(Boolean);
		expect(texts).toHaveLength(5);
		expect(texts[1]).toMatch(/^Item 1:.*commodo consequat\.$/);
		expect(texts[3]).toMatch(/^Item 2:.*commodo consequat\.$/);
	});
});
