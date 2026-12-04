import { describe, expect, it } from 'vitest';
import { pageLines } from './lines';
import { markerOf } from './list-markers';
import { buildParagraphs } from './paragraphs';
import { AREA, importedParagraphs, PITCH, span } from './test-support/helpers';

describe('labels in running text', () => {
	it('keeps a line that starts with a number of the running text in its paragraph', () => {
		const { lines } = pageLines(0, [
			span(
				'Lorem ipsum dolor sit amet, consectetur adipiscing elit, see item',
				70,
				100,
				false,
				450,
			),
			span('2°', 70, 100 + PITCH),
			span(
				'of the list and step 4 of the series, all of which follow.',
				83,
				100 + PITCH,
				false,
				300,
			),
		]);
		expect(markerOf(lines[1]!)).toMatchObject({ format: 'decimal', suffix: '°' });
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(1);
	});

	it('still starts an item after a line that ends short', () => {
		const { lines } = pageLines(0, [
			span('The list follows:', 70, 100),
			span('1.', 70, 100 + PITCH),
			span('lorem ipsum dolor sit amet.', 83, 100 + PITCH),
		]);
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(2);
	});

	it('keeps the numbers of a Word PDF paragraph in it (labels-in-running-text.pdf)', async () => {
		const paragraphs = await importedParagraphs('labels-in-running-text.pdf');
		expect(paragraphs.map((paragraph) => paragraph.text).filter(Boolean)).toHaveLength(2);
		expect(paragraphs.some((paragraph) => paragraph.xml.includes('<w:numPr>'))).toBe(false);
	});
});
