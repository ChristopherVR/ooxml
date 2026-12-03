import { describe, expect, it } from 'vitest';
import { pageLines } from './lines';
import { buildParagraphs } from './paragraphs';
import { AREA, importedParagraphs, PITCH, span } from './test-support/helpers';

describe('bold lines in a paragraph', () => {
	it('keeps a bold line that runs to the right edge in its paragraph', () => {
		const { lines } = pageLines(0, [
			span('Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed', 70, 100, false, 450),
			span('Example Sample Name for Generic Testing Purposes', 70, 100 + PITCH, true, 450),
			span('and the rest of the sentence after the bold words.', 70, 100 + 2 * PITCH, false, 230),
		]);
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(1);
	});

	it('starts a new paragraph after a short bold line (a heading)', () => {
		const { lines } = pageLines(0, [
			span('Heading', 70, 100, true),
			span(
				'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed',
				70,
				100 + PITCH,
				false,
				450,
			),
		]);
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(2);
	});

	it('keeps a right-aligned bold name and the line under it apart', () => {
		const { lines } = pageLines(0, [
			span('Example Name', 450, 100, true, 70),
			span('name@example.com', 430, 100 + PITCH, false, 90),
		]);
		expect(buildParagraphs(lines, AREA, 11)).toHaveLength(2);
	});

	it('keeps the paragraph of a Word PDF with a bold line whole (bold-line-in-paragraph.pdf)', async () => {
		const body = (await importedParagraphs('bold-line-in-paragraph.pdf')).filter((paragraph) =>
			paragraph.text.includes('Example Sample Name'),
		);
		expect(body).toHaveLength(1);
		expect(body[0]!.text).toMatch(/then ends here at last\.$/);
	});
});
