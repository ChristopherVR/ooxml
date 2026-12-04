import { describe, expect, it } from 'vitest';
import type { PdfTextSpan } from '../../pdf/index';
import { pageLines } from './lines';
import { assignLists } from './lists';
import { buildParagraphs } from './paragraphs';
import { AREA, importedParagraphs, PITCH, span } from './test-support/helpers';

/** Items typed "<label> text" with a plain space, their second line back under the label. */
function items(labels: string[], between?: string) {
	const spans: PdfTextSpan[] = [];
	let y = 100;
	labels.forEach((label, at) => {
		const after = 70 + label.length * 5 + 3;
		spans.push(span(label, 70, y));
		spans.push(
			span('first line of the item runs on to the right edge of', after, y, false, 520 - after),
		);
		spans.push(span('the text area and ends on the next line.', 70, y + PITCH, false, 200));
		y += 2 * PITCH + 6;
		if (between && at === 0) {
			spans.push(span(between, 70, y, false, 300));
			y += PITCH + 6;
		}
	});
	const blocks = buildParagraphs(pageLines(0, spans).lines, AREA, 11);
	const definitions = assignLists(blocks);
	return { blocks, definitions };
}

const textOf = (block: { fragments: { text: string }[] }) =>
	block.fragments.map((fragment) => fragment.text).join('');

describe('typed list labels', () => {
	it('makes numbers typed with a space a list when the next item has the same kind of number', () => {
		const { blocks, definitions } = items(['1.', '2.', '3.']);
		expect(blocks.map((block) => block.list?.numId)).toEqual([1, 1, 1]);
		expect(definitions[0]!.levels[0]).toMatchObject({ format: 'decimal', text: '%1.' });
		expect(textOf(blocks[0]!).startsWith('first line')).toBe(true);
		// Its lines go back under the number: no hanging indent, a tab stop after the number.
		expect(blocks[0]!.firstLine).toBe(0);
	});

	it('makes typed dashes a list when the next item starts with the same dash', () => {
		const { blocks } = items(['-', '-']);
		expect(blocks.every((block) => block.list)).toBe(true);
	});

	it('leaves a lone typed number with a space after it as text', () => {
		const { blocks } = items(['3.']);
		expect(blocks[0]!.list).toBeUndefined();
	});

	it('reads "1°" labels and numbers them on across a paragraph between the items', () => {
		const { blocks, definitions } = items(['1°', '2°'], 'A paragraph between the two items.');
		expect(blocks.map((block) => !!block.list)).toEqual([true, false, true]);
		expect(definitions[0]!.levels[0]).toMatchObject({ format: 'decimal', text: '%1°' });
		expect(blocks[0]!.list!.numId).toBe(blocks[2]!.list!.numId);
	});

	it('reads "1º" labels (the masculine ordinal indicator) like "1°"', () => {
		const { blocks, definitions } = items(['1º', '2º']);
		expect(blocks.every((block) => block.list)).toBe(true);
		expect(definitions[0]!.levels[0]).toMatchObject({ format: 'decimal', text: '%1º' });
		expect(textOf(blocks[0]!).startsWith('first line')).toBe(true);
	});

	it('leaves "123º" and "aº" as text', () => {
		expect(items(['123º', '124º']).blocks.some((block) => block.list)).toBe(false);
		expect(items(['aº', 'bº']).blocks.some((block) => block.list)).toBe(false);
	});

	it('makes typed numbers, dashes and "1°" of a Word PDF lists (typed-labels-wrapping.pdf)', async () => {
		const numbered = (await importedParagraphs('typed-labels-wrapping.pdf')).filter((paragraph) =>
			paragraph.xml.includes('<w:numPr>'),
		);
		expect(numbered).toHaveLength(7);
		expect(numbered.every((paragraph) => paragraph.text.startsWith('Lorem ipsum'))).toBe(true);
	});
});

describe('bullet items', () => {
	it('keeps the text font on the paragraph mark of an item whose bullet is drawn in another font', () => {
		const symbol = (x: number, y: number): PdfTextSpan => ({
			...span('•', x, y),
			font: { ...span('', 0, 0).font, name: 'Symbol', family: 'Symbol' },
		});
		const spans = [0, 1, 2].flatMap((row) => [
			symbol(70, 100 + row * 2 * PITCH),
			span(`Item ${row + 1} of the list`, 88, 100 + row * 2 * PITCH, false, 120),
		]);
		const blocks = buildParagraphs(pageLines(0, spans).lines, AREA, 11);
		const definitions = assignLists(blocks);
		const level = definitions[0]!.levels[0]!;
		expect(level.format).toBe('bullet');
		expect(level.font).toBeDefined();
		expect(blocks.every((block) => block.list?.mark.font.family === 'Calibri')).toBe(true);
	});
});
