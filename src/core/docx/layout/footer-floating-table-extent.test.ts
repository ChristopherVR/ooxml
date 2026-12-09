import { describe, expect, it } from 'vitest';
import { createDocument, twips } from '../index';
import type { Table } from '../model';
import { createFakeMeasurer } from './index';
import { flowStory } from './story-flow';

const measurer = createFakeMeasurer();

function footer(verticalAnchor: 'page' | 'margin' | 'text') {
	const rows = ['a', 'b', 'c', 'd', 'e'].map((text) => [
		{ paragraphs: [{ type: 'paragraph' as const, id: `c-${text}`, runs: [{ text }] }] },
	]);
	const table: Table = {
		type: 'table',
		id: 'floating',
		grid: [twips(3000)],
		floating: { horizontalAnchor: 'page', verticalAnchor, yAlign: 'bottom' },
		rows,
	};
	return [table, { type: 'paragraph' as const, id: 'last', runs: [] }];
}

const heightOf = (anchor: 'page' | 'margin' | 'text', distancePx?: number) =>
	flowStory(createDocument(), footer(anchor), 600, measurer, {}, () => {}, undefined, distancePx)
		.heightPx;

describe('footer height with a floating table', () => {
	// Word 16, R-pied-tableau-flottant.docx (the 2462 footer): with the table floating at the page
	// bottom the body stops 53 lines down, the footer distance plus the table's height above the
	// page bottom, as if the table were in the footer's flow; the empty last paragraph adds nothing.
	it('reserves the height of a table floating against the page bottom', () => {
		// Five rows of one fake 15 px line at least, against about 29 px for the paragraph alone.
		expect(heightOf('page', 64)).toBeGreaterThan(5 * 15);
		expect(heightOf('margin', 64)).toBeGreaterThan(5 * 15);
	});

	it('leaves a header (no footer distance) measured by its flow alone', () => {
		expect(heightOf('page')).toBeLessThan(40);
	});
});
