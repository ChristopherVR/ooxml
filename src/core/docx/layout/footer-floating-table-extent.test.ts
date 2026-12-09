import { describe, expect, it } from 'vitest';
import { createDocument, twips } from '../index';
import type { Table } from '../model';
import { createFakeMeasurer } from './index';
import { flowStory } from './story-flow';

const measurer = createFakeMeasurer();

function footer(verticalAnchor: 'page' | 'margin' | 'text', count = 5) {
	const rows = Array.from({ length: count }, (_, index) => `r${index}`).map((text) => [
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

	// Word 16, R-pied-flottant-fin.docx: Word lays the footer text out from the top of the bottom
	// margin. Its last paragraph meets the table floating at the page bottom and moves below it, so
	// the body stops as far above the footer distance as that paragraph lies below the margin's
	// top, the same for a 71 pt and an 85 pt table (321 lines of 2 pt both); with a footer distance
	// of 72 pt instead of 48.2 the body stops 23.8 pt higher. A table that stays below the margin's
	// top meets no text and takes no room from the body (350 lines, as without a footer).
	const page = {
		widthPx: 800,
		heightPx: 1000,
		marginTopPx: 100,
		marginRightPx: 100,
		marginBottomPx: 100,
		marginLeftPx: 100,
	};
	const onPage = (count: number, distancePx = 64) => {
		const flow = flowStory(
			createDocument(),
			footer('page', count),
			600,
			measurer,
			{},
			() => {},
			page,
			distancePx,
		);
		return flow.heightPx;
	};

	it('moves the footer text below a page-bottom table that rises past the margin top', () => {
		const paragraph = onPage(0);
		expect(onPage(12)).toBeCloseTo(100 + paragraph, 3);
		expect(onPage(10)).toBeCloseTo(onPage(12), 3);
		expect(onPage(12, 90)).toBeCloseTo(onPage(12), 3);
	});

	it('takes no room for a page-bottom table that stays below the margin top', () => {
		expect(onPage(2)).toBeCloseTo(onPage(0), 3);
	});
});
