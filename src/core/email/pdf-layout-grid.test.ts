import { describe, expect, it } from 'vitest';
import { gridLines, gridTracks } from './css-grid';
import { placeItems } from './grid-place';
import type { EmailTableCell } from './html-blocks';
import { fills, GIF, printHtml, span } from './test-support/pdf-print';

const COLORS = ['#ff0000', '#00ff00', '#0000ff', '#00ffff', '#ff00ff', '#777700'];
const item = (index: number, style = '', text = `N${index}`) =>
	`<div style="background:${COLORS[index]};${style}">${text}</div>`;
const grid = (style: string, ...items: string[]) =>
	`<div style="display:grid;${style}">${items.join('')}</div>`;

/** The left, top, width and height of each item's background, in points from the margin. */
async function boxes(html: string, count: number) {
	const { page, result } = await printHtml(html, { header: false });
	expect(result.report.omitted).toEqual([]);
	return COLORS.slice(0, count).map((color) => {
		const [box] = fills(page, color);
		return [box!.x0 - 54, box!.y0 - 54, box!.x1 - box!.x0, box!.y1 - box!.y0].map(Math.round);
	});
}

// The column is 487 points wide; a line of text is 13.75 points tall.
describe('exportEmailPdf: grids', () => {
	it('sets items in rows and columns with the gaps between them', async () => {
		const placed = await boxes(
			grid(
				'grid-template-columns:100px 1fr 25%;gap:20px 40px',
				...[0, 1, 2, 3].map((n) => item(n)),
			),
			4,
		);
		expect(placed).toEqual([
			[0, 0, 75, 14],
			[105, 0, 230, 14],
			[365, 0, 122, 14],
			[0, 29, 75, 14],
		]);
	});

	it('repeats tracks a number of times, or as often as they fit', async () => {
		const three = [
			[0, 0, 157],
			[165, 0, 157],
			[330, 0, 157],
			[0, 21, 157],
		];
		const items = [0, 1, 2, 3].map((n) => item(n));
		for (const columns of ['repeat(3,minmax(0,1fr))', 'repeat(auto-fill, minmax(200px, 1fr))']) {
			const placed = await boxes(grid(`grid-template-columns:${columns};gap:10px`, ...items), 4);
			expect(placed.map((box) => box.slice(0, 3))).toEqual(three);
		}
		const fit = 'grid-template-columns:repeat(auto-fit, minmax(min(100%, 100px), 1fr))';
		expect((await boxes(grid(fit, item(0), item(1)), 2)).map(([x, , w]) => [x, w])).toEqual([
			[0, 244],
			[244, 244],
		]);
	});

	it('puts items between the lines they name, the others in the free places', async () => {
		const placed = await boxes(
			grid(
				'grid-template-columns:repeat(4,1fr)',
				item(0, 'grid-column:1 / -1'),
				item(1, 'grid-row:2 / span 2'),
				item(2, 'grid-column:span 2'),
				item(3, 'grid-column:4'),
				item(4),
			),
			5,
		);
		expect(placed).toEqual([
			[0, 0, 487, 14],
			[0, 14, 122, 28],
			[122, 14, 244, 14],
			[365, 14, 122, 14],
			[122, 28, 122, 14],
		]);
	});

	it('reads named areas, whatever the order of the items', async () => {
		const placed = await boxes(
			grid(
				`grid-template-columns:200px 1fr;grid-template-areas:'head head' 'side main'`,
				item(0, 'grid-area:main'),
				item(1, 'grid-area:side'),
				item(2, 'grid-area:head'),
			),
			3,
		);
		expect(placed.map(([x, y]) => [x, y])).toEqual([
			[150, 14],
			[0, 14],
			[0, 0],
		]);
	});

	it('fills columns first with grid-auto-flow: column', async () => {
		const placed = await boxes(
			grid('grid-auto-flow:column;gap:10px', item(0), item(1), item(2)),
			3,
		);
		expect(placed.map(([x, y]) => [x, y])).toEqual([
			[0, 0],
			[165, 0],
			[330, 0],
		]);
	});

	it('stacks the items of a grid without columns, which break over pages', async () => {
		const placed = await boxes(grid('gap:20px', item(0), item(1)), 2);
		expect(placed).toEqual([
			[0, 0, 487, 14],
			[0, 29, 487, 14],
		]);
		const { pages } = await printHtml(
			grid('', item(0, '', 'line<br>'.repeat(40)), item(1, '', 'line<br>'.repeat(40))),
			{ header: false },
		);
		expect(pages).toHaveLength(2);
		expect(fills(pages[0]!, COLORS[1]!).length).toBeGreaterThan(0);
	});

	it('prints an item set over another under it, so no text is hidden', async () => {
		const { page } = await printHtml(
			grid(
				'grid-template-columns:1fr',
				item(0, 'grid-area:1/1', 'under'),
				item(1, 'grid-area:1/1', 'over'),
			),
			{ header: false },
		);
		expect(span(page, 'over').y).toBeGreaterThan(span(page, 'under').y);
	});

	it('draws a picture no wider than its column', async () => {
		const html = grid(
			'grid-template-columns:1fr 1fr',
			'<div><img src="cid:a" style="width:100%"></div>',
			item(0),
		);
		const attachment = {
			name: 'a.gif',
			mimeType: 'image/gif',
			bytes: GIF,
			contentId: 'a',
			inline: true,
		};
		const { page } = await printHtml(html, { header: false }, { attachments: [attachment] });
		expect(fills(page, COLORS[0]!)[0]!.x0 - 54).toBeCloseTo(243.6, 0);
	});

	it('scales a grid of fixed columns wider than the page', async () => {
		const placed = await boxes(grid('grid-template-columns:500px 500px', item(0), item(1)), 2);
		expect(placed.map(([x, , w]) => [x, w])).toEqual([
			[0, 244],
			[244, 244],
		]);
	});
});

describe('text beside the items of a grid', () => {
	it('keeps its line breaks, which are no item on their own', async () => {
		const { page } = await printHtml(
			grid(
				'grid-template-columns:1fr',
				'Dear team,<br>the meeting is off<br><p>Regards</p><br> <br>',
			),
			{ header: false },
		);
		expect(page.spans.map(({ text }) => text)).toEqual([
			'Dear team,',
			'the meeting is off',
			'Regards',
		]);
		const [first, second] = page.spans;
		expect(second!.y).toBeGreaterThan(first!.y);
		const beside = await boxes(
			grid('grid-template-columns:1fr 1fr', item(0) + '<br>' + item(1)),
			2,
		);
		expect(beside[0]![1]).toBe(beside[1]![1]);
	});
});

describe('grid bounds', () => {
	it('bounds counts, lines and spans as they are read', () => {
		expect(gridTracks('repeat(1000000, 1fr)', 12, 50)!.tracks).toHaveLength(50);
		expect(gridTracks('repeat(2, repeat(9, 1fr))', 12, 50)).toBeUndefined();
		expect(gridLines('1 / 999999999')).toEqual({ start: 1, end: 1000 });
		expect(gridLines(`span ${'9'.repeat(400)}`)).toEqual({ span: 1000 });
	});

	it('places items in time that grows with their number', () => {
		const cell = (row: number): EmailTableCell => ({
			blocks: [],
			colSpan: 1,
			style: {},
			valign: 'top',
			place: { row: { span: row }, column: { span: 7 } },
		});
		const start = performance.now();
		const placed = placeItems(
			Array.from({ length: 5000 }, () => cell(1000)),
			50,
			0,
		);
		expect(performance.now() - start).toBeLessThan(2000);
		// Seven stand side by side in each of the five bands of rows; the rest join the last.
		expect(placed).toHaveLength(35);
		expect(placed.at(-1)!.over).toHaveLength(4965);
	});
});
