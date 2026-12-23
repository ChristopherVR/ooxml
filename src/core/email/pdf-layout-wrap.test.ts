import { describe, expect, it } from 'vitest';
import { emailHtmlBlocks } from './html-flow';
import { fills, printHtml as print, span } from './test-support/pdf-print';

const cards = (css: string, count: number) =>
	Array.from({ length: count }, (_, i) => `<div style="${css}">Card${i + 1}</div>`).join('');

describe('exportEmailPdf: flex rows that wrap', () => {
	it('starts a new line when the items no longer fit, with the gaps of both directions', async () => {
		const { page, result } = await print(
			`<div style="display:flex;flex-wrap:wrap;gap:10px 20px">${cards('width:200px;padding:5px;background:#eeeeee', 5)}</div><p>After</p>`,
		);
		const boxes = fills(page, '#eeeeee');
		expect(boxes).toHaveLength(5);
		// Two 210 pixel boxes and their gap fit on the 487 points of an A4 page.
		expect(span(page, 'Card2').y).toBeCloseTo(span(page, 'Card1').y, 1);
		expect(boxes[1]!.x0 - boxes[0]!.x1).toBeCloseTo(15, 1);
		expect(boxes[2]!.x0).toBeCloseTo(boxes[0]!.x0, 1);
		expect(boxes[2]!.y0 - boxes[0]!.y1).toBeCloseTo(7.5, 1);
		expect(span(page, 'Card5').y).toBeGreaterThan(span(page, 'Card4').y);
		expect(span(page, 'After').y).toBeGreaterThan(boxes[4]!.y1);
		expect(result.report.notes).toEqual([]);
	});

	it('shares the room left on each line among growing items, up to their greatest width', async () => {
		const { page } = await print(
			`<div style="display:flex;flex-wrap:wrap;gap:12px">${cards('flex:1 1 250px;background:#eeeeee', 3)}</div>
			<div style="display:flex;flex-flow:row wrap">${cards('flex:1;min-width:300px;max-width:320px;box-sizing:border-box;padding:10px;background:#cccccc', 3)}</div>`,
		);
		const grown = fills(page, '#eeeeee');
		const width = (rule: { x0: number; x1: number }) => rule.x1 - rule.x0;
		expect(width(grown[0]!)).toBeCloseTo((487.28 - 9) / 2, 1);
		expect(width(grown[1]!)).toBeCloseTo(width(grown[0]!), 1);
		// The last one has its line to itself.
		expect(width(grown[2]!)).toBeCloseTo(487.28, 1);
		// `border-box` widths count the padding, and none passes its 320 pixels.
		const capped = fills(page, '#cccccc');
		expect(capped.map((rule) => Math.round(width(rule)))).toEqual([240, 240, 240]);
		expect(capped[2]!.y0).toBeGreaterThan(capped[0]!.y1 - 0.5);
	});

	it('spreads or centres every line, and stacks the lines upwards for wrap-reverse', async () => {
		const { page } = await print(
			`<div style="display:flex;flex-wrap:wrap;justify-content:space-between">${cards('width:45%;background:#eeeeee', 4)}</div>
			<div style="display:flex;flex-wrap:wrap-reverse;justify-content:center">${cards('width:300px;background:#cccccc', 3)}</div>`,
		);
		const spread = fills(page, '#eeeeee');
		expect(spread[1]!.x1).toBeCloseTo(541.28, 1);
		expect(spread[3]!.x0).toBeCloseTo(spread[1]!.x0, 1);
		const [top, left, right] = fills(page, '#cccccc');
		expect(top!.y0).toBeLessThan(left!.y0);
		expect((top!.x0 + top!.x1) / 2).toBeCloseTo(297.64, 1);
		expect((left!.x0 + right!.x1) / 2).toBeCloseTo(297.64, 1);
	});

	it('keeps a row that does not wrap on one line', async () => {
		const { page } = await print(
			`<div style="display:flex;flex-wrap:nowrap">${cards('width:300px', 3)}</div>`,
		);
		expect(span(page, 'Card3').y).toBeCloseTo(span(page, 'Card1').y, 1);
	});
});

describe('exportEmailPdf: boxes set as inline-block', () => {
	const column = (text: string) =>
		`<div style="display:inline-block;width:100%;max-width:300px;vertical-align:top;font-size:14px"><p>Head${text}</p><p>Text${text}</p></div>`;

	it('prints the columns of a mail that stack on a phone side by side', async () => {
		const { page } = await print(
			`<div style="font-size:0;text-align:center">${column('A')}<!--[if mso]></td><td><![endif]-->${column('B')}</div>`,
		);
		const [head, other] = [span(page, 'HeadA'), span(page, 'HeadB')];
		expect(other.y).toBeCloseTo(head.y, 1);
		// Each is as wide as its greatest width: 300 pixels.
		expect(other.x - head.x).toBeCloseTo(225, 0);
		expect(span(page, 'TextB').y).toBeCloseTo(span(page, 'TextA').y, 1);
		expect(span(page, 'TextA').y).toBeGreaterThan(head.y);
	});

	it('goes on to a next line when the column is full, each box at its own height', async () => {
		const { page } = await print(
			[1, 2, 3]
				.map(
					(n) =>
						`<div style="display:inline-block;width:260px;vertical-align:top;background:#eeeeee"><div>Col${n}</div>${n === 2 ? '<div>More</div>' : ''}</div>`,
				)
				.join('\n') + '<p>Next</p>',
		);
		expect(span(page, 'Col2').y).toBeCloseTo(span(page, 'Col1').y, 1);
		expect(span(page, 'Col3').y).toBeGreaterThan(span(page, 'More').y);
		expect(span(page, 'Col3').x).toBeCloseTo(span(page, 'Col1').x, 1);
		expect(span(page, 'Next').y).toBeGreaterThan(span(page, 'Col3').y);
	});

	it('lines up labels of a fixed width without a blank line for the break after them', async () => {
		const label = (text: string, width: number) =>
			`<span style="display:inline-block;width:${width}px">${text}</span>`;
		const { page } = await print(
			`<div>${label('Name', 100)}${label('Ann', 200)}<br>${label('Address', 100)}${label('Oslo', 200)}</div>`,
		);
		expect(span(page, 'Ann').x).toBeCloseTo(span(page, 'Name').x + 75, 1);
		expect(span(page, 'Oslo').x).toBeCloseTo(span(page, 'Ann').x, 1);
		expect(span(page, 'Address').y - span(page, 'Name').y).toBeLessThan(16);
	});

	it('leaves buttons and boxes beside text in the line', () => {
		const button = (text: string) =>
			`<a href="https://example.com/${text}" style="display:inline-block;padding:6px;background:#1f4e79">${text}</a>`;
		const { blocks } = emailHtmlBlocks(`<p>${button('Yes')} ${button('No')} or later</p>`);
		expect(blocks.map((block) => block.kind)).toEqual(['paragraph']);
		const beside = emailHtmlBlocks(
			'<p>See <span style="display:inline-block;width:20px">1</span><span style="display:inline-block">2</span></p>',
		);
		expect(beside.blocks.map((block) => block.kind)).toEqual(['paragraph']);
	});

	it('bounds how deep and how many boxes are set side by side', () => {
		const box = '<div style="display:inline-block;width:9px">x</div>';
		const nested = (depth: number): string =>
			depth
				? `<div style="display:inline-block"><p>a</p>${nested(depth - 1)}</div>${box}`
				: 'deepest';
		expect(JSON.stringify(emailHtmlBlocks(nested(40)).blocks)).toContain('deepest');
		const { blocks } = emailHtmlBlocks(box.repeat(5000));
		expect(blocks[0]).toMatchObject({ kind: 'table', boxes: { gap: 0, wrap: 'down' } });
	});
});
