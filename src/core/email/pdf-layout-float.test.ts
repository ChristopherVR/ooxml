import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { emailHtmlBlocks } from './html-flow';
import { fills, printHtml as print, span } from './test-support/pdf-print';

const PNG = encodePng(40, 20, new Uint8Array(40 * 20 * 3).fill(128));
const pngAttachment = {
	name: 'hero.png',
	mimeType: 'image/png',
	bytes: PNG,
	contentId: 'hero',
	inline: true,
};

const LONG = 'Words flow beside the floated picture until they pass its bottom edge. '.repeat(12);

describe('exportEmailPdf: floats', () => {
	it('wraps a paragraph beside a picture floated left, then returns to the full width', async () => {
		const { page } = await print(
			`<p><img src="cid:hero" align="left" width="80" height="80" hspace="5">${LONG}</p><p>After the float</p>`,
			{},
			{ attachments: [pngAttachment] },
		);
		const picture = page.images[0]!;
		expect(picture.width).toBeCloseTo(60, 0);
		expect(picture.x).toBeCloseTo(54 + 3.75, 0);
		const lines = page.spans.filter(
			(item) => item.text.includes('Words') || item.text.includes('edge'),
		);
		const beside = lines.filter((item) => item.y < picture.y + picture.height);
		const below = lines.filter((item) => item.y > picture.y + picture.height + 12);
		expect(beside.length).toBeGreaterThan(2);
		expect(below.length).toBeGreaterThan(0);
		for (const item of beside) expect(item.x).toBeGreaterThan(picture.x + picture.width);
		for (const item of below) expect(item.x).toBeLessThan(picture.x + 1);
		expect(span(page, 'After the float').x).toBeLessThan(picture.x + 1);
	});

	it('floats a box right with its width and background, text beside it on the left', async () => {
		const { page } = await print(
			`<div style="float:right;width:150px;background:#eeeeee;padding:4px">Side note</div><p style="margin:0">${LONG}</p>`,
		);
		const pieces = fills(page, '#eeeeee');
		const side = {
			x0: pieces[0]!.x0,
			x1: pieces[0]!.x1,
			y0: Math.min(...pieces.map((rule) => rule.y0)),
			y1: Math.max(...pieces.map((rule) => rule.y1)),
		};
		expect(side.x1).toBeCloseTo(page.width - 54, 0);
		expect(side.x1 - side.x0).toBeCloseTo(112.5 + 6, 0);
		const first = span(page, 'Words');
		expect(first.y).toBeLessThan(side.y1);
		for (const item of page.spans.filter(
			(s) => s.y > side.y0 && s.y < side.y1 && s.text.includes(' '),
		))
			if (item.text !== 'Side note') expect(item.x + item.width).toBeLessThan(side.x0 + 0.5);
	});

	it('lines floats up side by side, and clear starts below them', async () => {
		const { page } = await print(
			`<div style="float:left;width:50%;background:#ddeeff">Left half</div><div style="float:left;width:50%;background:#ffeedd">Right half<br>second</div><p style="clear:both">Cleared</p>
			<table align="left" width="280"><tr><td>Column A</td></tr></table><table align="left" width="280"><tr><td>Column B</td></tr></table>`,
		);
		const left = span(page, 'Left half');
		const right = span(page, 'Right half');
		expect(right.y).toBeCloseTo(left.y, 0);
		expect(right.x).toBeCloseTo(54 + 487.28 / 2, 0);
		// Both halves are half the column wide, whatever room the first left.
		const halves = [...fills(page, '#ddeeff'), ...fills(page, '#ffeedd')];
		for (const half of halves) expect(half.x1 - half.x0).toBeCloseTo(487.28 / 2, 0);
		expect(span(page, 'Cleared').y).toBeGreaterThan(span(page, 'second').y);
		const a = span(page, 'Column A');
		const b = span(page, 'Column B');
		expect(b.y).toBeCloseTo(a.y, 0);
		expect(b.x).toBeGreaterThan(a.x + 150);
	});

	it('records floats, clear and picture spacing in the blocks', () => {
		const { blocks } = emailHtmlBlocks(
			'<p>Text <img src="cid:a" style="float:right;margin:4px 8px">more</p><br clear="all"><p>next</p>',
		);
		expect(blocks[0]).toMatchObject({
			kind: 'box',
			style: { float: 'right', marginLeft: 6, marginRight: 6 },
			spaceBefore: 3,
			spaceAfter: 3,
		});
		expect(blocks[1]).toMatchObject({ kind: 'paragraph' });
		expect(blocks[2]).toMatchObject({ kind: 'paragraph', clear: true });
	});
});

describe('exportEmailPdf: flex rows', () => {
	it('lays a flex row out side by side with its gap, a growing item filling the rest', async () => {
		const { page } = await print(
			`<div style="display:flex;gap:10px;align-items:center"><div style="background:#ff0000;padding:5px">One</div><div style="flex:1;background:#00ff00">Two<br>lines</div><div style="width:100px">Three</div></div>`,
		);
		const one = span(page, 'One');
		const two = span(page, 'Two');
		const three = span(page, 'Three');
		expect(two.x).toBeGreaterThan(one.x + one.width);
		expect(three.x).toBeGreaterThan(two.x + two.width);
		const red = fills(page, '#ff0000')[0]!;
		const green = fills(page, '#00ff00')[0]!;
		expect(green.x0 - red.x1).toBeCloseTo(7.5, 0);
		expect(three.x - green.x1).toBeCloseTo(7.5, 0);
		expect(three.x + 75).toBeCloseTo(page.width - 54, 0);
		// Centred: the one-line items sit between the two lines of the tall one.
		expect(one.y).toBeGreaterThan(two.y);
		expect(one.y).toBeLessThan(span(page, 'lines').y);
	});

	it('packs items to the start, centre or end, and stacks a column direction', async () => {
		const { page } = await print(
			`<div style="display:flex"><span>Start1</span><span>Start2</span></div>
			<div style="display:flex;justify-content:center"><span>Mid</span></div>
			<div style="display:flex;justify-content:flex-end"><span>End</span></div>
			<div style="display:flex;flex-direction:column"><div>Col1</div><div>Col2</div></div>`,
		);
		const s1 = span(page, 'Start1');
		expect(s1.x).toBeCloseTo(54, 0);
		expect(span(page, 'Start2').x).toBeCloseTo(s1.x + s1.width, 0);
		const mid = span(page, 'Mid');
		expect(mid.x + mid.width / 2).toBeCloseTo(54 + 487.28 / 2, 0);
		const end = span(page, 'End');
		expect(end.x + end.width).toBeCloseTo(page.width - 54, 0);
		expect(span(page, 'Col2').y).toBeGreaterThan(span(page, 'Col1').y);
		expect(span(page, 'Col2').x).toBeCloseTo(span(page, 'Col1').x, 0);
	});

	it('spreads the room between items for space-between, keeping each item its own width', async () => {
		const { page } = await print(
			`<div style="display:flex;justify-content:space-between"><a href="https://example.com/a" style="background:#1f4e79;color:#fff;padding:6px 12px">Button A</a><a href="https://example.com/b" style="background:#1f4e79;color:#fff;padding:6px 12px">Button B</a></div>`,
		);
		const [a, b] = fills(page, '#1f4e79').sort((x, y) => x.x0 - y.x0);
		expect(a!.x0).toBeCloseTo(54, 0);
		expect(b!.x1).toBeCloseTo(page.width - 54, 0);
		expect(a!.x1 - a!.x0).toBeCloseTo(span(page, 'Button A').width + 18, 0);
		expect(span(page, 'Button A').y).toBeCloseTo(span(page, 'Button B').y, 1);
		expect(page.links.map((link) => link.uri)).toEqual([
			'https://example.com/a',
			'https://example.com/b',
		]);
	});
});
