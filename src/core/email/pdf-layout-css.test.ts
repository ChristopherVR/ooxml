import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../digest/base64';
import { encodePng } from '../drawingml/raster-encode';
import { emailHtmlBlocks } from './html-flow';
import { fills, printHtml as print, span } from './test-support/pdf-print';

/** A 40 x 20 pixel red PNG. */
const PNG = encodePng(
	40,
	20,
	new Uint8Array(40 * 20 * 3).map((_, i) => (i % 3 ? 0 : 255)),
);
const pngAttachment = {
	name: 'hero.png',
	mimeType: 'image/png',
	bytes: PNG,
	contentId: 'hero',
	inline: true,
};
const latin1 = (bytes: Uint8Array) =>
	Array.from(bytes, (byte) => String.fromCharCode(byte)).join('');

describe('exportEmailPdf: row spans', () => {
	it('draws a cell spanning rows beside the rows it spans, with colspan in the same table', async () => {
		const { page } = await print(
			`<table cellspacing="0" cellpadding="4">
				<tr><td rowspan="2" style="background:#ff0000">TALL</td><td>first</td><td>x1</td></tr>
				<tr><td>second</td><td>x2</td></tr>
				<tr><td colspan="2" style="background:#00ff00">WIDE</td><td>third</td></tr>
			</table>`,
		);
		const tall = fills(page, '#ff0000')[0]!;
		const first = span(page, 'first');
		const second = span(page, 'second');
		const third = span(page, 'third');
		expect(first.x).toBeGreaterThan(tall.x1);
		expect(Math.abs(first.x - second.x)).toBeLessThan(0.5);
		// The tall cell covers both rows, and its text is centred between them.
		expect(tall.y1 - tall.y0).toBeGreaterThan((second.y - first.y) * 1.5);
		const tallText = span(page, 'TALL');
		expect(tallText.y).toBeGreaterThan(first.y + 2);
		expect(tallText.y).toBeLessThan(second.y - 2);
		// The wide cell runs under both the spanning column and the next one.
		const wide = fills(page, '#00ff00')[0]!;
		expect(wide.x0).toBeCloseTo(tall.x0, 0);
		expect(wide.x1).toBeGreaterThan(first.x + first.width);
		expect(third.x).toBeGreaterThan(wide.x1 - 0.5);
		expect(Math.abs(span(page, 'x1').x - third.x)).toBeLessThan(0.5);
	});

	it('limits a row span to its row group and grows the rows a tall spanning cell needs', async () => {
		const { page } = await print(
			`<table cellspacing="0"><tbody>
				<tr><td rowspan="9">A<br>B<br>C<br>D<br>E<br>F</td><td>one</td></tr>
				<tr><td>two</td></tr>
			</tbody><tbody><tr><td>after</td><td>next</td></tr></tbody></table>`,
		);
		expect(span(page, 'two').y - span(page, 'one').y).toBeGreaterThan(20);
		expect(span(page, 'after').y).toBeGreaterThan(span(page, 'F').y);
		expect(span(page, 'after').x).toBeLessThan(span(page, 'one').x);
	});
});

describe('exportEmailPdf: border styles', () => {
	it('strokes dashed and dotted borders with dash arrays and keeps solid ones filled', async () => {
		const { page } = await print(
			`<div style="border:2px dashed #ff0000;padding:4px">dashed box</div>
			<div style="border-bottom:3px dotted #0000ff">dotted rule</div>
			<div style="border-top:1px dotted #00ff00">thin dots</div>
			<table cellspacing="0"><tr><td style="border-left:1.5pt dashed #ff00ff">cell</td></tr></table>
			<div style="border-top:1px solid #333333">solid</div>`,
		);
		const strokes = (color: string) => page.rules.filter((r) => r.stroked && r.color === color);
		const dashed = strokes('#ff0000');
		// The side borders are drawn beside each slice (top padding, the line, bottom padding).
		expect(dashed.filter((r) => r.y1 - r.y0 < 0.01)).toHaveLength(2);
		expect(dashed.length).toBe(8);
		for (const rule of dashed) {
			expect(rule.dash).toEqual([4.5, 4.5]);
			expect(rule.lineWidth).toBeCloseTo(1.5, 2);
		}
		expect(fills(page, '#ff0000')).toEqual([]);
		const dotted = strokes('#0000ff');
		expect(dotted).toHaveLength(1);
		expect(dotted[0]!.dash).toEqual([0, 4.5]);
		expect(dotted[0]!.y1 - dotted[0]!.y0).toBeLessThan(0.01);
		expect(strokes('#00ff00')[0]!.dash).toEqual([0.75, 0.75]);
		const cell = strokes('#ff00ff')[0]!;
		expect(cell.x1 - cell.x0).toBeLessThan(0.01);
		expect(cell.y1 - cell.y0).toBeGreaterThan(5);
		expect(fills(page, '#333333')).toHaveLength(1);
	});

	it('keeps a dashed side border regular across the lines of a long box', async () => {
		const lines = Array.from({ length: 6 }, (_, i) => `line ${i}`).join('<br>');
		const { page } = await print(`<div style="border-left:2px dashed #ff0000">${lines}</div>`);
		const pieces = page.rules
			.filter((r) => r.stroked && r.color === '#ff0000')
			.sort((a, b) => a.y0 - b.y0);
		expect(pieces.length).toBeGreaterThan(5);
		// Consecutive pieces meet, so the pattern is phased by the page rather than restarted.
		for (let i = 1; i < pieces.length; i++)
			expect(Math.abs(pieces[i]!.y0 - pieces[i - 1]!.y1)).toBeLessThan(0.01);
	});

	it('draws a double border as two lines with a gap', async () => {
		const { page } = await print('<div style="border-top:6px double #00aa00">double</div>');
		const lines = fills(page, '#00aa00');
		expect(lines).toHaveLength(2);
		expect(lines[0]!.y1 - lines[0]!.y0).toBeCloseTo(1.5, 1);
		expect(Math.abs(lines[1]!.y0 - lines[0]!.y0)).toBeCloseTo(3, 1);
	});
});

describe('exportEmailPdf: background pictures', () => {
	it('draws a cid: background picture once, placed and sized as the style says', async () => {
		const { page, result } = await print(
			`<div style="background:#202020 url(cid:hero) no-repeat right bottom / 60px 30px;height:100px;color:#ffffff">over a picture</div>`,
			{},
			{ attachments: [pngAttachment] },
		);
		const picture = page.images.find((image) => image.pixelWidth === 40)!;
		expect(picture).toBeTruthy();
		expect(picture.width).toBeCloseTo(45, 0);
		expect(picture.height).toBeCloseTo(22.5, 0);
		const box = fills(page, '#202020')[0]!;
		expect(picture.x + picture.width).toBeCloseTo(box.x1, 0);
		expect(span(page, 'over a picture').color).toBe('#ffffff');
		expect(result.report.omitted).toEqual([]);
	});

	it('tiles a repeated data: background with a pattern and reads the background attribute', async () => {
		const data = `data:image/png;base64,${encodeBase64(PNG)}`;
		const { result } = await print(
			`<table background="cid:hero" width="300"><tr><td style="background-image:url(${data});background-repeat:repeat-x">tiled</td></tr></table>`,
			{},
			{ attachments: [pngAttachment] },
		);
		const pdf = latin1(result.bytes);
		expect(pdf.match(/\/PatternType 1/g)?.length).toBeGreaterThanOrEqual(2);
		expect(result.report.omitted).toEqual([]);
	});

	it('never fetches a background picture on the web and reports it', async () => {
		const { result, page } = await print(
			'<div style="background:#123456 url(https://example.com/bg.png)">web</div>',
		);
		expect(page.images).toEqual([]);
		expect(fills(page, '#123456')).toHaveLength(1);
		expect(result.report.omitted.find((entry) => entry.kind === 'layout')?.reason).toContain(
			'Background pictures on the web are not downloaded',
		);
	});

	it('reads the background shorthand and longhands into the box style', () => {
		const { blocks } = emailHtmlBlocks(
			`<div style="background:url('cid:a') no-repeat center top;background-size:cover">x</div>
			<div style="background-image:url(data:image/png;base64,AAAA);background-position:10px 50%">y</div>
			<div style="background-image:url(cid:a);background:#ff0000">z</div>`,
		);
		const styles = blocks.map((block) => (block.kind === 'box' ? block.style : undefined));
		expect(styles[0]?.backgroundImage).toEqual({
			src: 'cid:a',
			repeat: 'no-repeat',
			size: 'cover',
			position: [{ percent: 50 }, { percent: 0 }],
		});
		expect(styles[1]?.backgroundImage).toEqual({
			src: 'data:image/png;base64,AAAA',
			repeat: 'repeat',
			position: [{ pt: 7.5 }, { percent: 50 }],
		});
		expect(styles[2]?.backgroundImage).toBeUndefined();
		expect(styles[2]?.background).toBe('FF0000');
	});
});
