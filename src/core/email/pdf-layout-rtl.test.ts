import { describe, expect, it } from 'vitest';
import { syntheticTrueType } from '../text/truetype/test-support/synthetic-truetype';
import { emailHtmlBlocks } from './html-flow';
import { fills, printHtml, span } from './test-support/pdf-print';
import type { PdfPageContent } from '../pdf';

/** A font that writes alef and bet, each with a glyph of its own. */
const fonts = [
	{
		family: 'Hebrew',
		data: syntheticTrueType([
			[0x5d0, 1],
			[0x5d1, 2],
		]),
	},
];
const LEFT = 54;
const RIGHT = 595.28 - 54;

const print = (html: string) => printHtml(html, { fonts, header: false });

/** The text of the page's lines, left to right, as a reader sees it. */
function lines(page: PdfPageContent): string[] {
	const rows = new Map<number, { x: number; text: string }[]>();
	for (const item of page.spans) {
		const y = Math.round(item.y);
		rows.set(y, [...(rows.get(y) ?? []), { x: item.x, text: item.text }]);
	}
	return [...rows.entries()]
		.sort(([a], [b]) => a - b)
		.map(([, row]) =>
			row
				.sort((a, b) => a.x - b.x)
				.map(({ text }) => text)
				.join(''),
		);
}
const flat = (text: string) => text.replace(/\s+/g, '');

describe('right-to-left mail bodies', () => {
	it('draws a right-to-left word from its last letter to its first', async () => {
		const { page, result } = await print('<p>one אב two</p>');
		expect(flat(lines(page)[0]!)).toBe('oneבאtwo');
		expect(span(page, 'one').x).toBeCloseTo(LEFT, 0);
		expect(result.report.omitted).toEqual([]);
	});

	it('aligns a right-to-left paragraph right, declared or by its first strong letter', async () => {
		for (const html of [
			'<p dir="rtl">אב abc</p>',
			'<p>אב abc</p>',
			'<p style="direction:rtl">אב abc</p>',
			'<p dir="auto">12 אב abc</p>',
		]) {
			const { page } = await print(html);
			// The line starts with its first word at the right edge and ends with the Latin one.
			expect(flat(lines(page)[0]!)).toMatch(/^abcבא/);
			expect(span(page, 'abc').x).toBeGreaterThan(RIGHT - 80);
		}
		const { page } = await print('<div dir="ltr"><p>אב abc</p></div>');
		expect(span(page, 'א').x).toBeCloseTo(LEFT, 0);
		expect(flat(lines(page)[0]!)).toBe('באabc');
	});

	it('keeps explicit alignment and puts the end of the line at the left', async () => {
		const left = await print('<p dir="rtl" align="left">אב</p>');
		expect(span(left.page, 'א').x).toBeCloseTo(LEFT, 0);
		const end = await print('<p dir="rtl" style="text-align:end">אב</p>');
		expect(span(end.page, 'א').x).toBeCloseTo(LEFT, 0);
		expect(emailHtmlBlocks('<p style="text-align:end">abc</p>').blocks[0]).toMatchObject({
			align: 'right',
		});
	});

	it('breaks a long paragraph in reading order', async () => {
		const { page } = await print(`<p dir="rtl">אב ${'בב '.repeat(300)}one</p>`);
		const all = lines(page).map(flat);
		expect(all.length).toBeGreaterThan(1);
		expect(all[0]).toMatch(/בא$/);
		expect(all.at(-1)).toMatch(/^one/);
	});

	it('keeps numbers readable and follows the direction of an inline element', async () => {
		const price = await print('<p dir="rtl">אב 1,234.50 א</p>');
		expect(flat(lines(price.page)[0]!)).toBe('א1,234.50בא');
		const bdo = await print('<p>x <bdo dir="rtl">abc</bdo> y</p>');
		expect(flat(lines(bdo.page)[0]!)).toBe('xcbay');
		// The direction of a first inline element is not its paragraph's.
		expect(emailHtmlBlocks('<p><span dir="rtl">אב</span> x</p>').blocks[0]).not.toHaveProperty(
			'direction',
		);
		expect(emailHtmlBlocks('<p>a</p><span dir="rtl"> </span><p>b</p>').blocks).toHaveLength(2);
	});

	it('puts list numbers and bullets to the right of their items', async () => {
		const { page } = await print('<ol dir="rtl"><li>אב</li></ol>');
		expect(flat(lines(page)[0]!)).toBe('בא.1');
		expect(span(page, 'א').x).toBeLessThan(RIGHT - 22);
	});

	it('runs the columns of a right-to-left table from right to left', async () => {
		const cells = (dir: string) =>
			`<table dir="${dir}" cellspacing="0"><tr><td width="40" bgcolor="red">a</td><td width="80" bgcolor="blue">b</td></tr></table>`;
		const { page } = await print(cells('rtl'));
		const [first] = fills(page, '#ff0000');
		const [second] = fills(page, '#0000ff');
		expect(second!.x1).toBeCloseTo(first!.x0, 1);
		expect(first!.x1).toBeCloseTo(RIGHT, 0);
		expect(span(page, 'a').x).toBeGreaterThan(first!.x0);
		const ltr = (await print(cells('ltr'))).page;
		expect(fills(ltr, '#ff0000')[0]!.x0).toBeCloseTo(LEFT, 0);
	});

	it('aligns text to a cell narrower than the least line width', async () => {
		const { page } = await print(
			'<table cellspacing="0" cellpadding="0"><tr><td width="12" align="right" bgcolor="red">i</td><td>x</td></tr></table>',
		);
		const [cell] = fills(page, '#ff0000');
		expect(span(page, 'i').x).toBeLessThan(cell!.x1);
	});

	it('orders right-to-left words of the header block', async () => {
		const { page } = await printHtml('<p>x</p>', { fonts }, { subject: 'Re: אב' });
		expect(page.spans.map((item) => item.text).join('')).toContain('בא');
	});
});
