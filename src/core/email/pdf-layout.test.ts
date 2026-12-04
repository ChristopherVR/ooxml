import { describe, expect, it } from 'vitest';
import { openPdf } from '../pdf';
import type { PdfPageContent } from '../pdf';
import { NEWSLETTER, OUTLOOK_REPLY } from './__fixtures__/issue-702';
import type { EmailMessage } from './model';
import { exportEmailPdf, type EmailPdfOptions } from './pdf-export';

const GIF = Uint8Array.from(atob('R0lGODlhAQABAIAAAP///wAAACwAAAAAAQABAAACAkQBADs='), (char) =>
	char.charCodeAt(0),
);

const message = (html: string, overrides: Partial<EmailMessage> = {}): EmailMessage => ({
	format: 'eml',
	subject: 'S',
	from: { address: 'a@example.test' },
	to: [],
	cc: [],
	bcc: [],
	headers: [],
	body: { html, htmlSource: 'html' },
	attachments: [],
	warnings: [],
	...overrides,
});

async function print(html: string, options: EmailPdfOptions = {}, overrides = {}) {
	const result = await exportEmailPdf(message(html, overrides), options);
	const pdf = await openPdf(result.bytes);
	const pages: PdfPageContent[] = [];
	for (let index = 0; index < pdf.pageCount; index++) pages.push(await pdf.page(index));
	return { result, pages, page: pages[0]! };
}

const span = (page: PdfPageContent, text: string) => {
	const found = page.spans.find((item) => item.text.includes(text));
	if (!found) throw new Error(`no span ${text}: ${page.spans.map((item) => item.text).join('|')}`);
	return found;
};
const fills = (page: PdfPageContent, color: string) =>
	page.rules.filter((rule) => rule.filled && rule.color === color);
/** The fill drawn last under the point, as a reader sees it. */
const groundAt = (page: PdfPageContent, x: number, y: number) =>
	page.rules
		.filter((rule) => rule.filled && rule.x0 <= x && x <= rule.x1 && rule.y0 <= y && y <= rule.y1)
		.at(-1)?.color ?? '#ffffff';

describe('exportEmailPdf: legible text', () => {
	it('prints white text on the background it was written for', async () => {
		const { page } = await print(NEWSLETTER);
		for (const text of ['Monthly update', 'LEFT white on green', 'Read more']) {
			const item = span(page, text);
			expect(item.color).toBe('#ffffff');
			expect(groundAt(page, item.x + 2, item.y - 2)).not.toBe('#ffffff');
		}
		expect(groundAt(page, span(page, 'LEFT').x + 2, span(page, 'LEFT').y - 2)).toBe('#00bb55');
	});

	it('never prints text that would vanish when its background is not printed', async () => {
		const { page } = await print(NEWSLETTER, { backgrounds: false });
		expect(page.rules.filter((rule) => rule.filled && rule.color !== '#000000')).toEqual([]);
		for (const text of ['Monthly update', 'LEFT white on green', 'Read more'])
			expect(span(page, text).color).toBe('#000000');
		expect(span(page, 'Footer').color).toBe('#888888');
		const plain = await print(
			'<p style="color:#ffffff">white</p><p style="color:#fefefe;background-image:url(x.png)">pale</p>',
		);
		expect(span(plain.page, 'white').color).toBe('#000000');
		expect(span(plain.page, 'pale').color).toBe('#000000');
		const dark = await print('<div style="background:#000000;color:#050505">dark</div>');
		expect(span(dark.page, 'dark').color).toBe('#ffffff');
	});
});

describe('exportEmailPdf: tables and boxes', () => {
	it('lays the newsletter out as a table: columns side by side, padded and aligned', async () => {
		const { page, result } = await print(NEWSLETTER);
		const left = span(page, 'LEFT');
		const middle = span(page, 'MIDDLE');
		const right = span(page, 'RIGHT');
		expect(middle.x).toBeGreaterThan(left.x + 100);
		expect(right.x).toBeGreaterThan(middle.x + 100);
		const yellow = fills(page, '#ffcc00')[0]!;
		// Right-aligned inside the yellow cell, padding kept.
		expect(yellow.x1 - (right.x + right.width)).toBeGreaterThan(5);
		expect(yellow.x1 - (right.x + right.width)).toBeLessThan(12);
		const title = span(page, 'Monthly update');
		const banner = fills(page, '#1f4e79')[0]!;
		expect(Math.abs((banner.x0 + banner.x1) / 2 - (title.x + title.width / 2))).toBeLessThan(2);
		expect(title.fontSize).toBeGreaterThan(span(page, 'LEFT').fontSize * 1.4);
		expect(span(page, 'Footer').fontSize).toBeLessThan(left.fontSize);
		expect(page.links.map((link) => link.uri)).toContain('https://example.com/');
		expect(result.report.notes.join(' ')).toContain('scaled to the page width');
		for (const item of page.spans) expect(item.x + item.width).toBeLessThanOrEqual(page.width - 53);
	});

	it('prints the Outlook reply with its borders, header row, alignment, signature and bars', async () => {
		const { page } = await print(OUTLOOK_REPLY);
		const amount = span(page, 'Amount');
		const value = span(page, '1,200.00');
		expect(Math.abs(amount.x + amount.width - (value.x + value.width))).toBeLessThan(1);
		expect(fills(page, '#d9d9d9')).toHaveLength(2);
		expect(fills(page, '#a6a6a6').length).toBeGreaterThanOrEqual(6);
		const signature = span(page, 'Ben Example');
		expect(signature.fontSize).toBeCloseTo(9, 1);
		expect(signature.color).toBe('#7f7f7f');
		const separator = fills(page, '#e1e1e1')[0]!;
		expect(separator.x1 - separator.x0).toBeGreaterThan(400);
		expect(separator.y1 - separator.y0).toBeLessThan(2);
		const bar = fills(page, '#cccccc')[0]!;
		expect(bar.x1 - bar.x0).toBeLessThan(2);
		const quote = span(page, 'Could you send');
		expect(bar.y0).toBeLessThan(quote.y);
		expect(bar.x1).toBeLessThan(quote.x);
		expect(span(page, 'Hi Anna').fontSize).toBeCloseTo(11, 1);
	});

	it('breaks a long table between rows and keeps every row', async () => {
		const rows = Array.from(
			{ length: 150 },
			(_, index) => `<tr><td style="background:#eeeeee">Row ${index + 1}</td><td>x</td></tr>`,
		).join('');
		const { pages } = await print(`<table border="1">${rows}</table>`);
		expect(pages.length).toBeGreaterThan(1);
		const all = pages.flatMap((page) => page.spans.map((item) => item.text));
		for (const index of [1, 75, 150]) expect(all).toContain(`Row ${index}`);
		for (const page of pages)
			for (const item of page.spans) expect(item.y).toBeLessThan(page.height - 50);
	});

	it('frames a bounded number of nested boxes and keeps the text of deeper ones', async () => {
		const colours = Array.from(
			{ length: 20 },
			(_, index) => `#${(index + 1).toString(16).padStart(2, '0')}0000`,
		);
		const html = colours
			.map((colour) => `<div style="border-left:2px solid ${colour};padding-left:2px">`)
			.join('');
		const { page, result } = await print(`${html}deep<br>line`);
		expect(span(page, 'deep')).toBeTruthy();
		expect(span(page, 'line')).toBeTruthy();
		expect(fills(page, colours[11]!).length).toBeGreaterThan(0);
		expect(fills(page, colours[12]!)).toEqual([]);
		expect(result.report.omitted.find((entry) => entry.kind === 'layout')?.reason).toContain(
			'nested more than 12 deep',
		);
	});

	it('scales wide fixed layouts to the page and keeps narrow ones at their size', async () => {
		const wide = await print('<table width="1200"><tr><td width="1200">wide</td></tr></table>');
		expect(span(wide.page, 'wide').fontSize).toBeCloseTo((11 * 487.28) / 900, 0);
		const narrow = await print('<table width="300"><tr><td>narrow</td></tr></table>');
		expect(span(narrow.page, 'narrow').fontSize).toBeCloseTo(11, 1);
		expect(narrow.result.report.notes).toEqual([]);
	});
});

describe('exportEmailPdf: pictures, fonts, headers', () => {
	it('prints GIF pictures at the size of their width and height attributes', async () => {
		const { page, result } = await print(
			'<p>Logo <img src="cid:logo" width="80" height="40"> <img src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACwAAAAAAQABAAACAkQBADs="></p>',
			{},
			{
				attachments: [
					{ name: 'logo.gif', mimeType: 'image/gif', bytes: GIF, contentId: 'logo', inline: true },
				],
			},
		);
		expect(page.images).toHaveLength(2);
		const [logo] = page.images;
		expect(logo!.width).toBeCloseTo(60, 0);
		expect(logo!.height).toBeCloseTo(30, 0);
		expect(result.report.omitted).toEqual([]);
	});

	it('writes the families the message names, the default family standing in when supplied', async () => {
		const { page } = await print(
			'<p style="font-family:Times New Roman">serif</p><p><font face="Courier New">mono</font></p>',
		);
		expect(span(page, 'serif').font.name).toMatch(/Times/);
		expect(span(page, 'mono').font.name).toMatch(/Courier/);
	});

	it('lists every author of a From field', async () => {
		const { page } = await print(
			'<p>x</p>',
			{},
			{
				authors: [{ name: 'Ann', address: 'ann@example.test' }, { address: 'bob@example.test' }],
			},
		);
		expect(page.spans.map((item) => item.text).join(' ')).toContain(
			'Ann <ann@example.test>; bob@example.test',
		);
	});
});
