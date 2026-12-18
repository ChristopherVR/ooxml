import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../pdf';
import { parseEml } from './eml';
import type { EmailMessage } from './model';
import { exportEmailPdf } from './pdf-export';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC',
	),
	(char) => char.charCodeAt(0),
);

const message = (overrides: Partial<EmailMessage> = {}): EmailMessage => ({
	format: 'eml',
	subject: 'Lunch plans',
	from: { name: 'Ann', address: 'ann@example.test' },
	to: [{ name: 'Bob', address: 'bob@example.test' }, { address: 'carol@example.test' }],
	cc: [{ name: 'Dan' }],
	bcc: [{ name: 'Secret' }],
	date: new Date('2024-03-05T14:30:00Z'),
	headers: [],
	body: {
		html: '<p>Hello <b>team</b>,</p><ul><li>Soup</li><li>Bread</li></ul><img src="cid:pic@x" width="20" height="10"><img src="https://example.test/track.png" alt="tracker">',
		htmlSource: 'html',
	},
	attachments: [
		{
			name: 'pic.png',
			mimeType: 'image/png',
			bytes: PNG,
			contentId: 'pic@x',
			inline: true,
		},
		{ name: 'menu.pdf', mimeType: 'application/pdf', bytes: new Uint8Array([1]), inline: false },
	],
	warnings: [],
	...overrides,
});

const pageTexts = async (bytes: Uint8Array) => {
	const pdf = await openPdf(bytes);
	const pages: string[][] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		pages.push((await pdf.page(index)).spans.map((span) => span.text));
	return pages;
};

describe('exportEmailPdf', () => {
	it('prints the body alone from the top of the page without the header block', async () => {
		const result = await exportEmailPdf(message(), { header: false, margin: 54 });
		const pdf = await openPdf(result.bytes);
		const { spans } = await pdf.page(0);
		const text = spans.map((span) => span.text).join(' ');
		for (const label of ['From:', 'Sent:', 'To:', 'Subject:', 'Attachments:', 'Lunch plans'])
			expect(text).not.toContain(label);
		expect(text).toContain('Hello');
		expect(spans[0]!.text).toContain('Hello');
		const below = await openPdf((await exportEmailPdf(message(), { margin: 54 })).bytes);
		const hello = (await below.page(0)).spans.find((span) => span.text.includes('Hello'))!;
		// Where the header block was, the body starts: its first line moves up by that block's height.
		expect(spans[0]!.y).toBeLessThan(hello.y - 60);
		expect(result.attachments.map((attachment) => attachment.name)).toEqual(['menu.pdf']);
	});

	it('prints the Outlook header block, then the HTML body', async () => {
		const result = await exportEmailPdf(message(), { timeZone: 'UTC', locale: 'en-US' });
		const [page] = await pageTexts(result.bytes);
		const text = page!.join(' ');
		for (const expected of [
			'From:',
			'Ann <ann@example.test>',
			'Sent:',
			'Tuesday, March 5, 2024',
			'To:',
			'Bob <bob@example.test>; carol@example.test',
			'Cc:',
			'Subject:',
			'Lunch plans',
			'Attachments:',
			'menu.pdf',
			'Hello',
			'team',
			'Soup',
			'[tracker]',
		])
			expect(text).toContain(expected);
		expect(text).not.toContain('Secret');
		expect(text).not.toContain('pic.png');
		expect(page!.indexOf('Subject:')).toBeLessThan(page!.findIndex((t) => t.includes('Hello')));
		expect(result.report).toMatchObject({ pages: 1, body: 'html' });
		expect(result.report.omitted.map((entry) => entry.kind)).toEqual(['remote-picture']);
		expect(result.attachments.map((attachment) => attachment.name)).toEqual(['menu.pdf']);
		const pdf = await openPdf(result.bytes);
		expect((await pdf.page(0)).images).toHaveLength(1);
	});

	it('prints a plain-text body line by line across pages', async () => {
		const text = Array.from({ length: 120 }, (_, index) => `Line ${index + 1}`).join('\n');
		const result = await exportEmailPdf(message({ body: { text, textSource: 'text' } }), {
			pageSize: 'letter',
		});
		expect(result.report.pages).toBe(3);
		expect(result.report.body).toBe('text');
		const pages = await pageTexts(result.bytes);
		expect(pages.flat()).toContain('Line 120');
	});

	it('prints Bcc on request, a heading and labels in another language', async () => {
		const result = await exportEmailPdf(message({ body: {} }), {
			includeBcc: true,
			heading: 'Ann Example',
			labels: { from: 'Von:' },
		});
		const [page] = await pageTexts(result.bytes);
		expect(page).toEqual(expect.arrayContaining(['Ann Example', 'Von:', 'Bcc:', 'Secret']));
		expect(result.report.body).toBe('none');
	});

	it('writes PDF/A and reports whether every font is embedded', async () => {
		const standard = await exportEmailPdf(message(), { pdfA: true });
		expect(standard.report.pdfA).toEqual({ part: 2, level: 'B', conformant: false });
		expect(new TextDecoder('latin1').decode(standard.bytes)).toContain('pdfaid:part');
		const font = readFileSync(
			new URL(
				'../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
				import.meta.url,
			),
		);
		const embedded = await exportEmailPdf(
			message({ subject: 'Hi', body: { text: 'Hi' }, from: { name: 'Ann' }, to: [], cc: [] }),
			{
				pdfA: true,
				fonts: [
					{ family: 'Calibri', data: font },
					{ family: 'Calibri', bold: true, data: font },
				],
				date: new Date(0),
			},
		);
		expect(embedded.report.embeddedFonts.length).toBeGreaterThan(0);
	});

	it('wraps long values and words inside the page', async () => {
		const long = 'x'.repeat(400);
		const result = await exportEmailPdf(message({ subject: long, body: { text: long } }));
		const [page] = await pageTexts(result.bytes);
		expect(page!.filter((text) => /^x+$/.test(text)).length).toBeGreaterThan(4);
	});

	it('prints a parsed .eml end to end', async () => {
		const eml = parseEml(
			new TextEncoder().encode(
				'From: a@example.test\r\nSubject: Hi\r\nContent-Type: text/html\r\n\r\n<p>Body <i>text</i></p>',
			),
		);
		const [page] = await pageTexts((await exportEmailPdf(eml)).bytes);
		expect(page!.join('')).toContain('HiBody text');
	});

	it('stops past the page limit', async () => {
		const text = 'line\n'.repeat(200);
		await expect(exportEmailPdf(message({ body: { text } }), { maxPages: 2 })).rejects.toThrow(
			RangeError,
		);
	});
});
