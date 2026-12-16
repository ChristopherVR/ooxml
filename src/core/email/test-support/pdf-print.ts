// Prints a message with an HTML body and reads the PDF back, for the layout tests.

import { openPdf } from '../../pdf';
import type { PdfPageContent } from '../../pdf';
import type { EmailMessage } from '../model';
import { exportEmailPdf, type EmailPdfOptions } from '../pdf-export';

/** A 1 x 1 white GIF. */
export const GIF = Uint8Array.from(
	atob('R0lGODlhAQABAIAAAP///wAAACwAAAAAAQABAAACAkQBADs='),
	(char) => char.charCodeAt(0),
);

export const htmlMessage = (html: string, overrides: Partial<EmailMessage> = {}): EmailMessage => ({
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

export async function printHtml(
	html: string,
	options: EmailPdfOptions = {},
	overrides: Partial<EmailMessage> = {},
) {
	const result = await exportEmailPdf(htmlMessage(html, overrides), options);
	const pdf = await openPdf(result.bytes);
	const pages: PdfPageContent[] = [];
	for (let index = 0; index < pdf.pageCount; index++) pages.push(await pdf.page(index));
	return { result, pages, page: pages[0]! };
}

export const span = (page: PdfPageContent, text: string) => {
	const found = page.spans.find((item) => item.text.includes(text));
	if (!found) throw new Error(`no span ${text}: ${page.spans.map((item) => item.text).join('|')}`);
	return found;
};

export const fills = (page: PdfPageContent, color: string) =>
	page.rules.filter((rule) => rule.filled && rule.color === color);

/** The fill drawn last under the point, as a reader sees it. */
export const groundAt = (page: PdfPageContent, x: number, y: number) =>
	page.rules
		.filter((rule) => rule.filled && rule.x0 <= x && x <= rule.x1 && rule.y0 <= y && y <= rule.y1)
		.at(-1)?.color ?? '#ffffff';
