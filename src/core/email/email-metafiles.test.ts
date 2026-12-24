import { afterEach, describe, expect, it, vi } from 'vitest';
import { bitmapEmf } from '../drawingml/test-support/bitmap-emf';
import * as pdf from '../pdf/write/index';
import { encodeBase64 } from '../digest/base64';
import { emailHtmlBlocks } from './index';
import { EMAIL_METAFILE_LIMITS, prepareEmailMetafiles } from './email-metafiles';
import type { EmailAttachment } from './model';
import { exportEmailHtml } from './html-export';
import { exportEmailPdf } from './pdf-export';
import { PictureResolver } from './pictures';
import { rtfBody } from './rtf-body';
import { WMF } from './test-support/metafiles';
import { htmlMessage, printHtml } from './test-support/pdf-print';

afterEach(() => vi.restoreAllMocks());

const EMF = bitmapEmf(40, 20);
const file = (bytes: Uint8Array, name = 'logo.emf'): EmailAttachment => ({
	...{ name, mimeType: 'image/x-emf', contentId: name, inline: true, bytes },
});
const hex = (bytes: Uint8Array) =>
	Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');

describe('metafiles in the PDF of a message', () => {
	it.each([
		['EMF', EMF],
		['WMF without a placeable header', WMF],
	])('draws an %s a body names by cid:, and does not list the file', async (_, bytes) => {
		const html = '<p>a<img src="cid:logo.emf" width="80" height="40" alt="Logo">b</p>';
		const message = htmlMessage(html, { attachments: [file(bytes)] });
		const { report, attachments } = await exportEmailPdf(message);
		expect(report.omitted).toEqual([]);
		expect(attachments).toEqual([]);
		// The HTML export leaves it to its description, and lists the file.
		const exported = await exportEmailHtml(message);
		expect(exported.html).toContain('[Logo]');
		expect(exported.attachments).toHaveLength(1);
	});

	it('draws the pictures of an RTF body at their size, once', async () => {
		const rtf = `{\\rtf1\\ansi a{\\pict\\picwgoal1440\\pichgoal720\\wmetafile8 ${hex(WMF)}}b\\par}`;
		const { html } = rtfBody(Uint8Array.from(rtf, (char) => char.charCodeAt(0)));
		const { result, page } = await printHtml(html!);
		expect(result.report.omitted).toEqual([]);
		expect(page.images).toHaveLength(1);
		const [image] = page.images;
		expect([image!.width, image!.height].map(Math.round)).toEqual([72, 36]);
	});

	it('prints the description of a damaged one and lists the file', async () => {
		const html = '<img src="cid:logo.emf" alt="Logo">';
		const damaged = EMF.slice(0, 100);
		const { report, attachments } = await exportEmailPdf(
			htmlMessage(html, { attachments: [file(damaged)] }),
		);
		expect(report.omitted.map(({ kind }) => kind)).toEqual(['picture']);
		expect(attachments).toHaveLength(1);
	});
});

describe('the limits of a message', () => {
	const prepare = async (html: string, limits: Partial<typeof EMAIL_METAFILE_LIMITS>) => {
		const { blocks } = emailHtmlBlocks(html);
		const files = ['a', 'b', 'c'].map((name) => file(EMF, name));
		const pictures = new PictureResolver(pdf, files, new Map());
		await prepareEmailMetafiles(blocks, pictures, [], { ...EMAIL_METAFILE_LIMITS, ...limits });
		return ['a', 'b', 'c'].map((name) => pictures.resolve(`cid:${name}`) !== undefined);
	};
	const body = '<img src="cid:a"><img src="cid:b"><img src="cid:a"><img src="cid:c">';

	it('stops at the number of pictures and at their pixels', async () => {
		expect(await prepare(body, {})).toEqual([true, true, true]);
		expect(await prepare(body, { pictures: 2 })).toEqual([true, true, false]);
		expect(await prepare(body, { pixels: 1200 })).toEqual([true, false, false]);
	});

	it('starts no replay after the time is up', async () => {
		let now = 0;
		vi.spyOn(Date, 'now').mockImplementation(() => (now += 6000));
		expect(await prepare(body, {})).toEqual([true, false, false]);
	});

	it('reads a data: address, and nothing on the web', () => {
		const pictures = new PictureResolver(pdf, [], new Map());
		const data = `data:image/x-emf;base64,${encodeBase64(EMF)}`;
		expect(pictures.metafileBytes(data)).toEqual(new Uint8Array(EMF));
		expect(pictures.metafileBytes('https://example.test/a.emf')).toBeUndefined();
	});
});
