import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { exportEmailHtml } from './html-export';
import { parseMsg } from './msg';
import { exportEmailPdf } from './pdf-export';
import { rtfBody } from './rtf-body';
import { htmlMessage, printHtml } from './test-support/pdf-print';
import { WMF } from './test-support/metafiles';
import { bitmapEmf } from '../drawingml/test-support/bitmap-emf';
import { buildMsg, compressRtfLiterals, type MsgProp } from './test-support/msg-builder';

const PNG = encodePng(1, 1, Uint8Array.of(255, 0, 0));
const hex = (bytes: Uint8Array) =>
	Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
const read = (rtf: string) =>
	rtfBody(Uint8Array.from(`{\\rtf1\\ansi ${rtf}}`, (char) => char.charCodeAt(0)));

describe('pictures in an RTF body', () => {
	it('shows a PNG at its size on the page, once', () => {
		const picture = `\\picwgoal1440\\pichgoal720\\picscalex50\\pngblip ${hex(PNG)}`;
		const { html, omitted } = read(
			`a{\\*\\shppict{\\pict${picture}}}{\\nonshppict{\\pict${picture}}}b\\par`,
		);
		expect(html?.match(/<img/g)).toHaveLength(1);
		expect(html).toContain('style="width:36pt;height:36pt"');
		expect(html).toMatch(/a<img src="data:image\/png;base64,[^"]+" alt="Picture"[^>]*>b/);
		expect(omitted).toBeUndefined();
	});

	it('keeps a metafile for the PDF export, described by the note', async () => {
		const header = hex(bitmapEmf(2, 2));
		for (const [picture, type] of [
			[`\\emfblip ${header}`, 'x-emf'],
			[`\\wmetafile8 ${hex(WMF)}`, 'x-wmf'],
		]) {
			const { html, omitted } = read(`a{\\pict\\picwgoal1440\\pichgoal720${picture}}b\\par`);
			expect(html).toContain(`<img src="data:image/${type};base64,`);
			expect(html).toContain('alt="A picture that cannot be shown" style="width:72pt;height:36pt"');
			expect(omitted).toBeUndefined();
			const exported = await exportEmailHtml(htmlMessage(html!));
			expect(exported.html).toContain('>[A picture that cannot be shown]</span>');
			expect(exported.html).not.toContain('x-emf');
			expect(exported.report.omitted.map(({ kind }) => kind)).toEqual(['picture']);
		}
	});

	it('prints a binary DIB at its requested size and keeps it in HTML', async () => {
		const dib = atob(
			'Qk0+AAAAAAAAADYAAAAoAAAAAgAAAAEAAAABABgAAAAAAAgAAADEDgAAxA4AAAAAAAAAAAAAAAD/AAD/AAA=',
		).slice(14);
		const { html, omitted } = read(
			`{\\pict\\dibitmap0\\picwgoal1440\\pichgoal720\\bin${dib.length} ${dib}}\\par`,
		);
		expect(omitted).toBeUndefined();
		expect((await exportEmailHtml(htmlMessage(html!))).html).toContain('data:image/bmp;base64,Qk');
		const { page, result } = await printHtml(html!);
		expect(result.report.omitted).toEqual([]);
		expect(page.images).toHaveLength(1);
		expect(page.images[0]).toMatchObject({ width: 72, height: 36 });
	});

	it('describes a bitmap whose pixels are missing in the PDF', async () => {
		const header = '28000000e8030000e803000001001800' + '0'.repeat(48);
		const { html } = read(`{\\pict\\dibitmap0 ${header}00000000}\\par`);
		const { page, result } = await printHtml(html!);
		expect(page.images).toHaveLength(0);
		expect(result.report.omitted.map(({ kind }) => kind)).toEqual(['picture']);
	});

	it('puts a note where a damaged picture is', () => {
		for (const picture of [
			'\\dibitmap0 0102',
			'\\wmetafile8 0102',
			'\\pngblip 0102',
			'\\pngblip zz',
			'',
		]) {
			const { html, omitted } = read(`a{\\pict${picture}}b\\par`);
			expect(html).toContain('a<i>[A picture that cannot be shown]</i>b');
			expect(omitted).toHaveLength(1);
		}
	});

	it('shows the picture that stands for an object, and reports one without', () => {
		const picture = `{\\pict\\pngblip ${hex(PNG)}}`;
		expect(read(`{\\object{\\*\\objdata 0105}{\\result ${picture}}}\\par`).html).toContain('<img');
		expect(read('{\\object{\\*\\objdata 0105}}x\\par').omitted).toEqual([
			'Drawings and embedded objects in the RTF body are not shown, or only by their picture.',
		]);
	});

	it('leaves out hidden pictures', () => {
		expect(read(`{\\v{\\pict\\pngblip ${hex(PNG)}}}x\\par`).html).not.toContain('<img');
	});
});

describe('files attached within an RTF body', () => {
	const attach = (name: string, position: number, bytes: Uint8Array, more: MsgProp[] = []) => ({
		props: [
			{ id: 0x3705, int: 1 },
			{ id: 0x3707, unicode: name },
			{ id: 0x370b, int: position },
			{ id: 0x3701, binary: bytes },
			...more,
		] as MsgProp[],
	});
	const message = (rtf: string, attachments: ReturnType<typeof attach>[]) =>
		parseMsg(
			buildMsg({
				props: [{ id: 0x1009, binary: compressRtfLiterals(`{\\rtf1\\ansi ${rtf}}`) }],
				attachments,
			}),
		);

	it('stand where the text places them, in the order of their positions', () => {
		const parsed = message('a{\\objattph}b{\\objattph}c\\par', [
			attach('<b>.txt', 9, Uint8Array.of(1)),
			attach('p.png', 3, PNG),
			attach('hidden.png', 1, PNG, [{ id: 0x7ffe, bool: true }]),
			attach('unplaced.png', -1, PNG),
		]);
		expect(parsed.body.html).toMatch(/a<img [^>]+>b<i>\[&#60;b&#62;\.txt\]<\/i>c/);
		expect(parsed.attachments.map(({ name, inline }) => [name, inline])).toEqual([
			['<b>.txt', false],
			['p.png', true],
			['hidden.png', false],
			['unplaced.png', false],
		]);
	});

	it('are listed when the picture cannot be drawn', async () => {
		const listed = async (bytes: Uint8Array) => {
			const parsed = message('a{\\objattph}b\\par', [attach('p.png', 3, bytes)]);
			return [
				(await exportEmailPdf(parsed)).attachments.length,
				(await exportEmailHtml(parsed)).attachments.length,
			];
		};
		expect(await listed(PNG)).toEqual([0, 0]);
		// The HTML export leaves decoding to the browser.
		expect((await listed(PNG.subarray(0, 24)))[0]).toBe(1);
	});

	it('stay in the list when the text places another number of files', () => {
		const parsed = message('a{\\objattph}b\\par', [
			attach('p.png', 1, PNG),
			attach('q.png', 2, PNG),
		]);
		expect(parsed.body.html).toContain('ab');
		expect(parsed.attachments.every(({ inline }) => !inline)).toBe(true);
	});
});

describe('the cells of an RTF table', () => {
	it('take borders, shading, alignment and merging', () => {
		const { html } = read(
			'{\\colortbl;\\red255\\green0\\blue0;}' +
				'\\trowd\\clmgf\\clbrdrt\\brdrs\\brdrw20\\brdrcf1\\clcbpat1\\clvertalc\\cellx1000\\clmrg\\cellx2000\\cellx3000 a\\cell b\\cell c\\cell\\row' +
				'\\trowd\\clvmgf\\cellx1000\\cellx3000 d\\cell e\\cell\\row' +
				'\\trowd\\clvmrg\\clbrdrb\\brdrs\\brdrw30\\cellx1000\\cellx3000 \\cell f\\cell\\row\\pard x\\par',
		);
		expect(html).toContain('<table style="border-collapse:collapse">');
		expect(html).toMatch(
			/<td colspan="2" style="width:100pt;background-color:#ff0000;vertical-align:middle;border-top:1pt solid #ff0000"><p[^>]*>a<\/p><p[^>]*>b<\/p><\/td>/,
		);
		expect(html).toMatch(
			/<td rowspan="2" style="width:50pt;border-bottom:1.5pt solid #000000;vertical-align:top"><p[^>]*>d<\/p><\/td>/,
		);
		expect(html).toMatch(/<td colspan="2" style="width:100pt"><p[^>]*>e<\/p>/);
		expect(html!.match(/<td/g)).toHaveLength(5);
	});

	it('take the text of any number of rows merged into them', () => {
		const row = (merge: string, text: string) =>
			`\\trowd${merge}\\clbrdrb\\brdrs\\brdrw10\\cellx1000 ${text}\\cell\\row`;
		const { html } = read(
			row('\\clvmgf', 'a') +
				row('\\clvmrg', 'b') +
				row('\\clvmrg', '') +
				row('\\clvmrg', 'c') +
				'\\pard',
		);
		expect(html).toMatch(/<td rowspan="4"[^>]*><p[^>]*>a<\/p><p[^>]*>b<\/p><p[^>]*>c<\/p><\/td>/);
		expect(html!.match(/border-bottom/g)).toHaveLength(1);
	});

	it('keep the text of a table within a cell', () => {
		const { html } = read(
			'\\trowd\\cellx3000 \\pard\\intbl\\itap2 in\\nestcell two\\nestcell{\\*\\nesttableprops\\trowd\\cellx500\\nestrow}{\\nonesttables\\par}\\pard\\intbl out\\cell\\row\\pard x\\par',
		);
		expect(html).toContain('in');
		expect(html).toContain('two');
		expect(html).toContain('out');
		expect(html!.match(/<td/g)).toHaveLength(3);
	});
});
