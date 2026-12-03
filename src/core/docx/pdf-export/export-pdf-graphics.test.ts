// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { encodePng } from '../../drawingml/raster-encode';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from '../layout/index';
import { afterEach, assert, describe, expect, it, vi } from 'vitest';
import {
	anchor,
	CHART_PARTS,
	cellFloatCases,
	cellFloatPackage,
	type CellFloatCase,
} from '../__fixtures__/cell-floats/cases';
import { exportDocxPdf } from './export-pdf';
import { DocxPdfPictures } from './pdf-pictures';
import { DocxPdfReportBuilder } from './pdf-report';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"`;
const FIXTURES = join(import.meta.dirname, '../__fixtures__');
const measurer = createFakeMeasurer();
/** An opaque black PNG. */
function blackPng(width = 1, height = 1, badProfile = false): Uint8Array {
	const table = Array.from({ length: 256 }, (_, n) => {
		let c = n;
		for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		return c >>> 0;
	});
	const chunk = (type: string, data: Uint8Array) => {
		const out = new Uint8Array(12 + data.length);
		const view = new DataView(out.buffer);
		view.setUint32(0, data.length);
		out.set(Buffer.from(type, 'latin1'), 4);
		out.set(data, 8);
		let crc = 0xffffffff;
		for (const byte of out.subarray(4, 8 + data.length))
			crc = table[(crc ^ byte) & 255]! ^ (crc >>> 8);
		view.setUint32(8 + data.length, (crc ^ 0xffffffff) >>> 0);
		return out;
	};
	const header = new Uint8Array([0, 0, 0, 0, 0, 0, 0, 0, 8, 2, 0, 0, 0]);
	const view = new DataView(header.buffer);
	view.setUint32(0, width);
	view.setUint32(4, height);
	const profile = badProfile ? chunk('iCCP', Uint8Array.of(1, 2, 3)) : undefined;
	if (profile) profile[profile.length - 1] = profile[profile.length - 1]! ^ 1;
	return Buffer.concat([
		Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
		chunk('IHDR', header),
		...(profile ? [profile] : []),
		chunk('IDAT', new Uint8Array(deflateSync(new Uint8Array((width * 3 + 1) * height)))),
		chunk('IEND', new Uint8Array()),
	]);
}
const PNG = blackPng();

/** The decoded page content of a PDF, its standard-font text and its image objects. */
function inspect(bytes: Uint8Array) {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	const images: Uint8Array[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		const data = bytes.subarray(start, start + length);
		const flate = /\/Filter \/FlateDecode/.test(match[1]!);
		if (/\/Subtype \/Image/.test(match[1]!)) {
			if (flate && /DeviceRGB/.test(match[1]!)) images.push(inflateSync(data));
		} else if (flate && !/\/Length1/.test(match[1]!))
			streams.push(inflateSync(data).toString('latin1'));
	}
	const content = streams.join('\n');
	const text = [...content.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)]
		.map((m) => m[1]!.replace(/\\(.)/g, '$1'))
		.join('|');
	return { raw, content, text, images };
}

/** A one-section document with an optional default header or footer (and its media). */
async function docx(
	body: string,
	options: {
		header?: string;
		footer?: string;
		pageWidthTwips?: number;
		pageHeightTwips?: number;
		pageMarginTwips?: number;
		sectPr?: string;
		png?: Uint8Array;
	} = {},
) {
	const zip = new JSZip();
	const kind = options.footer ? 'footer' : 'header';
	const story = options[kind];
	const storyRef = story ? `<w:${kind}Reference w:type="default" r:id="rStory"/>` : '';
	const margin = options.pageMarginTwips ?? 1440;
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}<w:sectPr>${storyRef}<w:pgSz w:w="${options.pageWidthTwips ?? 12240}" w:h="${options.pageHeightTwips ?? 15840}"/><w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="720" w:footer="720"/>${options.sectPr ?? ''}</w:sectPr></w:body></w:document>`,
	);
	if (story) {
		zip.file(
			'[Content_Types].xml',
			'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
		);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rStory" Type="${R}/${kind}" Target="${kind}1.xml"/></Relationships>`,
		);
		const tag = kind === 'header' ? 'hdr' : 'ftr';
		zip.file(`word/${kind}1.xml`, `<w:${tag} ${NS}>${story}</w:${tag}>`);
		zip.file(
			`word/_rels/${kind}1.xml.rels`,
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
		);
		zip.file('word/media/image1.png', options.png ?? PNG);
	}
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

async function cellFloatDocx(entry: CellFloatCase) {
	const chart = await JSZip.loadAsync(readFileSync(join(FIXTURES, 'chart.docx')));
	const parts: Record<string, string> = {};
	for (const part of CHART_PARTS) parts[part] = await chart.file(part)!.async('string');
	const zip = new JSZip();
	for (const [path, xml] of Object.entries(cellFloatPackage(entry, parts))) zip.file(path, xml);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const para = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

function anchoredPng(id: number, vertical: string, effects = ''): string {
	return anchor(id, 'margin:0', vertical, 'none', 1).replace(
		/<a:graphic>[\s\S]*<\/a:graphic>/,
		`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId5">${effects}</a:blip></pic:blipFill></pic:pic></a:graphicData></a:graphic>`,
	);
}

const omittedKinds = (report: { omitted: { kind: string }[] }) => report.omitted.map((o) => o.kind);

afterEach(() => vi.unstubAllGlobals());

describe('exportDocxPdf graphics', () => {
	it.each([
		{ text: 'Paragraph rule', kind: 'populated' },
		{ text: '', kind: 'blank' },
	])(
		'extends a lone bottom border under a $kind paragraph to Word’s rule ends',
		async ({ text }) => {
			const { model } = await docx(
				`<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr></w:pPr>${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`,
			);
			const { bytes } = await exportDocxPdf(model);
			const page = await (await openPdf(bytes)).page(0);
			expect(page.rules).toContainEqual(
				expect.objectContaining({
					filled: true,
					x0: expect.closeTo(70.584, 3),
					x1: expect.closeTo(541.534, 3),
				}),
			);
		},
	);

	it('uses Word’s RGB precision for text, paragraph shading and borders', async () => {
		const { model } = await docx(`<w:p><w:pPr>
			<w:pBdr><w:top w:val="single" w:sz="8" w:color="023A3E"/></w:pBdr>
			<w:shd w:val="clear" w:fill="084BE8"/></w:pPr>
			<w:r><w:rPr><w:color w:val="011D1F"/></w:rPr><w:t>Colour</w:t></w:r>
		</w:p>`);
		const { content } = inspect((await exportDocxPdf(model, { measurer })).bytes);
		expect(content).toContain('0.00392 0.114 0.122 rg');
		expect(content).toContain('0.0314 0.294 0.91 rg');
		expect(content).toContain('0.00784 0.227 0.243 rg');
	});

	it('rounds the origin and extent of a VML text frame as Word does', async () => {
		const style =
			'position:absolute;margin-left:94.03pt;margin-top:116.13pt;width:456.53pt;height:204.83pt;' +
			'mso-position-horizontal-relative:page;mso-position-vertical-relative:page';
		const { model } = await docx(`<w:p><w:r><w:pict>
			<v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="${style}" fillcolor="#E8E8E8">
				<v:textbox><w:txbxContent>${para('Inside')}</w:txbxContent></v:textbox>
			</v:rect></w:pict></w:r></w:p>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		expect(inspect(bytes).content).toContain('94.05 471 456.55 204.85 re');
	});

	it('joins adjacent body underlines and places their ends on the Word PDF column grid', async () => {
		const font = '<w:rPr><w:sz w:val="22"/><w:u w:val="single"/></w:rPr>';
		const { model } = await docx(`<w:p><w:pPr><w:ind w:left="675"/></w:pPr>
			<w:r>${font}<w:t>f</w:t></w:r><w:r>${font}<w:t>oo</w:t></w:r></w:p>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		expect(inspect(bytes).content).toMatch(/^140\.992 [\d.]+ 26\.4 [\d.]+ re\nf$/m);
	});

	it('keeps empty body paragraph marks as spaces in the PDF text stream', async () => {
		const { model } = await docx('<w:p/>' + para('Middle') + '<w:p/>');
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { text } = inspect(bytes);
		expect(text.split('|')).toEqual([' ', 'Middle', ' ', ' ']);
	});

	it('writes the blank paragraph mark within a table cell', async () => {
		const cell =
			'<w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>' + para('Title') + '</w:tc>';
		const { model } = await docx(
			`<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid><w:tr>${cell}</w:tr></w:tbl>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { text } = inspect(bytes);
		const [mark, ...title] = text.split('|');
		expect(mark).toBe(' ');
		expect(title.join('')).toBe('Title ');
	});

	it('collapses the required empty paragraph immediately after a nested table', async () => {
		const table = (story: string) =>
			`<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid><w:tr><w:tc>${story}</w:tc></w:tr></w:tbl>`;
		const nested = table(para('Nested'));
		const cellParagraphs = async (tail: string) => {
			const { model } = await docx(table(nested + tail) + para('After'));
			const box = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0];
			if (box?.kind !== 'table') throw new Error('Expected a table');
			return box.rows[0]!.cells[0]!;
		};
		const blank = await cellParagraphs('<w:p><w:r><w:rPr><w:b/></w:rPr></w:r></w:p>');
		expect(blank).toHaveLength(2);
		expect(blank[1]).toMatchObject({
			heightPx: 0,
			lines: [{ baselinePx: 0, emptyMark: { text: ' ', fontSizePt: 0.5 } }],
		});
		const literal = await cellParagraphs('<w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>');
		expect(literal[1]?.heightPx).toBeGreaterThan(0);
	});

	it('paints adjoining nested table border bands on the Word PDF page grid', async () => {
		const borders = ['top', 'left', 'bottom', 'right']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const inner = `<w:tbl><w:tblPr><w:tblBorders>${borders}</w:tblBorders></w:tblPr>
			<w:tblGrid><w:gridCol w:w="254"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="360" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>`;
		const { model } = await docx(`<w:tbl><w:tblPr><w:tblW w:w="264" w:type="dxa"/>
			<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
			<w:tblGrid><w:gridCol w:w="264"/></w:tblGrid><w:tr><w:tc>${inner}<w:p/></w:tc></w:tr></w:tbl>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		const corner = '72.024 719.52 0.48 0.48 re\nf*\n';
		expect(content).toContain(`${corner}${corner}72.504 719.52 12.24 0.48 re\nf*`);
	});

	it('snaps solid table borders and their joins to the Word PDF grid', async () => {
		const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const cell = (text: string, side: 'top' | 'bottom', margin: number) =>
			`<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:tcMar><w:${side} w:w="${margin}" w:type="dxa"/></w:tcMar></w:tcPr>${para(text)}</w:tc>`;
		const row = (left: string, right: string) =>
			`<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="atLeast"/></w:trPr>${cell(left, 'top', 60)}${cell(right, 'bottom', 80)}</w:tr>`;
		const { model } = await docx(
			`<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>
			<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>
			${row('Alpha', 'Beta')}${row('Gamma', 'Delta')}</w:tbl>`,
			{ pageWidthTwips: 11906, pageHeightTwips: 16838, pageMarginTwips: 1417 },
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		expect(content).toContain('65.184 767.64 0.48 3.48 re\nf*\n');
		expect(content).toContain('65.184 770.64 0.48 0.48 re\nf*\n');
		expect(content).toContain('185.21 767.64 0.48 3 re\nf*\n');
		expect(content).toMatch(
			/185\.69 675\.58 119\.52 0\.48 re\nf\*\n0 0 0 rg\n305\.21 676\.06 0\.48 44\.04 re\nf\*/,
		);
	});

	it('joins the right border of a short row to the next row’s top rule', async () => {
		const rule = 'w:val="single" w:sz="6" w:color="000000"';
		const borders = ['top', 'left', 'bottom', 'right']
			.map((side) => `<w:${side} ${rule}/>`)
			.join('');
		const row = (width: number, span: number, text: string) =>
			`<w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:gridSpan w:val="${span}"/>
				<w:tcBorders><w:top ${rule}/><w:bottom w:val="nil"/></w:tcBorders>
				</w:tcPr>${para(text)}</w:tc></w:tr>`;
		const { model } = await docx(
			`<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/><w:tblLayout w:type="fixed"/>
				<w:tblBorders>${borders}</w:tblBorders></w:tblPr>
				<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="2400"/></w:tblGrid>
				${row(1200, 1, 'Short')}${row(3600, 2, 'Wide')}</w:tbl>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		const squares = [...content.matchAll(/^([\d.]+) ([\d.]+) 0\.72 0\.72 re\nf\*/gm)];
		const shortRowRight = squares[2];
		assert(shortRowRight);
		const join = squares.find(
			(square) => square[1] === shortRowRight[1] && square[2] !== shortRowRight[2],
		);
		assert(join);
		expect(
			squares.some(
				(square) =>
					square[2] === join[2] && Math.abs(Number(square[1]) - Number(join[1]) - 0.72) < 0.001,
			),
		).toBe(true);
	});

	it.each([
		[14, '327.266667'],
		[15, '327.426667'],
	])('places centered table text on Word’s grid in compatibility mode %i', async (mode, x) => {
		const widths = [1413, 2551, 3119, 1719, 1429, 7];
		const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const row = (wide: boolean) =>
			`<w:tr>${
				wide ? '' : '<w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="7" w:type="dxa"/></w:trPr>'
			}${widths
				.slice(0, -1)
				.map((width, i) => {
					const mergesLast = wide && i === 4;
					const span = mergesLast ? '<w:gridSpan w:val="2"/>' : '';
					return `<w:tc><w:tcPr><w:tcW w:w="${width + (mergesLast ? 7 : 0)}" w:type="dxa"/>${span}</w:tcPr>
					<w:p><w:pPr><w:ind w:left="40"/></w:pPr><w:r><w:t>${wide ? 'Wide' : 'Short'}${i}</w:t></w:r></w:p></w:tc>`;
				})
				.join('')}</w:tr>`;
		const { model } = await docx(
			`<w:tbl><w:tblPr><w:tblW w:w="10238" w:type="dxa"/><w:jc w:val="center"/>
				<w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders>
				<w:tblCellMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar></w:tblPr>
				<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>
				${row(true)}${row(false)}</w:tbl>`,
			{ pageWidthTwips: 11907, pageHeightTwips: 16840, pageMarginTwips: 1418 },
		);
		const { bytes } = await exportDocxPdf({ ...model, compatibilityMode: mode }, { measurer });
		const { content } = inspect(bytes);
		expect(content.match(/1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n]*\(Short2\)/)?.[1]).toBe(x);
	});

	it.each([
		['centered', 'margin', 'w:tblpXSpec="center"', ['242.09']],
		['page offset', 'page', 'w:tblpX="1816"', ['90.744', '168.5', '218.09']],
		['negative margin offset', 'margin', 'w:tblpX="-37"', ['70.104', '147.86', '197.45']],
	])(
		'paints the Word border grid for a %s floating table',
		async (_name, anchor, position, rails) => {
			const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
				.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
				.join('');
			const row =
				`<w:tr><w:trPr><w:trHeight w:val="416"/></w:trPr>` +
				`<w:tc><w:tcPr><w:tcW w:w="1555" w:type="dxa"/></w:tcPr>${para('First')}</w:tc>` +
				`<w:tc><w:tcPr><w:tcW w:w="992" w:type="dxa"/></w:tcPr>${para('Second')}</w:tc></w:tr>`;
			const { model } = await docx(
				para('Heading') +
					`<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="${anchor}" w:vertAnchor="text" ${position} w:tblpY="1"/>
				<w:tblOverlap w:val="never"/><w:tblW w:w="2547" w:type="dxa"/><w:tblLayout w:type="fixed"/>
				<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
				<w:tblBorders>${borders}</w:tblBorders></w:tblPr>
				<w:tblGrid><w:gridCol w:w="1555"/><w:gridCol w:w="992"/></w:tblGrid>${row}${row}</w:tbl>` +
					para('After'),
			);
			const { bytes } = await exportDocxPdf(model, { measurer });
			const { content } = inspect(bytes);
			const verticalEdges = [...content.matchAll(/^([\d.]+) [\d.]+ 0\.48 [\d.]+ re\nf\*/gm)];
			expect(verticalEdges.map((edge) => edge[1])).toEqual(expect.arrayContaining(rails));
		},
	);

	it.each([
		['text', ['45.96', '123.74', '173.3', '400.15', '549.1']],
		['margin', ['45.84', '123.62', '173.18', '400.03', '548.98']],
		['page', ['45.84', '123.62', '173.18', '400.03', '548.98']],
	])(
		'rounds floating table borders from their frame centered against %s',
		async (anchor, rails) => {
			const widths = [1555, 992, 4536, 2977];
			const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
				.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
				.join('');
			const columns = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
			const cells = widths
				.map((w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para('Text')}</w:tc>`)
				.join('');
			const row = `<w:tr><w:trPr><w:trHeight w:val="416"/></w:trPr>${cells}</w:tr>`;
			const { model } = await docx(
				para('Heading') +
					`<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="${anchor}" w:vertAnchor="text" w:tblpXSpec="center" w:tblpY="400"/>
				<w:tblW w:w="10060" w:type="dxa"/><w:tblLayout w:type="fixed"/>
				<w:tblBorders>${borders}</w:tblBorders></w:tblPr><w:tblGrid>${columns}</w:tblGrid>${row}${row}</w:tbl>` +
					para('Below'),
				{ pageWidthTwips: 11906, pageHeightTwips: 16838, pageMarginTwips: 1417 },
			);
			const { bytes } = await exportDocxPdf({ ...model, compatibilityMode: 15 }, { measurer });
			const { content } = inspect(bytes);
			const vertical = [...content.matchAll(/^([\d.]+) [\d.]+ 0\.48 ([\d.]+) re\nf\*/gm)];
			expect([
				...new Set(vertical.filter((edge) => Number(edge[2]) > 8).map((edge) => edge[1])),
			]).toEqual(rails);
		},
	);

	it('projects both edges of the bottom table border to the PDF page grid', async () => {
		const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const row = `<w:tr><w:trPr><w:trHeight w:val="416"/></w:trPr>
			<w:tc><w:tcPr><w:tcW w:w="1555" w:type="dxa"/></w:tcPr>${para('First')}</w:tc>
			<w:tc><w:tcPr><w:tcW w:w="992" w:type="dxa"/></w:tcPr>${para('Second')}</w:tc></w:tr>`;
		const { model } = await docx(
			para('Heading') +
				`<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="text" w:vertAnchor="page" w:tblpXSpec="center" w:tblpY="11494"/>
				<w:tblW w:w="2547" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>
				<w:tblGrid><w:gridCol w:w="1555"/><w:gridCol w:w="992"/></w:tblGrid>${row}${row}</w:tbl>`,
			{ pageWidthTwips: 11906, pageHeightTwips: 16838, pageMarginTwips: 1417 },
		);
		const { bytes } = await exportDocxPdf({ ...model, compatibilityMode: 15 }, { measurer });
		const { content } = inspect(bytes);
		// Word's bottom rule is 0.504 pt high here, while its top rule is 0.48 pt.
		expect(content).toContain('234.29 224.06 77.304 0.504 re\nf*');
		expect(content).toContain('312.07 224.06 49.08 0.504 re\nf*');
	});

	it('paints cell shading inside the printer-grid borders, including an explicitly suppressed edge', async () => {
		const widths = [1555, 992, 4536, 2977];
		const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const row = (shaded: boolean) =>
			`<w:tr><w:trPr><w:trHeight w:val="416"/></w:trPr>${widths
				.map((width, index) => {
					const left = index === 1 ? '<w:tcBorders><w:left w:val="nil"/></w:tcBorders>' : '';
					const fill = shaded ? '<w:shd w:val="clear" w:fill="00B050"/>' : '';
					return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${left}${fill}</w:tcPr>${para('Text')}</w:tc>`;
				})
				.join('')}</w:tr>`;
		const { model } = await docx(
			para('Heading') +
				`<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpXSpec="center" w:tblpY="400"/>
				<w:tblW w:w="10060" w:type="dxa"/><w:tblLayout w:type="fixed"/>
				<w:tblBorders>${borders}</w:tblBorders></w:tblPr><w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${row(true)}${row(false)}</w:tbl>`,
			{ pageWidthTwips: 11906, pageHeightTwips: 16838, pageMarginTwips: 1417 },
		);
		const { bytes } = await exportDocxPdf({ ...model, compatibilityMode: 15 }, { measurer });
		const { content } = inspect(bytes);
		// Word begins the second fill on the centerline of the border contributed by the first cell.
		expect(content).toMatch(/46\.44 [\d.]+ 77\.184 [\d.]+ re\nf\*/);
		expect(content).toMatch(/123\.98 [\d.]+ 49\.32 [\d.]+ re\nf\*/);
		expect(content).toMatch(/173\.78 [\d.]+ 226\.37 [\d.]+ re\nf\*/);
	});

	it('paints an inline text box with Word page coordinates and round corner joins', async () => {
		const { model } = await docx(`<w:p><w:r><w:drawing><wp:inline>
			<wp:extent cx="1524000" cy="635000"/><wp:docPr id="1" name="Inline box"/>
			<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
				<wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
				<a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>
				<wps:txbx><w:txbxContent><w:p><w:r><w:t>Inline</w:t></w:r></w:p></w:txbxContent></wps:txbx>
				<wps:bodyPr/>
				</wps:wsp>
			</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content, text } = inspect(bytes);
		expect(content).toMatch(/0\.5 w 0 J 1 j \[\] 0 d\n72 [\d.]+ 120 50 re\nS/);
		expect(text).toContain('Inline');
	});

	it('turns a cell’s text at the bottom of the rows it spans', async () => {
		const { model } = await docx(`<w:tbl>
			<w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
			<w:tblGrid><w:gridCol w:w="480"/><w:gridCol w:w="1600"/></w:tblGrid>
			<w:tr><w:trPr><w:trHeight w:val="1200" w:hRule="exact"/></w:trPr><w:tc>
				<w:tcPr><w:vMerge w:val="restart"/><w:textDirection w:val="btLr"/></w:tcPr>
				<w:p><w:r><w:t>Rotated vertically</w:t></w:r></w:p>
			</w:tc><w:tc><w:p><w:r><w:t>One</w:t></w:r></w:p></w:tc></w:tr>
			<w:tr><w:trPr><w:trHeight w:val="1200" w:hRule="exact"/></w:trPr><w:tc>
				<w:tcPr><w:vMerge/></w:tcPr><w:p/>
			</w:tc><w:tc><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:tc></w:tr>
		</w:tbl>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		expect(content).toMatch(/0 -1 1 0 [\d.]+ 256 cm/);
		expect(content.match(/0 -1 1 0 /g)).toHaveLength(1);
	});

	it('keeps a large opaque PNG stream compressed in PDF and ignores unused PNG metadata', async () => {
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:160pt;height:160pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const png = Buffer.concat([blackPng(160, 160, true), Buffer.of(10)]);
		const { model, media } = await docx(para('Body'), { header: picture, png });
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		const pdf = inspect(bytes);
		expect(report.omitted).toEqual([]);
		expect(pdf.raw).toContain(
			'/DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns 160 >>',
		);
		expect(pdf.images[0]).toEqual(Buffer.alloc(481 * 160));
	});

	it('offers the source GIF bytes to the host picture decoder', async () => {
		const decoder = vi.fn(async () => ({ width: 1, height: 1, rgba: Uint8Array.of(0, 0, 0, 255) }));
		const pictures = new DocxPdfPictures(undefined, decoder, new DocxPdfReportBuilder());
		const gif = Buffer.from('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7', 'base64');
		expect(await pictures.decode(gif, 'image/gif')).toMatchObject({ width: 1, height: 1 });
		expect(decoder).toHaveBeenCalledWith(gif, 'image/gif');
	});

	it('decodes the first GIF frame by signature when no host decoder is supplied', async () => {
		const pictures = new DocxPdfPictures(undefined, undefined, new DocxPdfReportBuilder());
		const gif = Buffer.from('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7', 'base64');
		expect(await pictures.decode(gif, 'image/jpeg')).toMatchObject({ width: 1, height: 1 });
	});

	it('decodes a PNG-compressed BMP and rejects invalid payload bounds', async () => {
		const bmp = Buffer.alloc(54 + PNG.length);
		bmp.write('BM');
		bmp.writeUInt32LE(bmp.length, 2);
		bmp.writeUInt32LE(54, 10);
		bmp.writeUInt32LE(40, 14);
		bmp.writeInt32LE(1, 18);
		bmp.writeInt32LE(1, 22);
		bmp.writeUInt16LE(1, 26);
		bmp.writeUInt32LE(5, 30);
		bmp.writeUInt32LE(PNG.length, 34);
		bmp.set(PNG, 54);
		const pictures = new DocxPdfPictures(undefined, undefined, new DocxPdfReportBuilder());
		expect(await pictures.decode(bmp, 'image/bmp')).toMatchObject({
			width: 1,
			height: 1,
			data: Uint8Array.of(0, 0, 0),
		});
		expect(await pictures.decode(bmp.subarray(0, -1), 'image/bmp')).toBeNull();
	});

	it('exports the first image of a mislabeled LZW-compressed TIFF', async () => {
		// Two RGB pages written by Pillow. The first has two distinct pixels.
		const tiff = Buffer.from(
			'SUkqABIAAACABQPCgZDwjQEACgAAAQMAAQAAAAIAAAABAQMAAQAAAAEAAAACAQMAAwAAAJAAAAADAQMAAQAAAAUAAAAGAQMAAQAAAAIAAAARAQQAAQAAAAgAAAAVAQMAAQAAAAMAAAAWAQMAAQAAAAEAAAAXAQQAAQAAAAkAAAAcAQMAAQAAAAEAAACuAAAACAAIAAgAAAAAAAAAAAAAAElJKgAOAAAAgAAgUBAACgAAAQMAAQAAAAEAAAABAQMAAQAAAAEAAAACAQMAAwAAACwBAAADAQMAAQAAAAUAAAAGAQMAAQAAAAIAAAARAQQAAQAAAKgAAAAVAQMAAQAAAAMAAAAWAQMAAQAAAAEAAAAXAQQAAQAAAAUAAAAcAQMAAQAAAAEAAAAAAAAACAAIAAgAAAAAAAAAAAAAAAAAAAA=',
			'base64',
		);
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:20pt;height:10pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const { model, media } = await docx(para('Body'), { header: picture, png: tiff });
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const pdf = inspect(bytes);
		expect(pdf.content).toMatch(/\/Im\d+ Do/);
		expect(pdf.images).toEqual([Buffer.of(20, 30, 40, 50, 60, 70)]);
	});

	it('rasterizes a WMF when its hatch brush needs an unsupported PDF SVG pattern', async () => {
		// Placeable 20x20 WMF: create and select a red horizontal hatch brush, draw a rectangle.
		const wmf = Buffer.from(
			'183GmgAAAAAAABQAFABgAAAAAABxVwEACQAAAx4AAAABAAcAAAAAAAcAAAD8AgIA/wAAAAAABAAAAC0BAAAHAAAAGwQSABIAAgACAAMAAAAAAA==',
			'base64',
		);
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:20pt;height:20pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const { model, media } = await docx(para('Body'), { header: picture, png: wmf });
		// Use the headless renderer. jsdom's canvas and ImageData come from different implementations.
		vi.stubGlobal('document', undefined);
		vi.stubGlobal('DOMParser', undefined);
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const pdf = inspect(bytes);
		expect(pdf.content).toMatch(/\/Im\d+ Do/);
		expect(pdf.images[0]).toHaveLength(20 * 20 * 3);
		expect(
			pdf.images[0]?.some(
				(value, i, rgb) => i % 3 === 0 && value === 255 && rgb[i + 1] === 0 && rgb[i + 2] === 0,
			),
		).toBe(true);
	});

	it('paints a WMF flood fill through destination readback', async () => {
		// Placeable 20x20 WMF with R2_BLACK and a flood fill of the transparent background.
		const wmf = Buffer.from(
			'183GmgAAAAAAABQAFABgAAAAAABxVwEACQAAAxcAAAABAAcAAAAAAAQAAAAEAQEABwAAABkEAAAAAAUABQADAAAAAAA=',
			'base64',
		);
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:20pt;height:20pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const { model, media } = await docx(para('Body'), { header: picture, png: wmf });
		vi.stubGlobal('document', undefined);
		vi.stubGlobal('DOMParser', undefined);
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const pdf = inspect(bytes);
		expect(pdf.content).toMatch(/\/Im\d+ Do/);
		expect(pdf.images).toEqual([Buffer.alloc(20 * 20 * 3)]);
		expect(pdf.raw).not.toContain('/SMask');
	});

	it('inverts an already painted WMF region in the resulting PDF', async () => {
		// META_CREATEREGION, META_CREATEBRUSHINDIRECT (#204060), META_FILLREGION and META_INVERTREGION.
		const wmf = Buffer.from(
			'183GmgAAAAAAABQAFABgAAAAAABxVwEACQAAAzAAAAAIABQAAAAAABQAAAD/BgAABgAAAAAAAAABAAIAAAAAAAQABAACAAAABAAAAAQAAgAHAAAA/AIAACBAYAAAAAUAAAAoAgAAAQAEAAAAKgEAAAMAAAAAAA==',
			'base64',
		);
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:20pt;height:20pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const { model, media } = await docx(para('Body'), { header: picture, png: wmf });
		vi.stubGlobal('document', undefined);
		vi.stubGlobal('DOMParser', undefined);
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const pdf = inspect(bytes);
		expect(pdf.content).toMatch(/\/Im\d+ Do/);
		expect(pdf.images[0]?.subarray(63, 66)).toEqual(Buffer.of(223, 191, 159));
	});

	it('preserves a VML text box group in the source after adjacent text edits', async () => {
		const { model, save } = await docx(
			`<w:p><w:r><w:pict><v:group xmlns:v="urn:schemas-microsoft-com:vml" style="width:80pt;height:40pt" coordorigin="-100,200" coordsize="800,400"><v:rect style="position:absolute;left:0;top:240;width:600;height:320"><v:textbox><w:txbxContent>${para('Group box')}</w:txbxContent></v:textbox></v:rect></v:group></w:pict></w:r></w:p>`,
		);
		const block = model.blocks[0];
		if (block?.type !== 'paragraph') throw new Error('Expected text box paragraph');
		block.runs.push({ text: 'Edited' });
		const saved = await JSZip.loadAsync(await save());
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).toContain('<v:group ');
		expect(xml).toContain('Group box');
		expect(xml).toContain('Edited');
	});

	it('paints a native footnote separator as a rule rather than looking for a picture part', async () => {
		const { model } = await docx(
			'<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
		);
		const { bytes, report } = await exportDocxPdf(
			{
				...model,
				footnotes: [
					{ id: '1', blocks: [{ type: 'paragraph', id: 'note', runs: [{ text: 'Note' }] }] },
				],
				footnoteSeparators: {
					separator: {
						id: '-1',
						blocks: [
							{ type: 'paragraph', id: 'rule', runs: [{ text: '', noteSeparator: 'separator' }] },
						],
					},
				},
			},
			{ measurer },
		);
		expect(report.omitted).toEqual([]);
		expect(inspect(bytes).content).toMatch(/\b192 1 re\nf/);
	});

	it('paints Office Math text and fraction strokes as vectors in the run color', async () => {
		const { model } = await docx(
			`<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><m:t>n</m:t></m:r></m:num><m:den><m:r><m:t>d</m:t></m:r></m:den></m:f></m:oMath></w:p>`,
		);
		const block = model.blocks[0];
		if (block?.type !== 'paragraph' || !block.runs[0]) throw new Error('Expected an equation run');
		block.runs[0].color = 'FF0000';
		const font = readFileSync(
			join(import.meta.dirname, '__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf'),
		);
		const { bytes, report } = await exportDocxPdf(model, {
			fonts: [{ family: 'Cambria Math', data: new Uint8Array(font) }],
		});
		const pdf = inspect(bytes);
		expect(report.omitted).toEqual([]);
		expect(pdf.raw).toContain('/Subtype /Type0');
		expect(pdf.content).toMatch(/1 0 0 RG/);
		expect(pdf.content).toContain('[<0001>] TJ');
		expect(pdf.content).toContain('<0001> <006e>');
	});

	it('paints the page colour across the PDF media box behind the text', async () => {
		const { model } = await docx(para('Foreground'));
		const { bytes } = await exportDocxPdf({ ...model, pageColor: 'FFFF00' }, { measurer });
		const pdf = inspect(bytes);
		const background = '/Artifact <</Type /Layout>> BDC\nq\n1 1 0 rg\n0 0 612 792 re\nf\nQ\nEMC';
		const paint = pdf.content.indexOf(background);
		expect(paint).toBeGreaterThanOrEqual(0);
		expect(paint).toBeLessThan(pdf.content.indexOf('BT'));
		expect(pdf.text).toContain('Foreground');
	});

	it('paints the bordered paragraph below its top-and-bottom picture', async () => {
		const fixture = join(
			import.meta.dirname,
			'../layout/fixtures/float-in-bordered-paragraph/issue-352-picture-in-bordered-paragraph.docx',
		);
		const { model, media } = await loadDocx(readFileSync(fixture));
		const { bytes } = await exportDocxPdf(model, { measurer, ...(media ? { media } : {}) });
		const { content } = inspect(bytes);
		expect(content).toMatch(/\/Im\d+ Do/);
		const shading = /([\d.]+) ([\d.]+) 620\.64 ([\d.]+) re\nf/.exec(content);
		expect(Number(shading?.[2])).toBeCloseTo(280.13, 1);
		expect(Number(shading?.[3])).toBeCloseTo(56.95, 1);
	});

	it('writes a chart as vector paths with real text, never as a picture', async () => {
		const { model } = await loadDocx(new Uint8Array(readFileSync(join(FIXTURES, 'chart.docx'))));
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		expect(pdf.raw).not.toContain('/Subtype /Image');
		// Gridlines and bars are paths; the title and axis labels are text.
		expect(pdf.content).toMatch(/ m\n[\d. ]+ l\n[SB]\n/);
		expect(pdf.content).toMatch(/ l\nh\nf\n/);
		expect(pdf.text).toContain('Sales by region');
		expect(pdf.text).toContain('North');
		expect(omittedKinds(report)).not.toContain('chart');
	});

	it('writes the same chart without a DOMParser, through the DOM-free XML parser', async () => {
		const { model } = await loadDocx(new Uint8Array(readFileSync(join(FIXTURES, 'chart.docx'))));
		const withDom = inspect((await exportDocxPdf(model, { measurer })).bytes);
		vi.stubGlobal('DOMParser', undefined);
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		expect(omittedKinds(report)).not.toContain('chart');
		expect(inspect(bytes).content).toBe(withDom.content);
	});

	it('draws floating objects in table cells and a text box with its laid-out lines', async () => {
		const shapes = await cellFloatDocx(cellFloatCases()['textbox-cell']!);
		const { bytes, report } = await exportDocxPdf(shapes.model, { measurer });
		const pdf = inspect(bytes);
		// The red shape is a filled path; its text is real text, clipped to its text rectangle.
		expect(pdf.content).toMatch(/1 0 0 rg\n[^]*?\nf/);
		expect(pdf.text).toContain('alpha');
		expect(pdf.text).toContain('beta');
		expect(report.omitted).toEqual([]);
		const chart = await cellFloatDocx(cellFloatCases()['chart-cell']!);
		const charted = await exportDocxPdf(chart.model, { measurer });
		expect(inspect(charted.bytes).raw).not.toContain('/Subtype /Image');
		expect(charted.report.omitted).toEqual([]);
	});

	it('draws a header text watermark turned and half transparent', async () => {
		const watermark =
			'<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="PowerPlusWaterMarkObject357" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;width:412pt;height:165pt;rotation:315;z-index:-251658752" fillcolor="silver" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r>';
		const { model } = await docx(para('Body'), {
			header: `<w:p>${watermark}<w:r><w:t>Head</w:t></w:r></w:p>`,
		});
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		expect(pdf.text.split('|')).toEqual(['DRAFT', 'Head', ' ', 'Body', ' ']);
		expect(pdf.content).toMatch(/\/GS\d gs\n0\.707107 -0\.707107 0\.707107 0\.707107 408 528 cm/);
		expect(pdf.raw).toMatch(/\/GS\d << \/ca 0\.5 \/CA 0\.5 >>/);
		expect(omittedKinds(report)).not.toContain('watermark');
	});

	it.each([
		{ style: '', fit: 't', font: 'Helvetica', sizePt: 100, baselinePt: 423 },
		{ style: ';font-weight:bold', fit: 't', font: 'Helvetica-Bold', sizePt: 100, baselinePt: 423 },
	])(
		'draws a $font watermark with fitshape=$fit (#647)',
		async ({ style, fit, font, sizePt, baselinePt }) => {
			const watermark = `<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shapetype id="_x0000_t136"><v:textpath fitshape="${fit}"/></v:shapetype><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="width:400pt;height:100pt" fillcolor="silver"><v:fill opacity="1"/><v:textpath style="font-family:Arial;font-size:1pt${style}" string="draft"/></v:shape></w:pict></w:r>`;
			const { model } = await docx(para('Body'), { header: `<w:p>${watermark}</w:p>` });
			const { bytes } = await exportDocxPdf(model, { measurer });
			const page = await (await openPdf(bytes)).page(0);
			const drawn = page.spans.find((span) => span.text === 'draft');
			expect(drawn?.font.name).toBe(font);
			expect(drawn?.fontSize).toBeCloseTo(sizePt, 1);
			expect(drawn?.y).toBeCloseTo(baselinePt, 0);
		},
	);

	it('draws a washed-out picture watermark centred on the margins', async () => {
		const picture = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="WordPictureWatermark7" o:spid="_x0000_s2050" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:234pt;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f"><v:imagedata r:id="rId5" o:title="logo" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r>`;
		const loaded = await docx(para('Body'), { header: `<w:p>${picture}</w:p>` });
		const { bytes, report } = await exportDocxPdf(loaded.model, {
			measurer,
			media: loaded.media!,
		});
		const pdf = inspect(bytes);
		// 468 x 234 pt centred on the 6.5 x 9 in text area of a Letter page, 96 px per inch.
		expect(pdf.content).toContain('624 0 0 -312 96 684 cm\n/Im0 Do');
		// The black pixel is washed out to light grey (0.8), as Word does; white stays white.
		expect([...pdf.images[0]!]).toEqual([204, 204, 204]);
		expect(report.omitted).toEqual([]);
	});

	it('washes out any VML picture with gain and blacklevel, whatever its shape id', async () => {
		const shape = (id: string) =>
			`<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="${id}" o:spid="_x0000_s2049" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:300pt;height:300pt;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f"><v:imagedata r:id="rId5" o:title="mark" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r>`;
		const exportImages = async (id: string) => {
			const loaded = await docx(para('Body'), { header: `<w:p>${shape(id)}</w:p>` });
			const { bytes } = await exportDocxPdf(loaded.model, { measurer, media: loaded.media! });
			return inspect(bytes).images;
		};
		const control = await exportImages('WordPictureWatermark1');
		const plain = await exportImages('_x0000_s2051');
		expect([...control[0]!]).toEqual([204, 204, 204]);
		expect([...plain[0]!]).toEqual([204, 204, 204]);
	});

	it('keeps white pixels white in a washed-out picture watermark', async () => {
		const picture = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="WordPictureWatermark7" o:spid="_x0000_s2050" type="#_x0000_t75" style="position:absolute;width:100pt;height:50pt;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"><v:imagedata r:id="rId5" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r>`;
		// One black and one white pixel.
		const png = Buffer.from(
			'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGNgYGD4//8/AAYBAv4CsjmuAAAAAElFTkSuQmCC',
			'base64',
		);
		const loaded = await docx(para('Body'), { header: `<w:p>${picture}</w:p>`, png });
		const { bytes } = await exportDocxPdf(loaded.model, { measurer, media: loaded.media! });
		expect([...inspect(bytes).images[0]!]).toEqual([204, 204, 204, 255, 255, 255]);
	});

	it('strokes a connector with a zero height, level', async () => {
		const connector = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>360000</wp:posOffset></wp:positionV><wp:extent cx="3600000" cy="0"/><wp:wrapNone/><wp:docPr id="1" name="Line 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
		const { model } = await docx(`<w:p>${connector}<w:r><w:t>Below</w:t></w:r></w:p>`);
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		// The 3600000 EMU extent truncates to 283.45 pt on Word's twip grid.
		expect(pdf.content).toMatch(/1 0 0 RG\n1\.5 w[^\n]*\n72 691\.7 m\n355\.45 691\.7 l\nS/);
		expect(report.omitted).toEqual([]);
	});

	it('draws a floating shape anchored in the header', async () => {
		const shape = anchor(9, 'page:36', 'page:36', 'none', 1, { color: '0000FF' });
		const { model } = await docx(para('Body'), {
			header: `<w:p>${shape}<w:r><w:t>Head</w:t></w:r></w:p>`,
		});
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		// A 36 pt square, 36 pt from the page's top-left corner: 48 px at 48 px.
		expect(pdf.content).toMatch(/1 0 0 1 48 48 cm\n[^Q]*0 0 1 rg\n0 0 m\n48 0 l/);
		expect(report.omitted).toEqual([]);
	});

	it('wraps body lines using the clearances above and below a floating shape', async () => {
		const drawing = anchor(4, 'margin:left', 'page:104', 'topAndBottom', 1, {
			widthPt: 468,
			heightPt: 44,
		})
			.replace('distT="0" distB="0"', 'distT="76200" distB="63500"')
			.replace(
				'<wp:effectExtent l="0" t="0" r="0" b="0"/>',
				'<wp:effectExtent l="0" t="0" r="0" b="25400"/>',
			);
		const { model } = await docx(
			`<w:p><w:r><w:t>Anchor</w:t></w:r>${drawing}</w:p>${para('First')}`,
		);
		const layout = layoutDocumentModel(model, { ...measurer, lineHeightOf: () => 20 });
		const page = layout.pages[0];
		const first = page?.columns[0]?.blocks[1];
		if (!page || first?.kind !== 'paragraph') throw new Error('Expected the following paragraph');
		expect((page.marginTopPx + first.yPx + (first.lines[0]?.yPx ?? 0)) * 0.75).toBeCloseTo(155);
		expect((page.floats?.[0]?.yPx ?? 0) * 0.75).toBeCloseTo(104);
	});

	it.each(['paragraph', 'page'])(
		'uses the Word PDF page origin for a footer picture anchored to %s',
		async (from) => {
			const picture = anchoredPng(9, `${from}:30`);
			const { model, media } = await docx(para('Body'), {
				footer: `<w:p>${picture}<w:r><w:t>Footer</w:t></w:r></w:p>`,
				pageHeightTwips: 8391,
			});
			const { pages } = layoutDocumentModel(model, measurer);
			const [footer] = createPageStories(model, pages, measurer)(0);
			const { bytes } = await exportDocxPdf(model, { measurer, media: media! });
			const { content, raw } = inspect(bytes);
			expect(raw).toContain('/MediaBox [0 0 612 419.52]');
			const frame = /^96 ([\d.]+) 48 48 re$/m.exec(content);
			const topPt = Number(frame?.[1]) * 0.75 + 419.52 - 419.55;
			const expectedTopPt = footer!.floats[0]!.yPx * 0.75;
			expect(topPt).toBeCloseTo(expectedTopPt - (from === 'page' ? 0.03 : 0), 4);
		},
	);

	it('applies DrawingML picture opacity per drawing when pictures share media', async () => {
		const translucent = anchoredPng(9, 'page:30', '<a:alphaModFix amt="99000"/>');
		const opaque = anchoredPng(10, 'page:90');
		const { model, media } = await docx(para('Body'), {
			header: `<w:p>${translucent}${opaque}</w:p>`,
		});
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		const { raw, content } = inspect(bytes);
		expect(raw).toContain('/ca 0.99');
		expect(content.match(/^\/GS0 gs$/gm)).toHaveLength(1);
		expect(content.match(/^\/Im0 Do$/gm)).toHaveLength(2);
		expect(report.omitted).toEqual([]);
	});

	it.each([
		[678180, 751781, 53.359, 59.15],
		[851880, 832485, 67.05, 65.523],
		[677545, 752160, 53.327, 59.2],
	])('fits a %d × %d EMU raster within its Word print box', async (cx, cy, width, height) => {
		const picture = anchoredPng(9, 'page:30').replace(
			/<wp:extent[^>]*\/>/,
			`<wp:extent cx="${cx}" cy="${cy}"/>`,
		);
		const { model, media } = await docx(para('Body'), { header: `<w:p>${picture}</w:p>` });
		const { bytes } = await exportDocxPdf(model, { measurer, media: media! });
		const { images } = await (await openPdf(bytes)).page(0, { images: true });
		expect(images).toHaveLength(1);
		expect(images[0]?.width).toBeCloseTo(width, 3);
		expect(images[0]?.height).toBeCloseTo(height, 3);
	});

	it.each([
		['center', 279.35],
		['right', 486.7],
	])('uses the whole-twip frame width to %s an inline picture', async (alignment, left) => {
		const graphic = anchoredPng(9, 'page:30').match(/<a:graphic>[\s\S]*<\/a:graphic>/)?.[0];
		const picture = `<w:p><w:pPr><w:jc w:val="${alignment}"/></w:pPr><w:r><w:drawing><wp:inline>
			<wp:extent cx="677544" cy="752160"/><wp:docPr id="9" name="Picture"/>
			${graphic}</wp:inline></w:drawing></w:r></w:p>`;
		const { model, media } = await docx(para('Body'), { header: picture });
		const { bytes } = await exportDocxPdf(model, { measurer, media: media! });
		const { images } = await (await openPdf(bytes)).page(0, { images: true });
		expect(images).toHaveLength(1);
		expect(images[0]?.x).toBeCloseTo(left, 3);
	});

	it('keeps colour, grayscale and black-and-white uses of the same picture distinct', async () => {
		const color = anchoredPng(9, 'page:30');
		const grayscale = anchoredPng(10, 'page:90', '<a:grayscl/>');
		const bilevel = anchoredPng(11, 'page:150', '<a:grayscl/><a:biLevel thresh="50200"/>');
		const rgb = Uint8Array.of(255, 0, 0, 0, 255, 0, 52, 31, 191, 201, 191, 217, 182, 103, 224);
		const { model, media } = await docx(para('Body'), {
			header: `<w:p>${color}${grayscale}${bilevel}</w:p>`,
			png: encodePng(5, 1, rgb, Uint8Array.of(255, 128, 255, 255, 255)),
		});
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		const { raw, images } = inspect(bytes);
		expect(images).toHaveLength(3);
		expect(images.map((pixels) => [...pixels])).toEqual(
			expect.arrayContaining([
				[...rgb],
				[54, 54, 54, 182, 182, 182, 46, 46, 46, 195, 195, 195, 128, 128, 128],
				[0, 0, 0, 255, 255, 255, 0, 0, 0, 255, 255, 255, 255, 255, 255],
			]),
		);
		expect(raw.match(/\/SMask \d+ 0 R/g)).toHaveLength(3);
		expect(report.omitted).toEqual([]);
	});

	it('draws page borders and line numbers', async () => {
		const border = 'w:val="single" w:sz="12" w:space="24" w:color="FF0000"';
		const { model } = await docx(para('one two three') + para('four'), {
			sectPr: `<w:pgBorders w:offsetFrom="page"><w:top ${border}/><w:left ${border}/><w:bottom ${border}/><w:right ${border}/></w:pgBorders><w:lnNumType w:countBy="1" w:restart="continuous"/>`,
		});
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		// 24 pt from each edge (32 px), 1.5 pt wide (2 px), red.
		expect(pdf.content).toContain('1 0 0 rg\n32 32 752 2 re\nf');
		expect(pdf.content).toContain('32 32 2 992 re\nf');
		expect(pdf.text).toBe('one |two |three| |four| |1|2');
		expect(report.omitted).toEqual([]);
		// Word's PDF: line numbers end 0.25 in left of the text, on the line's baseline.
		expect(pdf.content).toMatch(/1 0 0 -1 (\d+(\.\d+)?) [\d.]+ Tm[^\n]*\(1\) Tj/);
		const numberX = Number(/1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n]*\(1\) Tj/.exec(pdf.content)![1]);
		expect(numberX + measurer.widthOf('1', { family: 'Calibri', sizePx: 40 / 3 })).toBeCloseTo(
			72,
			3,
		);
	});

	it('measures text-relative page borders to the lines inner edge, as Word does', async () => {
		const border = 'w:val="single" w:sz="12" w:space="24" w:color="FF0000"';
		const { model } = await docx(para('x'), {
			sectPr: `<w:pgBorders w:offsetFrom="text"><w:top ${border}/><w:left ${border}/><w:bottom ${border}/><w:right ${border}/></w:pgBorders>`,
		});
		const pdf = inspect((await exportDocxPdf(model, { measurer })).bytes);
		// Word draws the 1.5 pt line from 46.5 to 48 pt: its inner edge 24 pt outside the 1 in margin.
		expect(pdf.content).toContain('62 62 692 2 re\nf');
	});
});
