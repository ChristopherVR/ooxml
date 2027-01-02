// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { loadDocx, signedTwips, twips } from '../index';
import { openPdf } from '../../pdf';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from '../layout/index';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { encodeJpeg } from '../../drawingml/raster-resample';
import { encodePng } from '../../drawingml/raster-encode';
import { buildVectorPdf, PdfVectorPage } from '../../pdf/write/pdf-vector';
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
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"`;
const FIXTURES = join(import.meta.dirname, '../__fixtures__');
const measurer = createFakeMeasurer();
/** An opaque RGB PNG, defaulting to black when no rows are supplied. */
function rgbPng(width = 1, height = 1, badProfile = false, rows?: Uint8Array): Uint8Array {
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
		chunk('IDAT', new Uint8Array(deflateSync(rows ?? new Uint8Array((width * 3 + 1) * height)))),
		chunk('IEND', new Uint8Array()),
	]);
}
const PNG = rgbPng();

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
	it('decodes Adam7 grayscale PNG and 32-bit float grayscale TIFF without a host', async () => {
		const pictures = new DocxPdfPictures(undefined, undefined, new DocxPdfReportBuilder());
		const png =
			'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAAAAAEg2mJuAAAAD0lEQVR4nGNgZGBiYGYBAAAfAAuTYsRUAAAAAElFTkSuQmCC';
		const tiff =
			'SUkqAAgAAAAKAAABBAABAAAAAgAAAAEBBAABAAAAAQAAAAIBAwABAAAAIAAAAAMBAwABAAAAAQAAAAYBAwABAAAAAQAAABEBBAABAAAAhgAAABYBBAABAAAAAQAAABcBBAABAAAACAAAABwBAwABAAAAAQAAAFMBAwABAAAAAwAAAAAAAAAAAAAAAACAPw==';
		const bytes = (data: string) => Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
		expect((await pictures.decode(bytes(png), 'image/png'))?.data).toEqual(
			Uint8Array.of(1, 1, 1, 2, 2, 2, 3, 3, 3, 4, 4, 4),
		);
		expect((await pictures.decode(bytes(tiff), 'image/tiff'))?.data).toEqual(
			Uint8Array.of(0, 0, 0, 255, 255, 255),
		);
	});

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
		model.compatibilityMode = 14;
		// Word's default table style, which moves a legacy table left to align its first cell text.
		model.tableStyles = {
			styles: {
				TableNormal: {
					id: 'TableNormal',
					isDefault: true,
					cellMargins: { left: signedTwips(108), right: signedTwips(108) },
					conditional: {},
				},
			},
			warnings: [],
		};
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		expect(content).toContain('65.184 767.64 0.48 3.48 re\nf*\n');
		expect(content).toContain('65.184 770.64 0.48 0.48 re\nf*\n');
		expect(content).toContain('185.21 767.64 0.48001 3 re\nf*\n');
		expect(content).toMatch(
			/185\.69 675\.58 119\.52 0\.48 re\nf\*\n0 g\n305\.21 676\.06 0\.47998 44\.04 re\nf\*/,
		);
	});

	it.each([
		['centered', 'margin', 'w:tblpXSpec="center"', 15, ['242.09']],
		['page offset', 'page', 'w:tblpX="1816"', 15, ['90.744', '168.5', '218.09']],
		['negative margin offset', 'margin', 'w:tblpX="-37"', 15, ['70.104', '147.86', '197.45']],
		['older page offset', 'page', 'w:tblpX="1816"', 14, ['90.264', '168.02', '217.61']],
		['older negative margin offset', 'margin', 'w:tblpX="-37"', 14, ['69.624', '147.38', '196.97']],
	])(
		'paints the Word border grid for a %s floating table',
		async (_name, anchor, position, mode, rails) => {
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
			model.compatibilityMode = mode;
			const { bytes } = await exportDocxPdf(model, { measurer });
			const { content } = inspect(bytes);
			const verticalEdges = [...content.matchAll(/^([\d.]+) [\d.]+ 0\.48 [\d.]+ re\nf\*/gm)];
			expect(verticalEdges.map((edge) => edge[1])).toEqual(expect.arrayContaining(rails));
		},
	);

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
		expect(content).toMatch(/1 0 0 1 96 96 cm\n0 -1 1 0 [\d.]+ 160 cm/);
		expect(content.match(/0 -1 1 0 /g)).toHaveLength(1);
	});

	it.each([
		{ text: 'Paragraph rule', kind: 'populated' },
		{ text: '', kind: 'empty' },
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

	it('puts side rules on the Word page grid and covers the spacing between paragraphs', async () => {
		const bordered = (text: string, before: number, after: number, secondLine = '') =>
			`<w:p><w:pPr>
				<w:pBdr><w:left w:val="single" w:sz="4" w:space="4" w:color="0066CC"/></w:pBdr>
				<w:spacing w:before="${before}" w:after="${after}" w:line="360" w:lineRule="exact"/>
				<w:ind w:left="709" w:hanging="1"/>
			</w:pPr><w:r><w:t>${text}</w:t>${secondLine && `<w:br/><w:t>${secondLine}</w:t>`}</w:r></w:p>`;
		const { model } = await docx(
			bordered('Paragraph 1', 0, 160, 'Second line') +
				bordered('Paragraph 2', 300, 0) +
				bordered('Paragraph 3', 300, 160),
		);
		model.compatibilityMode = 15;
		const { bytes } = await exportDocxPdf(model, { measurer });
		const page = await (await openPdf(bytes)).page(0);
		expect(page.rules).toEqual(
			[
				[71.996, 90.02],
				[90.02, 116.06],
				[116.06, 141.02],
				[141.02, 182.06],
			].map(([y0, y1]) =>
				expect.objectContaining({
					filled: true,
					x0: expect.closeTo(101.54, 2),
					x1: expect.closeTo(102.02, 2),
					y0: expect.closeTo(y0!, 2),
					y1: expect.closeTo(y1!, 2),
				}),
			),
		);
	});

	it('paints a top rule above an empty paragraph in a page-anchored frame', async () => {
		const { model } = await docx(
			para('Body') +
				`<w:p><w:pPr>
					<w:framePr w:w="11702" w:h="720" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="622" w:y="15084"/>
					<w:pBdr><w:top w:val="single" w:sz="4" w:space="1"/></w:pBdr>
					<w:ind w:left="450" w:right="1080"/>
				</w:pPr></w:p>`,
		);
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				x0: expect.closeTo(52.2, 3),
				x1: expect.closeTo(563.74, 2),
				y0: expect.closeTo(754.32, 2),
				y1: expect.closeTo(754.8, 2),
			}),
		);
	});

	it('writes the native Word RGB operands for coloured text', async () => {
		const { model } = await docx(
			'<w:p><w:r><w:rPr><w:color w:val="3DA7BB"/></w:rPr><w:t>Teal</w:t></w:r><w:r><w:rPr><w:color w:val="F3933D"/></w:rPr><w:t>Orange</w:t></w:r><w:r><w:rPr><w:color w:val="01000A"/></w:rPr><w:t>Navy</w:t></w:r></w:p>',
		);
		const { bytes } = await exportDocxPdf(model);
		const ops = inspect(bytes).content;
		expect(ops).toMatch(/0\.239 0\.655 0\.733 rg\nBT[^\n]+\(Teal\) Tj/);
		expect(ops).toMatch(/0\.953 0\.576 0\.239 rg\nBT[^\n]+\(Orange\) Tj/);
		expect(ops).toMatch(/0\.00392 0 0\.0392 rg\nBT[^\n]+\(Navy\) Tj/);
	});
	it('draws the column separator to the bottom of the taller used column', async () => {
		const paragraph = (text: string, lines: number, breaksColumn = false) => {
			const content = Array.from({ length: lines }, () => `<w:t>${text}</w:t>`).join('<w:br/>');
			const end = breaksColumn ? '<w:br w:type="column"/>' : '';
			return `<w:p><w:pPr><w:spacing w:after="0" w:line="360" w:lineRule="exact"/></w:pPr><w:r>${content}${end}</w:r></w:p>`;
		};
		const { model } = await docx(paragraph('Left', 2, true) + paragraph('Right', 6), {
			sectPr: '<w:cols w:num="2" w:space="720" w:sep="1"/>',
		});
		model.compatibilityMode = 15;
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				color: '#000000',
				x0: expect.closeTo(305.69, 3),
				x1: expect.closeTo(306.41, 3),
				y0: expect.closeTo(72, 3),
				y1: expect.closeTo(198.02, 3),
			}),
		);
	});

	it('paints borderless paragraph shading past the hanging indent on the Word page grid', async () => {
		const { model } = await docx(
			'<w:p><w:pPr><w:ind w:left="400" w:right="360" w:hanging="210"/><w:shd w:val="clear" w:fill="FFFF00"/><w:spacing w:line="425" w:lineRule="exact"/></w:pPr><w:r><w:t>A paragraph</w:t></w:r></w:p>',
		);
		model.compatibilityMode = 15;
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				color: '#ffff00',
				x0: expect.closeTo(80.064, 3),
				x1: expect.closeTo(523.534, 3),
				y0: expect.closeTo(71.996, 3),
				y1: expect.closeTo(93.26, 3),
			}),
		);
	});

	it('paints solid table corner and rail bounds on the Word device grid', async () => {
		const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
			.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
			.join('');
		const cell = (text: string, side: 'top' | 'bottom', margin: number) => {
			const lineBreak = side === 'top' ? '<w:br/><w:t>Continued</w:t>' : '';
			return `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:shd w:val="clear" w:fill="D9D9D9"/><w:tcMar><w:${side} w:w="${margin}" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:pPr><w:spacing w:line="200" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t>${lineBreak}</w:r></w:p></w:tc>`;
		};
		const row = (left: string, right: string) =>
			`<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr>${cell(left, 'top', 60)}${cell(right, 'bottom', 80)}</w:tr>`;
		const { model } = await docx(
			`<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>
			<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>
			${row('Alpha', 'Beta')}${row('Gamma', 'Delta')}</w:tbl>`,
		);
		model.compatibilityMode = 15;
		const { bytes } = await exportDocxPdf(model);
		const { content } = inspect(bytes);
		// Word derives upright heights from the unrounded printer rows.
		expect(content).toContain('72.024 675.94 0.48 40.584 re\nf*');
		// Word leaves both uprights outside the gray fill rectangle.
		expect(content).toMatch(/0\.851 g\n72\.504 [\d.]+ 119\.54 [\d.]+ re\nf\*/);
		// Each visual line receives a fill bounded by the cell margins. The second row's fills
		// follow the first row's text, keeping antialiasing at adjoining horizontal rules intact.
		const firstText = content.indexOf('(Alpha)');
		expect(firstText).toBeGreaterThan(0);
		const lineFill = /0\.851 g\n77\.664 [\d.]+ 109\.2 [\d.]+ re\nf\*/g;
		expect(content.slice(0, firstText).match(lineFill)).toHaveLength(2);
		expect(content.slice(firstText).match(lineFill)).toHaveLength(2);
		const page = await (await openPdf(bytes)).page(0);
		// Word 16 exports the top rail between the adjoining upright borders.
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				x0: expect.closeTo(72.504, 3),
				x1: expect.closeTo(192.044, 3),
				y0: expect.closeTo(72, 3),
				y1: expect.closeTo(72.48, 3),
			}),
		);
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				x0: expect.closeTo(72.024, 3),
				x1: expect.closeTo(72.504, 3),
				y0: expect.closeTo(72, 3),
				y1: expect.closeTo(72.48, 3),
			}),
		);
		// The shared rail continues through the row's 3 pt top padding.
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				filled: true,
				x0: expect.closeTo(192.05, 3),
				x1: expect.closeTo(192.53, 3),
				y0: expect.closeTo(72.48, 3),
				y1: expect.closeTo(75.48, 3),
			}),
		);
	});

	it('keeps a large opaque PNG stream compressed in PDF and ignores unused PNG metadata', async () => {
		const picture = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:160pt;height:160pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>`;
		const png = Buffer.concat([rgbPng(160, 160, true), Buffer.of(10)]);
		const { model, media } = await docx(para('Body'), { header: picture, png });
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		const pdf = inspect(bytes);
		expect(report.omitted).toEqual([]);
		expect(pdf.raw).toContain(
			'/DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns 160 >>',
		);
		expect(pdf.images[0]).toEqual(Buffer.alloc(481 * 160));
	});

	it.each([4, 48])('chooses the PDF encoding for an opaque PNG with %d flat rows', async (flat) => {
		const width = 96;
		const height = 80;
		const stride = width * 3 + 1;
		const rows = new Uint8Array(stride * height);
		let value = 1;
		for (let y = flat; y < height; y++) {
			for (let x = 1; x < stride; x++) {
				value = (Math.imul(value, 1664525) + 1013904223) >>> 0;
				rows[y * stride + x] = value >>> 24;
			}
		}
		const png = rgbPng(width, height, false, rows);
		const picture =
			'<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:96pt;height:80pt"><v:imagedata r:id="rId5"/></v:shape></w:pict></w:r></w:p>';
		const { model, media } = await docx(para('Body'), { header: picture, png });
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const filter = flat < height / 3 ? 'DCTDecode' : 'FlateDecode';
		expect(inspect(bytes).raw).toMatch(new RegExp(`/Width 96 /Height 80[^>]+/Filter /${filter}`));
	});

	it('recompresses standard PDF JPEG images at their original resolution', async () => {
		const width = 32;
		const height = 24;
		const rgb = Uint8Array.from({ length: width * height * 3 }, (_, i) => (i * 13) % 256);
		const jpeg = await encodeJpeg(width, height, rgb, 0.95);
		const pictures = new DocxPdfPictures(
			new Map([['photo', jpeg]]),
			undefined,
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([
			{ partName: 'photo', contentType: 'image/jpeg', widthPx: 20, heightPx: 15 },
		]);
		const result = pictures.resource('photo');
		expect(result).toMatchObject({ width, height, filter: 'DCTDecode' });
		const data = Buffer.from(result!.data);
		const qtable = data.indexOf(Uint8Array.of(0xff, 0xdb));
		expect(qtable).toBeGreaterThan(0);
		expect(data[qtable + 5]).toBe(8);
	});

	it.each([
		[549, 549],
		[550, 399],
	])(
		'uses Word’s 275 ppi cutoff for a %s pixel wide PNG independently of its height',
		async (sourceWidth, width) => {
			const picture = { partName: 'bitmap', contentType: 'image/png', widthPx: 192, heightPx: 144 };
			const pictures = new DocxPdfPictures(
				new Map([[picture.partName, rgbPng(sourceWidth, 330)]]),
				undefined,
				new DocxPdfReportBuilder(),
			);
			await pictures.prepare([picture]);
			expect(pictures.resource(picture.partName)).toMatchObject({ width, height: 330 });
		},
	);

	it('area-averages the soft mask on the same 16.16 grid as Word', async () => {
		const width = 600;
		const height = 450;
		const rgba = new Uint8Array(width * height * 4);
		for (let y = 0; y < height; y += 37)
			for (let x = 0; x < width; x += 41) rgba.set([159, 104, 49, 255], (y * width + x) * 4);
		const picture = { partName: 'bitmap', contentType: 'image/png', widthPx: 192, heightPx: 144 };
		const pictures = new DocxPdfPictures(
			new Map([[picture.partName, Uint8Array.of(1)]]),
			() => ({ width, height, rgba }),
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([picture]);
		const resource = pictures.resource(picture.partName);
		expect(resource).toMatchObject({ width: 399, height: 299 });
		const nativeMaskIndices = [0, 27, 54, 55, 81, 82, 109];
		expect(nativeMaskIndices.map((index) => resource?.alpha?.data[index])).toEqual([
			113, 113, 80, 33, 35, 78, 113,
		]);
		const page = new PdfVectorPage(612, 792);
		pictures.draw(page, picture, 10, 20);
		expect(inspect(buildVectorPdf([page])).raw).toContain('/Matte [0 0 0]');
	});

	it('truncates premultiplied PNG samples when Word keeps the source size', async () => {
		const picture = { partName: 'bitmap', contentType: 'image/png', widthPx: 2, heightPx: 1 };
		const alpha = Uint8Array.of(128, 0);
		const png = encodePng(2, 1, Uint8Array.of(51, 255, 61, 255, 255, 255), alpha);
		const pictures = new DocxPdfPictures(
			new Map([[picture.partName, png]]),
			undefined,
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([picture]);
		expect(pictures.resource(picture.partName)).toMatchObject({
			width: 2,
			height: 1,
			data: Uint8Array.of(25, 128, 30, 0, 0, 0),
			alpha: { data: alpha, matte: [0, 0, 0] },
		});
	});

	it('clips a rotated inline PNG and writes its matrix in Word page points', async () => {
		const picture = {
			partName: 'bitmap',
			contentType: 'image/png',
			widthPx: 2077200 / 9525,
			heightPx: 428400 / 9525,
			transform: { rotation: 315 },
			inlinePictureFrame: { sideways: false, left: 0, top: 68, right: 0, bottom: 676910 / 9525 },
		};
		const pictures = new DocxPdfPictures(
			new Map([[picture.partName, rgbPng()]]),
			undefined,
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([picture]);
		const page = new PdfVectorPage(595.32, 841.92);
		pictures.draw(page, picture, 85.05 / 0.75, 121.85 / 0.75, {
			centered: false,
			pageHeightPx: 841.9 / 0.75,
		});
		const { content } = page;
		expect(content).toContain('214.39 771.12 l 210.82 771.12 l');
		expect(content).toContain('115.54 115.54 -23.829 23.829 120.89 633.53 cm');
	});

	it('crops inline bitmap samples and their mask before writing the Word page matrix', async () => {
		const picture = {
			partName: 'bitmap',
			contentType: 'image/example',
			widthPx: 163,
			heightPx: 55,
			pictureFill: {
				kind: 'picture' as const,
				crop: { cropLeft: 0.25, cropTop: 0.25, cropRight: 0.25, cropBottom: 0.25 },
			},
		};
		const rgba = Uint8Array.from(
			Array.from({ length: 16 }, (_, i) => [i, i + 16, i + 32, i + 48]).flat(),
		);
		const pictures = new DocxPdfPictures(
			new Map([[picture.partName, Uint8Array.of(1)]]),
			() => ({ width: 4, height: 4, rgba }),
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([picture]);
		const page = new PdfVectorPage(595.32, 841.92);
		const inline = { centered: false, pageHeightPx: 841.9 / 0.75 };
		pictures.draw(page, picture, 96, 125.987684, inline);
		pictures.draw(page, picture, 96, 200, inline);
		expect(page.images.size).toBe(1);
		expect(page.images.get('Im0')).toMatchObject({
			width: 2,
			height: 2,
			data: Uint8Array.of(5, 21, 37, 6, 22, 38, 9, 25, 41, 10, 26, 42),
			alpha: { data: Uint8Array.of(53, 54, 57, 58) },
		});
		expect(page.content).toContain('122.3 0 0 41.25 72 706.22 cm');
	});

	it.each([
		[150.049, 100.001, 150, 99.968],
		[150.001, 100.049, 149.93, 100],
	])('fits the %s by %s point bitmap to Word’s inner twip box', async (width, height, w, h) => {
		const picture = {
			partName: 'bitmap',
			contentType: 'image/png',
			widthPx: (width * 96) / 72,
			heightPx: (height * 96) / 72,
		};
		const pictures = new DocxPdfPictures(
			new Map([[picture.partName, rgbPng()]]),
			undefined,
			new DocxPdfReportBuilder(),
		);
		await pictures.prepare([picture]);
		const page = new PdfVectorPage(612, 792);
		pictures.draw(page, picture, 10, 20);
		const matrix = page.content
			.split('\n')
			.find((line) => line.endsWith(' cm'))
			?.split(' ');
		expect(Number(matrix?.[0]) * (72 / 96)).toBeCloseTo(w, 5);
		expect(-Number(matrix?.[3]) * (72 / 96)).toBeCloseTo(h, 5);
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

	it('paints a locked DrawingML canvas from its nested content bounds and preserves its source', async () => {
		const uri = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
		const rect =
			'<a:sp><a:spPr><a:xfrm><a:off x="95250" y="190500"/><a:ext cx="381000" cy="285750"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill></a:spPr></a:sp>';
		const connector =
			'<a:cxnSp><a:spPr><a:xfrm><a:off x="476250" y="476250"/><a:ext cx="190500" cy="95250"/></a:xfrm><a:prstGeom prst="line"/><a:ln w="12700"><a:solidFill><a:srgbClr val="385D8A"/></a:solidFill></a:ln></a:spPr></a:cxnSp>';
		const group = `<a:grpSp><a:grpSpPr><a:xfrm><a:ext cx="952500" cy="952500"/><a:chExt cx="952500" cy="952500"/></a:xfrm></a:grpSpPr>${rect}${connector}</a:grpSp>`;
		const canvas = `<w:drawing><wp:inline><wp:extent cx="571500" cy="381000"/><wp:effectExtent l="19050" t="0" r="0" b="0"/><wp:docPr id="1" name="Canvas"/><a:graphic><a:graphicData uri="${uri}"><lc:lockedCanvas xmlns:lc="${uri}"><a:grpSpPr/>${group}</lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing>`;
		const loaded = await docx(`<w:p><w:r>${canvas}</w:r></w:p>${para('Caption')}`);
		const [drawing, caption] = loaded.model.blocks;
		expect(drawing?.type === 'paragraph' && drawing.runs[0]?.image?.shape).toMatchObject({
			lockedCanvas: true,
			editable: false,
			groupExtent: { xPx: 10, yPx: 20, widthPx: 60, heightPx: 40 },
		});
		const { bytes } = await exportDocxPdf(loaded.model);
		const { content } = inspect(bytes);
		expect(content).toContain('0.309804 0.505883 0.741177 rg');
		expect(content).toContain('0.219608 0.364706 0.541177 RG');
		if (caption?.type === 'paragraph' && caption.runs[0]) caption.runs[0].text = 'New caption';
		const saved = await JSZip.loadAsync(await loaded.save());
		const xml = await saved.file('word/document.xml')?.async('string');
		expect(xml).toContain(canvas);
		expect(xml).toContain('New caption');
	});

	it('paints a grouped VML freeform with an even-odd hole and preserves its source path', async () => {
		const path = 'm0,0r80,,0,40,-80,xm20,10l60,10,60,30,20,30xe';
		const { model, save } = await docx(
			`<w:p><w:r><w:pict><v:group xmlns:v="urn:schemas-microsoft-com:vml" style="width:80pt;height:40pt" coordsize="80,40">
			<v:shape style="width:80;height:40" coordsize="80,40" fillcolor="#3da7bb [3204]" stroked="f" path="${path}"/>
			</v:group></w:pict></w:r></w:p>`,
		);
		const { bytes, report } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		expect(report.omitted).toEqual([]);
		expect(content).toContain('0.239 0.655 0.733 rg');
		expect(content).toMatch(/0 0 m\n106\.666667 0 l\n106\.666667 53\.333333 l/);
		expect(content).toMatch(/26\.666667 13\.333333 m[\s\S]+?\nf\*/);
		const block = model.blocks[0];
		if (block?.type !== 'paragraph') throw new Error('Expected a drawing paragraph');
		block.runs.push({ text: 'Edited' });
		const saved = await JSZip.loadAsync(await save());
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).toContain(`path="${path}"`);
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

	it('places the footnote separator at the font strikeout above the baseline', async () => {
		const { model } = await docx(
			'<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
		);
		const fontFamily = 'Carlito';
		const face = { fontFamily, fontSize: 11 };
		const data = readFileSync(
			join(import.meta.dirname, '__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf'),
		);
		const { bytes } = await exportDocxPdf(
			{
				...model,
				compatibilityMode: 14,
				footnotes: [
					{ id: '1', blocks: [{ type: 'paragraph', id: 'note', runs: [{ text: 'Note' }] }] },
				],
				footnoteSeparators: {
					separator: {
						id: '-1',
						blocks: [
							{
								type: 'paragraph',
								id: 'rule',
								runs: [
									{ ...face, text: '', noteSeparator: 'separator' },
									{ ...face, text: 'Marker' },
								],
							},
						],
					},
				},
			},
			{ fonts: [{ family: fontFamily, data }] },
		);
		const rule = (await (await openPdf(bytes)).page(0)).rules[0]!;
		const marker = (await pdfGlyphLines(bytes)).find((line) => line.text === 'Marker')!;
		expect(rule.x0).toBeCloseTo(72.024, 3);
		expect(rule.x1 - rule.x0).toBeCloseTo(144.02, 2);
		expect(rule.y1 - rule.y0).toBeCloseTo(0.72, 2);
		expect(792 - marker.y - rule.y0).toBeCloseTo(2.76, 2);
	});

	it('draws 11 point superscripts and subscripts at Word’s half-point size', async () => {
		const { model } = await docx(
			`<w:p><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>Body</w:t></w:r>
				<w:r><w:rPr><w:sz w:val="22"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>Up</w:t></w:r>
				<w:r><w:rPr><w:sz w:val="22"/><w:vertAlign w:val="subscript"/></w:rPr><w:t>Down</w:t></w:r>
			</w:p>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const lines = await pdfGlyphLines(bytes);
		const sizes = Object.fromEntries(
			lines.map((line) => [line.text, Number(line.size.toFixed(2))]),
		);
		expect(sizes).toEqual({ Body: 11.04, Up: 6.96, Down: 6.96 });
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
		expect(pdf.content).toContain('0.082 0.376 0.51 rg');
		expect(pdf.content).toContain('0.851 G');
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
		const page = await (await openPdf(bytes)).page(0);
		expect(page.rules).toContainEqual(
			expect.objectContaining({
				kind: 'rect',
				filled: true,
				color: '#0000ff',
				x0: expect.closeTo(36, 6),
				y0: expect.closeTo(36, 6),
				x1: expect.closeTo(72, 6),
				y1: expect.closeTo(72, 6),
			}),
		);
		expect(report.omitted).toEqual([]);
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

	it('writes Word’s shape fill precision and page blending space', async () => {
		const shape =
			'<w:p><w:r><w:drawing><wp:inline><wp:extent cx="360000" cy="360000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0D2C40"><a:alpha val="68000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
		const { model } = await docx(shape);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		const match = /\/ca ([\d.]+)/u.exec(pdf.raw);
		expect(Number(match?.[1])).toBeCloseTo(173 / 255, 5);
		expect(pdf.content).toContain('0.051 0.173 0.251 rg');
		expect(pdf.raw).toContain('/Group << /Type /Group /S /Transparency /CS /DeviceRGB >>');
	});

	it('draws a mirrored VML line as a vector and preserves its source on save', async () => {
		const line =
			'<v:line xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;flip:y" from="0,20pt" to="30pt,35pt"/>';
		const document = await docx(`<w:p><w:r><w:pict>${line}</w:pict></w:r></w:p>`);
		const { bytes, report } = await exportDocxPdf(document.model, { measurer });
		const { content } = inspect(bytes);
		expect(content).toContain('1 0 0 1 0 20 cm\n1 0 0 -1 0 0 cm');
		expect(content).toContain('0 G\n1 w 0 J 0 j [] 0 d\n0 0 m\n40 20 l\nS');
		expect(report.omitted).toEqual([]);
		const saved = await JSZip.loadAsync(await document.save(document.model));
		const xml = await saved.file('word/document.xml')?.async('string');
		expect(xml).toContain(line);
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
		expect(pdf.text).toBe('one |two |three| |1|four| |2');
		expect(report.omitted).toEqual([]);
		// Word's PDF: line numbers end 0.25 in left of the text, on the line's baseline.
		expect(pdf.content).toMatch(/1 0 0 -1 (\d+(\.\d+)?) [\d.]+ Tm[^\n]*\(1\) Tj/);
		const numberX = Number(/1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n]*\(1\) Tj/.exec(pdf.content)![1]);
		expect(numberX + measurer.widthOf('1', { family: 'Calibri', sizePx: 40 / 3 })).toBeCloseTo(
			72,
			3,
		);
	});

	it.each([
		[282, [39.72, 45.36, 51]],
		[0, [35.88, 41.52, 47.16]],
	])('places all three line-number digits on the printer grid at distance %i', async (gap, x) => {
		const { model } = await docx(para('Line A'), {
			sectPr: `<w:lnNumType w:countBy="1" w:start="99" w:distance="${gap}"/>`,
		});
		model.sections![0]!.marginLeftTwips = twips(1417);
		model.characterStyles = {
			docDefaults: {},
			warnings: [],
			styles: {
				LineNumber: {
					id: 'LineNumber',
					type: 'character',
					formatting: { fontSize: 11, fontFamily: 'Carlito' },
				},
			},
		};
		const font = readFileSync(
			join(import.meta.dirname, '__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf'),
		);
		const { bytes } = await exportDocxPdf(model, { fonts: [{ family: 'Carlito', data: font }] });
		const line = (await pdfGlyphLines(bytes)).find((line) => line.text.startsWith('100'));
		// The first three positions are the margin label's digits in Word 16's native PDF.
		expect(line?.x.slice(0, 3).map((position) => Number(position.toFixed(3)))).toEqual(x);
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

	it('draws a page border w:shadow to the right and below the box (issue 377)', async () => {
		const border = (shadow: boolean) =>
			`w:val="single" w:sz="12" w:space="24" w:color="FF0000"${shadow ? ' w:shadow="1"' : ''}`;
		const rects = async (shadow: boolean) => {
			const { model } = await docx(para('x'), {
				sectPr: `<w:pgBorders w:offsetFrom="page"><w:top ${border(false)}/><w:left ${border(false)}/><w:bottom ${border(shadow)}/><w:right ${border(shadow)}/></w:pgBorders>`,
			});
			return inspect((await exportDocxPdf(model, { measurer })).bytes).content.match(
				/^[\d.]+ [\d.]+ [\d.]+ [\d.]+ re$/gm,
			)!;
		};
		const plain = await rects(false);
		const shadowed = await rects(true);
		// The box is unchanged; two strips as wide as the line fall just outside its right and bottom.
		for (const rect of plain) expect(shadowed).toContain(rect);
		expect(shadowed.length - plain.length).toBe(2);
		expect(shadowed).toContain('784 32 2 992 re');
		expect(shadowed).toContain('34 1024 752 2 re');
	});
});
