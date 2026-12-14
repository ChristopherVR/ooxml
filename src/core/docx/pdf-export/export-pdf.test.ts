import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { loadDocx, saveDocx, twips } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { expectParagraph } from '../test-support/access';
import { bitmapEmf } from '../../drawingml/test-support/bitmap-emf';
import { describe, expect, it } from 'vitest';
import { parseTrueType } from '../../text/truetype/parse';
import {
	syntheticFigureTrueType,
	syntheticLigatureTrueType,
	syntheticTrueType,
} from '../../text/truetype/test-support/synthetic-truetype';
import { openPdf } from '../../pdf/index';
import { WORD_2010_NS } from '../ligatures';
import { exportDocxPdf } from './export-pdf';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfLines } from './__fixtures__/word-reference/pdf-lines';
import { writeSfnt } from '../../text/truetype/sfnt-write';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const measurer = createFakeMeasurer();

/** The decoded content streams of a PDF, one per page, and its raw text. */
function inspect(bytes: Uint8Array) {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		const data = bytes.subarray(start, start + length);
		if (/\/Filter \/FlateDecode/.test(match[1]!) && !/\/Subtype \/Image|\/Length1/.test(match[1]!))
			streams.push(inflateSync(data).toString('latin1'));
	}
	const pages = (raw.match(/\/Type \/Page\b(?!s)/g) ?? []).length;
	// The standard-font text of each page, in drawing order.
	const texts = streams.map((stream) =>
		[...stream.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)]
			.map((match) => match[1]!.replace(/\\(.)/g, '$1'))
			.join(''),
	);
	return { raw, streams, content: streams.join('\n'), pages, text: texts.join('\n'), texts };
}

async function docx(
	body: string,
	extra: Record<string, string | Uint8Array> = {},
	rels = '',
	references = '',
) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${body}<w:sectPr>${references}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	if (rels)
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
		);
	for (const [name, data] of Object.entries(extra)) zip.file(name, data);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const paragraph = (text: string, props = '') =>
	`<w:p><w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

async function issueDocument(name: string) {
	return loadDocx(
		await readFile(new URL(`./__fixtures__/word-issues/${name}.docx`, import.meta.url)),
	);
}

describe('exportDocxPdf', () => {
	it('wraps text using the requested font metrics when it has no font file', async () => {
		const { model } = await docx(
			paragraph('WWWW WWWW', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>'),
		);
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(4180) })),
		};
		const { bytes } = await exportDocxPdf(narrow);
		expect(await pdfLines(bytes)).toEqual([['WWWW', 'WWWW']]);
	});

	it('writes each line of a paragraph in a separate text object', async () => {
		const { model } = await docx('<w:p><w:r><w:t>A</w:t><w:br/><w:t>B</w:t></w:r></w:p>');
		const fonts = [{ family: 'Calibri', data: syntheticTrueType() }];
		const { bytes } = await exportDocxPdf(model, { fonts });
		const { content } = inspect(bytes);
		const objects = content.match(/\bBT\b[^]*?\bET\b/g) ?? [];
		expect(objects).toHaveLength(2);
		expect(objects.every((object) => object.includes(' TJ'))).toBe(true);
		expect(content).toMatch(/\bET(?: 100 Tz)?\s+0 g\s+BT\b/);
	});

	it('writes spaces for a manual break and a styled paragraph mark', async () => {
		const { model } = await docx(`<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman"/>
			<w:sz w:val="32"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r>
			<w:r><w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="28"/></w:rPr><w:br/></w:r>
			<w:r><w:t>B</w:t></w:r></w:p>`);
		const { bytes } = await exportDocxPdf(model, {
			fonts: [{ family: 'Calibri', data: syntheticTrueType() }],
		});
		const { spans } = await (await openPdf(bytes)).page(0);
		expect(spans.map(({ text }) => text).join('')).toBe('A B ');
		expect(spans[1]?.fontSize).toBeCloseTo(14.04, 2);
		expect(spans.at(-1)?.fontSize).toBeCloseTo(15.96, 2);
	});

	it('positions RTL line-break and paragraph marks on the Word device grid', async () => {
		const { model } = await docx(`<w:p><w:pPr><w:bidi/><w:rPr><w:sz w:val="24"/>
			<w:szCs w:val="32"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r>
			<w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="28"/></w:rPr><w:br/></w:r>
			<w:r><w:t>B</w:t></w:r></w:p>`);
		const fonts = [{ family: 'Calibri', data: syntheticTrueType([[0xb6, 2]]) }];
		const { bytes } = await exportDocxPdf(model, { fonts });
		const { spans } = await (await openPdf(bytes)).page(0);
		const [beforeBreak, breakMark, text, end] = spans;
		expect(beforeBreak?.text).toBe('A');
		expect(breakMark?.text).toBe(' ');
		expect(breakMark?.fontSize).toBeCloseTo(14.04, 2);
		expect((beforeBreak?.x ?? 0) - (breakMark?.x ?? 0)).toBeCloseTo(9.12, 4);
		expect(text?.text).toBe('B');
		expect(end?.text).toBe(' ');
		expect(end?.fontSize).toBeCloseTo(15.96, 2);
		expect((text?.x ?? 0) - (end?.x ?? 0)).toBeCloseTo(11.28, 4);
	});

	it('fits enabled standard ligatures and preserves their text in the exported PDF', async () => {
		const text = (value: string) =>
			paragraph(
				'AB AB',
				`<w:sz w:val="24"/><w14:ligatures xmlns:w14="${WORD_2010_NS}" w14:val="${value}"/>`,
			);
		const { model } = await docx(text('standardContextual') + text('none'));
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(3320) })),
		};
		const fonts = [{ family: 'Calibri', data: syntheticLigatureTrueType() }];
		const { bytes } = await exportDocxPdf(narrow, { fonts });
		expect(await pdfLines(bytes)).toEqual([['ABAB', 'AB', 'AB']]);
		const { spans } = await (await openPdf(bytes)).page(0);
		expect(spans.map(({ text }) => text).join('')).toBe('AB AB ABAB ');
		expect(inspect(bytes).content).toMatch(/<[\da-f]{4}> <00410042>/i);
	});

	it('measures inherited proportional figures and honors direct and compatibility overrides', async () => {
		const spacing = (value: string) =>
			`<ext:numSpacing xmlns:ext="${WORD_2010_NS}" ext:val="${value}"/>`;
		const { model } = await docx(
			paragraph('11 11') +
				paragraph('11 11', spacing('default')) +
				paragraph('22 22', spacing('tabular')),
			{
				'word/styles.xml': `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:rFonts w:ascii="Figures" w:hAnsi="Figures"/><w:sz w:val="24"/>${spacing('proportional')}</w:rPr></w:style></w:styles>`,
				'word/settings.xml': `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat></w:settings>`,
			},
		);
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(3560) })),
		};
		const fonts = [{ family: 'Figures', data: syntheticFigureTrueType() }];
		const { bytes } = await exportDocxPdf(narrow, { fonts });
		expect(await pdfLines(bytes)).toEqual([['1111', '11', '11', '22', '22']]);
		// The same Unicode digit is written with two distinct glyphs and their actual widths.
		expect(inspect(bytes).raw).toMatch(/\/W \[0 \[500 600 300 700 700\]\]/);
		const disabled = await exportDocxPdf({ ...narrow, enableOpenTypeFeatures: false }, { fonts });
		expect(await pdfLines(disabled.bytes)).toEqual([['11', '11', '11', '11', '2222']]);
	});

	it.each([
		['proportional', undefined, 2.4],
		['proportional', 'tabular', 0],
		[undefined, 'proportional', 2.4],
	])(
		'draws a list number with the figures of the level, else of the paragraph (mark %s, level %s)',
		async (mark, level, narrowerPt) => {
			const spacing = (value: string | undefined) =>
				value ? `<w14:numSpacing xmlns:w14="${WORD_2010_NS}" w14:val="${value}"/>` : '';
			const { model } = await docx(
				'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>X</w:t></w:r></w:p>',
				{
					'word/styles.xml': `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:rFonts w:ascii="Figures" w:hAnsi="Figures"/><w:sz w:val="24"/>${spacing(mark)}</w:rPr></w:style></w:styles>`,
					'word/settings.xml': `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat></w:settings>`,
					'word/numbering.xml': `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="11"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/><w:suff w:val="space"/>${level ? `<w:rPr>${spacing(level)}</w:rPr>` : ''}</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
				},
				`<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/><Relationship Id="settings" Type="${R}/settings" Target="settings.xml"/><Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/>`,
			);
			const fonts = [{ family: 'Figures', data: syntheticFigureTrueType() }];
			const textX = async (bytes: Uint8Array) =>
				(await (await openPdf(bytes)).page(0)).spans.find((span) => span.text.includes('X'))!.x;
			const drawn = await textX((await exportDocxPdf(model, { fonts })).bytes);
			const tabular = await textX(
				(await exportDocxPdf({ ...model, enableOpenTypeFeatures: false }, { fonts })).bytes,
			);
			// Each proportional "1" is 0.1 em narrower than the tabular one: 2.4 pt for "11" at 12 pt.
			// Word 16 keeps a level's tabular figures over a proportional mark, and the reverse.
			expect(tabular - drawn).toBeCloseTo(narrowerPt, 1);
		},
	);

	it('applies oldstyle and lining figure substitutions when exporting the PDF', async () => {
		const figures = (text: string, form: string) =>
			paragraph(
				text,
				`<w:rFonts w:ascii="Figures" w:hAnsi="Figures"/><w:sz w:val="24"/><w14:numForm xmlns:w14="${WORD_2010_NS}" w14:val="${form}"/>`,
			);
		const { model } = await docx(figures('11 11', 'oldStyle') + figures('22 22', 'lining'));
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(3560) })),
		};
		const fonts = [{ family: 'Figures', data: syntheticFigureTrueType() }];
		const { bytes } = await exportDocxPdf(narrow, { fonts });
		expect(await pdfLines(bytes)).toEqual([['1111', '22', '22']]);
	});

	it('keeps all 30 lines of a vertically merged cell in the PDF across a split row', async () => {
		const line = (text: string) =>
			paragraph(text, '<w:sz w:val="24"/>').replace(
				'<w:p>',
				'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>',
			);
		const cell = (content: string, merge = '') =>
			`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
		const merged = Array.from({ length: 30 }, (_, i) => `Merged line ${i + 1}`);
		const rows = Array.from({ length: 8 }, (_, row) => {
			const beside = Array.from({ length: 4 }, (_, i) => line(`Row ${row + 1} line ${i + 1}`)).join(
				'',
			);
			return `<w:tr>${cell(beside)}${
				row === 0
					? cell(merged.map(line).join(''), '<w:vMerge w:val="restart"/>')
					: cell('<w:p/>', '<w:vMerge/>')
			}</w:tr>`;
		}).join('');
		const { model } = await docx(
			line('Before table').repeat(32) +
				`<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>` +
				line('After table'),
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const pages = await pdfLines(bytes);
		expect(pages).toHaveLength(2);
		expect(pages[0]?.at(-1)).toMatch(/Row4line[1-3]Mergedline\d+/);
		expect(pages[1]?.[0]).toMatch(/Row4line[2-4]Mergedline\d+/);
		expect(pages.flat().flatMap((line) => line.match(/Mergedline\d+/g) ?? [])).toEqual(
			merged.map((line) => line.replaceAll(' ', '')),
		);
		const pdf = await openPdf(bytes);
		for (const page of [0, 1]) {
			const { spans } = await pdf.page(page);
			expect(
				spans.filter((span) => span.text.includes('Merged')).every((span) => span.y <= 720),
			).toBe(true);
		}
	});

	it('keeps the caption searchable beside the bitmap in a 2.8 MB EMF', async () => {
		const { model, media } = await docx(
			`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5400000" cy="3780000"/><wp:docPr id="1" name="Scan"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rScan"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
			{ 'word/media/scan.emf': bitmapEmf(1000, 700, 'Quarterly report') },
			`<Relationship Id="rScan" Type="${R}/image" Target="media/scan.emf"/>`,
		);
		const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
		expect(report.omitted).toEqual([]);
		const { images, spans } = await (await openPdf(bytes)).page(0, { images: true });
		expect(spans.map(({ text }) => text).join('')).toContain('Quarterly report');
		expect(images).toHaveLength(1);
		expect(images[0]).toMatchObject({ pixelWidth: 1000, pixelHeight: 700 });
		expect(Math.abs(images[0]!.width - 5400000 / 12700)).toBeLessThan(1);
		expect(Math.abs(images[0]!.height - 3780000 / 12700)).toBeLessThan(1);
	});

	it('writes the measured Word PDF width for a glyph just under a half unit', async () => {
		const data = syntheticTrueType();
		const font = parseTrueType(data)!;
		const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
		view.setUint16(font.tables.get('head')!.offset + 18, 2048);
		view.setUint16(font.tables.get('hmtx')!.offset + 4, 470);
		const { model } = await docx(paragraph('A'));
		const { bytes } = await exportDocxPdf(model, { fonts: [{ family: 'Calibri', data }] });
		// Word stores 470 / 2048 em as 230 thousandths in the PDF font.
		expect(inspect(bytes).raw).toContain('/W [0 [244 230 146]]');
	});

	it('starts a run on the device advance when text changes baseline', async () => {
		const { model } = await docx(`<w:p>
			<w:r><w:rPr><w:position w:val="-1"/><w:sz w:val="22"/></w:rPr><w:t>AB</w:t></w:r>
			<w:r><w:rPr><w:position w:val="-2"/><w:sz w:val="22"/></w:rPr><w:t>AB</w:t></w:r>
		</w:p>`);
		const fonts = [{ family: 'Calibri', data: syntheticTrueType() }];
		const { bytes } = await exportDocxPdf(model, { fonts });
		const { content } = inspect(bytes);
		const starts = [...content.matchAll(/\b1 0 0 -1 ([\d.]+) [\d.]+ Tm/g)];
		expect(starts).toHaveLength(3);
		// The first two glyphs advance 55 and 64 device units at 1/600 inch each.
		expect((Number(starts[1]?.[1]) - Number(starts[0]?.[1])) * 0.75).toBeCloseTo(14.28, 5);
	});

	it('keeps the device advances through preserved spaces on both sides of a run boundary', async () => {
		const { model } = await docx(`<w:p>
			<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">AB </w:t></w:r>
			<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve"> AB</w:t></w:r>
		</w:p>`);
		const fonts = [{ family: 'Calibri', data: syntheticTrueType() }];
		const { bytes } = await exportDocxPdf(model, { fonts });
		const starts = [...inspect(bytes).content.matchAll(/\b1 0 0 -1 ([\d.]+) [\d.]+ Tm/g)];
		expect(starts).toHaveLength(4);
		// The 1.9 em nominal advance takes a net 0.001 em device correction across the two spaces.
		expect((Number(starts[2]?.[1]) - Number(starts[0]?.[1])) * 0.75).toBeCloseTo(20.96496, 5);
	});

	it('writes a floating rectangle’s fill and stroke at Word’s page coordinates', async () => {
		const { model } = await docx(`<w:p><w:r><w:drawing><wp:anchor relativeHeight="1">
			<wp:positionH relativeFrom="page"><wp:posOffset>1440180</wp:posOffset></wp:positionH>
			<wp:positionV relativeFrom="page"><wp:posOffset>1080135</wp:posOffset></wp:positionV>
			<wp:extent cx="3600000" cy="2520000"/><wp:wrapNone/><wp:docPr id="1" name="Box"/>
			<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
				<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
					<wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>
					<a:ln w="12700"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln></wps:spPr>
					<wps:txbx><w:txbxContent>${paragraph('Text in the rectangle')}</w:txbxContent></wps:txbx>
					<wps:bodyPr/>
				</wps:wsp>
			</a:graphicData></a:graphic>
		</wp:anchor></w:drawing></w:r></w:p>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content, text } = inspect(bytes);
		expect(content).toContain('0.267 0.447 0.769 rg\n113.4 508.55 283.45 198.4 re\nf*');
		expect(content).toContain(
			'0.184 0.322 0.561 RG\n1 w 0 J 1 j [] 0 d\n113.4 508.55 283.45 198.4 re\nS',
		);
		expect(text).toContain('Text in the rectangle');
	});

	it('paints the three bands of Word’s standard 3-D page border', async () => {
		const sides = [
			['top', 'threeDEmboss'],
			['left', 'threeDEmboss'],
			['bottom', 'threeDEngrave'],
			['right', 'threeDEngrave'],
		].map(([side, style]) => `<w:${side} w:val="${style}" w:sz="6" w:space="24" w:color="auto"/>`);
		const { model } = await docx(
			paragraph('Body'),
			{},
			'',
			`<w:pgBorders>${sides.join('')}</w:pgBorders>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { content } = inspect(bytes);
		expect(content).toContain('0.753 g\n26.16 767.28 559.8 0.72 re\nf*');
		expect(content).toContain('0.376 g\n26.16 766.56 559.8 0.72 re\nf*');
		expect(content).toContain('0 g\n26.16 765.84 559.8 0.72 re\nf*');
	});

	it.each([
		{ format: 'decimal', label: '%1.', family: 'Arial', text: 'Heading', extracted: '1. Heading' },
		{ format: 'decimal', label: '%1.', family: 'Arial', text: 'člen', extracted: '1. ?len' },
		{ format: 'bullet', label: 'o', family: 'Courier New', text: 'Item', extracted: 'o Item' },
		{ format: 'bullet', label: '&#xF0B7;', family: 'Symbol', text: 'Item', extracted: '• Item' },
	])('writes a real space after a $format list label before $text', async (item) => {
		const { model } = await docx(
			`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${item.text}</w:t></w:r></w:p>`,
			{
				'word/numbering.xml': `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">
				<w:start w:val="1"/><w:numFmt w:val="${item.format}"/><w:lvlText w:val="${item.label}"/><w:suff w:val="tab"/>
				<w:rPr><w:rFonts w:ascii="${item.family}" w:hAnsi="${item.family}"/></w:rPr></w:lvl></w:abstractNum>
				<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
			},
			`<Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/>`,
		);
		const fonts =
			item.family === 'Symbol'
				? [{ family: 'Symbol', data: syntheticTrueType([[0xf0b7, 1]], 0) }]
				: [];
		const { bytes } = await exportDocxPdf(model, { measurer, fonts });
		const page = await (await openPdf(bytes)).page(0);
		expect(
			page.spans
				.map((span) => span.text)
				.join('')
				.trimEnd(),
		).toBe(item.extracted);
	});

	it.each([
		[899794, 179999, '70.8 721.2 m\n84.95 721.2 l'],
		[899795, 180000, '70.85 721.15 m\n85 721.15 l'],
	])(
		'writes the page position and extent of a floating line on Word’s twip grid',
		async (off, cx, path) => {
			const { model } = await docx(`<w:p><w:r><w:drawing><wp:anchor relativeHeight="1">
			<wp:positionH relativeFrom="page"><wp:posOffset>${off}</wp:posOffset></wp:positionH>
			<wp:positionV relativeFrom="page"><wp:posOffset>${off}</wp:posOffset></wp:positionV>
			<wp:extent cx="${cx}" cy="0"/><wp:wrapNone/><wp:docPr id="1" name="Line"/>
			<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
				<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
					<wps:spPr><a:prstGeom prst="line"/><a:ln w="6350"><a:solidFill><a:srgbClr val="E7E6E6"/></a:solidFill></a:ln></wps:spPr>
				</wps:wsp>
			</a:graphicData></a:graphic>
		</wp:anchor></w:drawing></w:r></w:p>`);
			const { bytes } = await exportDocxPdf(model, { measurer });
			const { raw, content } = inspect(bytes);
			expect(raw).toContain('/Group << /Type /Group /S /Transparency /CS /DeviceRGB >>');
			expect(content).toContain(`0.906 0.902 0.902 RG\n0.5 w 0 J 0 j [] 0 d\n${path}\nS`);
		},
	);

	it('uses one glyph for a ligature and maps it back to the original letters', async () => {
		const base = parseTrueType(
			syntheticTrueType([
				[0x66, 1],
				[0x69, 2],
			]),
		)!;
		const tables = Array.from(base.tables, ([tag, table]): [string, Uint8Array] => [
			tag,
			base.data.subarray(table.offset, table.offset + table.length),
		]);
		// Default Latin liga lookup: f + i selects glyph 1, also used by f alone.
		const words = [
			1, 0, 10, 30, 44, 1, 0x6c61, 0x746e, 8, 4, 0, 0, 0xffff, 1, 0, 1, 0x6c69, 0x6761, 8, 0, 1, 0,
			1, 4, 4, 0, 1, 8, 1, 8, 1, 14, 1, 1, 1, 1, 4, 1, 2, 2,
		];
		const gsub = Uint8Array.from(words.flatMap((value) => [value >> 8, value & 255]));
		const family = 'Fixture Ligatures';
		const fonts = [{ family, data: writeSfnt([...tables, ['GSUB', gsub]]) }];
		const { model } = await docx(
			paragraph(
				'f fi',
				'<w:rFonts w:ascii="Fixture Ligatures"/>' +
					'<w14:ligatures xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:val="standard"/>',
			),
		);
		model.compatibilityMode = 14;
		model.enableOpenTypeFeatures = true;
		const { bytes } = await exportDocxPdf(model, { fonts });
		expect(inspect(bytes).content).toMatch(/<\w{4}> <00660069>/);
		const text = async (input: Uint8Array) =>
			(await (await openPdf(input)).page(0)).spans.map((span) => span.text).join('');
		expect(await text(bytes)).toBe('f fi ');
		model.enableOpenTypeFeatures = false;
		const disabled = await exportDocxPdf(model, { fonts });
		expect(inspect(disabled.bytes).content).not.toContain('<00660069>');
		expect(await text(disabled.bytes)).toBe('f fi ');
		expect((await loadDocx(await saveDocx(model))).model.enableOpenTypeFeatures).toBe(false);
	});

	it('paints permission brackets as three rectangles per edge until protection is enforced', async () => {
		const { model } = await docx(
			'<w:p><w:permStart w:id="1" w:edGrp="everyone"/></w:p>' +
				paragraph('Editable') +
				'<w:permEnd w:id="1"/>' +
				paragraph('Outside'),
		);
		const exportContent = async () => inspect((await exportDocxPdf(model, { measurer })).bytes);
		const visible = await exportContent();
		expect(visible.pages).toBe(1);
		expect(visible.content.match(/0\.498 g\n(?:[\d. ]+ re\nf\*\n){3}/g)).toHaveLength(2);
		expect(visible.text).toContain('Editable');
		expect(visible.text).toContain('Outside');
		model.protection = { edit: 'readOnly', enforced: true };
		const enforced = await exportContent();
		expect(enforced.content).not.toContain('0.498 g');
		expect(enforced.text).toBe(visible.text);
	});

	it('uses the Word compatibility mode to round Aptos PDF advances', async () => {
		const data = syntheticTrueType([
			[99, 1],
			[101, 2],
			[108, 3],
		]);
		const font = parseTrueType(data)!;
		const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
		view.setUint16(font.tables.get('head')!.offset + 18, 2048);
		const widths = font.tables.get('hmtx')!.offset;
		[1075, 1079, 533].forEach((width, index) => view.setUint16(widths + 4 * (index + 1), width));
		const { model } = await docx(
			paragraph('cell', '<w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/><w:sz w:val="24"/>'),
		);
		const { bytes } = await exportDocxPdf(model, { fonts: [{ family: 'Aptos', data }] });
		// Word advances the 52.4902-row 'c' to row 53, written as a -4 text adjustment.
		expect(inspect(bytes).content).toMatch(/\[<[\da-f]{4}> -4 <[\da-f]{12}>\] TJ/);
		model.compatibilityMode = 15;
		const modern = await exportDocxPdf(model, { fonts: [{ family: 'Aptos', data }] });
		expect(inspect(modern.bytes).content).toMatch(/\[<[\da-f]{4}> 5 <[\da-f]{12}>\] TJ/);
	});

	it('uses legacy fractional-row rounding for Calibri at 13.5 pt', async () => {
		const data = await readFile(
			new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
		);
		const { model } = await docx(
			paragraph(
				'fz',
				'<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="27"/><w:kern w:val="3276"/>',
			),
		);
		const fonts = [{ family: 'Calibri', data }];
		model.compatibilityMode = 14;
		const legacy = await exportDocxPdf(model, { fonts });
		// The native controls put the next glyph 35 device columns away in mode 14, and 34 in mode 15.
		expect(inspect(legacy.bytes).content).toContain('0.0856 Tc');
		model.compatibilityMode = 15;
		const modern = await exportDocxPdf(model, { fonts });
		expect(inspect(modern.bytes).content).toContain('-0.0744 Tc');
	});

	it('wraps text using the requested font metrics when it has no font file', async () => {
		const { model } = await docx(
			paragraph('WWWW WWWW', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>'),
		);
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(4180) })),
		};
		const { bytes } = await exportDocxPdf(narrow);
		expect(await pdfLines(bytes)).toEqual([['WWWW', 'WWWW']]);
	});

	it('wraps GPOS-only fonts with the kerning rules of the document compatibility mode', async () => {
		const { model } = await docx(
			paragraph('To To', '<w:rFonts w:ascii="Carlito"/><w:kern w:val="16"/><w:sz w:val="22"/>'),
		);
		// The column is 24 pt wide. The two words fit when OpenType kerning applies.
		const narrow = {
			...model,
			sections: model.sections!.map((section) => ({ ...section, pageWidthTwips: twips(3360) })),
		};
		const fonts = referenceFonts();
		const legacy = await exportDocxPdf({ ...narrow, compatibilityMode: 14 }, { fonts });
		const modern = await exportDocxPdf({ ...narrow, compatibilityMode: 15 }, { fonts });
		expect(await pdfLines(legacy.bytes)).toEqual([['To', 'To']]);
		expect(await pdfLines(modern.bytes)).toEqual([['ToTo']]);
	});

	it('prints current PAGEREF labels and keeps locked results', async () => {
		const field = (label: string, switches: string, lock = '') =>
			`<w:p><w:r><w:t xml:space="preserve">${label} </w:t></w:r>
			<w:r><w:fldChar w:fldCharType="begin" ${lock}/></w:r>
			<w:r><w:instrText>PAGEREF "target" ${switches}</w:instrText></w:r>
			<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r>
			<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
		const { model } = await docx(
			field('Page', '\\h \\* MERGEFORMAT') +
				field('Locked page', '', 'w:fldLock="true"') +
				field('Relative page', '\\p') +
				'<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="0" w:name="Target"/><w:r><w:t>Heading</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>',
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const { texts, pages } = inspect(bytes);
		expect(pages).toBe(2);
		expect(texts[0]).toContain('Page 2');
		expect(texts[0]).toContain('Locked page 9');
		expect(texts[0]).toContain('Relative page on page 2');
		expect(texts[1]).toContain('Heading');
		expect(expectParagraph(model.blocks[0]).runs.some(({ text }) => text === '9')).toBe(true);
	});

	it('draws flat 3-D runs and numbering markers as images like Word', async () => {
		const scene = `<w14:scene3d xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:camera w14:prst="orthographicFront"/><w14:lightRig w14:rig="threePt" w14:dir="t"/></w14:scene3d>`;
		const font = '<w:rFonts w:ascii="Liberation Serif"/><w:sz w:val="22"/>';
		const { model } = await docx(
			paragraph('Scene', font + scene) +
				`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr>${font}</w:rPr><w:t>Heading</w:t></w:r></w:p>`,
			{
				'word/numbering.xml': `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1">
					<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>
						<w:rPr>${font}${scene}</w:rPr></w:lvl></w:abstractNum>
					<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
			},
			`<Relationship Id="num" Type="${R}/numbering" Target="numbering.xml"/>`,
		);
		for (const doc of [model, (await loadDocx(await saveDocx(model))).model]) {
			const { bytes } = await exportDocxPdf(doc, { fonts: referenceFonts() });
			const page = await (await openPdf(bytes)).page(0, { images: true });
			expect(page.images).toHaveLength(2);
			expect(page.spans.map(({ text }) => text.trim()).filter(Boolean)).toEqual(['Heading']);
		}
	});

	it('writes each line of a multiline cell in a separate PDF text object', async () => {
		const run = paragraph(
			'First Second',
			'<w:rFonts w:ascii="Liberation Serif"/><w:sz w:val="22"/>',
		);
		const { model } = await docx(`<w:tbl>
			<w:tblPr><w:tblLayout w:type="fixed"/><w:tblW w:w="900" w:type="dxa"/></w:tblPr>
			<w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>
			<w:tr><w:tc>${run}</w:tc></w:tr>
		</w:tbl>`);
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const { content } = inspect(bytes);
		expect(content.match(/\bBT\b[^]*?\bET\b/gu)).toHaveLength(2);
		const { spans } = await (await openPdf(bytes)).page(0);
		expect(spans.map((span) => span.text.trim()).filter(Boolean)).toEqual(['First', 'Second']);
	});

	it('prints a nested EQ fraction and radical across save while retaining the field code', async () => {
		const { model } = await docx(
			'<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
				'<w:r><w:rPr><w:sz w:val="24"/><w:color w:val="FF0000"/></w:rPr><w:instrText> EQ \\f(</w:instrText></w:r>' +
				'<w:r><w:instrText>7,\\r(9)) </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
				'<w:r><w:t>After</w:t></w:r></w:p>',
		);
		const reopened = await loadDocx(await saveDocx(model));
		for (const doc of [model, reopened.model]) {
			const runs = expectParagraph(doc.blocks[0]).runs;
			expect(runs.map((run) => run.fieldCode).join('')).toBe(' EQ \\f(7,\\r(9)) ');
			expect(runs.some((run) => run.equation)).toBe(false);
			const { bytes, report } = await exportDocxPdf(doc, { measurer });
			expect(report.omitted).toEqual([]);
			const { spans } = await (await openPdf(bytes)).page(0);
			expect(spans.map(({ text }) => text).join('')).toContain('Before79After');
			const numerator = spans.find((span) => span.text === '7')!;
			const radicand = spans.find((span) => span.text === '9')!;
			expect(numerator.y).toBeLessThan(radicand.y);
			expect(numerator.color.toLowerCase()).toBe('#ff0000');
			expect(inspect(bytes).content).toMatch(/1 0 0 RG/u);
		}
	});

	it('exports formatted EQ overstrikes as selectable text at their authored baselines', async () => {
		const { model } = await docx(
			'<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
				'<w:r><w:instrText> EQ \\o(\\s\\up 12(</w:instrText></w:r>' +
				'<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:instrText>Top\\</w:instrText></w:r>' +
				'<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:instrText>,</w:instrText></w:r>' +
				'<w:r><w:instrText>),\\s\\do 4(</w:instrText></w:r>' +
				'<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:instrText>Bottom</w:instrText></w:r>' +
				'<w:r><w:instrText>))</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
				'<w:r><w:t>After</w:t></w:r></w:p>',
		);
		const reopened = await loadDocx(await saveDocx(model));
		for (const doc of [model, reopened.model]) {
			const { bytes } = await exportDocxPdf(doc, { measurer });
			const { spans } = await (await openPdf(bytes)).page(0);
			expect(spans.map(({ text }) => text).join('')).toContain('BeforeTop,BottomAfter');
			const before = spans.find((span) => span.text === 'Before')!;
			const top = spans.find((span) => span.text.startsWith('Top'))!;
			const bottom = spans.find((span) => span.text === 'Bottom')!;
			const after = spans.find((span) => span.text === 'After')!;
			expect(top.fontSize).toBeCloseTo(12);
			expect(before.y - top.y).toBeCloseTo(12, 0);
			expect(bottom.y - before.y).toBeCloseTo(4, 0);
			expect(bottom.x).toBeLessThan(top.x);
			expect(after.x).toBeGreaterThan(bottom.x + bottom.width - 0.5);
			expect(after.y).toBeCloseTo(before.y);
		}
	});

	it('clears inherited colour for directly automatic text and list marks across save (#489)', async () => {
		const { model } = await issueDocument('auto-color-over-style');
		for (const document of [model, (await loadDocx(await saveDocx(model))).model]) {
			const { bytes } = await exportDocxPdf(document, { measurer });
			const page = await (await openPdf(bytes)).page(0);
			const text = page.spans.filter((span) => span.text.trim() === 'Lorem');
			expect(text.map((span) => span.color.toLowerCase())).toEqual([
				'#4f81bd',
				'#000000',
				'#000000',
				'#000000',
			]);
			expect(page.spans.filter((span) => span.color.toLowerCase() === '#4f81bd')).toHaveLength(8);
		}
	});

	it('paints a PNG above 16 million pixels in its original layout box (#490)', async () => {
		const { model, media } = await issueDocument('picture-4001x4000');
		const { bytes, report } = await exportDocxPdf(model, { measurer, ...(media && { media }) });
		const { raw, content } = inspect(bytes);
		expect(raw).toContain('/Subtype /Image /Width 499 /Height 224');
		expect(content).toMatch(/[\d.]+ [\d.]+ 240 107\.821522 re\nW n/);
		// Word's image matrix fits 179.96 by 80.85 points inside the authored layout box.
		expect(content).toMatch(/239\.946667 0 0 -107\.8 [\d.]+ [\d.]+ cm\n\/Im0 Do/);
		expect(report.omitted).toEqual([]);
		expect(report.notes).toContain('Large PNG pictures were downsampled for PDF export.');
	});

	it('paints the EMF+ dual picture as a vector at its Word extent (#491)', async () => {
		const { model, media } = await issueDocument('picture-emf');
		const { bytes, report } = await exportDocxPdf(model, { measurer, ...(media && { media }) });
		const { raw, content } = inspect(bytes);
		expect(raw).not.toContain('/Subtype /Image');
		expect(content).toContain('0.27451 0.509804 0.705882 rg');
		expect(content).toContain('400 300 l');
		expect(report.omitted).toEqual([]);
	});

	it('keeps the vectors, text and embedded bitmap of an EMF+ dual picture (#491)', async () => {
		const { model } = await issueDocument('picture-emf');
		const emf = await readFile(
			new URL('./__fixtures__/word-issues/emf-plus-dual-table.emf', import.meta.url),
		);
		const media = new Map([['word/media/image1.emf', emf]]);
		const { bytes, report } = await exportDocxPdf(model, { measurer, media });
		const { raw, content, text } = inspect(bytes);
		expect(text).toContain('Units sold');
		expect(text).toContain('128');
		expect(content).toContain('0.27451 0.509804 0.705882 rg');
		expect(raw).toContain('/Subtype /Image /Width 10 /Height 10');
		expect(report.omitted).toEqual([]);
	});

	it('paints the cached EMF preview of a linked OLE object (#491)', async () => {
		const { media } = await issueDocument('picture-emf');
		const preview = media?.get('word/media/image1.emf');
		if (!preview) throw new Error('The reporter fixture has no EMF preview');
		const linked = await docx(
			`<w:p>
				<w:r><w:fldChar w:fldCharType="begin"/></w:r>
				<w:r><w:instrText> LINK Excel.Sheet.12 "missing.xlsx" "Sheet1!R1C1" </w:instrText></w:r>
				<w:r><w:fldChar w:fldCharType="separate"/></w:r>
				<w:r><w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
					<v:shape id="preview" style="width:180pt;height:135pt"><v:imagedata r:id="previewImage"/></v:shape>
					<o:OLEObject Type="Link" ProgID="Excel.Sheet.12" ShapeID="preview" r:id="linkedWorkbook"/>
				</w:object></w:r>
				<w:r><w:fldChar w:fldCharType="end"/></w:r>
			</w:p>`,
			{
				'[Content_Types].xml':
					'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="emf" ContentType="image/x-emf"/></Types>',
				'word/media/image1.emf': preview,
			},
			`<Relationship Id="previewImage" Type="${R}/image" Target="media/image1.emf"/>
			 <Relationship Id="linkedWorkbook" Type="${R}/oleObject" TargetMode="External" Target="file:///missing/source.xlsx"/>`,
		);
		expectParagraph(linked.model.blocks[0]).runs.push({ text: 'After the linked picture' });
		const saved = await linked.save();
		const relationships = (await JSZip.loadAsync(saved)).file('word/_rels/document.xml.rels');
		expect(await relationships?.async('string')).toContain('file:///missing/source.xlsx');
		for (const { model, media } of [linked, await loadDocx(saved)]) {
			const { bytes, report } = await exportDocxPdf(model, { measurer, ...(media && { media }) });
			const { raw, content } = inspect(bytes);
			expect(raw).not.toContain('/Subtype /Image');
			expect(content).toMatch(/240 180 re\nW n/);
			expect(content).toContain('0.27451 0.509804 0.705882 rg');
			expect(report.omitted).toEqual([]);
		}
	});

	it('draws the cached WMF preview of an embedded OLE object as vectors', async () => {
		// Placeable WMF with a single black diagonal.
		const wmf = Buffer.from(
			'183GmgAAAAAAABQAFABgAAAAAABxVwEACQAAAxYAAAABAAUAAAAAAAUAAAAUAgIAAgAFAAAAEwISABIAAwAAAAAA',
			'base64',
		);
		const { model, media } = await docx(
			`<w:p><w:r><w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
				<v:shape style="width:15pt;height:15pt"><v:imagedata r:id="preview"/></v:shape>
				<o:OLEObject Type="Embed" ProgID="Equation.3" r:id="equation"/>
			</w:object></w:r></w:p>`,
			{
				'[Content_Types].xml':
					'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="wmf" ContentType="image/x-wmf"/></Types>',
				'word/media/preview.wmf': wmf,
			},
			`<Relationship Id="preview" Type="${R}/image" Target="media/preview.wmf"/>`,
		);
		const { bytes, report } = await exportDocxPdf(model, { measurer, ...(media && { media }) });
		const { content } = inspect(bytes);
		expect(content).toContain('2.5 2.5 m\n18.5 18.5 l\nS');
		expect(report.omitted).toEqual([]);
	});

	it('paints the six block, row and cell tags in the Word tag colours', async () => {
		const file = join(
			import.meta.dirname,
			'../layout/fixtures/word-layout-reports/block-content-control-tags.docx',
		);
		const { model } = await loadDocx(new Uint8Array(await readFile(file)));
		const { bytes } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		expect(pdf.text).toContain('BlockLorem ipsum');
		expect(pdf.text).toContain('RowsCellsConsectetur');
		expect(pdf.text).toMatch(/amet\s*Block/);
		expect(pdf.text).toMatch(/adipiscing\s*Cells/);
		expect(pdf.text).toMatch(/eiusmod\s*Rows/);
		expect(pdf.content.match(/0\.988235 g/g)).toHaveLength(6);
		expect(pdf.content.match(/0\.627451 0\.745098 0\.843137 RG/g)).toHaveLength(6);
	});

	it('writes real text with no images for a text-only document', async () => {
		const { model } = await docx(paragraph('Hello PDF') + paragraph('Second (line)', '<w:b/>'));
		const { bytes, blob, report } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		expect(pdf.raw.startsWith('%PDF-1.4')).toBe(true);
		expect(blob.type).toBe('application/pdf');
		expect(pdf.pages).toBe(1);
		expect(pdf.raw).toContain('/MediaBox [0 0 612 792]');
		expect(pdf.raw).not.toContain('/Subtype /Image');
		expect(pdf.text).toBe('Hello PDF Second (line) ');
		expect(pdf.raw).toContain('/BaseFont /Helvetica-Bold');
		expect(report.pages).toBe(1);
		expect(report.substitutedFonts).toContainEqual({
			family: 'Calibri',
			standardFont: 'Helvetica',
		});
	});

	it('embeds a supplied font as a subset with a ToUnicode map', async () => {
		const { model } = await docx(paragraph('AB BA', '<w:rFonts w:ascii="Synth" w:hAnsi="Synth"/>'));
		const { bytes, report } = await exportDocxPdf(model, {
			measurer,
			fonts: [{ family: 'Synth', data: syntheticTrueType() }],
		});
		const pdf = inspect(bytes);
		expect(pdf.raw).toContain('/Subtype /Type0');
		expect(pdf.raw).toContain('/FontFile2');
		expect(pdf.raw).toContain('/ToUnicode');
		// AB  then BA: the glyphs get CIDs in first use, the space stretched by kerning. Drawn at
		// 9.96 pt (Word's 1/600 inch size for 10 pt), each glyph is moved back onto its 10 pt
		// advance with a whole TJ offset.
		expect(pdf.content).toContain('/E0 13.28 Tf');
		expect(pdf.content).toMatch(/\[<0001> -\d+ <0002> -\d+ <0003> -?[\d.]+\] TJ/);
		expect(pdf.content).toMatch(/\[<0002> -\d+ <0001> -\d+\] TJ/);
		expect(report.embeddedFonts).toEqual(['Synth']);
		expect(report.substitutedFonts).toEqual([]);
	});

	it('draws table borders and header and footer tables as vector paths (t10)', async () => {
		const file = join(
			import.meta.dirname,
			'../layout/fixtures/table-reports/t10-tableau-entete-pied.docx',
		);
		const { model } = await loadDocx(new Uint8Array(await readFile(file)));
		const { bytes } = await exportDocxPdf(model, { measurer });
		const pdf = inspect(bytes);
		expect(pdf.raw).not.toContain('/Subtype /Image');
		for (const text of ['Corps de la lettre.', 'Cabinet Exemple', 'Toque P 000', 'Contrat'])
			expect(pdf.text).toContain(text);
		// Header text is WinAnsi-encoded: "référence" keeps its accented letters as real text.
		expect(pdf.text).toContain('Notre r\xe9f\xe9rence : DOS-2026-001');
		// Three tables of 4, 4 and 6 cells: each cell draws at least its top and left border.
		expect((pdf.content.match(/ re\nf/g) ?? []).length).toBeGreaterThanOrEqual(28);
	});

	it('fills page fields per page and honours the page range', async () => {
		const breakRun = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
		const footer = `<w:ftr xmlns:w="${W}"><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>`;
		const body = `${paragraph('One')}${breakRun}${paragraph('Two')}${breakRun}${paragraph('Three')}`;
		const { model } = await docx(
			body,
			{ 'word/footer1.xml': footer },
			`<Relationship Id="rF" Type="${R}/footer" Target="footer1.xml"/>`,
			'<w:footerReference w:type="default" r:id="rF"/>',
		);
		const all = inspect((await exportDocxPdf(model, { measurer })).bytes);
		expect(all.pages).toBe(3);
		const some = await exportDocxPdf(model, { measurer, pages: { from: 2, to: 3 } });
		const pdf = inspect(some.bytes);
		expect(pdf.pages).toBe(2);
		expect(some.report.pages).toBe(2);
		expect(pdf.texts).toEqual(['Two Page 2 ', 'Three Page 3 ']);
		await expect(exportDocxPdf(model, { measurer, pages: { from: 9, to: 9 } })).rejects.toThrow(
			RangeError,
		);
	});

	it('preserves PNG alpha and enables interpolation for JPEG pictures', async () => {
		const png = rgbaPng(3, 2);
		const jpeg = new Uint8Array([
			0xff, 0xd8, 0xff, 0xc0, 0, 11, 8, 0, 2, 0, 3, 1, 1, 0x11, 0, 0xff, 0xda, 0, 8, 1, 1, 0, 0,
			0x3f, 0, 0x12, 0xff, 0xd9,
		]);
		const drawing = (rel: string, id: number) =>
			`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="635000"/><wp:docPr id="${id}" name="P${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="${rel}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
		const loaded = await docx(
			drawing('rP', 1) + drawing('rJ', 2),
			{ 'word/media/a.png': png, 'word/media/b.jpeg': jpeg },
			`<Relationship Id="rP" Type="${R}/image" Target="media/a.png"/><Relationship Id="rJ" Type="${R}/image" Target="media/b.jpeg"/>`,
		);
		const { bytes, report } = await exportDocxPdf(loaded.model, { measurer, media: loaded.media! });
		const pdf = inspect(bytes);
		expect(pdf.raw).toMatch(
			/\/Subtype \/Image \/Width 3 \/Height 2 \/ColorSpace \/DeviceRGB[^>]*\/SMask/,
		);
		expect(pdf.raw).toMatch(
			/\/Width 3 \/Height 2 \/ColorSpace \/DeviceGray \/BitsPerComponent 8 \/Filter \/DCTDecode \/Interpolate true/,
		);
		expect(pdf.raw.match(/\/Interpolate true/g)).toHaveLength(1);
		expect(pdf.content.match(/\/Im\d Do/g)).toHaveLength(2);
		expect(report.omitted).toEqual([]);
	});

	it('reports a picture it cannot read instead of dropping it silently', async () => {
		const loaded = await docx(
			`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="635000"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rX"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
			{ 'word/media/x.gif': new Uint8Array([71, 73, 70, 56, 57, 97, 1, 0, 1, 0, 0, 0, 0]) },
			`<Relationship Id="rX" Type="${R}/image" Target="media/x.gif"/>`,
		);
		const { report } = await exportDocxPdf(loaded.model, { measurer, media: loaded.media! });
		expect(report.omitted).toEqual([expect.objectContaining({ kind: 'picture', pages: [1] })]);
	});

	it('writes the document properties as Unicode text', async () => {
		const { model } = await docx(paragraph('x'));
		model.properties = { title: 'Résumé', creator: 'Ada' };
		const pdf = inspect((await exportDocxPdf(model, { measurer, language: 'fr-FR' })).bytes);
		expect(pdf.raw).toContain('/Title <FEFF005200E900730075006D00E9>');
		expect(pdf.raw).toContain('/Author (Ada)');
		expect(pdf.raw).toContain('/Lang (fr-FR)');
		const bare = inspect(
			(await exportDocxPdf(model, { measurer, documentProperties: false })).bytes,
		);
		expect(bare.raw).not.toContain('/Title');
	});

	it('stops when its signal is aborted', async () => {
		const { model } = await docx(paragraph('x'));
		const controller = new AbortController();
		controller.abort();
		await expect(exportDocxPdf(model, { measurer, signal: controller.signal })).rejects.toThrow();
	});
});

/** A small RGBA PNG with one translucent pixel. */
function rgbaPng(width: number, height: number): Uint8Array {
	const crcTable = Array.from({ length: 256 }, (_, n) => {
		let c = n;
		for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		return c >>> 0;
	});
	const crc = (bytes: Uint8Array) => {
		let c = 0xffffffff;
		for (const b of bytes) c = crcTable[(c ^ b) & 255]! ^ (c >>> 8);
		return (c ^ 0xffffffff) >>> 0;
	};
	const chunk = (type: string, data: Uint8Array) => {
		const out = new Uint8Array(12 + data.length);
		const view = new DataView(out.buffer);
		view.setUint32(0, data.length);
		out.set(
			[...type].map((c) => c.charCodeAt(0)),
			4,
		);
		out.set(data, 8);
		view.setUint32(8 + data.length, crc(out.subarray(4, 8 + data.length)));
		return out;
	};
	const header = new Uint8Array(13);
	new DataView(header.buffer).setUint32(0, width);
	new DataView(header.buffer).setUint32(4, height);
	header.set([8, 6, 0, 0, 0], 8);
	const rows: number[] = [];
	for (let y = 0; y < height; y++) {
		rows.push(0);
		for (let x = 0; x < width; x++) rows.push(200, 10, 10, x === 0 && y === 0 ? 128 : 255);
	}
	const parts = [
		new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]),
		chunk('IHDR', header),
		chunk('IDAT', new Uint8Array(deflateSync(new Uint8Array(rows)))),
		chunk('IEND', new Uint8Array()),
	];
	return Uint8Array.from(parts.flatMap((part) => [...part]));
}
