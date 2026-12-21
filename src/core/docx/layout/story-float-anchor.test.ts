// A header or footer float anchored in a paragraph is placed from where that paragraph is laid, not
// from the top of the story: a paragraph after a table from its own top, a cell paragraph from its
// cell's content box and its own top in the cell, vertical alignment included. A float measured from
// the paragraph's top starts before its space before, never above the end of the block before it: a
// rectangle at paragraph offset 0 in a paragraph with 12 or 24 pt before, after a paragraph with and
// without space after, in a header and in the body. A story is laid out per page
// (`createPageStories`), so these guard that its floats keep those places.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutFloatBox, LayoutPageBox, LayoutParagraphBox, LayoutTableBox } from './result';
import { createPageStories } from './story-flow';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const measurer: TextMeasurer = { widthOf: (text) => [...text].length * 5, lineHeightOf: () => 20 };
const EMU = 12700;
const spacing = (before: number, after: number) =>
	`<w:spacing w:before="${before * 20}" w:after="${after * 20}" w:line="240" w:lineRule="auto"/>`;
// A 36 x 7.2 pt picture at column offset 3 in, paragraph offset 0, wrapped by nothing.
const float = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${216 * EMU}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${36 * EMU}" cy="${7.2 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="2" name="F"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${36 * EMU}" cy="${7.2 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const para = (text: string, before = 0, after = 0, anchored = false, from = 'paragraph') =>
	`<w:p><w:pPr>${spacing(before, after)}</w:pPr>${anchored ? float.replace('relativeFrom="paragraph"', `relativeFrom="${from}"`) : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (content: string, align = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>${align}</w:tcPr>${content}</w:tc>`;
const grid =
	'<w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>';
const table = (rows: string) => `<w:tbl>${grid}${rows}</w:tbl>`;
const row = (left: string, right: string, props = '') => `<w:tr>${props}${left}${right}</w:tr>`;
const SECT =
	'<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2880" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';

/** A one-section document with `body`, and `header` as its default header when given. */
async function open(body: string, header?: string, sectionProps = `<w:sectPr>${SECT}</w:sectPr>`) {
	const hdr = header
		? sectionProps.replace(
				'<w:sectPr>',
				'<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/>',
			)
		: sectionProps;
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${header ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}</Types>`,
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>${header ? '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' : ''}</Relationships>`,
	);
	if (header) {
		zip.file(
			'word/_rels/header1.xml.rels',
			'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
		);
		zip.file('word/header1.xml', `<?xml version="1.0"?><w:hdr ${NS}>${header}</w:hdr>`);
	}
	zip.file('word/media/p.png', PNG);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${NS}><w:body>${body}${hdr}</w:body></w:document>`,
	);
	const { model } = await loadDocx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
	const { pages } = layoutDocumentModel(model, measurer);
	return { model, pages: pages as LayoutPageBox[] };
}

/** A header with `content` on page one: the placed story and its one float, in page coordinates. */
async function story(content: string) {
	const { model, pages } = await open(para('Body'), content);
	const placed = createPageStories(
		model,
		pages,
		measurer,
	)(0).find((each) => each.kind === 'header');
	if (!placed) throw new Error('no header story');
	const laid = placed.blocks;
	const found = placed.floats[0];
	if (!found) throw new Error('no header float');
	return { placed, laid, float: found as LayoutFloatBox };
}

/** The body laid out: the page, its paragraphs in order, and its one float. */
async function body(content: string, sectionProps?: string) {
	const { pages } = await open(content, undefined, sectionProps);
	const page = pages[0]!;
	const paragraphs = page.columns[0]!.blocks.filter(
		(block): block is LayoutParagraphBox => block.kind === 'paragraph',
	);
	return { page, paragraphs, float: page.floats![0]! };
}

describe('a header float is placed from its own paragraph', () => {
	it('places a float in a paragraph after a table at that paragraph, below the table', async () => {
		const {
			placed,
			laid,
			float: placedFloat,
		} = await story(
			`${table(row(cell(para('r0c0')), cell(para('r0c1'))))}${para('after', 0, 0, true)}`,
		);
		const tableBox = laid.find((block): block is LayoutTableBox => block.kind === 'table')!;
		const after = laid.find((block): block is LayoutParagraphBox => block.kind === 'paragraph')!;
		expect(placedFloat.yPx).toBeCloseTo(placed.y + after.yPx, 3);
		expect(placedFloat.yPx).toBeGreaterThanOrEqual(placed.y + tableBox.yPx + tableBox.heightPx);
	});

	it("places a float in a cell paragraph from its row's top and the paragraph's own top in the cell", async () => {
		const exact = '<w:trPr><w:trHeight w:val="720" w:hRule="exact"/></w:trPr>';
		const {
			placed,
			laid,
			float: placedFloat,
		} = await story(
			table(
				row(cell(para('r0c0')), cell(para('r0c1'))) +
					row(cell(para('r1c0', 0, 0, true)), cell(para('r1c1')), exact),
			),
		);
		const tableBox = laid[0] as LayoutTableBox;
		const second = tableBox.rows[1]!;
		const inCell = second.cells[0]![0]!;
		expect(placedFloat.yPx).toBeCloseTo(placed.y + tableBox.yPx + second.yPx + inCell.yPx, 3);
		// The float's column is the cell's: the first cell starts at the story's left edge.
		expect(placedFloat.xPx).toBeGreaterThanOrEqual(placed.x);
	});

	it("places a vertically centred cell's float where its text is drawn, lower than a top-aligned one", async () => {
		const exact = '<w:trPr><w:trHeight w:val="720" w:hRule="exact"/></w:trPr>';
		const centred = '<w:vAlign w:val="center"/>';
		const top = await story(table(row(cell(para('r0c0', 0, 0, true)), cell(para('r0c1')), exact)));
		const middle = await story(
			table(row(cell(para('r0c0', 0, 0, true), centred), cell(para('r0c1')), exact)),
		);
		// The row is 48 px high; its one 20 px line is centred in it, so the centred float sits 14 px lower.
		expect(middle.float.yPx - top.float.yPx).toBeCloseTo((48 - 20) / 2, 3);
	});
});

describe('a paragraph-anchored float is measured from the top before space before', () => {
	it('body: 12 pt before after a paragraph with none, at the end of the paragraph before', async () => {
		const {
			page,
			paragraphs,
			float: placedFloat,
		} = await body(`${para('first')}${para('anchored', 12, 0, true)}`);
		const [first, second] = paragraphs;
		expect(second!.yPx - (first!.yPx + first!.heightPx)).toBeCloseTo(16, 3);
		expect(placedFloat.yPx).toBeCloseTo(page.marginTopPx + first!.yPx + first!.heightPx, 3);
	});

	it('body: 24 pt before, 32 px above the text', async () => {
		const {
			page,
			paragraphs,
			float: placedFloat,
		} = await body(`${para('first')}${para('anchored', 24, 0, true)}`);
		expect(placedFloat.yPx).toBeCloseTo(page.marginTopPx + paragraphs[1]!.yPx - 32, 3);
	});

	it('body: 12 pt after then 12 pt before, from the end of the space after', async () => {
		const {
			page,
			paragraphs,
			float: placedFloat,
		} = await body(`${para('first', 0, 12)}${para('anchored', 12, 0, true)}`);
		const [first] = paragraphs;
		expect(placedFloat.yPx).toBeCloseTo(page.marginTopPx + first!.yPx + first!.heightPx + 16, 3);
	});

	it('header: 12 pt after then 12 pt before, from the end of the space after', async () => {
		const {
			placed,
			laid,
			float: placedFloat,
		} = await story(`${para('first', 0, 12)}${para('anchored', 12, 0, true)}`);
		const first = laid[0] as LayoutParagraphBox;
		expect(placedFloat.yPx).toBeCloseTo(placed.y + first.yPx + first.heightPx + 16, 3);
	});

	it('header: the first paragraph with 12 pt before, from the top of the story', async () => {
		const { placed, laid, float: placedFloat } = await story(para('anchored', 12, 0, true));
		const box = laid[0] as LayoutParagraphBox;
		expect(box.yPx).toBeCloseTo(16, 3);
		expect(placedFloat.yPx).toBeCloseTo(placed.y, 3);
	});

	it('header: a later paragraph with 12 or 24 pt before', async () => {
		for (const before of [12, 24]) {
			const {
				placed,
				laid,
				float: placedFloat,
			} = await story(`${para('first')}${para('anchored', before, 0, true)}`);
			const second = laid[1] as LayoutParagraphBox;
			expect(placedFloat.yPx).toBeCloseTo(placed.y + second.yPx - (before * 4) / 3, 3);
		}
	});

	it('a header cell paragraph with 12 pt before after one with none, from the end of the one before', async () => {
		const {
			placed,
			laid,
			float: placedFloat,
		} = await story(
			table(row(cell(`${para('first')}${para('anchored', 12, 0, true)}`), cell(para('right')))),
		);
		const tableBox = laid[0] as LayoutTableBox;
		const first = tableBox.rows[0]!.cells[0]![0]!;
		const second = tableBox.rows[0]!.cells[0]![1]!;
		expect(second.yPx - (first.yPx + first.heightPx)).toBeCloseTo(16, 3);
		const top = placed.y + tableBox.yPx + tableBox.rows[0]!.yPx;
		expect(placedFloat.yPx).toBeCloseTo(top + first.yPx + first.heightPx, 3);
	});

	it('a line-anchored float in a paragraph with space before stays on its first line', async () => {
		const content = `${para('first')}${para('anchored', 12, 0, true, 'line')}`;
		const { page, paragraphs, float: placedFloat } = await body(content);
		expect(placedFloat.yPx).toBeCloseTo(page.marginTopPx + paragraphs[1]!.yPx, 3);
		const header = await story(content);
		const second = header.laid[1] as LayoutParagraphBox;
		expect(header.float.yPx).toBeCloseTo(header.placed.y + second.yPx, 3);
	});

	it('the first paragraph of a continuous section is measured from no higher than the band top', async () => {
		// Section 1 ends with 12 pt after; section 2 starts on the same page (continuous) with 12 pt before, which the
		// layout takes into the space after before it: the float starts no higher than the end of that space after.
		const ends = `<w:sectPr><w:type w:val="nextPage"/>${SECT}</w:sectPr>`;
		const continuous = `<w:sectPr><w:type w:val="continuous"/>${SECT}</w:sectPr>`;
		const { page, float: placedFloat } = await body(
			`<w:p><w:pPr>${spacing(0, 12)}${ends}</w:pPr><w:r><w:t>end</w:t></w:r></w:p>${para('anchored', 12, 0, true)}`,
			continuous,
		);
		const anchored = page.columns
			.flatMap((column) => column.blocks)
			.filter((block): block is LayoutParagraphBox => block.kind === 'paragraph')
			.at(-1)!;
		expect(placedFloat.yPx).toBeGreaterThanOrEqual(page.marginTopPx + anchored.yPx - 16 - 1e-6);
		const end = page.columns[0]!.blocks[0]!;
		expect(placedFloat.yPx).toBeGreaterThanOrEqual(
			page.marginTopPx + end.yPx + end.heightPx + 16 - 1e-6,
		);
	});
});
