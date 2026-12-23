import { describe, expect, it } from 'vitest';
import { checkDocumentAccessibility } from './accessibility';
import { loadDocx } from './parse';
import { docx, p } from './test-support/compare-docs';

const heading = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Tides</w:t></w:r></w:p>';
const check = async (body: string, options = {}) =>
	checkDocumentAccessibility((await loadDocx(await docx(body))).model, options);
const rules = async (body: string) => (await check(body)).issues.map((issue) => issue.rule);

const shape = (docPr: string) =>
	`<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Buoy" ${docPr}</wp:docPr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const decorative =
	'><a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>';
const table = (properties: string, cell = '') =>
	`<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr>${cell}</w:tcPr>${p('Port')}</w:tc>${cell ? '' : `<w:tc>${p('Depth')}</w:tc>`}</w:tr></w:tbl>`;
const tableOf = (first: number) => table(`<w:tblLook w:val="0000" w:firstRow="${first}"/>`);
/** A chart without its part: the drawing is kept and named like any other object. */
const chart =
	'<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="2" name="Chart 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const control = (properties: string) =>
	`<w:p><w:sdt><w:sdtPr>${properties}<w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Berth</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
const run = (properties: string, text = 'Mooring') =>
	`<w:p><w:r><w:rPr>${properties}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;

describe('checkDocumentAccessibility', () => {
	it('finds nothing in an empty or a well built document', async () => {
		expect(await check('<w:p/>')).toEqual({ issues: [], truncated: false });
		expect(await rules(heading + p('Water rises twice a day.'))).toEqual([]);
	});

	it('names an object without alt text by its place in the paragraph', async () => {
		const { issues } = await check(
			`${heading}<w:p>${shape('descr="A red buoy">')}${shape('>')}${shape(decorative)}</w:p>`,
		);
		expect(issues).toHaveLength(1);
		expect(issues[0]).toMatchObject({
			rule: 'missing-alt-text',
			severity: 'error',
			location: { kind: 'drawing', index: 1 },
			subject: 'Buoy',
		});
	});

	it('reports a table without a header row and one with merged cells', async () => {
		const look = (first: number) => `<w:tblLook w:val="0000" w:firstRow="${first}"/>`;
		expect(await rules(heading + table(look(1)))).toEqual([]);
		expect(await rules(heading + table(look(0)))).toEqual(['no-header-row']);
		expect(await rules(heading + table(look(1), '<w:gridSpan w:val="2"/>'))).toEqual([
			'complex-table',
		]);
	});

	it('reports a fill-in control without a title once', async () => {
		expect(await rules(heading + control(''))).toEqual(['untitled-content-control']);
		expect(await rules(heading + control('<w:alias w:val="Berth number"/>'))).toEqual([]);
	});

	it('compares text with the highlight, shading or page behind it', async () => {
		const pale = await check(heading + run('<w:color w:val="CCCCCC"/>'));
		expect(pale.issues).toMatchObject([
			{ rule: 'low-contrast', severity: 'warning', subject: 'Mooring', location: { kind: 'text' } },
		]);
		expect(await rules(heading + run('<w:color w:val="333333"/>'))).toEqual([]);
		expect(await rules(heading + run('<w:highlight w:val="darkBlue"/>'))).toEqual(['low-contrast']);
		// Automatic text turns white on a dark shading by itself.
		expect(
			await rules(heading + run('<w:shd w:val="clear" w:color="auto" w:fill="000080"/>')),
		).toEqual([]);
		expect(await rules(heading + run('<w:color w:val="CCCCCC"/><w:vanish/>'))).toEqual([]);
	});

	it('suggests heading styles for text without any', async () => {
		expect((await check(p('Only body text.'))).issues).toEqual([
			{ rule: 'no-headings', severity: 'tip', location: { kind: 'document' } },
		]);
	});

	it('keeps a bounded number of findings per rule', async () => {
		const report = await check(heading + run('<w:color w:val="CCCCCC"/>').repeat(4), {
			maxPerRule: 2,
		});
		expect(report.issues).toHaveLength(2);
		expect(report.truncated).toBe(true);
	});

	it('reads the decorative mark of an object', async () => {
		const loaded = await loadDocx(await docx(`<w:p>${shape(decorative)}</w:p>`));
		const block = loaded.model.blocks[0]!;
		if (block.type !== 'paragraph') throw new Error('Expected a paragraph.');
		expect(block.runs[0]!.image?.decorative).toBe(true);
	});

	it('says where hard-to-read text is, past the same words before it', async () => {
		const pale = '<w:rPr><w:color w:val="CCCCCC"/></w:rPr>';
		const { issues } = await check(
			`${heading}<w:p><w:r><w:t xml:space="preserve">Mooring, </w:t></w:r><w:r>${pale}<w:t>Moo</w:t></w:r><w:r>${pale}<w:t>ring</w:t></w:r></w:p>`,
		);
		expect(issues).toMatchObject([
			{ rule: 'low-contrast', location: { offset: 9, length: 7, text: 'Mooring' } },
		]);
	});

	it('reports alt text that is a file name', async () => {
		expect(await rules(`${heading}<w:p>${shape('descr="IMG_0042.JPG">')}</w:p>`)).toEqual([
			'file-name-alt-text',
		]);
		expect(await rules(`${heading}<w:p>${shape('descr="A chart of tides">')}</w:p>`)).toEqual([]);
	});

	it('counts a table of contents as structure', async () => {
		const toc = `<w:p><w:fldSimple w:instr=" TOC \\o "><w:r><w:t>Contents</w:t></w:r></w:fldSimple></w:p>`;
		expect(await rules(toc + p('Body text.'))).toEqual([]);
	});

	it('checks headers and notes as stories of their own', async () => {
		const { model } = await loadDocx(await docx(heading + run('<w:color w:val="CCCCCC"/>')));
		const [, pale] = model.blocks;
		const table = (await loadDocx(await docx(tableOf(0)))).model.blocks[0]!;
		if (pale?.type !== 'paragraph') throw new Error('Expected a paragraph.');
		const note = { ...pale, runs: [{ text: '', noteMark: 'footnote' as const }, ...pale.runs] };
		const { issues } = await checkDocumentAccessibility({
			...model,
			blocks: [model.blocks[0]!],
			sections: [
				{ ...model.sections?.[0], headers: { default: { blocks: [table] } } },
			] as NonNullable<typeof model.sections>,
			footnotes: [{ id: '2', blocks: [note] }],
			endnotes: [{ id: '3', blocks: [note] }],
		});
		expect(issues).toMatchObject([
			{ rule: 'no-header-row', location: { story: 'header:0:default', kind: 'table' } },
			// The note's own number is no part of the text its editor shows.
			{ rule: 'low-contrast', location: { story: 'footnote:2', offset: 0, length: 7 } },
			{ rule: 'low-contrast', location: { story: 'endnote:3', offset: 0, length: 7 } },
		]);
	});

	it('names the text box that holds a finding', async () => {
		const { model } = await loadDocx(await docx(heading + run('<w:color w:val="CCCCCC"/>')));
		const [title, pale] = model.blocks;
		if (title?.type !== 'paragraph' || !pale) throw new Error('Expected paragraphs.');
		const box = (fill: string) => ({
			text: '',
			image: {
				relId: '',
				partName: '',
				contentType: '',
				widthPx: 100,
				heightPx: 50,
				textBoxText: ['Mooring'],
				textBoxContent: { blocks: [pale] },
				shape: {
					preset: 'rect',
					fill: {
						kind: 'solid' as const,
						color: { kind: 'srgb' as const, value: fill, transforms: [] },
					},
				},
			},
		});
		const boxed = (fill: string) =>
			checkDocumentAccessibility({
				...model,
				blocks: [{ ...title, runs: [...title.runs, box(fill)] }],
			} as typeof model);
		expect((await boxed('FFFFFF')).issues).toMatchObject([
			{
				rule: 'low-contrast',
				location: {
					kind: 'textBox',
					paragraphId: title.id,
					index: 0,
					inside: { kind: 'text', paragraphId: pale.id, offset: 0, length: 7 },
				},
			},
		]);
		expect((await boxed('000000')).issues).toEqual([]);
	});

	it('gives no inner place to a finding in a text box inside a text box', async () => {
		const { model } = await loadDocx(await docx(heading + run('<w:color w:val="CCCCCC"/>')));
		const [title, pale] = model.blocks;
		if (title?.type !== 'paragraph' || pale?.type !== 'paragraph')
			throw new Error('Expected paragraphs.');
		const box = (blocks: unknown) => ({
			text: '',
			image: {
				relId: '',
				partName: '',
				contentType: '',
				widthPx: 100,
				heightPx: 50,
				textBoxText: ['Mooring'],
				textBoxEditable: true,
				textBoxContent: { blocks },
			},
		});
		const outer = [{ ...title, id: 'outer', runs: [box([pale])] }];
		const { issues } = await checkDocumentAccessibility({
			...model,
			blocks: [{ ...title, runs: [...title.runs, box(outer)] }],
		} as typeof model);
		expect(issues).toMatchObject([
			{ rule: 'low-contrast', location: { kind: 'textBox', paragraphId: title.id, index: 0 } },
		]);
		expect(issues[0]!.location).not.toHaveProperty('inside');
	});

	it('writes alt text and the decorative mark of a chart and a shape', async () => {
		const loaded = await loadDocx(await docx(`<w:p>${shape('>')}${chart}</w:p>`));
		const block = loaded.model.blocks[0]!;
		if (block.type !== 'paragraph') throw new Error('Expected a paragraph.');
		const [first, second] = block.runs;
		const bytes = await loaded.save({
			...loaded.model,
			blocks: [
				{
					...block,
					runs: [
						{ ...first!, image: { ...first!.image!, decorative: true } },
						{ ...second!, image: { ...second!.image!, altText: 'Tide heights' } },
					],
				},
			],
		});
		const again = await loadDocx(bytes);
		const images = (again.model.blocks[0] as typeof block).runs.map((item) => item.image);
		expect(images[0]).toMatchObject({ drawingName: 'Buoy', decorative: true });
		expect(images[1]).toMatchObject({ altText: 'Tide heights' });
		expect(images[1]!.decorative).toBeUndefined();
	});
});
