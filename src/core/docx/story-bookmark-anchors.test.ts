import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, withoutBookmarks, withoutFrameBookmarks } from './index';
import { textBoxBookmarks } from './text-box-bookmarks';
import type { DocumentModel, Paragraph } from './model';
import { expectParagraph, expectTable } from './test-support/access';
import { paragraphAnchors, type TextAnchor } from './text-anchors';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;
const MARK = '<w:r><w:footnoteRef/></w:r>';

/** A document whose header and only footnote hold `story`; the note starts with its number. */
async function load(story: string, note = story) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p>${run('Body')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`,
	);
	zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${story}</w:hdr>`);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}"><w:footnote w:id="1"><w:p>${start(0, 'other')}${run('Other')}${end(0)}</w:p></w:footnote><w:footnote w:id="2">${note}</w:footnote></w:footnotes>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
type Loaded = Awaited<ReturnType<typeof load>>;

async function saved(loaded: Loaded, model: DocumentModel, part: string): Promise<string> {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	return zip.file(part)!.async('string');
}
const header = (model: DocumentModel) =>
	model.sections![0]!.headers!.default!.blocks as Paragraph[];
const note = (model: DocumentModel) =>
	model.footnotes!.find(({ id }) => id === '2')!.blocks as Paragraph[];
const anchors = (paragraph: Paragraph) =>
	(paragraph.bookmarkAnchors?.anchors ?? []).map(
		({ name, edge, offset, block }) => `${edge} ${name} ${offset}${block ? ' block' : ''}`,
	);
const moved = (paragraph: Paragraph, text: string, list: TextAnchor[]): Paragraph => {
	const runs = [{ text }];
	return { ...paragraph, runs, bookmarkAnchors: paragraphAnchors(runs, list) };
};

describe('bookmarks in headers, footers and notes', () => {
	const SPAN = `<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('three')}${end(3)}${run(' four')}</w:p>`;

	it('are read at their characters, also from one paragraph to another', async () => {
		const { model } = await load(SPAN, SPAN.replace('<w:p>', `<w:p>${MARK}`));
		expect(header(model).map(anchors)).toEqual([['start span 4'], ['end span 5']]);
		expect(note(model).map(anchors)).toEqual([['start span 5'], ['end span 5']]);
		expect(model.warnings.join('\n')).not.toMatch(/Bookmarks in/);
	});

	it('are saved where an edit moved them', async () => {
		const loaded = await load(SPAN);
		const [first, second] = header(loaded.model);
		// An "a" typed beside another: comparing the text could not tell on which side of the edge.
		const edited = [
			moved(first!, 'One twoo', [{ name: 'span', edge: 'start', offset: 7 }]),
			moved(second!, 'three four', [{ name: 'span', edge: 'end', offset: 2 }]),
		];
		const [section] = loaded.model.sections!;
		const content = section!.headers!.default!;
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				sections: [{ ...section!, headers: { default: { ...content, blocks: edited } } }],
			},
			'word/header1.xml',
		);
		expect(xml).toMatch(/One two<\/w:t>.*bookmarkStart w:id="3" w:name="span".*>o<\/w:t>/s);
		expect(xml).toMatch(/>th<\/w:t>.*bookmarkEnd w:id="3".*>ree four<\/w:t>/s);
	});

	it('are deleted from a note with their text, and leave the other notes alone', async () => {
		const loaded = await load(`<w:p>${run('h')}</w:p>`, SPAN);
		const [first] = note(loaded.model);
		// What the editor gives for a paragraph that lost its last bookmark.
		const runs = [{ text: 'One ' }];
		const rest = { ...first!, runs, bookmarks: [], bookmarkAnchors: paragraphAnchors(runs, []) };
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				footnotes: loaded.model.footnotes!.map((item) =>
					item.id === '2' ? { ...item, blocks: [rest] } : item,
				),
			},
			'word/footnotes.xml',
		);
		expect(xml).not.toContain('w:id="3"');
		expect(xml).toMatch(/w:name="other".*Other.*bookmarkEnd w:id="0"/s);
	});

	it('fall back to comparing the text when the runs are not those of the anchors', async () => {
		const loaded = await load(`<w:p>${run('One ')}${start(3, 'two')}${run('two')}${end(3)}</w:p>`);
		const [first] = header(loaded.model);
		const [section] = loaded.model.sections!;
		const content = section!.headers!.default!;
		const blocks = [{ ...first!, runs: [{ text: 'Number One two' }] }];
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				sections: [{ ...section!, headers: { default: { ...content, blocks } } }],
			},
			'word/header1.xml',
		);
		expect(xml).toMatch(/Number One <\/w:t>.*w:name="two".*>two<\/w:t>.*bookmarkEnd w:id="3"/s);
	});
});

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

const wspXml = (id: number, story: string) =>
	`<wps:wsp xmlns:wps="${WPS}"><wps:cNvPr id="${id}" name="Box ${id}"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm xmlns:a="${A}"><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom xmlns:a="${A}" prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${story}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;

const drawingXml = (id: number, uri: string, inner: string) =>
	`<w:r><w:drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="${id}" name="Drawing ${id}"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

async function loadBody(bodyXml: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

describe('bookmarks in nested text boxes, groups and table columns', () => {
	it('collects and removes bookmarks inside nested text boxes and group shapes', async () => {
		const nestedBox = drawingXml(
			2,
			WPS,
			wspXml(20, `<w:p>${start(1, 'innerBox')}${run('Inner')}${end(1)}</w:p>`),
		);
		const outerBox = drawingXml(1, WPS, wspXml(10, `<w:p>${run('Outer ')}${nestedBox}</w:p>`));
		const grouped = drawingXml(
			3,
			WPG,
			`<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm xmlns:a="${A}"><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></wpg:grpSpPr>` +
				wspXml(30, `<w:p>${start(2, 'inGroup')}${run('Grouped')}${end(2)}</w:p>`) +
				`<wpg:grpSp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm xmlns:a="${A}"><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></wpg:grpSpPr>${wspXml(
					31,
					`<w:p>${start(3, 'nestedGroup')}${run('Nested group')}${end(3)}</w:p>`,
				)}</wpg:grpSp>` +
				`</wpg:wgp>`,
		);
		const { model } = await loadBody(`<w:p>${outerBox}${grouped}</w:p>`);
		const host = expectParagraph(model.blocks[0]);
		expect(textBoxBookmarks(host)).toEqual(['innerBox', 'inGroup', 'nestedGroup']);

		const stripped = withoutBookmarks(model.blocks, (name) => name === 'nestedGroup');
		expect(textBoxBookmarks(expectParagraph(stripped[0]))).toEqual(['innerBox', 'inGroup']);

		const groupImage = expectParagraph(stripped[0]).runs[1]!.image!;
		const clearedGroup = withoutFrameBookmarks(groupImage, (name) => name === 'inGroup');
		expect(
			textBoxBookmarks({
				...host,
				runs: [{ text: '', image: clearedGroup }],
			}),
		).toEqual([]);
	});

	it('preserves colFirst and colLast on table-column bookmarks through load and save', async () => {
		const row = (cells: string[]) =>
			`<w:tr>${cells.map((cell) => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`;
		const { model, save } = await loadBody(
			`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
				row([
					`<w:p>${run('A1')}</w:p>`,
					`<w:p><w:bookmarkStart w:id="1" w:name="ColMid" w:colFirst="1" w:colLast="1"/>${run('B1')}</w:p>`,
					`<w:p>${run('C1')}</w:p>`,
				]) +
				row([
					`<w:p>${run('A2')}</w:p>`,
					`<w:p>${run('B2')}<w:bookmarkEnd w:id="1"/></w:p>`,
					`<w:p>${run('C2')}</w:p>`,
				]) +
				`</w:tbl>` +
				`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
				`<w:bookmarkStart w:id="2" w:name="ColBlock" w:colFirst="1" w:colLast="1"/>` +
				row([`<w:p>${run('X1')}</w:p>`, `<w:p>${run('Y1')}</w:p>`]) +
				row([`<w:p>${run('X2')}</w:p>`, `<w:p>${run('Y2')}</w:p>`]) +
				`<w:bookmarkEnd w:id="2"/>` +
				`<w:tr><w:tc><w:p><w:bookmarkStart w:id="3" w:name="BadCols" w:colFirst="2" w:colLast="1"/>${run('Z')}<w:bookmarkEnd w:id="3"/></w:p></w:tc></w:tr>` +
				`</w:tbl>`,
		);

		const firstTable = expectTable(model.blocks[0]);
		expect(firstTable.rows[0]![1]!.paragraphs[0]!.bookmarkAnchors?.anchors).toEqual([
			{ name: 'ColMid', edge: 'start', offset: 0, colFirst: 1, colLast: 1 },
		]);

		const secondTable = expectTable(model.blocks[1]);
		expect(model.blockBookmarks).toContainEqual(['ColBlock', 't1-r0c0p0']);
		expect(secondTable.rows[0]![0]!.paragraphs[0]!.bookmarkAnchors?.anchors).toContainEqual({
			name: 'ColBlock',
			edge: 'start',
			offset: 0,
			block: true,
			colFirst: 1,
			colLast: 1,
		});
		expect(secondTable.rows[2]![0]!.paragraphs[0]!.bookmarkAnchors?.anchors).toEqual([
			{ name: 'BadCols', edge: 'start', offset: 0 },
			{ name: 'BadCols', edge: 'end', offset: 1 },
		]);

		const nextP = { ...firstTable.rows[0]![1]!.paragraphs[0]!, runs: [{ text: 'B1 edited' }] };
		const savedModel: DocumentModel = {
			...model,
			blocks: [
				{
					...firstTable,
					rows: [
						[
							firstTable.rows[0]![0]!,
							{ ...firstTable.rows[0]![1]!, paragraphs: [nextP] },
							firstTable.rows[0]![2]!,
						],
						firstTable.rows[1]!,
					],
				},
				secondTable,
			],
		};
		const savedBytes = await save(savedModel);
		const reloaded = await loadDocx(savedBytes);
		const reloadedTable = expectTable(reloaded.model.blocks[0]);
		expect(reloadedTable.rows[0]![1]!.paragraphs[0]!.bookmarkAnchors?.anchors).toEqual([
			{ name: 'ColMid', edge: 'start', offset: 0, colFirst: 1, colLast: 1 },
		]);
	});

	// Word 16.0.20625 writes the end of a column bookmark after its last row, or after the table.
	it('removes the end of a deleted column bookmark after a row and after the table', async () => {
		const row = (first: string) =>
			`<w:tr><w:tc><w:p>${first}${run('A')}</w:p></w:tc><w:tc><w:p>${run('B')}</w:p></w:tc></w:tr>`;
		const columns = (id: number, name: string) =>
			`<w:bookmarkStart w:id="${id}" w:name="${name}" w:colFirst="1" w:colLast="1"/>`;
		const { model, save } = await loadBody(
			`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
				`${row(columns(1, 'Rows') + columns(2, 'Whole') + columns(3, 'Kept'))}<w:bookmarkEnd w:id="1"/>` +
				`${row('')}</w:tbl><w:bookmarkEnd w:id="2"/><w:bookmarkEnd w:id="3"/><w:p>${run('after')}</w:p>`,
		);
		const blocks = withoutBookmarks(model.blocks, (name) => name !== 'Kept');
		const zip = await JSZip.loadAsync(await save({ ...model, blocks }));
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<w:bookmark(Start|End) [^>]*>/g)).toEqual([
			columns(3, 'Kept'),
			'<w:bookmarkEnd w:id="3"/>',
		]);
	});
});
