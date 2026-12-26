// The blocks of notes, headers and footers, which a co-author's editor can put anything into.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx } from '../index';
import type { Block, DocumentModel, Paragraph, Table } from '../model';
import { WORD_NS } from '../xml';
import { sectionPartsJson } from './header-footer-history';
import { parseNoteParts } from './note-data';
import { notePartsJson } from './note-parts';
import { parseSectionParts } from './section-part-data';
import { checkedBlocks, leftOut } from './story-data';

const paragraph = (fields: object = {}): Paragraph => ({
	type: 'paragraph',
	id: 'n',
	runs: [{ text: 'note' }],
	...fields,
});
const table = (fields: object = {}, cell: object = {}): Table => ({
	type: 'table',
	id: 't',
	rows: [[{ paragraphs: [paragraph()], ...cell }]],
	...fields,
});
/** A document whose only footnote holds what is read of `blocks`. */
function noted(blocks: Block[]): DocumentModel {
	const model = createDocument();
	const reference = { text: '', noteReference: { kind: 'footnote' as const, id: '1' } };
	model.blocks = [paragraph({ id: 'p', runs: [{ text: 'body' }, reference] })];
	return { ...model, ...parseNoteParts(JSON.stringify({ footnotes: [{ id: '1', blocks }] })) };
}

const bad: Record<string, Block> = {
	'a paragraph': paragraph({
		align: 5,
		direction: 'up',
		markRevision: null,
		bookmarks: 5,
		bookmarkAnchors: null,
		tabStops: [null],
		sourceParagraphPropertiesXml: 5,
		spacingBeforeTwips: -1.5,
		formatRevision: { kind: 'paragraphChange', author: 'a', previousParagraphPropertiesXml: 'x' },
	}),
	'a run': paragraph({
		runs: [
			{
				text: 'note',
				language: 'x',
				eastAsiaLanguage: 'x',
				formatRevision: { kind: 'formatChange', author: 'a', id: '1' },
			},
		],
	}),
	'a table': table({ grid: 5, widthTwips: 'x', rowProperties: [null], look: null }),
	'a cell': table(
		{},
		{
			gridSpan: 'x',
			shadingFill: 'x',
			shadingThemeFill: null,
			formatRevision: {
				kind: 'cellChange',
				author: 'a',
				id: '1',
				previousProperties: { shadingFill: 5, widthTwips: null },
			},
		},
	),
	'the widths of a cell': table(
		{ widthPercent: 1e300, layout: 'x', floating: { xTwips: 'x', verticalAnchor: 5 } },
		{
			widthPercent: 'x',
			noWrap: 5,
			textDirection: 'up',
			percentageShading: { pattern: 'pct20', color: 5 },
			writtenProperties: { tcFitText: { 'a b': '1' } },
			borders: { top: 5 },
		},
	),
	'a row': table({
		rowProperties: [
			{
				gridBefore: 1.5,
				gridAfter: 1,
				widthBeforePercent: 'x',
				widthAfterPercent: -1,
				widthAfterTwips: 'x',
				heightTwips: 200,
				heightRule: 'x',
				insertion: { kind: 'insert' },
				revision: { kind: 'delete', author: 'a', id: '1', date: 'x' },
				tableOverrides: { indentTwips: 'x', borders: { top: 5 }, cellMargins: 5 },
				writtenProperties: { hidden: { 'a:b': '1' }, jc: 5 },
			},
		],
	}),
	'a paragraph of a cell': table({}, { paragraphs: [paragraph({ align: 'x', bookmarks: {} })] }),
	'a table in a cell': table({}, { sourceBlocks: [paragraph(), table({ alignment: 5 })] }),
};

describe('the blocks of notes, headers and footers', () => {
	it.each(Object.entries(bad))('leaves out the bad values of %s, so it saves', async (_, block) => {
		const { model } = await loadDocx(await saveDocx(noted([block, paragraph()])));
		expect(JSON.stringify(model.footnotes)).toContain('"note"');
	});

	it('leaves out a picture whose size is no length, and keeps one of no size', () => {
		const image = { relId: 'r', partName: 'p', contentType: 'c', widthPx: 0, heightPx: 2 };
		const pictures = [
			image,
			{ ...image, widthPx: null },
			{ ...image, heightPx: '2' },
			{ ...image, heightPx: -1 },
			{ relId: 'r', partName: 'p', contentType: 'c' },
		];
		const [checked] = checkedBlocks([
			paragraph({ runs: pictures.map((picture) => ({ text: '', image: picture })) }),
		]) as Paragraph[];
		expect(checked!.runs.map((run) => run.image)).toEqual([image, ...Array(4).fill(undefined)]);
	});

	it('keeps long texts and deep controls of a file, and the very block', () => {
		const long = 'a'.repeat(40_000);
		const control = (id: number) => ({ id: String(id), kind: 'richText', level: 'inline' });
		const block = paragraph({
			runs: [
				{ text: 'link', link: { href: `https://example.test/${long}`, tooltip: long } },
				{ text: 'field', field: { instr: ` IF ${long}`, simple: true } },
				{
					text: 'deep',
					contentControl: control(0),
					outerContentControls: Array.from({ length: 40 }, (_, index) => control(index + 1)),
				},
			],
		});
		const count = leftOut.count;
		const inCell = table({}, { paragraphs: [block] });
		expect(checkedBlocks([block])[0]).toBe(block);
		expect(checkedBlocks([inCell])[0]).toBe(inCell);
		expect(leftOut.count).toBe(count);
	});

	it('counts what it leaves out of a run', () => {
		for (const field of [{ link: { href: 5 } }, { field: { instr: 5 } }, { ruby: 5 }]) {
			const count = leftOut.count;
			checkedBlocks([paragraph({ runs: [{ text: 'x', ...field }] })]);
			expect(leftOut.count).toBeGreaterThan(count);
		}
	});

	it('leaves out only the bad bookmarks and permissions of a paragraph', () => {
		const permission = { id: '1', editor: 'a@example.com' };
		const [checked] = checkedBlocks([
			paragraph({ bookmarks: ['a', 5, null, 'b'], permissions: [null, permission, 'x'] }),
		]);
		expect(checked).toEqual(paragraph({ bookmarks: ['a', 'b'], permissions: [permission] }));
	});

	it('leaves out a cell span no file has, which saving would walk column by column', () => {
		const [checked] = checkedBlocks([
			table({ rowProperties: [{ gridBefore: 1e9, header: true }] }, { gridSpan: 1e9 }),
		]);
		expect(checked).toEqual(table({ rowProperties: [{ header: true }] }));
	});

	it.each(['x', -1, 0, 1e-300, 1e300, Number.NaN, Number.POSITIVE_INFINITY, null, {}])(
		'leaves out %j where a width of a row, a cell or a table is a share',
		(share) => {
			const row = { header: true, gridBefore: 1, gridAfter: 2 };
			const [checked] = checkedBlocks([
				table(
					{
						widthPercent: share,
						rowProperties: [{ ...row, widthBeforePercent: share, widthAfterPercent: share }],
					},
					{ widthPercent: share, noWrap: true },
				),
			]);
			expect(checked).toEqual(table({ rowProperties: [row] }, { noWrap: true }));
		},
	);

	it('keeps every plain value a table of a file can have, and the very block', () => {
		const block = table(
			{
				widthPercent: 1.5,
				layout: 'fixed',
				floating: {
					horizontalAnchor: 'page',
					xTwips: -20,
					yAlign: 'inline',
					leftFromTextTwips: 180,
					allowOverlap: false,
				},
				writtenProperties: { tblCellSpacing: { w: '20', type: 'dxa' } },
				rowProperties: [
					{
						conditionalEdges: { firstRow: true },
						tableOverrides: { layout: 'autofit', indentTwips: -5, cellMargins: { left: 10 } },
						gridBefore: 1,
						gridAfter: 1,
						widthBeforePercent: 0.2,
						widthAfterTwips: 300,
						heightTwips: 400,
						heightRule: 'exact',
						cantSplit: true,
						header: false,
						writtenProperties: { hidden: {}, jc: { val: 'center' } },
					},
				],
			},
			{
				widthPercent: 0.25,
				textDirection: 'btLr',
				hideMark: true,
				noWrap: false,
				percentageShading: { pattern: 'pct20', color: '#112233' },
				writtenProperties: { tcFitText: { val: '1' } },
			},
		);
		const count = leftOut.count;
		expect(checkedBlocks([block])[0]).toBe(block);
		expect(leftOut.count).toBe(count);
	});

	it('leaves out the bad values of a row before a tracked change, and keeps the others', () => {
		const formatRevision = (previousProperties: object) => ({
			kind: 'rowChange',
			author: 'a',
			id: '1',
			previousProperties,
		});
		const [checked] = checkedBlocks([
			table({
				rowProperties: [
					{
						formatRevision: formatRevision({
							heightTwips: -1,
							widthBeforePercent: 'x',
							gridBefore: 1,
							header: null,
						}),
					},
				],
			}),
		]);
		expect(checked).toEqual(
			table({
				rowProperties: [{ formatRevision: formatRevision({ gridBefore: 1, header: null }) }],
			}),
		);
	});

	it('leaves out a note with a table where a paragraph of a cell belongs', () => {
		const blocks = [table({}, { paragraphs: [table()] })];
		const json = JSON.stringify({ footnotes: [{ id: '1', blocks }] });
		expect(parseNoteParts(json).footnotes).toEqual([]);
	});

	it('keeps the good values next to a bad one', () => {
		const [checked] = checkedBlocks([
			paragraph({ align: 'center', direction: 'up', bookmarks: ['a'], keepNext: true }),
		]);
		expect(checked).toEqual(paragraph({ align: 'center', bookmarks: ['a'], keepNext: true }));
	});

	it('keeps a tracked change whose date is none, without the date', async () => {
		const deleted = { kind: 'delete', author: 'Ada', id: '7' };
		const dated = { ...deleted, date: 'yesterday' };
		const [checked] = checkedBlocks([
			paragraph({ markRevision: dated, runs: [{ text: 'gone', revision: dated }] }),
		]);
		expect(checked).toEqual(
			paragraph({ markRevision: deleted, runs: [{ text: 'gone', revision: deleted }] }),
		);
		const { model } = await loadDocx(await saveDocx(noted([checked!, paragraph()])));
		const [first] = model.footnotes![0]!.blocks as Paragraph[];
		expect(first!.runs.find(({ text }) => text === 'gone')?.revision).toMatchObject({
			kind: 'delete',
			author: 'Ada',
		});
	});

	it('leaves out only the innermost value that is wrong, and what is nothing without it', () => {
		const good = { posTwips: 720, align: 'left' };
		const value = paragraph({
			frame: { widthTwips: -1, heightTwips: 300 },
			dropCap: { style: 'drop', lines: 3, distanceTwips: -1 },
			numbering: { numId: -1, level: 0 },
			shadingThemeFill: { token: 'accent1', tint: 0.5 },
			tabStops: [
				{ posTwips: 1.5, align: 'x', leader: 'x' },
				{ ...good, leader: 'x' },
				null,
				{ posTwips: 'x', align: 'left' },
				{ ...good, leader: 'dot' },
			],
			runs: [{ text: 'note', bold: true, colorTheme: { token: 'x', tint: 0.5 } }],
		});
		const before = JSON.stringify(value);
		expect(checkedBlocks([value])).toEqual([
			paragraph({
				frame: { heightTwips: 300 },
				dropCap: { style: 'drop', lines: 3 },
				shadingThemeFill: { token: 'accent1', tint: 0.5 },
				tabStops: [good, { ...good, leader: 'dot' }],
				runs: [{ text: 'note', bold: true }],
			}),
		]);
		expect(JSON.stringify(value)).toBe(before);
	});

	it('keeps the other sides, margins and rows of a table next to a wrong one', () => {
		const line = { style: 'single', color: '112233' };
		const [checked] = checkedBlocks([
			table(
				{
					borders: { top: { ...line, sizeEighthPoints: -1 }, left: line },
					cellMargins: { left: 100, right: 1.5 },
					rowProperties: [{ heightTwips: -1, header: true }, { heightTwips: 400 }],
				},
				{ borders: { top: { ...line, style: 'x' }, bottom: line } },
			),
		]);
		expect(checked).toEqual(
			table(
				{
					borders: { top: line, left: line },
					cellMargins: { left: 100 },
					rowProperties: [{ header: true }, { heightTwips: 400 }],
				},
				{ borders: { top: { color: '112233' }, bottom: line } },
			),
		);
	});

	it.each([
		['2024-01-31', '2024-01-31T00:00:00'],
		['2024-01-31T09:30:00+0000', '2024-01-31T09:30:00+00:00'],
		['2024-01-31T09:30:00Z', '2024-01-31T09:30:00Z'],
	])('keeps a deletion dated %s in a file, and the date', async (written, read) => {
		const model = noted([paragraph()]);
		const revision = {
			kind: 'delete' as const,
			author: 'Ada',
			id: '7',
			date: '2000-01-01T00:00:00Z',
		};
		(model.blocks[0] as Paragraph).runs[0]!.revision = revision;
		(model.footnotes![0]!.blocks[0] as Paragraph).runs[0]!.revision = revision;
		const zip = await JSZip.loadAsync(await saveDocx(model));
		for (const name of ['word/document.xml', 'word/footnotes.xml']) {
			const xml = await zip.file(name)!.async('string');
			expect(xml).toContain('"2000-01-01T00:00:00Z"');
			zip.file(name, xml.replaceAll('2000-01-01T00:00:00Z', written));
		}
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const [body] = loaded.model.blocks as Paragraph[];
		expect(body!.runs[0]!.revision).toMatchObject({ kind: 'delete', date: read });
		const { footnotes } = parseNoteParts(notePartsJson(loaded.model));
		const [note] = footnotes![0]!.blocks as Paragraph[];
		expect(note!.runs.find(({ text }) => text === 'note')?.revision).toMatchObject({
			kind: 'delete',
			date: read,
		});
		await expect(saveDocx({ ...loaded.model, footnotes: footnotes! })).resolves.toBeDefined();
	});

	it('leaves out previews of tables in a cell that hold anything but texts', () => {
		const rows = [[{ text: 'a' }]];
		for (const wrong of [[null], [[null]], [[{ text: 5 }]], [{}], 5]) {
			const [checked] = checkedBlocks([table({}, { nestedTables: [{ rows }, { rows: wrong }] })]);
			expect(checked).toEqual(table());
		}
		const kept = table({}, { nestedTables: [{ rows }] });
		expect(checkedBlocks([kept])).toEqual([kept]);
	});

	it('leaves out a note whose tables in tables never end', () => {
		const nested = (depth: number) => {
			// Put together as text: JSON.stringify itself runs out of stack this deep.
			const [open, close] = JSON.stringify(table({}, { sourceBlocks: ['x'] as never })).split(
				'"x"',
			);
			const block = open!.repeat(depth) + JSON.stringify(paragraph()) + close!.repeat(depth);
			const whole = JSON.stringify({ id: '2', blocks: [paragraph()] });
			return parseNoteParts(`{"footnotes":[{"id":"1","blocks":[${block}]},${whole}]}`);
		};
		expect(nested(20).footnotes).toHaveLength(2);
		// The other notes stay, however deep it goes.
		for (const depth of [150, 1000, 4000])
			expect(nested(depth).footnotes?.map(({ id }) => id)).toEqual(['2']);
	});

	it('keeps tables and paragraphs in controls in a cell, and controls of rows', async () => {
		const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
		const sdt = (id: number, content: string) =>
			`<w:sdt><w:sdtPr><w:tag w:val="t${id}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
		const row = (content: string) => `<w:tr><w:tc>${content}</w:tc></w:tr>`;
		const grid = '<w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
		const inner = `<w:tbl>${grid}${sdt(4, row(p('deep')))}</w:tbl>`;
		const content =
			`<w:tbl>${grid}${sdt(1, row(sdt(2, sdt(3, inner) + p('in')) + p('after')))}</w:tbl>` +
			p('end');
		const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}" xmlns:r="${rels}"><w:body><w:p><w:r><w:t>body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'word/footnotes.xml',
			`<w:footnotes xmlns:w="${WORD_NS}"><w:footnote w:id="1">${content}</w:footnote></w:footnotes>`,
		);
		zip.file('word/header1.xml', `<w:hdr xmlns:w="${WORD_NS}">${content}</w:hdr>`);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rels}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="${rels}/header" Target="header1.xml"/></Relationships>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const [notes, headers] = [notePartsJson(model), sectionPartsJson(model.sections)];
		for (const json of [notes, headers]) {
			for (const id of [1, 2, 3, 4]) expect(json).toContain(`"tag":"t${id}"`);
			expect(json).toContain('"deep"');
			expect(json).toContain('"outerContentControls"');
		}
		expect(notePartsJson(parseNoteParts(notes))).toBe(notes);
		expect(JSON.stringify(parseSectionParts(headers))).toBe(headers);
	});
});

describe('the bookmark anchors of a co-author', () => {
	const anchor = (name: string, offset = 0) => ({ name, edge: 'start' as const, offset });
	const kept = (anchors: unknown[]) => {
		const block = paragraph({ bookmarkAnchors: { basis: 'note', anchors } });
		return (noted([block]).footnotes![0]!.blocks[0] as Paragraph).bookmarkAnchors;
	};

	it('are taken up to a number and a length of name', () => {
		expect(kept([anchor('a', 2)])?.anchors).toEqual([anchor('a', 2)]);
		expect(kept(Array.from({ length: 2001 }, (_, at) => anchor(`b${at}`)))).toBeUndefined();
		expect(kept([anchor('n'.repeat(1025))])).toBeUndefined();
		expect(kept([anchor('a', -1)])).toBeUndefined();
	});
});
