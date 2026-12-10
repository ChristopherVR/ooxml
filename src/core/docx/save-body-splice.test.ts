import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { IdSource } from '../opc/reproducible';
import type { Block, DocumentModel, Paragraph, Table } from './model';
import { loadDocx } from './parse';
import { paragraphAnchors } from './text-anchors';
import { DocPrIdAllocator } from './docpr-ids';
import { bodySplicing, ReplayableIds } from './save-splice';
import { buildXml, parseXml } from './xml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

const run = (text: string, rsid = '00A1B2C3') =>
	`<w:r w:rsidR="${rsid}"><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (inner: string, rsid = '00A1B2C3') =>
	`<w:p w:rsidR="${rsid}" w:rsidRDefault="${rsid}" w:rsidP="00D4E5F6">${inner}</w:p>`;
const picture = (id: number) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="${id}" name="Picture ${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:inline></w:drawing></w:r>`;

/** A body with every kind of markup a splice has to leave or carry across correctly. */
const BODY = [
	paragraph(`${run('Title text')}`),
	// A bookmark and a comment that span paragraphs, starting at body level.
	'<w:bookmarkStart w:id="0" w:name="Span"/>',
	paragraph(`<w:commentRangeStart w:id="1"/>${run('Comment starts here')}`),
	paragraph(run('Inside the comment and the bookmark')),
	paragraph(
		`${run('Comment ends')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`,
	),
	'<w:bookmarkEnd w:id="0"/>',
	// A complex field and a simple field.
	paragraph(
		`${run('Page ')}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>${run(' of the field paragraph')}`,
	),
	paragraph(
		`<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Someone</w:t></w:r></w:fldSimple>${run(' wrote this')}`,
	),
	// Tracked changes.
	paragraph(
		`${run('Kept ')}<w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z">${run('inserted ')}</w:ins><w:del w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>deleted </w:delText></w:r></w:del>${run('tail')}`,
	),
	// A section break inside the body.
	`<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>${run('Section one ends')}</w:p>`,
	`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${paragraph(run('Cell one'))}</w:tc><w:tc>${paragraph(run('Cell two'))}</w:tc></w:tr></w:tbl>`,
	paragraph(`${run('With a picture ')}${picture(7)}`),
	'<w:proofErr w:type="spellStart"/>',
	paragraph(run('Last paragraph')),
].join('');

const DOCUMENT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}"><w:body>${BODY}<w:sectPr w:rsidR="00A1B2C3"><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`;
const COMMENTS = `<?xml version="1.0"?><w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z" w:initials="A"><w:p>${run('A note')}</w:p></w:comment></w:comments>`;

async function fixture(document = DOCUMENT): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>',
	);
	zip.file('word/document.xml', document);
	zip.file('word/comments.xml', COMMENTS);
	return zip.generateAsync({ type: 'uint8array' });
}

const now = new Date(Date.UTC(2026, 0, 1));
const seeded = (): IdSource => {
	let state = 7;
	return { next: () => (state = (Math.imul(state, 1103515245) + 12345) >>> 0) };
};

type Edit = (model: DocumentModel) => DocumentModel;

const withBlock = (model: DocumentModel, index: number, block: Block): DocumentModel => {
	const blocks = model.blocks.slice();
	blocks[index] = block;
	return { ...model, blocks };
};
const paragraphAt = (model: DocumentModel, index: number) => model.blocks[index] as Paragraph;
const findBlock = (model: DocumentModel, text: string) =>
	model.blocks.findIndex(
		(block) => block.type === 'paragraph' && block.runs.some((each) => each.text.includes(text)),
	);
const editRuns = (text: string, change: (runs: Paragraph['runs']) => Paragraph['runs']): Edit => {
	return (model) => {
		const index = findBlock(model, text);
		const block = paragraphAt(model, index);
		return withBlock(model, index, { ...block, runs: change(block.runs.slice()) });
	};
};
const typeInto = (text: string, typed = 'X'): Edit =>
	editRuns(text, (runs) =>
		runs.map((each) => (each.text.includes(text) ? { ...each, text: each.text + typed } : each)),
	);

const EDITS: Record<string, Edit> = {
	'types into the first paragraph': typeInto('Title text'),
	'types into the last paragraph': typeInto('Last paragraph'),
	'types inside a comment and a bookmark that span paragraphs': typeInto('Inside the comment'),
	'types where a comment starts and where it ends': (model) =>
		typeInto('Comment ends')(typeInto('Comment starts')(model)),
	'takes the last paragraph out of a spanning comment': editRuns('Comment ends', (runs) =>
		runs.map(({ commentIds: _ids, ...rest }) => rest),
	),
	'removes the comment from every paragraph': (model) => ({
		...model,
		blocks: model.blocks.map((block) =>
			block.type === 'paragraph'
				? { ...block, runs: block.runs.map(({ commentIds: _ids, ...rest }) => rest) }
				: block,
		),
	}),
	'types around a complex field': typeInto(' of the field paragraph'),
	'types after a simple field': typeInto(' wrote this'),
	'types into tracked changes': (model) => typeInto('tail')(typeInto('inserted')(model)),
	'types into the paragraph that ends a section': typeInto('Section one ends'),
	'formats a paragraph': (model) => {
		const index = findBlock(model, 'Title text');
		return withBlock(model, index, { ...paragraphAt(model, index), align: 'center' });
	},
	'bolds a run': editRuns('Last paragraph', (runs) =>
		runs.map((each) => ({ ...each, bold: true })),
	),
	'types into a table cell': (model) => {
		const index = model.blocks.findIndex((block) => block.type === 'table');
		const table = model.blocks[index] as Table;
		const cell = table.rows[0]![1]!;
		const first = cell.paragraphs[0]!;
		const rows = [
			[
				table.rows[0]![0]!,
				{
					...cell,
					paragraphs: [
						{ ...first, runs: first.runs.map((each) => ({ ...each, text: `${each.text}!` })) },
					],
				},
			],
		];
		return withBlock(model, index, { ...table, rows });
	},
	'types next to a picture': typeInto('With a picture'),
	'edits paragraphs far apart': (model) =>
		typeInto('Last paragraph')(typeInto('Title text')(model)),
};

async function partsOf(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const parts: Record<string, string> = {};
	for (const name of Object.keys(zip.files).sort())
		parts[name] = (await zip.file(name)?.async('string')) ?? '';
	return parts;
}

/** Saves with and without splicing; returns both packages' parts. */
async function bothWays(bytes: Uint8Array, edits: readonly Edit[]) {
	const results = [];
	for (const enabled of [true, false]) {
		bodySplicing.enabled = enabled;
		const loaded = await loadDocx(bytes);
		let output: Uint8Array | undefined;
		for (const edit of edits)
			output = await loaded.save(edit(loaded.model), undefined, { now, ids: seeded() });
		results.push(await partsOf(output!));
	}
	bodySplicing.enabled = true;
	return { spliced: results[0]!, full: results[1]! };
}

const canonical = (xml: string) => buildXml(parseXml(xml));

afterEach(() => {
	bodySplicing.enabled = true;
});

describe('saving an edit by splicing the changed body blocks', () => {
	for (const [name, edit] of Object.entries(EDITS))
		it(`${name}, as a full save does`, async () => {
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(), [edit]);
			expect(bodySplicing.spliced).toBe(before + 1);
			expect(Object.keys(spliced)).toEqual(Object.keys(full));
			for (const part of Object.keys(full))
				if (part === 'word/document.xml')
					expect(canonical(spliced[part]!)).toBe(canonical(full[part]!));
				else expect(spliced[part], part).toBe(full[part]);
		});

	it('keeps the source bytes of every block it did not change', async () => {
		const { spliced } = await bothWays(await fixture(), [
			EDITS['types inside a comment and a bookmark that span paragraphs']!,
		]);
		const xml = spliced['word/document.xml']!;
		const edited = DOCUMENT.indexOf(paragraph(run('Inside the comment and the bookmark')));
		expect(xml.startsWith(DOCUMENT.slice(0, edited))).toBe(true);
		const after = DOCUMENT.indexOf('</w:p>', edited) + '</w:p>'.length;
		// The final section properties are written as a full save writes them (with page margins).
		const section = DOCUMENT.lastIndexOf('<w:sectPr');
		expect(xml).toContain(`X</w:t></w:r></w:p>${DOCUMENT.slice(after, section)}<w:sectPr`);
		expect(xml).toContain('Inside the comment and the bookmarkX');
	});

	it('saves again from the loaded source after an earlier save', async () => {
		const { spliced, full } = await bothWays(await fixture(), [
			EDITS['types into the first paragraph']!,
			EDITS['types into a table cell']!,
			EDITS['types into tracked changes']!,
		]);
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
		expect(spliced['word/document.xml']).not.toContain('Title textX');
	});

	it('keeps both drawings of a run that holds two when its paragraph is typed into', async () => {
		// 2254: LibreOffice wrote two anchored pictures in one run; typing beside them lost one.
		const two = picture(7).replace(
			'</w:drawing></w:r>',
			`</w:drawing>${picture(8).slice('<w:r>'.length)}`,
		);
		const odd = DOCUMENT.replace(picture(7), two);
		const { spliced, full } = await bothWays(await fixture(odd), [typeInto('With a picture')]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('With a picture X');
			expect(xml).toContain('<wp:docPr id="7" name="Picture 7"/>');
			expect(xml).toContain('<wp:docPr id="8" name="Picture 8"/>');
		}
	});

	it('keeps the text beside a picture in its run when its paragraph is typed into', async () => {
		// 4240 (ONLYOFFICE): `<w:r><w:drawing/><w:t xml:space="preserve"> </w:t></w:r>`; the space was
		// lost on reading, so any edit of the paragraph was refused.
		const beside = picture(7).replace(
			'</w:drawing></w:r>',
			'</w:drawing><w:t xml:space="preserve"> ZZ</w:t></w:r>',
		);
		const odd = DOCUMENT.replace(picture(7), beside);
		const loaded = await loadDocx(await fixture(odd));
		const runs = loaded.model.blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs : [],
		);
		expect(runs.some((item) => item.text === ' ZZ')).toBe(true);
		const { spliced, full } = await bothWays(await fixture(odd), [typeInto('With a picture')]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('With a picture X');
			expect(xml).toContain('<wp:docPr id="7" name="Picture 7"/>');
			expect(xml).toContain('<w:t xml:space="preserve"> ZZ</w:t>');
		}
	});

	it('edits a paragraph whose run holds a field separator and end together', async () => {
		// 4305: `<w:r><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/></w:r>`
		// made the paragraph impossible to edit: the save was refused.
		const field = `${run('Linked ')}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "http://example.org/" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/></w:r>`;
		const odd = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			paragraph(`${run('Last paragraph')}${field}`),
		);
		const { spliced, full } = await bothWays(await fixture(odd), [
			EDITS['types into the last paragraph']!,
		]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Last paragraphX');
			expect(xml).toContain('HYPERLINK "http://example.org/"');
			const markers = xml.match(/w:fldCharType="(?:begin|separate|end)"/g) ?? [];
			expect(markers.length).toBeGreaterThanOrEqual(5);
		}
	});

	it('edits a paragraph whose field is written in one run', async () => {
		// 2276, 2366, 4323, 4324, 4329, 4240: begin, instruction, separator, result and end in one
		// run; any edit of the paragraph was refused.
		const field = `<w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>4</w:t><w:fldChar w:fldCharType="end"/></w:r>`;
		const odd = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			paragraph(`${run('Last paragraph')}${field}`),
		);
		const { spliced, full } = await bothWays(await fixture(odd), [
			EDITS['types into the last paragraph']!,
		]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Last paragraphX');
			expect(xml).toContain('> PAGE </w:instrText>');
			expect(xml).toContain('<w:t>4</w:t>');
		}
	});

	it('splices an edit beside a block content control, and keeps the control as it was', async () => {
		// 23 documents of the corpus hold one (110, 119, 132, 140, 85, 86): a typed letter outside it
		// reserialised every paragraph of document.xml.
		const control = `<w:sdt><w:sdtPr><w:id w:val="12"/></w:sdtPr><w:sdtContent>${paragraph(run('In a control'))}<w:sdt><w:sdtPr><w:id w:val="13"/></w:sdtPr><w:sdtContent>${paragraph(run('l&apos;été'))}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>`;
		const withControl = DOCUMENT.replace('<w:proofErr w:type="spellStart"/>', control);
		for (const edit of ['types into the first paragraph', 'types into the last paragraph']) {
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(withControl), [EDITS[edit]!]);
			expect(bodySplicing.spliced, edit).toBe(before + 1);
			expect(canonical(spliced['word/document.xml']!), edit).toBe(
				canonical(full['word/document.xml']!),
			);
			expect(spliced['word/document.xml'], edit).toContain(control);
		}
	});

	it('edits a paragraph whose list level is negative and keeps it', async () => {
		// 3011: `<w:ilvl w:val="-1"/><w:numId w:val="0"/>` on 26 paragraphs; every edit was refused.
		const numbered = `<w:p><w:pPr><w:numPr><w:ilvl w:val="-1"/><w:numId w:val="0"/></w:numPr></w:pPr>${run('Last paragraph')}</w:p>`;
		const odd = DOCUMENT.replace(paragraph(run('Last paragraph')), numbered);
		const { spliced, full } = await bothWays(await fixture(odd), [
			EDITS['types into the last paragraph']!,
		]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Last paragraphX');
			expect(xml).toContain('<w:numPr><w:ilvl w:val="-1"/><w:numId w:val="0"/></w:numPr>');
		}
	});

	it('saves text typed just before a drawing that has no media part', async () => {
		// 77, 84, 86, 2079, 3338, 4138: a shape or text box run was matched to its source by position,
		// so text typed before it gave it the wrong source and the save was refused.
		for (const typed of ['ZZ', 'ZZ YY']) {
			const edit: Edit = (model) => {
				const index = findBlock(model, 'With a picture');
				const block = paragraphAt(model, index);
				const at = block.runs.findIndex((each) => each.image);
				const runs = [
					...block.runs.slice(0, at),
					...typed.split(' ').map((text) => ({ text })),
					...block.runs.slice(at),
				];
				return withBlock(model, index, { ...block, runs });
			};
			const { spliced, full } = await bothWays(await fixture(), [edit]);
			for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
				expect(xml).toContain('<wp:docPr id="7" name="Picture 7"/>');
				expect(xml).toContain('>ZZ<');
			}
		}
	});

	it('types beside a citation field that keeps its data', async () => {
		// 4097, 4128 (EndNote): a begin marker holding w:fldData made every edit of its paragraph
		// refuse to save; the data is the citation and must come back as it was.
		const citation =
			'<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData></w:fldChar></w:r>' +
			'<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r>' +
			'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Smith, 2007)</w:t></w:r>' +
			'<w:r><w:fldChar w:fldCharType="end"/></w:r>';
		const cited = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			paragraph(`${run('Last paragraph')}${citation}`),
		);
		const { spliced, full } = await bothWays(await fixture(cited), [typeInto('Last paragraph')]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Last paragraphX');
			expect(xml).toContain(citation);
		}
	});

	it('keeps an empty source run of the paragraph typed into as it was', async () => {
		// 86: Word leaves runs with only their properties inside a field code; typing elsewhere in
		// the paragraph gave each of them an empty w:t.
		const empty = '<w:r w:rsidR="009A363B"><w:rPr><w:webHidden/></w:rPr></w:r>';
		const withEmpty = DOCUMENT.replace(
			run('Last paragraph'),
			`${run('Last paragraph')}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF x \\h </w:instrText></w:r>${empty}<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('2')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
		);
		const { spliced, full } = await bothWays(await fixture(withEmpty), [
			EDITS['types into the last paragraph']!,
		]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Last paragraphX');
			expect(xml).toContain(empty);
		}
	});

	it('adds no section properties to a body that has none', async () => {
		// 4398 (pandoc): any edit wrote a w:sectPr with default page size and margins.
		const bare = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="${W}"><w:body>${paragraph(run('Only paragraph'))}</w:body></w:document>`;
		const { spliced, full } = await bothWays(await fixture(bare), [typeInto('Only paragraph')]);
		for (const xml of [spliced['word/document.xml']!, full['word/document.xml']!]) {
			expect(xml).toContain('Only paragraphX');
			expect(xml).not.toContain('sectPr');
		}
		const wider: Edit = (model) => ({
			...model,
			page: { ...model.page, width: model.page.width + 96 },
		});
		const { full: resized } = await bothWays(await fixture(bare), [wider]);
		expect(resized['word/document.xml']).toContain('<w:pgSz w:w="13680"');
	});

	it('splices beside comment range edges written between blocks, as a full save does', async () => {
		// Word ends a comment on a whole table after the table (17, 81, 83): those edges sent every
		// save down the full path, which reserialised all of document.xml.
		const table = DOCUMENT.slice(DOCUMENT.indexOf('<w:tbl>'), DOCUMENT.indexOf('</w:tbl>') + 8);
		const ranged = DOCUMENT.replace(
			table,
			`<w:commentRangeStart w:id="1"/>${table}<w:commentRangeEnd w:id="1"/>${paragraph(`<w:r><w:commentReference w:id="1"/></w:r>${run('After the table')}`)}`,
		)
			.replace(
				'<w:commentRangeStart w:id="1"/>' + run('Comment starts here'),
				run('Comment starts here'),
			)
			.replace(
				`${run('Comment ends')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`,
				run('Comment ends'),
			);
		const edits = {
			last: EDITS['types into the last paragraph']!,
			reference: typeInto('After the table'),
			cell: EDITS['types into a table cell']!,
			uncomment: (model: DocumentModel) => ({
				...model,
				blocks: model.blocks.map((block) =>
					block.type === 'paragraph'
						? { ...block, runs: block.runs.map(({ commentIds: _ids, ...rest }) => rest) }
						: block,
				),
			}),
		};
		for (const [name, edit] of Object.entries(edits)) {
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(ranged), [edit]);
			if (name !== 'uncomment') expect(bodySplicing.spliced, name).toBe(before + 1);
			expect(canonical(spliced['word/document.xml']!), name).toBe(
				canonical(full['word/document.xml']!),
			);
		}
	});

	it('splices an edit inside a block content control that stays as it was', async () => {
		// Forms (2486: 126 controls, 86) are typed into inside their controls.
		const control = `<w:sdt><w:sdtPr><w:id w:val="12"/></w:sdtPr><w:sdtContent>${paragraph(run('First in a control'))}<w:sdt><w:sdtPr><w:id w:val="13"/></w:sdtPr><w:sdtContent>${paragraph(run('Nested in a control'))}</w:sdtContent></w:sdt>${paragraph(run('Last in a control'))}</w:sdtContent></w:sdt>`;
		const withControl = DOCUMENT.replace('<w:proofErr w:type="spellStart"/>', control);
		for (const text of ['First in a control', 'Nested in a control', 'Last in a control']) {
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(withControl), [typeInto(text)]);
			expect(bodySplicing.spliced, text).toBe(before + 1);
			expect(canonical(spliced['word/document.xml']!), text).toBe(
				canonical(full['word/document.xml']!),
			);
			const xml = spliced['word/document.xml']!;
			expect(xml.startsWith(withControl.slice(0, withControl.indexOf('<w:sdt>'))), text).toBe(true);
			expect(xml, text).toContain(`${text}X`);
		}
	});

	it('rewrites only the paragraph typed into inside a block content control', async () => {
		// 86: a letter typed into one paragraph of a form control rewrote the whole control. The
		// other blocks, the control's properties and the markup between them keep their bytes,
		// even where a serialiser would write them otherwise.
		const kept = (text: string) =>
			`<w:p w:rsidR='00A1B2C3'><w:pPr><w:jc w:val='left' /></w:pPr><w:r><w:t xml:space='preserve'>${text}</w:t></w:r><w:bookmarkStart w:id='40' w:name='k${text.length}'></w:bookmarkStart><w:bookmarkEnd w:id='40' /></w:p>`;
		const control = `<w:sdt><w:sdtPr><w:alias w:val='Form' /><w:id w:val="12"/></w:sdtPr><w:sdtContent>${kept('First in a control')}\n<w:sdt><w:sdtPr><w:id w:val="13"/></w:sdtPr><w:sdtContent>${paragraph(run('Nested in a control'))}${kept('Second nested')}</w:sdtContent></w:sdt>${paragraph(run('Typed in a control'))}${kept('Last in a control')}</w:sdtContent></w:sdt>`;
		const withControl = DOCUMENT.replace('<w:proofErr w:type="spellStart"/>', control);
		for (const text of ['Typed in a control', 'Nested in a control']) {
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(withControl), [typeInto(text)]);
			expect(bodySplicing.spliced, text).toBe(before + 1);
			expect(canonical(spliced['word/document.xml']!), text).toBe(
				canonical(full['word/document.xml']!),
			);
			const xml = spliced['word/document.xml']!;
			expect(xml, text).toContain(`${text}X`);
			const typed = paragraph(run(text));
			const [head, tail] = control.split(typed);
			expect(xml, text).toContain(head);
			expect(xml, text).toContain(tail);
		}
	});

	it('keeps the bytes of the markup around a typed paragraph and of the final section', async () => {
		// 138: a source not written by Word (`<w:spacing />`, `<w:cols ...></w:cols>`) had its
		// final section properties and the markup beside the typed paragraph serialised again.
		const between = `<w:bookmarkStart w:id='30' w:name='Odd' /><w:bookmarkEnd w:id='30' />`;
		const section = `<w:sectPr w:rsidR='00A1B2C3' ><w:pgSz w:w='12240' w:h='15840' /><w:pgMar w:top='1440' w:right='1440' w:bottom='1440' w:left='1440' w:header='720' w:footer='720' w:gutter='0' /><w:cols w:space='720' ></w:cols></w:sectPr>`;
		const odd = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			`${between}${paragraph(run('Last paragraph'))}${between.replaceAll('30', '31').replace('Odd', 'Odder')}`,
		).replace('<w:sectPr w:rsidR="00A1B2C3"><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>', section);
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(odd), [
			EDITS['types into the last paragraph']!,
		]);
		expect(bodySplicing.spliced).toBe(before + 1);
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
		const xml = spliced['word/document.xml']!;
		expect(xml).toContain('Last paragraphX');
		expect(xml).toContain(section);
		expect(xml).toContain(between);
		expect(xml).toContain(between.replaceAll('30', '31').replace('Odd', 'Odder'));
	});

	it('splices after a header edit that gave sections without headers an empty set of slots', async () => {
		// 02, 2056, 23, 2354, 3010: the editor rebuilds every section's slots when one header is
		// edited, and a section without headers came back with `{}`: document.xml was written whole.
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(), [
			(model) => ({
				...typeInto('Last paragraph')(model),
				sections: (model.sections ?? []).map((section) => ({
					...section,
					headers: {},
					footers: {},
				})),
			}),
		]);
		expect(bodySplicing.spliced).toBe(before + 1);
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
	});

	it('keeps the bytes of the untouched runs of the paragraph typed into', async () => {
		// 78, 107: a picture's `o:gfxdata="...&#xA;..."` beside the typed run came back as `&#10;`.
		const kept = `<w:r><w:rPr><w:b /><w:color w:val='FF0000' /></w:rPr><w:t xml:space='preserve'>Kept </w:t></w:r><w:r><w:pict xmlns:v='urn:schemas-microsoft-com:vml'><v:line from='0,0' to='1&#xA;,1' /></w:pict></w:r>`;
		const odd = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			paragraph(`${kept}${run('Last paragraph')}`),
		);
		const { spliced, full } = await bothWays(await fixture(odd), [
			EDITS['types into the last paragraph']!,
		]);
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
		expect(spliced['word/document.xml']).toContain('Last paragraphX');
		expect(spliced['word/document.xml']).toContain(kept);
	});

	it('splices a body with CR LF line ends inside it', async () => {
		// EndNote breaks a citation's w:fldData into CR LF lines (3138, 4137, 4097…), and some
		// pictures are written indented with CR LF: every edit wrote the whole body again.
		const lines =
			'<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">PEVuZE5vdGU+PENp\r\ndGU+PC9DaXRlPg==\r\n</w:fldData></w:fldChar></w:r>' +
			'<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r>' +
			'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Smith)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
		const source = DOCUMENT.replace(
			paragraph(run('Last paragraph')),
			`${paragraph(lines)}\r\n  ${paragraph(run('Last paragraph'))}`,
		);
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(source), [typeInto('Last paragraph')]);
		expect(bodySplicing.spliced).toBe(before + 1);
		expect(spliced['word/document.xml']).toContain(`${paragraph(lines)}\r\n  <w:p`);
		expect(spliced['word/document.xml']).toContain('Last paragraphX');
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
	});

	it('takes the full path when an edit changes the block control itself', async () => {
		const withControl = DOCUMENT.replace(
			'<w:proofErr w:type="spellStart"/>',
			`<w:sdt><w:sdtPr><w:id w:val="12"/></w:sdtPr><w:sdtContent>${paragraph(run('In a control'))}</w:sdtContent></w:sdt>`,
		);
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(withControl), [
			(model: DocumentModel) => {
				const index = findBlock(model, 'In a control');
				const block = paragraphAt(model, index);
				return withBlock(model, index, {
					...block,
					runs: [...block.runs, { text: 'X' }],
					contentControl: { ...block.contentControl!, tag: 'changed' },
				});
			},
		]);
		expect(bodySplicing.spliced).toBe(before);
		expect(spliced['word/document.xml']).toBe(full['word/document.xml']);
	});

	it('splices a body that follows a page colour, and keeps its other blocks as they were', async () => {
		// LibreOffice and Word write w:background before w:body (2232, 139, 74): the full path
		// reserialised every paragraph (&apos; -> ', empty runs) for one typed letter.
		const coloured = DOCUMENT.replace(
			'<w:body>',
			'<w:background w:color="FFFFCC"/><w:body>',
		).replace(run('Title text'), `${run('Title text')}<w:r><w:rPr/></w:r>${run('l&apos;été')}`);
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(coloured), [
			EDITS['types into the last paragraph']!,
		]);
		expect(bodySplicing.spliced).toBe(before + 1);
		const xml = spliced['word/document.xml']!;
		expect(canonical(xml)).toBe(canonical(full['word/document.xml']!));
		const last = coloured.indexOf(paragraph(run('Last paragraph')));
		expect(xml.startsWith(coloured.slice(0, last))).toBe(true);
		expect(xml).toContain('<w:background w:color="FFFFCC"/>');
	});

	const fresh = (id: string, text: string): Paragraph => ({
		type: 'paragraph',
		id,
		runs: [{ text }],
	});
	const insertAt =
		(at: (model: DocumentModel) => number, ...added: Paragraph[]): Edit =>
		(model) => {
			const blocks = model.blocks.slice();
			blocks.splice(at(model), 0, ...added);
			return { ...model, blocks };
		};
	const removeAt =
		(at: (model: DocumentModel) => number, count = 1): Edit =>
		(model) => {
			const blocks = model.blocks.slice();
			blocks.splice(at(model), count);
			return { ...model, blocks };
		};
	const ADDED_OR_REMOVED: Record<string, Edit> = {
		'removes the last paragraph': removeAt((model) => model.blocks.length - 1),
		'removes the first paragraph': removeAt(() => 0),
		'removes the table': removeAt((model) => model.blocks.findIndex((b) => b.type === 'table')),
		'removes two paragraphs inside a spanning comment': removeAt(
			(model) => findBlock(model, 'Inside the comment'),
			2,
		),
		'splits a paragraph (Enter)': (model) =>
			insertAt(
				(m) => findBlock(m, 'Title text') + 1,
				fresh('p-new', 'second half'),
			)(typeInto('Title text', '')(model)),
		'adds a paragraph at the start': insertAt(() => 0, fresh('p-new', 'First')),
		'adds paragraphs at the end': insertAt(
			(model) => model.blocks.length,
			fresh('p-new', 'Last one'),
			fresh('p-new2', 'Last two'),
		),
		'adds a paragraph after the table': insertAt(
			(model) => model.blocks.findIndex((b) => b.type === 'table') + 1,
			fresh('p-new', 'Below the table'),
		),
		'adds a paragraph and types far away': (model) =>
			insertAt(() => 1, fresh('p-new', 'Second'))(typeInto('Last paragraph')(model)),
	};
	for (const [name, edit] of Object.entries(ADDED_OR_REMOVED))
		it(`${name}: splices it as a full save does, keeping the other blocks as they were`, async () => {
			// Enter or Backspace across paragraphs sent every save down the full path, which
			// reserialised all of document.xml.
			const before = bodySplicing.spliced;
			const { spliced, full } = await bothWays(await fixture(), [edit]);
			expect(bodySplicing.spliced).toBe(before + 1);
			expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
			for (const part of Object.keys(full))
				if (part !== 'word/document.xml') expect(spliced[part], part).toBe(full[part]);
		});

	it('keeps the id of a bookmark whose start is outside the blocks it rewrites', async () => {
		// Deleting the paragraph a bookmark ends in moves the end to the next paragraph. The writer
		// read bookmark ids from the blocks it was given only, so that end took an id no start has.
		const marked = DOCUMENT.replace(
			run('Title text'),
			`<w:bookmarkStart w:id="40" w:name="Far"/>${run('Title text')}`,
		).replace(run('With a picture '), `${run('With a picture ')}<w:bookmarkEnd w:id="40"/>`);
		const moveEnd: Edit = (model) => {
			const index = findBlock(model, 'Last paragraph');
			const block = paragraphAt(model, index);
			const anchors = [...(block.bookmarkAnchors?.anchors ?? [])];
			anchors.push({ name: 'Far', edge: 'end', offset: 0 });
			const moved = withBlock(model, index, {
				...block,
				bookmarkAnchors: paragraphAnchors(block.runs, anchors),
			});
			return removeAt(() => findBlock(moved, 'With a picture'))(moved);
		};
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(marked), [moveEnd]);
		expect(bodySplicing.spliced).toBe(before + 1);
		const xml = spliced['word/document.xml']!;
		expect(canonical(xml)).toBe(canonical(full['word/document.xml']!));
		expect(xml).toContain('<w:bookmarkStart w:id="40" w:name="Far"/>');
		expect(xml).toMatch(/<w:bookmarkEnd w:id="40"\/>(<w:r [^>]*>)?<w:t[^>]*>Last paragraph/);
	});

	it('splices a block moved within the stretch it rewrites, as a full save does', async () => {
		const before = bodySplicing.spliced;
		const { spliced, full } = await bothWays(await fixture(), [
			(model) => {
				const blocks = model.blocks.slice(1);
				blocks.splice(4, 0, model.blocks[0]!);
				return { ...model, blocks: blocks.slice(0, -1) };
			},
		]);
		expect(bodySplicing.spliced).toBe(before + 1);
		expect(canonical(spliced['word/document.xml']!)).toBe(canonical(full['word/document.xml']!));
	});

	it('gives back the ids and drawing ids an abandoned attempt took', () => {
		const ids = new ReplayableIds(seeded());
		const reference = seeded();
		const expected = [reference.next(), reference.next(), reference.next()];
		expect(ids.next()).toBe(expected[0]);
		const mark = ids.mark();
		ids.next();
		ids.next();
		ids.rollback(mark);
		expect([ids.next(), ids.next()]).toEqual(expected.slice(1));
		const drawings = new DocPrIdAllocator();
		drawings.reserve(4);
		const restore = drawings.checkpoint();
		expect(drawings.next()).toBe('5');
		restore();
		expect(drawings.next()).toBe('5');
	});
});

describe('saving a header or footer edit', () => {
	it('splices the body and keeps document.xml as it was', async () => {
		const { letterheadFixture } = await import('./test-support/letterhead-fixture');
		const bytes = await letterheadFixture();
		const loaded = await loadDocx(bytes);
		const header = loaded.model.sections?.[0]?.headers?.first;
		const first = header?.blocks[0];
		if (!header || first?.type !== 'paragraph') throw new Error('Expected a header paragraph');
		const before = bodySplicing.spliced;
		const edited: DocumentModel = {
			...loaded.model,
			sections: loaded.model.sections!.map((section, index) =>
				index
					? section
					: {
							...section,
							headers: {
								...section.headers,
								first: {
									...header,
									blocks: [
										{ ...first, runs: [...first.runs, { text: ' edited' }] },
										...header.blocks.slice(1),
									],
								},
							},
						},
			),
		};
		const parts = await partsOf(await loaded.save(edited, undefined, { now, ids: seeded() }));
		const source = await partsOf(bytes);
		expect(bodySplicing.spliced).toBe(before + 1);
		expect(parts['word/header1.xml']).toContain('edited');
		expect(canonical(parts['word/document.xml']!)).toBe(canonical(source['word/document.xml']!));
	});
});
