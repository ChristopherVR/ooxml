// Which text an editable range (`w:permStart` .. `w:permEnd`) opens, for every place its markers can
// stand: a protected document must never let people edit more than the file says.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { documentParagraphs } from './cell-blocks';
import type { Block, DocumentModel, Paragraph, Table } from './model';
import { loadDocx } from './parse';
import { acceptRevision } from './revision-commands';
import { deleteColumns, insertColumn, insertRow } from './table-structure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (inner: string, props = '') => `<w:tc><w:tcPr>${props}</w:tcPr>${inner}</w:tc>`;
const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const tbl = (...rows: string[]) =>
	`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`;
const sdt = (inner: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const start = (attributes = '', id = 1) =>
	`<w:permStart w:id="${id}" w:edGrp="everyone"${attributes && ` ${attributes}`}/>`;
const end = (attributes = '', id = 1) =>
	`<w:permEnd w:id="${id}"${attributes && ` ${attributes}`}/>`;

async function load(body: string, stories: Record<string, string> = {}) {
	const zip = new JSZip();
	const names = Object.keys(stories);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names
			.map((name) => `<Relationship Id="r_${name}" Type="${R}/${name}" Target="${name}.xml"/>`)
			.join('')}</Relationships>`,
	);
	for (const [name, xml] of Object.entries(stories)) zip.file(`word/${name}.xml`, xml);
	const references = names
		.filter((name) => name === 'header' || name === 'footer')
		.map((name) => `<w:${name}Reference w:type="default" r:id="r_${name}"/>`)
		.join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${references}</w:sectPr></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const textOf = (paragraph: Paragraph) => paragraph.runs.map((run) => run.text).join('');
/** The text each paragraph opens, by the paragraph's text; an empty range counts as an opening. */
function open(blocks: readonly Block[]): Record<string, string[]> {
	return Object.fromEntries(
		documentParagraphs(blocks).flatMap((paragraph) => {
			const text = textOf(paragraph);
			const ranges = paragraph.permissions ?? [];
			return ranges.length ? [[text, ranges.map(({ from, to }) => text.slice(from, to))]] : [];
		}),
	);
}
const opened = async (body: string) => open((await load(body)).model.blocks);
/** The names of the paragraphs that are open, all of them from end to end. */
const whole = (...names: string[]) => Object.fromEntries(names.map((name) => [name, [name]]));

describe('where an editable range ends and starts', () => {
	const [a, b, c, d] = [p('a'), p('b'), p('c'), p('d')];
	const after = p('after');
	it.each<[string, string, string[]]>([
		['between rows, an end', start() + tbl(tr(tc(a)) + end(), tr(tc(b))) + after, ['a']],
		['between rows, a start', tbl(tr(tc(a)) + start(), tr(tc(b))) + end() + after, ['b']],
		['between cells, an end', start() + tbl(tr(tc(a) + end(), tc(b)), tr(tc(c))) + after, ['a']],
		[
			'between cells, a start',
			tbl(tr(tc(a) + start(), tc(b)), tr(tc(c))) + end() + after,
			['b', 'c'],
		],
		['in a cell, an end', start() + tbl(tr(tc(a + end() + b), tc(c))) + after, ['a']],
		['in a cell, a start', tbl(tr(tc(a + start() + b), tc(c))) + end() + after, ['b', 'c']],
		['before the rows, a start', tbl(start() + tr(tc(a)), tr(tc(b)) + end()) + after, ['a', 'b']],
		['in a block control, an end', start() + sdt(a + end() + b) + after, ['a']],
		['in a block control, a start', a + sdt(b + start() + c) + end() + after, ['c']],
		['in a row control, an end', start() + tbl(sdt(tr(tc(a)) + end() + tr(tc(b)))) + after, ['a']],
		['in a cell control, an end', start() + tbl(tr(sdt(tc(a) + end() + tc(b)))) + after, ['a']],
		["in a cell's control, an end", start() + tbl(tr(tc(sdt(a + end() + b)))) + after, ['a']],
		[
			'in custom XML around rows, an end',
			start() +
				tbl(`<w:customXml w:element="e">${tr(tc(a))}${end()}</w:customXml>`, tr(tc(b))) +
				after,
			['a'],
		],
		[
			'in custom XML around paragraphs the model leaves out, an end',
			`${start()}${a}<w:customXml w:element="e">${b}${end()}</w:customXml>${after}`,
			['a'],
		],
		[
			'in a nested table, an end',
			start() + tbl(tr(tc(a + tbl(tr(tc(b)) + end(), tr(tc(c))) + d))) + after,
			['a', 'b'],
		],
		[
			'around a nested table',
			tbl(tr(tc(a + start() + tbl(tr(tc(b)), tr(tc(c))) + end() + d))) + after,
			['b', 'c'],
		],
		['before a table that follows text', a + start() + tbl(tr(tc(b))) + end() + after, ['b']],
	])('%s', async (_name, body, names) => {
		expect(await opened(body)).toEqual(whole(...names));
	});

	it('does not open the end of the paragraph before a start between blocks', async () => {
		expect(await opened(p('locked') + start() + p('open') + end())).toEqual(whole('open'));
	});
});

describe('a range whose extent cannot be read', () => {
	it.each<[string, string]>([
		['a start without an end', start() + p('a') + tbl(tr(tc(p('b')))) + p('c')],
		[
			'a start without an end, in a paragraph',
			`<w:p>${start()}<w:r><w:t>a</w:t></w:r></w:p>${p('b')}`,
		],
		['an end before its start', end() + p('a') + start() + p('b')],
		['an end with another id', start() + p('a') + end('', 2) + p('b')],
		[
			'an end in a text box',
			`${start()}${p('a')}<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${p('box')}${end()}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`,
		],
		[
			'two starts for different people',
			start() + p('a') + '<w:permStart w:id="1" w:ed="Ada"/>' + p('b') + end(),
		],
	])('%s opens nothing', async (_name, body) => {
		expect(await opened(body)).toEqual({});
	});

	it('takes the shorter of two starts with one end', async () => {
		expect(await opened(start() + p('a') + start() + p('b') + end() + p('c') + end())).toEqual(
			whole('b'),
		);
	});

	it('closes a paragraph whose content cannot be placed', async () => {
		const odd = (marker: string) =>
			`<w:p><w:r><w:t>x</w:t></w:r>${marker}<w:r><w:t>y</w:t><w:unknown/></w:r></w:p>`;
		const { model } = await load(start() + p('a') + odd(end()) + p('b'));
		const [first, second, third] = model.blocks as Paragraph[];
		expect(first!.permissions).toMatchObject([{ from: 0, to: 1 }]);
		expect(second!.permissions ?? []).toMatchObject([{ from: 0, to: 0 }]);
		expect(third!.permissions).toBeUndefined();
	});
});

describe('w:colFirst and w:colLast', () => {
	const grid = (first: string, last = '', extra = '') =>
		tbl(
			first + tr(tc(p('a0')), tc(p('a1')), tc(p('a2'))),
			tr(tc(p('b0')), tc(p('b1')), tc(p('b2'))) + last,
			tr(tc(p('c0')), tc(p('c1')), tc(p('c2'))) + extra,
		);
	const columns = (from: number | string, to: number | string) =>
		start(`w:colFirst="${from}" w:colLast="${to}"`);
	it('opens only those columns of the rows it covers', async () => {
		expect(await opened(grid(columns(1, 1), end()) + p('after'))).toEqual(whole('a1', 'b1'));
		expect(await opened(grid(columns(0, 1), end()) + p('after'))).toEqual(
			whole('a0', 'a1', 'b0', 'b1'),
		);
	});

	it('reads the start Word puts in the first cell, and an end after the table', async () => {
		const first = `<w:p>${columns(1, 2)}<w:r><w:t>a0</w:t></w:r></w:p>`;
		const body = tbl(
			tr(tc(first), tc(p('a1')), tc(p('a2'))),
			tr(tc(p('b0')), tc(p('b1')), tc(p('b2'))),
		);
		expect(await opened(body + end() + p('after'))).toEqual(whole('a1', 'a2', 'b1', 'b2'));
		expect(await opened(`${body}${p('after')}${end()}`)).toEqual(whole('a1', 'a2', 'b1', 'b2'));
	});

	it('opens a nested table with the cell that holds it', async () => {
		const nested = tbl(tr(tc(p('n0')), tc(p('n1'))));
		const body = tbl(
			columns(1, 1) +
				tr(tc(nested + p('a0')), tc(tbl(tr(tc(p('m0')), tc(p('m1')))) + p('a1'))) +
				end(),
		);
		expect(await opened(body)).toEqual(whole('m0', 'm1', 'a1'));
	});

	it('leaves out a merged cell that reaches outside the columns, and one that may be another', async () => {
		const wide = '<w:gridSpan w:val="2"/>';
		const body = tbl(
			columns(1, 1) + tr(tc(p('a01'), wide), tc(p('a2'))),
			tr(tc(p('b0')), tc(p('b12'), wide)),
			tr(tc(p('c0')), tc(p('c1')), tc(p('c2'))) + end(),
		);
		expect(await opened(body)).toEqual(whole('c1'));
	});

	it.each([
		['one of the two', `w:colFirst="1"`],
		['the other', `w:colLast="1"`],
		['a number that is none', `w:colFirst="x" w:colLast="1"`],
		['columns in the wrong order', `w:colFirst="2" w:colLast="1"`],
	])('opens nothing for %s', async (_name, attributes) => {
		expect(await opened(grid(start(attributes), end()))).toEqual({});
	});

	it('opens nothing for columns outside a table', async () => {
		expect(await opened(columns(0, 0) + p('a') + end())).toEqual({});
	});
});

describe('w:displacedByCustomXml', () => {
	it('reads a marker beside the tag that displaced it', async () => {
		const next = 'w:displacedByCustomXml="next"';
		const prev = 'w:displacedByCustomXml="prev"';
		expect(await opened(start(next) + sdt(p('a')) + end(prev) + p('b'))).toEqual(whole('a'));
		expect(await opened(p('0') + sdt(start(prev) + p('a') + end(next)) + p('b'))).toEqual(
			whole('a'),
		);
		expect(
			await opened(start(next) + '<w:proofErr w:type="gramStart"/>' + sdt(p('a')) + end()),
		).toEqual(whole('a'));
	});

	it.each([
		['a start', `${start('w:displacedByCustomXml="next"')}${p('a')}${sdt(p('b'))}${end()}`],
		['an end', `${start()}${sdt(p('a'))}${p('b')}${end('w:displacedByCustomXml="prev"')}`],
		['an unknown direction', `${start('w:displacedByCustomXml="up"')}${sdt(p('b'))}${end()}`],
	])('opens nothing when text stands between %s and that tag', async (_name, body) => {
		expect(await opened(body)).toEqual({});
	});
});

describe('a run of displaced markers', () => {
	it('reads each one by the tag at its own end of the run', async () => {
		const next = 'w:displacedByCustomXml="next"';
		const prev = 'w:displacedByCustomXml="prev"';
		const run = start(next, 1) + start(prev, 2) + start(next, 3);
		const ends = end('', 1) + end('', 2) + end('', 3);
		expect((await load(run + sdt(p('a')) + ends)).model.blocks[0]).toMatchObject({
			permissions: [{ id: '1' }, { id: '3' }],
		});
		expect((await load(sdt(p('0')) + run + p('a') + ends)).model.blocks[1]).toMatchObject({
			permissions: [{ id: '2' }],
		});
	});
});

describe('legacy horizontal merges', () => {
	const merge = (kind: string) => `<w:hMerge w:val="${kind}"/>`;
	it('ends in a table read from a normalised copy', async () => {
		const body = tbl(
			tr(tc(p('a'), merge('restart')), tc('<w:p/>', merge('continue'))) + end(),
			tr(tc(p('b'))),
		);
		expect(await opened(start() + body + p('after'))).toEqual(whole('a'));
	});

	it('opens nothing when the merge moves cells past a marker', async () => {
		const body = tbl(tr(tc(p('a'), merge('restart')) + end() + tc(p('hidden'), merge('continue'))));
		expect(await opened(start() + body + p('after'))).toEqual({});
	});
});

describe('headers, footers and notes', () => {
	const story = tbl(tr(tc(p('a'))) + end(), tr(tc(p('b')))) + p('c');
	const root = (tag: string, inner: string) => `<w:${tag} xmlns:w="${W}">${inner}</w:${tag}>`;
	const stories = {
		header: root('hdr', start() + story),
		footer: root('ftr', start() + story),
		footnotes: root('footnotes', `<w:footnote w:id="2">${start()}${story}</w:footnote>`),
		endnotes: root('endnotes', `<w:endnote w:id="2">${start()}${story}</w:endnote>`),
	};
	const blocks = (model: DocumentModel) =>
		[
			...(model.sections ?? []).flatMap(({ headers, footers }) => [
				headers?.default,
				footers?.default,
			]),
			model.footnotes?.find((note) => note.id === '2'),
			model.endnotes?.find((note) => note.id === '2'),
		].map((part) => part && open(part.blocks));

	it('reads the same extent there, and saves the markers as they were', async () => {
		const body = `${start()}${story}<w:p><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p>`;
		const loaded = await load(body, stories);
		expect(open(loaded.model.blocks)).toEqual(whole('a'));
		expect(blocks(loaded.model)).toEqual([whole('a'), whole('a'), whole('a'), whole('a')]);
		const saved = await JSZip.loadAsync(await loaded.save());
		for (const [name, xml] of Object.entries(stories))
			expect(await saved.file(`word/${name}.xml`)!.async('string'), name).toBe(xml);
		expect(await saved.file('word/document.xml')!.async('string')).toContain(story);
	});
});

describe('saving ranges beside markers that open nothing', () => {
	const xmlOf = async (bytes: Uint8Array) =>
		await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	const first = (model: DocumentModel) => documentParagraphs(model.blocks)[0]!;

	it('gives a new range an id no other marker has', async () => {
		// The pane does not see a start without an end, so it offers that id again.
		const loaded = await load(start() + p('a') + p('b'));
		documentParagraphs(loaded.model.blocks)[1]!.permissions = [
			{ id: '1', group: 'everyone', from: 0, to: 1 },
		];
		const saved = await loaded.save();
		expect(await xmlOf(saved)).toContain(start());
		expect(open((await loadDocx(saved)).model.blocks)).toEqual(whole('b'));
		expect(await xmlOf(saved)).toMatch(/<w:permStart w:id="2"/);
	});

	it('keeps the start of a column range in the first cell when that cell gets its own', async () => {
		const columns = start('w:colFirst="1" w:colLast="1"');
		const cell = `<w:p>${columns}<w:r><w:t>a0</w:t></w:r></w:p>`;
		const loaded = await load(tbl(tr(tc(cell), tc(p('a1')))) + end() + p('after'));
		first(loaded.model).permissions = [{ id: '5', group: 'everyone', from: 0, to: 2 }];
		const again = await loadDocx(await loaded.save());
		expect(open(again.model.blocks)).toEqual(whole('a0', 'a1'));
	});

	it('keeps an edited paragraph of a range that starts before it in that range', async () => {
		const loaded = await load(p('0') + start() + p('a') + end() + p('b'));
		documentParagraphs(loaded.model.blocks)[1]!.runs[0]!.text = 'abc';
		documentParagraphs(loaded.model.blocks)[1]!.permissions![0]!.to = 3;
		const saved = await loaded.save();
		expect((await xmlOf(saved)).match(/<w:perm/g)).toHaveLength(2);
		expect(open((await loadDocx(saved)).model.blocks)).toEqual(whole('abc'));
	});
});

describe('rows that change places', () => {
	it.each([
		['column 1', 'w:colFirst="1" w:colLast="1"', { a: ['a1'], b: ['b1'] }],
		['every column', '', { a: ['a0', 'a1'], b: ['b0', 'b1'] }],
	])('keep what a range over %s opens', async (_name, attributes, { a, b }) => {
		const loaded = await load(
			tbl(
				start(attributes) + tr(tc(p('a0')), tc(p('a1'))),
				tr(tc(p('b0')), tc(p('b1'))) + end(),
				tr(tc(p('c0')), tc(p('c1'))),
			) + p('after'),
		);
		expect(open(loaded.model.blocks)).toEqual(whole(...a, ...b));
		const [table, ...rest] = loaded.model.blocks;
		if (table?.type !== 'table') throw new Error('expected a table');
		const rows = [2, 0, 1].map((index) => table.rows[index]!);
		const saved = await loaded.save({ ...loaded.model, blocks: [{ ...table, rows }, ...rest] });
		expect(open((await loadDocx(saved)).model.blocks)).toEqual(whole(...a, ...b));
	});

	it('leave a start without an end as it is', async () => {
		const loaded = await load(start() + p('a') + p('b') + p('c'));
		const [a, b, c] = loaded.model.blocks;
		const saved = await loaded.save({ ...loaded.model, blocks: [b!, a!, c!] });
		expect(open((await loadDocx(saved)).model.blocks)).toEqual({});
	});
});

describe('table columns that are added or deleted', () => {
	let serial = 0;
	const newId = () => `new-${++serial}`;
	const columns = (first: number, last = first) =>
		start(`w:colFirst="${first}" w:colLast="${last}"`);
	const cells = (name: string, count: number) =>
		tr(...Array.from({ length: count }, (_, index) => tc(p(`${name}${index}`))));
	/** What is open once `edit` changed the first table of `body` and the file was saved. */
	async function saved(body: string, edit: (table: Table) => Table | undefined) {
		const loaded = await load(body + p('after'));
		const [table, ...rest] = loaded.model.blocks;
		if (table?.type !== 'table') throw new Error('expected a table');
		const next = edit(table);
		if (!next) throw new Error('the edit was refused');
		const bytes = await loaded.save({ ...loaded.model, blocks: [next, ...rest] });
		return open((await loadDocx(bytes)).model.blocks);
	}
	const wide = (rows: string) =>
		tbl(rows).replace(/(<w:gridCol w:w="2000"\/>)+/, '<w:gridCol w:w="2000"/>'.repeat(4));
	const ROW = wide(columns(2) + cells('c', 4)) + end();

	it.each<[string, (table: Table) => Table | undefined, string[]]>([
		['the first is deleted', (table) => deleteColumns(table, 0, 0), ['c2']],
		['the one before it is deleted', (table) => deleteColumns(table, 1, 1), ['c2']],
		['the column itself is deleted', (table) => deleteColumns(table, 2, 2), []],
		['the last is deleted', (table) => deleteColumns(table, 3, 3), ['c2']],
		['one is added at the start', (table) => insertColumn(table, 0, 'left', newId), ['c2']],
		['one is added before it', (table) => insertColumn(table, 2, 'left', newId), ['c2']],
		['one is added at the end', (table) => insertColumn(table, 3, 'right', newId), ['c2']],
	])('keep a range on its own column when %s', async (_name, edit, names) => {
		expect(await saved(ROW, edit)).toEqual(whole(...names));
	});

	it('open no row that is added below the range', async () => {
		expect(await saved(ROW, (table) => insertRow(table, 0, 'below', newId))).toEqual(whole('c2'));
	});

	it('open no cell that comes into columns the range had none in', async () => {
		const body = tbl(columns(3) + cells('c', 3)) + end();
		expect(await saved(body, (table) => insertColumn(table, 0, 'left', newId))).toEqual({});
	});

	it('leave the markers of a range over other tables as they open it', async () => {
		const body = tbl(cells('a', 3)) + start() + tbl(cells('b', 3)) + end();
		expect(await saved(body, (table) => deleteColumns(table, 0, 0))).toEqual(
			whole('b0', 'b1', 'b2'),
		);
	});
});

describe('a saved document with legacy horizontal merges', () => {
	const joined = (between = '') =>
		tr(
			tc(p('a'), '<w:hMerge w:val="restart"/>') + between,
			tc('<w:p/>', '<w:hMerge w:val="continue"/>'),
			tc(p('b')),
		);

	it.each(['before', 'after'])('keeps moved ranges when the table comes %s them', async (place) => {
		const table = tbl(joined());
		const range = start() + p('x') + p('y') + end() + p('z');
		const loaded = await load(place === 'before' ? table + range : range + table + p('after'));
		const at = place === 'before' ? 1 : 0;
		const blocks = [...loaded.model.blocks];
		blocks.splice(at, 2, blocks[at + 1]!, blocks[at]!);
		const saved = await loadDocx(await loaded.save({ ...loaded.model, blocks }));
		expect(open(saved.model.blocks)).toEqual(whole('x', 'y'));
	});

	it('keeps a range whose own table has them', async () => {
		const loaded = await load(start() + tbl(joined()) + p('x') + end() + p('y') + p('z'));
		const [table, x, y, z] = loaded.model.blocks;
		const blocks = [y!, table!, x!, z!];
		const saved = await loadDocx(await loaded.save({ ...loaded.model, blocks }));
		expect(open(saved.model.blocks)).toEqual(whole('a', 'b', 'x'));
	});

	it('opens nothing for a marker between joined cells, also once they are written as one', async () => {
		const loaded = await load(tbl(joined(start())) + p('x') + end() + p('after'));
		expect(open(loaded.model.blocks)).toEqual({});
		const [table, ...rest] = loaded.model.blocks;
		if (table?.type !== 'table') throw new Error('expected a table');
		const cell = table.rows[0]![0]!;
		const text = { ...cell.paragraphs[0]!, runs: [{ text: 'changed' }] };
		const rows = [[{ ...cell, paragraphs: [text] }, ...table.rows[0]!.slice(1)]];
		const saved = await loadDocx(
			await loaded.save({ ...loaded.model, blocks: [{ ...table, rows }, ...rest] }),
		);
		expect(open(saved.model.blocks)).toEqual({});
	});
});

describe('the ids that pair two markers', () => {
	const mark = (name: 'permStart' | 'permEnd', id: string) =>
		`<w:${name} w:id="${id}"${name === 'permStart' ? ' w:edGrp="everyone"' : ''}/>`;

	it.each([
		['1', '01'],
		['+1', '1'],
		['-0', '0'],
		['2147483647', '02147483647'],
	])('are numbers: %s ends at %s', async (from, to) => {
		const body = mark('permStart', from) + p('a') + mark('permEnd', to) + p('b');
		expect(await opened(body + mark('permEnd', from))).toEqual(whole('a'));
	});

	it.each(['', 'x', '1.0', '1e0', '0x1', '2147483648', '99999999999999999999'])(
		'open nothing when they are not whole numbers: "%s"',
		async (id) => {
			expect(await opened(mark('permStart', id) + p('a') + mark('permEnd', id))).toEqual({});
		},
	);

	it('are still numbers when the paragraphs of the range move', async () => {
		const loaded = await load(
			mark('permStart', '01') + p('a') + p('b') + mark('permEnd', '1') + p('c'),
		);
		const [a, b, c] = loaded.model.blocks;
		const saved = await loadDocx(await loaded.save({ ...loaded.model, blocks: [b!, a!, c!] }));
		expect(open(saved.model.blocks)).toEqual(whole('a', 'b'));
	});
});

describe('paragraphs that become one', () => {
	it('keep only their own text open when the mark between them is resolved', async () => {
		const mark = '<w:pPr><w:rPr><w:del w:id="7" w:author="A"/></w:rPr></w:pPr>';
		const loaded = await load(
			`<w:p>${mark}<w:r><w:t>LOCK</w:t></w:r></w:p><w:p>${start()}<w:r><w:t>open</w:t></w:r>${end()}<w:r><w:t>ED</w:t></w:r></w:p>`,
		);
		const accepted = acceptRevision(loaded.model, '7');
		expect(open(accepted.blocks)).toEqual({ LOCKopenED: ['open'] });
		expect(open((await loadDocx(await loaded.save(accepted))).model.blocks)).toEqual({
			LOCKopenED: ['open'],
		});
	});
});
