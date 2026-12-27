// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Table, type TableCell } from 'ooxml-core/docx';
import { tableStructureGuardPlugin, trackChangesPlugin } from 'ooxml-core/docx/ui';
import { history, redo, undo } from 'prosemirror-history';
import { Fragment } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';
import { canExecuteTableCommand, executeTableCommand, type TableCommand } from './table-commands';
import { tableAt } from './test-support';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (text: string, props = '') =>
	`<w:tc><w:tcPr>${props}</w:tcPr>${text ? p(text) : '<w:p/>'}</w:tc>`;
const w = (n: number) => `<w:tcW w:w="${n}" w:type="dxa"/>`;
const grid = (cols: number[]) =>
	`<w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join('')}</w:tblGrid>`;

/** A | B (A spans two columns) over C | D | E, with E merged down over F. */
const MERGED =
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/>${grid([2000, 2000, 2000])}` +
	`<w:tr>${tc('A', w(4000) + '<w:gridSpan w:val="2"/><w:noWrap/>')}${tc('B', w(2000) + '<w:vMerge w:val="restart"/>')}</w:tr>` +
	`<w:tr>${tc('C', w(2000))}${tc('D', w(2000))}${tc('', w(2000) + '<w:vMerge/>')}</w:tr>` +
	`</w:tbl><w:sectPr/></w:body></w:document>`;
const SIMPLE =
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/>${grid([2000, 2000])}` +
	`<w:tr>${tc('a', w(2000))}${tc('b', w(2000))}</w:tr><w:tr>${tc('c', w(2000))}${tc('d', w(2000))}</w:tr>` +
	`</w:tbl><w:sectPr/></w:body></w:document>`;
const INNER_OUTER = (inner: string) =>
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/>${grid([4000, 4000])}<w:tr>` +
	`<w:tc><w:tcPr>${w(4000)}</w:tcPr>${p('outer')}${inner}<w:p/></w:tc>${tc('B', w(4000))}</w:tr></w:tbl><w:sectPr/></w:body></w:document>`;

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

async function setup(xml: string, selectText: string, tracked = false) {
	const zip = new JSZip();
	zip.file('word/document.xml', xml);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const doc = modelToDoc(loaded.model);
	let at = -1;
	doc.descendants((node, pos) => {
		if (at < 0 && node.type === schema.nodes.paragraph && node.textContent === selectText)
			at = pos + 1;
		return at < 0;
	});
	const state = EditorState.create({
		doc,
		selection: TextSelection.create(doc, at),
		plugins: [
			history(),
			tableStructureGuardPlugin(),
			...(tracked
				? [
						trackChangesPlugin(
							() => 'Test User',
							() => true,
						),
					]
				: []),
			bookmarkAnchorsPlugin(),
		],
	});
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, { state });
	views.push(view);
	return { loaded, view };
}

/** The tables of the editor document laid out as text: `A:2`, `B^`, `|` for a continuation. */
function layout(table: Table): string[][] {
	const text = (cell: TableCell) =>
		cell.paragraphs
			.map((q) => q.runs.map((r) => r.text).join(''))
			.filter(Boolean)
			.join('/');
	return table.rows.map((row) =>
		row.map(
			(cell) =>
				`${text(cell)}${cell.gridSpan && cell.gridSpan > 1 ? `:${cell.gridSpan}` : ''}${
					cell.verticalMerge === 'restart' ? '^' : cell.verticalMerge === 'continue' ? '|' : ''
				}`,
		),
	);
}

async function roundTrip({ loaded, view }: Awaited<ReturnType<typeof setup>>) {
	const model = docToModel(view.state.doc, loaded.model);
	const bytes = await loaded.save(model);
	const xml =
		(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
	return { saved: tableAt((await loadDocx(bytes)).model.blocks, 0), xml, model };
}

describe('table commands on merged tables', () => {
	it('enables the row and column commands that used to be blocked', async () => {
		const { view } = await setup(MERGED, 'C');
		for (const action of ['rowBefore', 'rowAfter', 'deleteRow', 'columnAfter'] as TableCommand[])
			expect(canExecuteTableCommand(view, action), action).toBe(true);
	});

	it('inserts a row through the vertical merge and saves it', async () => {
		const ctx = await setup(MERGED, 'C');
		expect(executeTableCommand(ctx.view, 'rowBefore')).toBe(true);
		const { saved, xml } = await roundTrip(ctx);
		expect(layout(saved)).toEqual([
			['A:2', 'B^'],
			['', '', '|'],
			['C', 'D', '|'],
		]);
		expect(xml).toContain('<w:noWrap/>');
	});

	it('inserts a column through the merged cell as Word does: it moves aside as a whole', async () => {
		const ctx = await setup(MERGED, 'D');
		expect(canExecuteTableCommand(ctx.view, 'columnBefore')).toBe(true);
		expect(executeTableCommand(ctx.view, 'columnBefore')).toBe(true);
		const { saved, xml } = await roundTrip(ctx);
		expect(layout(saved)).toEqual([
			['', 'A:2', 'B^'],
			['C', '', 'D', '|'],
		]);
		expect(saved.grid).toEqual([2000, 2000, 2000, 2000]);
		expect(xml).not.toContain('w:gridAfter');
	});

	it('inserts as seen in a right-to-left table, and lets its set width grow', async () => {
		const turned = MERGED.replace('<w:tblPr/>', '<w:tblPr><w:bidiVisual/>TBLW</w:tblPr>');
		for (const [width, wanted] of [
			['w:w="6000" w:type="dxa"', 'w:w="8000" w:type="dxa"'],
			['w:w="3000" w:type="pct"', 'w:w="4000" w:type="pct"'],
			['w:w="4500" w:type="pct"', 'w:w="5000" w:type="pct"'],
		]) {
			const ctx = await setup(turned.replace('TBLW', `<w:tblW ${width}/>`), 'D');
			expect(executeTableCommand(ctx.view, 'columnBefore')).toBe(true);
			const { saved, xml } = await roundTrip(ctx);
			expect(layout(saved)).toEqual([
				['A:2', '', 'B^'],
				['C', 'D', '', '|'],
			]);
			expect(xml).toContain(`<w:tblW ${wanted}/>`);
		}
	});

	it('takes the cursor in a merged cell as in its first row, as Word does', async () => {
		const below = await setup(MERGED, 'B');
		expect(executeTableCommand(below.view, 'rowAfter')).toBe(true);
		expect(layout((await roundTrip(below)).saved)).toEqual([
			['A:2', 'B^'],
			[':2', '|'],
			['C', 'D', '|'],
		]);
		const deleted = await setup(MERGED, 'B');
		expect(executeTableCommand(deleted.view, 'deleteRow')).toBe(true);
		expect(layout((await roundTrip(deleted)).saved)).toEqual([['C', 'D', '']]);
	});

	it('does not extend a vertical merge when a row is added below its last row', async () => {
		const ctx = await setup(MERGED, 'C');
		expect(executeTableCommand(ctx.view, 'rowAfter')).toBe(true);
		expect(layout((await roundTrip(ctx)).saved)[2]).toEqual(['', '', '']);
	});

	it('undoes a structure command in one step', async () => {
		const ctx = await setup(MERGED, 'C');
		const before = ctx.view.state.doc;
		executeTableCommand(ctx.view, 'rowBefore');
		expect(ctx.view.state.doc.eq(before)).toBe(false);
		undo(ctx.view.state, ctx.view.dispatch);
		expect(ctx.view.state.doc.eq(before)).toBe(true);
	});

	describe('with a bookmark from D to the paragraph after the table', () => {
		const from = '<w:bookmarkStart w:id="1" w:name="Span"/>';
		const to = '<w:bookmarkEnd w:id="1"/>';
		const marked = (body: string, text: string) =>
			body
				.replace(p(text), p(text).replace('<w:p>', `<w:p>${from}`))
				.replace('<w:sectPr/>', `${p('After').replace('</w:p>', `${to}</w:p>`)}<w:sectPr/>`);
		const xml = marked(MERGED, 'D');
		/** The text of the paragraphs that hold the two edges in the saved file. */
		const edges = async (ctx: Awaited<ReturnType<typeof setup>>) => {
			const saved = await ctx.loaded.save(docToModel(ctx.view.state.doc, ctx.loaded.model));
			const written = await (
				await JSZip.loadAsync(saved)
			)
				.file('word/document.xml')!
				.async('string');
			const paragraphs = written.match(/<w:p>.*?<\/w:p>/gs) ?? [];
			return [from, to].map((edge) =>
				paragraphs
					.filter((each) => each.includes(edge))
					.map((each) => /<w:t>([^<]*)/.exec(each)?.[1]),
			);
		};

		it.each([false, true])(
			'keeps it when a row is added, undone and redone: tracked %s',
			async (tracked) => {
				const ctx = await setup(xml, 'C', tracked);
				expect(executeTableCommand(ctx.view, 'rowBefore')).toBe(true);
				expect(await edges(ctx)).toEqual([['D'], ['After']]);
				undo(ctx.view.state, ctx.view.dispatch);
				expect(await edges(ctx)).toEqual([['D'], ['After']]);
				redo(ctx.view.state, ctx.view.dispatch);
				expect(await edges(ctx)).toEqual([['D'], ['After']]);
			},
		);

		it.each([
			['deleteRow', 'merged', xml, 'D'],
			['deleteRow', 'plain', marked(SIMPLE, 'd'), 'd'],
			['deleteColumn', 'plain', marked(SIMPLE, 'd'), 'd'],
		] as [TableCommand, string, string, string][])(
			'starts it at the next text after %s of its first cell in a %s table',
			async (command, _kind, body, text) => {
				const ctx = await setup(body, text);
				expect(executeTableCommand(ctx.view, command)).toBe(true);
				expect(await edges(ctx)).toEqual([['After'], ['After']]);
				undo(ctx.view.state, ctx.view.dispatch);
				expect(await edges(ctx)).toEqual([[text], ['After']]);
			},
		);
	});

	it('deletes a column and a row', async () => {
		// Deleting column 1 takes the whole merged cell A, as Word does. The others close up, so the
		// cells of the vertical merge B no longer line up and come apart.
		const apart = await setup(MERGED, 'C');
		expect(executeTableCommand(apart.view, 'deleteColumn')).toBe(true);
		expect(layout((await roundTrip(apart)).saved)).toEqual([['B'], ['D', '']]);
		const column = await setup(MERGED, 'B');
		expect(executeTableCommand(column.view, 'deleteColumn')).toBe(true);
		expect(layout((await roundTrip(column)).saved)).toEqual([['A:2'], ['C', 'D']]);
		const row = await setup(MERGED, 'C');
		expect(executeTableCommand(row.view, 'deleteRow')).toBe(true);
		expect(layout((await roundTrip(row)).saved)).toEqual([['A:2', 'B']]);
	});

	it('merges the cells a selection spans', async () => {
		const ctx = await setup(MERGED, 'C');
		const { doc } = ctx.view.state;
		let from = -1;
		let to = -1;
		doc.descendants((node, pos) => {
			if (node.type !== schema.nodes.paragraph) return true;
			if (node.textContent === 'C') from = pos + 1;
			if (node.textContent === 'D') to = pos + 1;
			return false;
		});
		ctx.view.dispatch(ctx.view.state.tr.setSelection(TextSelection.create(doc, from, to)));
		expect(executeTableCommand(ctx.view, 'mergeCells')).toBe(true);
		expect(layout((await roundTrip(ctx)).saved)).toEqual([
			['A:2', 'B^'],
			['C/D:2', '|'],
		]);
	});

	it('splits a cell into columns', async () => {
		const ctx = await setup(MERGED, 'A');
		expect(executeTableCommand(ctx.view, 'splitCell', { rows: 1, columns: 2 })).toBe(true);
		expect(layout((await roundTrip(ctx)).saved)[0]).toEqual(['A', '', 'B^']);
	});

	it('guards the merged table against edits that are not structure commands', async () => {
		const ctx = await setup(MERGED, 'C');
		const before = ctx.view.state.doc;
		let from = -1;
		before.descendants((node, pos) => {
			if (from < 0 && node.type === schema.nodes.tableCell) from = pos;
			return from < 0;
		});
		const cell = before.nodeAt(from)!;
		ctx.view.dispatch(ctx.view.state.tr.delete(from, from + cell.nodeSize));
		expect(ctx.view.state.doc.eq(before)).toBe(true);
	});
});

describe('merge and split on a plain table', () => {
	it('merges two cells and saves the merged table', async () => {
		const ctx = await setup(SIMPLE, 'a');
		const { doc } = ctx.view.state;
		let to = -1;
		doc.descendants((node, pos) => {
			if (node.type === schema.nodes.paragraph && node.textContent === 'b') to = pos + 1;
			return to < 0;
		});
		ctx.view.dispatch(
			ctx.view.state.tr.setSelection(TextSelection.create(doc, ctx.view.state.selection.from, to)),
		);
		expect(canExecuteTableCommand(ctx.view, 'mergeCells')).toBe(true);
		expect(executeTableCommand(ctx.view, 'mergeCells')).toBe(true);
		expect(ctx.view.state.doc.child(0).attrs.structureEditable).toBe(false);
		const { saved } = await roundTrip(ctx);
		expect(layout(saved)).toEqual([['a/b:2'], ['c', 'd']]);
	});

	it('keeps plain tables on the rectangular row and column commands', async () => {
		const ctx = await setup(SIMPLE, 'a');
		expect(executeTableCommand(ctx.view, 'columnAfter')).toBe(true);
		expect(ctx.view.state.doc.child(0).attrs.structureEditable).toBe(true);
	});

	it('restores rectangular editing and drops the imported spans after splitting', async () => {
		const ctx = await setup(MERGED, 'A');
		const { view } = ctx;
		expect(executeTableCommand(view, 'splitCell')).toBe(true);
		expect(view.state.doc.child(0).attrs.structureEditable).toBe(false);
		const firstSplit = view.state.doc;
		const firstModel = docToModel(firstSplit, ctx.loaded.model);
		let start = -1;
		firstSplit.descendants((node, pos) => {
			if (node.type === schema.nodes.paragraph && node.textContent === 'B') start = pos + 1;
			return start < 0;
		});
		view.dispatch(view.state.tr.setSelection(TextSelection.create(firstSplit, start)));
		expect(executeTableCommand(view, 'splitCell')).toBe(true);
		expect(view.state.doc.child(0).attrs.structureEditable).toBe(true);
		const model = docToModel(view.state.doc, firstModel, firstSplit);
		expect(tableAt(model.blocks, 0).structureEditable).toBe(true);
		const bytes = await ctx.loaded.save(model);
		const reopened = tableAt((await loadDocx(bytes)).model.blocks, 0);
		expect(layout(reopened)).toEqual([
			['A', '', 'B'],
			['C', 'D', ''],
		]);
		expect(reopened.structureEditable).toBe(true);
	});

	it('saves redistributed paragraphs after merging and splitting a rectangular source', async () => {
		const { loaded, view } = await setup(SIMPLE, 'a');
		const { doc, selection } = view.state;
		let to = -1;
		doc.descendants((node, pos) => {
			if (node.type === schema.nodes.paragraph && node.textContent === 'c') to = pos + 1;
			return to < 0;
		});
		view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, selection.from, to)));
		expect(executeTableCommand(view, 'mergeCells')).toBe(true);
		const merged = view.state.doc;
		const mergedModel = docToModel(merged, loaded.model, doc);
		expect(executeTableCommand(view, 'splitCell')).toBe(true);
		const model = docToModel(view.state.doc, mergedModel, merged);
		const reopened = tableAt((await loadDocx(await loaded.save(model))).model.blocks, 0);
		expect(layout(reopened)).toEqual([
			['a/c', 'b'],
			['', 'd'],
		]);
		expect(reopened.structureEditable).toBe(true);
	});
});

describe('table commands on a nested table', () => {
	const INNER = `<w:tbl><w:tblPr/>${grid([2000, 2000])}<w:tr>${tc('i1', w(2000))}${tc('i2', w(2000))}</w:tr></w:tbl>`;

	it('puts the merge caret in the outer cell when it starts with a nested table', async () => {
		const outer = INNER_OUTER(INNER).replace(p('outer') + INNER, INNER + p('outer'));
		const { view } = await setup(outer, 'outer');
		const { doc, selection } = view.state;
		let to = -1;
		doc.descendants((node, pos) => {
			if (node.type === schema.nodes.paragraph && node.textContent === 'B') to = pos + 1;
			return to < 0;
		});
		view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, selection.from, to)));
		expect(executeTableCommand(view, 'mergeCells')).toBe(true);
		expect(view.state.selection).toBeInstanceOf(TextSelection);
		expect(view.state.selection.empty).toBe(true);
		expect(view.state.selection.$from.parent.textContent).toBe('outer');
		expect(view.state.selection.$from.parentOffset).toBe(0);
	});

	it('edits the inner table and leaves the outer table untouched', async () => {
		const ctx = await setup(INNER_OUTER(INNER), 'i1');
		expect(executeTableCommand(ctx.view, 'columnAfter')).toBe(true);
		expect(ctx.view.state.selection.$head.parent.textContent).toBe('i1');
		expect(executeTableCommand(ctx.view, 'rowAfter')).toBe(true);
		expect(ctx.view.state.selection.$head.parent.textContent).toBe('i1');
		const { saved } = await roundTrip(ctx);
		expect(saved.rows.map((row) => row.length)).toEqual([2]);
		expect(saved.grid).toEqual([4000, 4000]);
		const inner = saved.rows[0]![0]!.sourceBlocks!.find(
			(block): block is Table => block.type === 'table',
		)!;
		expect(layout(inner)).toEqual([
			['i1', '', 'i2'],
			['', '', ''],
		]);
		expect(inner.grid).toEqual([2000, 2000, 2000]);
	});

	it('keeps the nested table in one part when its cell is split', async () => {
		const ctx = await setup(INNER_OUTER(p('more') + INNER), 'outer');
		expect(executeTableCommand(ctx.view, 'splitCell', { rows: 1, columns: 2 })).toBe(true);
		const { saved, xml } = await roundTrip(ctx);
		expect(xml.match(/<w:t>i1<\/w:t>/g)).toHaveLength(1);
		const nested = saved.rows[0]!.map((each) =>
			Boolean(each.sourceBlocks?.some((block) => block.type === 'table')),
		);
		expect(nested).toEqual([true, false, false]);
	});

	it('merges cells of the inner table', async () => {
		const ctx = await setup(INNER_OUTER(INNER), 'i1');
		const { doc } = ctx.view.state;
		let to = -1;
		doc.descendants((node, pos) => {
			if (node.type === schema.nodes.paragraph && node.textContent === 'i2') to = pos + 1;
			return to < 0;
		});
		ctx.view.dispatch(
			ctx.view.state.tr.setSelection(TextSelection.create(doc, ctx.view.state.selection.from, to)),
		);
		expect(executeTableCommand(ctx.view, 'mergeCells')).toBe(true);
		const { saved } = await roundTrip(ctx);
		const inner = saved.rows[0]![0]!.sourceBlocks!.find(
			(block): block is Table => block.type === 'table',
		)!;
		expect(layout(inner)).toEqual([['i1/i2:2']]);
		expect(layout(saved)[0]![1]).toBe('B');
	});
});

describe('a row covered entirely by vertical merges', () => {
	const COVERED =
		`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/>${grid([2000, 2000])}` +
		`<w:tr>${tc('a', w(2000) + '<w:vMerge w:val="restart"/>')}${tc('b', w(2000) + '<w:vMerge w:val="restart"/>')}</w:tr>` +
		`<w:tr>${tc('', w(2000) + '<w:vMerge/>')}${tc('', w(2000) + '<w:vMerge/>')}</w:tr>` +
		`</w:tbl><w:sectPr/></w:body></w:document>`;

	it('opens as a row without cells and saves the merge again', async () => {
		const ctx = await setup(COVERED, 'a');
		const table = ctx.view.state.doc.firstChild!;
		expect(table.child(1).childCount).toBe(0);
		const { saved } = await roundTrip(ctx);
		expect(layout(saved)).toEqual([
			['a^', 'b^'],
			['|', '|'],
		]);
	});
});

it('saves no row that two people together left without cells', async () => {
	const { loaded, view } = await setup(SIMPLE, 'a');
	const [table] = view.state.doc.children;
	const empty = table!.child(0).copy();
	const rows = [empty, table!.child(1), empty];
	const doc = view.state.doc.copy(Fragment.from(table!.copy(Fragment.from(rows))));
	const { blocks } = docToModel(doc, loaded.model, view.state.doc);
	expect(layout(blocks[0] as Table)).toEqual([['c', 'd']]);
});
