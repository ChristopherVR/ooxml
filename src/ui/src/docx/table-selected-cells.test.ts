// @vitest-environment jsdom
// Table edits with several cells selected: as many rows and columns as are selected are inserted,
// and a dragged border moves for those cells only. The core rules against Word's own results are in
// ooxml-core's table-column-edits.test.ts.
import { loadWordTableTools, rejectAllChanges } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import { describe, expect, it } from 'vitest';
import { setUpEditors } from './__fixtures__/picture-stories';
import {
	at,
	firstTable,
	FOUR,
	NEXT,
	openBody,
	p,
	select,
	shown,
	START,
	tbl,
	tc,
} from './__fixtures__/table-stories';
import { executeTableCommand, type TableCommand } from './table-commands';
import { applyColumnMove, draggedRows, rowsResizeReason } from './table-resize-edit';

setUpEditors();

describe('inserting beside selected cells', () => {
	it.each<[TableCommand, string[]]>([
		['rowBefore', [' ', ' ', 'A B', 'C D']],
		['rowAfter', ['A B', 'C D', ' ', ' ']],
		['columnBefore', ['  A B', '  C D']],
		['columnAfter', ['A B  ', 'C D  ']],
	])('%s adds as many as are selected, in one undo step', async (command, rows) => {
		const { view, save } = await openBody(FOUR + p('z'));
		select(view, at(view, 'A'), at(view, 'D', true));
		executeTableCommand(view, command);
		expect(shown(await save())).toEqual([rows, 'z']);
		undo(view.state, view.dispatch);
		expect(shown(await save())).toEqual([['A B', 'C D'], 'z']);
	});

	it('tracks every new row', async () => {
		const { view, save } = await openBody(FOUR + p('z'), true);
		select(view, at(view, 'A'), at(view, 'C', true));
		executeTableCommand(view, 'rowAfter');
		expect(shown(await save())).toEqual([['A B', 'C D', '+ ', '+ '], 'z']);
		rejectAllChanges(view);
		expect(shown(await save())).toEqual([['A B', 'C D'], 'z']);
	});

	it('adds one for a cursor', async () => {
		const { view, save } = await openBody(FOUR + p('z'));
		select(view, at(view, 'A'));
		executeTableCommand(view, 'columnBefore');
		executeTableCommand(view, 'rowBefore');
		expect(shown(await save())).toEqual([['  ', ' A B', ' C D'], 'z']);
	});
});

describe('dragging the border of selected cells', () => {
	const THREE = tbl(
		tc(p('A')) + tc(p('B'), START),
		tc(p('C')) + tc(p(), NEXT),
		tc(p('E')) + tc(p(), NEXT),
	);
	const open = async (body: string, from: string, to: string) => {
		const opened = await openBody(body + p('z'));
		const { view, core } = opened;
		select(view, at(view, from), at(view, to, from !== to));
		return { ...opened, rows: draggedRows(core, firstTable(view.state.doc), 1, 0) };
	};
	const grid = (xml: string) =>
		[...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));

	it('moves it in their rows, and parts a merge that no longer lines up', async () => {
		const { view, core, rows, save, xml } = await open(THREE, 'A', 'C');
		expect([...rows!]).toEqual([0, 1]);
		const before = view.state.doc;
		const drag = { edge: 1, deltaTwips: 300, mode: 'neighbour', rows } as const;
		const tools = await loadWordTableTools();
		expect(applyColumnMove(core, tools, firstTable(before), drag)).toBe(true);
		expect(grid(await xml())).toEqual([2000, 300, 1700]);
		expect(shown(await save())).toEqual([['A B^', 'C |', 'E '], 'z']);
		undo(view.state, view.dispatch);
		expect(view.state.doc.eq(before)).toBe(true);
	});

	it('keeps them selected for the next drag', async () => {
		const plain = tbl(tc(p('A')) + tc(p('B')), tc(p('C')) + tc(p('D')), tc(p('E')) + tc(p('F')));
		const { view, core, rows } = await open(plain, 'A', 'C');
		const tools = await loadWordTableTools();
		const drag = { edge: 1, deltaTwips: 300, mode: 'neighbour', rows } as const;
		applyColumnMove(core, tools, firstTable(view.state.doc), drag);
		const { from, to } = view.state.selection;
		expect([from, to]).toEqual([at(view, 'A'), at(view, 'C', true)]);
		expect([...draggedRows(core, firstTable(view.state.doc), 2, 0)!]).toEqual([0, 1]);
	});

	it('is the whole border with a cursor, for a whole column, and beside other rows', async () => {
		expect((await open(FOUR, 'A', 'A')).rows).toBeUndefined();
		expect((await open(FOUR, 'A', 'C')).rows).toBeUndefined();
		const { core, view } = await open(THREE, 'A', 'C');
		expect(draggedRows(core, firstTable(view.state.doc), 1, 2)).toBeUndefined();
	});

	it('says that it cannot while changes are tracked', async () => {
		const { core, view } = await open(THREE, 'A', 'C');
		expect(rowsResizeReason(core)).toBeUndefined();
		view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
		expect(rowsResizeReason(core)).toBe('tableTab.resizeCells');
	});
});
