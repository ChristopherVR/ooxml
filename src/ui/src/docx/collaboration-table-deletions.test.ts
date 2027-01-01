// @vitest-environment jsdom
import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { TextSelection } from 'prosemirror-state';
import { createMemoryHub } from 'ooxml-core/collab';
import { loadDocx, twips } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { room, agree, settle, type Editor } from './__fixtures__/collaboration-crossings';
import {
	run,
	deleteRange,
	press,
	viewOf,
	rowsOf,
	tableOf,
	setUpTableEditors,
	mount,
	enterRoom,
	caretIn,
	type,
} from './__fixtures__/collaboration-tables';

setUpTableEditors();

async function check(expected: readonly string[], ...editors: Editor[]) {
	// After the initial exchange the hub delivers edits synchronously. Give
	// the grid repair a turn without forcing another round of resyncs.
	await new Promise((resolve) => setTimeout(resolve, 0));
	for (const editor of editors) {
		const view = viewOf(editor);
		expect(view.state.doc.eq(viewOf(editors[0]!).state.doc)).toBe(true);
		expect(rowsOf(editor)).toEqual(expected);
		if (expected.length) {
			expect(JSON.parse(tableOf(editor)!.attrs.grid)).toHaveLength(expected[0]!.split('|').length);
		} else {
			expect(tableOf(editor)).toBeUndefined();
			expect(view.dom.querySelector('table')).toBeNull();
			const { model } = await loadDocx(await editor.saveBytes());
			expect(model.blocks.map((block) => block.type)).toEqual(['paragraph', 'paragraph']);
		}
	}
}

for (const [command, other, first, second] of [
	['deleteRow', 'a2', ['a1|b1'], ['a2|b2']],
	['deleteColumn', 'b1', ['a1', 'a2'], ['b1', 'b2']],
] as const) {
	it.each([false, true])(
		`undoes each simultaneous ${command} separately (reverse %s)`,
		async (reverse) => {
			const pair = room(reverse);
			const { column: a, row: b } = pair;
			pair.partition();
			run(a, 'a1', command);
			run(b, other, command);
			expect(rowsOf(a)).toEqual(second);
			expect(rowsOf(b)).toEqual(first);
			pair.unblock();
			await settle(a, b);
			const reader = pair.reader();
			await check([], a, b, reader);
			press(a, 'Mod-z');
			await agree([...first], a, b, reader);
			press(b, 'Mod-z');
			await check(['a1|b1', 'a2|b2'], a, b, reader);
			press(a, 'Mod-y');
			await check(second, a, b, reader);
			press(b, 'Mod-y');
			await check([], a, b, reader);
			press(b, 'Mod-z');
			await check(second, a, b, reader);
			press(a, 'Mod-z');
			await agree(['a1|b1', 'a2|b2'], a, b, reader);
		},
	);
}

it('restores a range of rows with a hidden cell in a deleted column', async () => {
	const pair = room();
	const { column: a, row: b } = pair;
	pair.cross(true);
	pair.unblock();
	await settle(a, b);
	expect(rowsOf(a)).toEqual(['COLa1', 'ROW', 'a2']);
	pair.partition();
	deleteRange(a, 'COLa1', 'ROW', 'deleteRow');
	run(b, 'a2', 'deleteRow');
	pair.unblock();
	await settle(a, b);
	await check([], a, b);
	press(b, 'Mod-z');
	await check(['a2'], a, b);
	press(a, 'Mod-z');
	await agree(['COLa1', 'ROW', 'a2'], a, b, pair.reader());
});

it('keeps a late row and an independent undo of each earlier row', async () => {
	const pair = room();
	const { column: a, row: b } = pair;
	const c = pair.reader();
	pair.partition();
	run(a, 'a1', 'deleteRow');
	run(b, 'a2', 'deleteRow');
	run(c, 'b1', 'rowAfter');
	type(c, '', 'middle');
	Y.applyUpdate(pair.left.doc, Y.encodeStateAsUpdate(pair.right.doc));
	expect(tableOf(a)).toBeUndefined();
	press(a, 'Mod-z');
	expect(rowsOf(a)).toEqual(['a1|b1']);
	pair.unblock();
	await agree(['a1|b1', 'middle|-'], a, b, c);
	press(b, 'Mod-z');
	await agree(['a1|b1', 'middle|-', 'a2|b2'], a, b, c, pair.reader());
});

it('keeps a restored comment and a caret after the table through independent offline undos', async () => {
	const pair = room();
	const { column: a, row: b } = pair;
	caretIn(a, 'a1');
	const view = viewOf(a);
	const from = view.state.selection.from;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, from + 2)));
	const binding = wordYjsPluginKey.getState(view.state)!;
	expect(binding.comments.add(view, 'Ada', 'Check this', () => 'row-comment')).not.toBeNull();
	await settle(a, b);
	pair.partition();
	run(a, 'a1', 'deleteRow');
	run(b, 'a2', 'deleteRow');
	pair.unblock();
	await settle(a, b);
	const c = pair.reader();
	type(c, 'After', 'Kept ');
	await settle(a, b, c);
	expect(viewOf(c).state.selection.$head.parent.textContent).toBe('Kept After');
	expect((await loadDocx(await c.saveBytes())).model.comments ?? []).toEqual([]);
	pair.partition();
	press(a, 'Mod-z');
	press(b, 'Mod-z');
	expect(rowsOf(a)).toEqual(['a1|b1']);
	expect(rowsOf(b)).toEqual(['a2|b2']);
	pair.unblock();
	await agree(['a1|b1', 'a2|b2'], a, b, c);
	const reader = viewOf(c);
	reader.dispatch(reader.state.tr.insertText('here '));
	await settle(a, b, c);
	for (const editor of [a, b, c, pair.reader()]) {
		expect(viewOf(editor).state.doc.textContent).toBe('Beforea1b1a2b2Kept here After');
		const { model } = await loadDocx(await editor.saveBytes());
		expect(model.comments?.map((comment) => comment.text)).toEqual(['Check this']);
		const restored = model.blocks.find((block) => block.type === 'table')!;
		expect(restored.rows[0]![0]!.paragraphs[0]!.runs[0]!.commentIds).toEqual([
			model.comments![0]!.id,
		]);
	}
});

it('respects an explicit table deletion when the other person undoes deleting a row', async () => {
	const pair = room();
	const { column: a, row: b } = pair;
	pair.partition();
	run(a, 'a1', 'deleteRow');
	run(b, 'b2', 'deleteTable');
	pair.unblock();
	await settle(a, b);
	press(a, 'Mod-z');
	const reader = pair.reader();
	await settle(a, b, reader);
	for (const editor of [a, b, reader]) {
		expect(tableOf(editor)).toBeUndefined();
		expect(
			(await loadDocx(await editor.saveBytes())).model.blocks.some(
				(block) => block.type === 'table',
			),
		).toBe(false);
	}
	press(b, 'Mod-z');
	await agree(['a1|b1', 'a2|b2'], a, b, reader);
});

it.each(['deleteRow', 'deleteColumn'] as const)(
	'keeps the caret and column widths when %s empties the entire body',
	async (command) => {
		let online = true;
		const hub = createMemoryHub({ filter: () => online });
		const a = mount(),
			b = mount();
		const left = enterRoom(hub, 1),
			right = enterRoom(hub, 2);
		for (const editor of [a, b]) {
			const model = editor.documentModel!;
			const table = model.blocks.find((block) => block.type === 'table')!;
			// The source can specify widths on the grid alone.
			table.grid = [twips(900), twips(2100)];
			for (const cell of table.rows.flat()) delete cell.widthTwips;
			editor.documentModel = { ...model, blocks: [table] };
		}
		a.startYjsCollaboration(left, { documentId: 'source', initializeIfEmpty: true });
		b.startYjsCollaboration(right, { documentId: 'source' });
		online = false;
		const rows = command === 'deleteRow';
		run(a, 'a1', command);
		run(b, rows ? 'a2' : 'b1', command);
		online = true;
		await settle(a, b);
		for (const editor of [a, b]) {
			expect(tableOf(editor)).toBeUndefined();
			expect(viewOf(editor).state.selection.$head.parent.type.name).toBe('paragraph');
			const { model } = await loadDocx(await editor.saveBytes());
			expect(model.blocks.map((block) => block.type)).toEqual(['paragraph']);
		}
		press(a, 'Mod-z');
		await agree(rows ? ['a1|b1'] : ['a1', 'a2'], a, b);
		for (const editor of [a, b]) {
			expect(viewOf(editor).state.selection.$head.parent.type.name).toBe('paragraph');
			expect(viewOf(editor).state.selection.empty).toBe(true);
		}
		expect(JSON.parse(tableOf(a)!.attrs.grid)).toEqual(rows ? [900, 2100] : [900]);
		expect(viewOf(a).state.doc.childCount).toBe(1);
		press(a, 'Mod-y');
		await settle(a, b);
		const reader = mount();
		reader.startYjsCollaboration(enterRoom(hub, 3), { documentId: 'source' });
		type(reader, '', 'Keep');
		press(b, 'Mod-z');
		await agree(rows ? ['a2|b2'] : ['b1', 'b2'], a, b, reader);
		expect(JSON.parse(tableOf(a)!.attrs.grid)).toEqual(rows ? [900, 2100] : [2100]);
		expect(viewOf(a).state.doc.textContent).toBe(rows ? 'a2b2Keep' : 'b1b2Keep');
		press(a, 'Mod-z');
		await check(['a1|b1', 'a2|b2'], a, b, reader);
		const { model } = await loadDocx(await reader.saveBytes());
		expect(model.blocks.find((block) => block.type === 'table')?.grid).toEqual([900, 2100]);
		if (!rows) {
			// An intervening insertion changes the position of both original columns.
			press(a, 'Mod-y');
			await agree(['b1', 'b2'], a, b, reader);
			run(reader, 'b1', 'columnBefore');
			type(reader, '', 'New');
			await settle(a, b, reader);
			const [width] = JSON.parse(tableOf(reader)!.attrs.grid);
			expect(width).toBeGreaterThan(0);
			press(a, 'Mod-z');
			await agree(['New|a1|b1', '-|a2|b2'], a, b, reader);
			const reopened = await loadDocx(await reader.saveBytes());
			expect(reopened.model.blocks.find((block) => block.type === 'table')?.grid).toEqual([
				width,
				900,
				2100,
			]);
		}
	},
);
