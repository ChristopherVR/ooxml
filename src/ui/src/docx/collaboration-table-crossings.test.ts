// @vitest-environment jsdom
import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { createMemoryHub } from 'ooxml-core/collab';
import { loadDocx } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import {
	mount,
	enterRoom,
	type,
	run,
	rowsOf,
	tableOf,
	press,
	caretIn,
	viewOf,
	setUpTableEditors,
} from './__fixtures__/collaboration-tables';

setUpTableEditors();
type Editor = ReturnType<typeof mount>;
async function settle(...editors: Editor[]) {
	for (let i = 0; i < 3; i++) {
		for (const editor of editors) editor.resyncCollaboration();
		await new Promise((resolve) => setTimeout(resolve, 0));
	}
}
const complete = ['a1|COL|b1', 'ROW|-|-', 'a2|-|b2'];
async function agree(expected: string[], ...editors: Editor[]) {
	const width = expected[0]!.split('|').length;
	await settle(...editors);
	for (const editor of editors) {
		expect(rowsOf(editor)).toEqual(expected);
		expect(tableOf(editor)!.toJSON()).toEqual(tableOf(editors[0]!)!.toJSON());
		expect(JSON.parse(tableOf(editor)!.attrs.grid)).toHaveLength(width);
		const { model } = await loadDocx(await editor.saveBytes());
		const table = model.blocks.find((block) => block.type === 'table')!;
		// A concurrent deletion can leave an occupied cell outside the surviving grid.
		expect(table.grid).toHaveLength(Math.max(...expected.map((row) => row.split('|').length)));
		expect(
			table.rows.map((row) =>
				row
					.map(
						(cell) =>
							cell.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join(' ') || '-',
					)
					.join('|'),
			),
		).toEqual(expected);
	}
}

// When the row arrives, its author has not received the column change yet.
function room(reverse = false) {
	let blocked = false,
		partitioned = false;
	const hub = createMemoryHub({
		filter: (_data, from) => !partitioned && (!blocked || from !== 0),
	});
	const [a, b] = reverse ? ([6_000_002, 6_000_001] as const) : ([6_000_001, 6_000_002] as const);
	const left = enterRoom(hub, a),
		right = enterRoom(hub, b);
	const column = mount(),
		row = mount();
	column.startYjsCollaboration(left, { documentId: 'source', initializeIfEmpty: true });
	row.startYjsCollaboration(right, { documentId: 'source' });
	let client = 6_000_002;
	return {
		column,
		row,
		left,
		right,
		cross(remove = false, occupied = false, adjacent = false) {
			blocked = true;
			run(column, remove && !occupied ? 'b1' : 'a1', remove ? 'deleteColumn' : 'columnAfter');
			type(column, remove ? (occupied ? 'b1' : 'a1') : '', 'COL');
			if (adjacent) run(column, 'a1', 'columnAfter');
			run(row, 'b1', 'rowAfter');
			type(row, '', occupied ? 'occupied' : 'ROW');
			expect(rowsOf(row)).toEqual(['a1|b1', occupied ? 'occupied|-' : 'ROW|-', 'a2|b2']);
		},
		partition() {
			partitioned = true;
		},
		unblock() {
			blocked = false;
			partitioned = false;
		},
		reader() {
			const session = enterRoom(hub, ++client, b);
			const reader = mount();
			reader.startYjsCollaboration(session, { documentId: 'source' });
			return reader;
		},
	};
}
it('fits a new row to a concurrent column while both editors stay online', async () => {
	const pair = room();
	pair.cross();
	pair.unblock();
	await agree(complete, pair.column, pair.row, pair.reader());
});
it('repairs the row while its author is disconnected and adds no second cell on reconnect', async () => {
	const pair = room();
	pair.cross();
	pair.right.disconnect();
	pair.unblock();
	const reader = pair.reader();
	await agree(complete, pair.column, reader);
	expect(rowsOf(pair.row)).toEqual(['a1|b1', 'ROW|-', 'a2|b2']);
	pair.right.connect();
	await agree(complete, pair.column, pair.row, reader);
});
it('gives a new client a whole row when its author has closed the editor', async () => {
	const pair = room(true);
	pair.cross();
	pair.right.disconnect();
	pair.row.stopCollaboration(true);
	pair.unblock();
	await agree(complete, pair.column, pair.reader(), pair.reader());
});
it('settles a room after both original editors close before the first correction', async () => {
	const pair = room();
	pair.cross();
	pair.right.disconnect();
	pair.row.stopCollaboration(true);
	pair.column.stopCollaboration(true);
	pair.unblock();
	const first = pair.reader();
	await agree(complete, first);
	await agree(complete, first, pair.reader());
});
it('removes only the empty cell of a deleted column and restores it on undo', async () => {
	const pair = room(true);
	pair.cross(true);
	pair.right.disconnect();
	pair.unblock();
	const reader = pair.reader();
	await agree(['COLa1', 'ROW', 'a2'], pair.column, reader);
	pair.right.connect();
	await agree(['COLa1', 'ROW', 'a2'], pair.column, pair.row, reader);
	press(pair.column, 'Mod-z');
	await agree(['a1', 'ROW', 'a2'], pair.column, pair.row, reader);
	press(pair.column, 'Mod-z');
	await agree(['a1|b1', 'ROW|-', 'a2|b2'], pair.column, pair.row, reader);
});
it('keeps text in a column removed while its row was being added', async () => {
	const pair = room();
	pair.cross(true, true);
	pair.right.disconnect();
	pair.unblock();
	await agree(['COLb1', 'occupied|-', 'b2'], pair.column, pair.reader());
});
it('converges after isolated peers independently supply the missing cell', async () => {
	const pair = room();
	pair.cross();
	pair.partition();
	// The column update arrives at the row author, but neither correction can cross yet.
	Y.applyUpdate(pair.right.doc, Y.encodeStateAsUpdate(pair.left.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(rowsOf(pair.column)).toEqual(complete);
	expect(rowsOf(pair.row)).toEqual(complete);
	expect(tableOf(pair.column)!.child(1).child(1).attrs.sourceCellKey).not.toEqual(
		tableOf(pair.row)!.child(1).child(1).attrs.sourceCellKey,
	);
	// An edit of the second correction must win over the first, empty one.
	type(pair.row, '', 'typed');
	pair.unblock();
	await agree(['a1|COL|b1', 'ROW|typed|-', 'a2|-|b2'], pair.column, pair.row, pair.reader());
});

it('keeps typing sent after a peer has hidden a redundant blank', async () => {
	const pair = room();
	pair.cross();
	pair.partition();
	Y.applyUpdate(pair.right.doc, Y.encodeStateAsUpdate(pair.left.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	Y.applyUpdate(pair.left.doc, Y.encodeStateAsUpdate(pair.right.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(rowsOf(pair.column)).toEqual(complete);
	type(pair.row, '', 'late');
	pair.unblock();
	await agree(['a1|COL|b1', 'ROW|late|-', 'a2|-|b2'], pair.column, pair.row, pair.reader());
	caretIn(pair.column, 'b2');
	type(pair.row, 'a1', 'remote ');
	await settle(pair.row, pair.column);
	viewOf(pair.column).dispatch(viewOf(pair.column).state.tr.insertText('local '));
	await agree(['remote a1|COL|b1', 'ROW|late|-', 'a2|-|local b2'], pair.column, pair.row);
});
it('keeps typing in the new row sent after the other editor removed its empty cell', async () => {
	const pair = room();
	pair.cross(true);
	pair.partition();
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(rowsOf(pair.column)).toEqual(['COLa1', 'ROW', 'a2']);
	type(pair.row, '', 'late');
	expect(rowsOf(pair.row)).toEqual(['a1|b1', 'ROW|late', 'a2|b2']);
	pair.unblock();
	await agree(['COLa1', 'ROW|late', 'a2'], pair.column, pair.row, pair.reader());
});
it('keeps separate text when both peers type into interleaved repairs', async () => {
	const pair = room();
	pair.cross(false, false, true);
	pair.partition();
	Y.applyUpdate(pair.right.doc, Y.encodeStateAsUpdate(pair.left.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	function put(editor: Editor, index: number, text: string) {
		const view = viewOf(editor);
		const target = tableOf(editor)!.child(1).child(index);
		let at: number | undefined;
		view.state.doc.descendants((node, pos) => {
			if (node === target) at = pos + 2;
		});
		expect(at).toBeDefined();
		view.dispatch(view.state.tr.insertText(text, at));
	}
	put(pair.column, 2, 'right');
	put(pair.row, 1, 'left');
	pair.unblock();
	// Taking out both blanks would silently put 'right' under the left column.
	await agree(
		['a1|-|COL|b1', 'ROW|-|right|left|-|-', 'a2|-|-|b2'],
		pair.column,
		pair.row,
		pair.reader(),
	);
});
it('keeps an inline comment after a row with a hidden blank', async () => {
	const pair = room();
	pair.cross(true);
	pair.unblock();
	await settle(pair.column, pair.row);
	caretIn(pair.column, 'a2');
	const view = viewOf(pair.column);
	const at = view.state.selection.from;
	view.dispatch(view.state.tr.insert(at, view.state.schema.nodes.hardBreak!.create()));
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at, at + 1)));
	const binding = wordYjsPluginKey.getState(view.state)!;
	expect(binding.comments.add(view, 'Ada', 'Line break', () => 'break-comment')).not.toBeNull();
	const reader = pair.reader();
	await settle(pair.column, pair.row, reader);
	for (const editor of [pair.column, pair.row, reader]) {
		const line = tableOf(editor)!.child(2).child(0).child(0).child(0);
		expect(line.type.name).toBe('hardBreak');
		expect(line.marks.find((mark) => mark.type.name === 'inlineCommentAnchors')?.attrs.ids).toEqual(
			['break-comment'],
		);
	}
});
it('leaves an unmarked short row from a document as written', async () => {
	const hub = createMemoryHub();
	const source = mount(true),
		reader = mount(true);
	const left = enterRoom(hub, 1234),
		right = enterRoom(hub, 1235);
	source.startYjsCollaboration(left, {
		documentId: 'source',
		initializeIfEmpty: true,
	});
	reader.startYjsCollaboration(right, { documentId: 'source' });
	type(source, 'a1', 'typed ');
	await agree(['typed a1|b1', 'a2'], source, reader);
});
it('keeps the columns of later edits in an already repaired row', async () => {
	const pair = room();
	pair.cross();
	pair.right.disconnect();
	pair.unblock();
	const reader = pair.reader();
	await agree(complete, pair.column, reader);
	run(reader, 'ROW', 'columnBefore');
	await agree(['-|a1|COL|b1', '-|ROW|-|-', '-|a2|-|b2'], pair.column, reader);
	pair.right.connect();
	await agree(['-|a1|COL|b1', '-|ROW|-|-', '-|a2|-|b2'], pair.column, reader, pair.row);
});
