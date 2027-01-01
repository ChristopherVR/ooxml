// @vitest-environment jsdom
import { expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { TextSelection } from 'prosemirror-state';
import { refreshWordYjsPresence } from 'ooxml-core/docx/ui';
import { executeTableCommand } from './table-commands';
import {
	type,
	run,
	rowsOf,
	press,
	caretIn,
	viewOf,
	setUpTableEditors,
} from './__fixtures__/collaboration-tables';
import { room, agree, complete, settle } from './__fixtures__/collaboration-crossings';
setUpTableEditors();

it('stays aligned after removing the source row of a deleted column', async () => {
	const pair = room();
	pair.cross(true);
	pair.unblock();
	await agree(['COLa1', 'ROW', 'a2'], pair.column, pair.row);
	run(pair.column, 'COLa1', 'deleteRow');
	const reader = pair.reader();
	await agree(['ROW', 'a2'], pair.column, pair.row, reader);
	press(pair.column, 'Mod-z');
	await agree(['COLa1', 'ROW', 'a2'], pair.column, pair.row, reader);
	press(pair.column, 'Mod-y');
	await agree(['ROW', 'a2'], pair.column, pair.row, reader);
	run(reader, 'ROW', 'columnAfter');
	await agree(['ROW|-', 'a2|-'], pair.column, pair.row, reader);
});
it('keeps a single correction after removing the source row of raced repairs', async () => {
	const pair = room();
	pair.cross();
	pair.partition();
	Y.applyUpdate(pair.right.doc, Y.encodeStateAsUpdate(pair.left.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	pair.unblock();
	await agree(complete, pair.column, pair.row);
	run(pair.column, 'a1', 'deleteRow');
	const reader = pair.reader();
	await agree(['ROW|-|-', 'a2|-|b2'], pair.column, pair.row, reader);
	run(reader, 'b2', 'deleteColumn');
	await agree(['ROW|-', 'a2|-'], pair.column, pair.row, reader);
});

it('keeps typing in a hidden cell between two columns removed together', async () => {
	const pair = room(false, true);
	pair.cross(true);
	pair.partition();
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(rowsOf(pair.column)).toEqual(['COLa1|c1|d1', 'ROW|-|-', 'a2|c2|d2']);
	const view = viewOf(pair.column);
	caretIn(pair.column, 'COLa1');
	const from = view.state.selection.from;
	caretIn(pair.column, 'c1');
	view.dispatch(
		view.state.tr.setSelection(
			TextSelection.create(view.state.doc, from, view.state.selection.from + 1),
		),
	);
	expect(executeTableCommand(view, 'deleteColumn')).toBe(true);
	expect(rowsOf(pair.column)).toEqual(['d1', '-', 'd2']);
	type(pair.row, '', 'late');
	expect(rowsOf(pair.row)).toEqual(['a1|b1|c1|d1', 'ROW|late|-|-', 'a2|b2|c2|d2']);
	pair.unblock();
	const reader = pair.reader();
	await agree(['d1', 'late|-', 'd2'], pair.column, pair.row, reader);
	press(pair.column, 'Mod-z');
	await agree(['COLa1|c1|d1', 'ROW|late|-|-', 'a2|c2|d2'], pair.column, pair.row, reader);
});

it('keeps peer cursors after a table through typing and presence refresh', async () => {
	const pair = room();
	pair.cross(true);
	pair.unblock();
	const third = pair.reader();
	await settle(pair.column, pair.row, third);
	const first = viewOf(pair.column),
		second = viewOf(pair.row);
	// ProseMirror calls execCommand while focusing a shadow root. jsdom lacks it.
	const original = Object.getOwnPropertyDescriptor(document, 'execCommand');
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	try {
		first.focus();
		caretIn(pair.column, 'After');
		expect(pair.left.awareness.getLocalState()?.cursor).toBeTruthy();
		const check = (refresh = true) => {
			if (refresh) second.dispatch(refreshWordYjsPresence(second.state));
			const cursor = second.dom.querySelector('.dve-peer-cursor');
			expect(cursor).toBeTruthy();
			expect(second.posAtDOM(cursor!, 0)).toEqual(first.state.selection.head);
		};
		await settle(pair.column, pair.row, third);
		await vi.waitFor(() =>
			expect(pair.right.awareness.getStates().get(pair.left.doc.clientID)?.cursor).toBeTruthy(),
		);
		check();
		type(third, 'Before', 'typed ');
		check(false);
		await settle(third, pair.column, pair.row);
		check();
	} finally {
		if (original) Object.defineProperty(document, 'execCommand', original);
		else Reflect.deleteProperty(document, 'execCommand');
	}
});

it('keeps late text in a raced repair after the source row is gone', async () => {
	const pair = room();
	pair.cross();
	pair.partition();
	Y.applyUpdate(pair.right.doc, Y.encodeStateAsUpdate(pair.left.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	Y.applyUpdate(pair.left.doc, Y.encodeStateAsUpdate(pair.right.doc));
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(rowsOf(pair.column)).toEqual(complete);
	run(pair.column, 'a1', 'deleteRow');
	type(pair.row, '', 'late');
	pair.unblock();
	await agree(['ROW|late|-', 'a2|-|b2'], pair.column, pair.row, pair.reader());
});
