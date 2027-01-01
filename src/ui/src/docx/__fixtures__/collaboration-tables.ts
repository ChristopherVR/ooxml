import { afterEach, expect } from 'vitest';
import * as Y from 'yjs';
import {
	createCollabSession,
	transportProvider,
	type MemoryHub,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument, type Table } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { registerDocxEditor, type DocxEditorElement } from '../index';
import type { EditorCore } from '../editor-core';
import { editorBindings } from '../editor-commands';
import { executeTableCommand, type TableCommand } from '../table-commands';

registerDocxEditor();

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
export function setUpTableEditors() {
	afterEach(() => {
		for (const editor of editors.splice(0)) {
			editor.stopCollaboration(true);
			editor.remove();
		}
		for (const session of sessions.splice(0)) {
			session.destroy();
			session.doc.destroy();
		}
	});
}
const viewOf = (editor: DocxEditorElement) =>
	(editor as unknown as { core: EditorCore }).core.view!;

const cell = (id: string) => ({
	paragraphs: [{ type: 'paragraph' as const, id, runs: [{ text: id }] }],
	widthTwips: 1500,
});
function mount(shortRow = false, wide = false): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = {
		...createDocument(),
		blocks: [
			{ type: 'paragraph', id: 'before', runs: [{ text: 'Before' }] },
			{
				type: 'table',
				id: 't1',
				rows: wide
					? [1, 2].map((index) => ['a', 'b', 'c', 'd'].map((col) => cell(col + index)))
					: [[cell('a1'), cell('b1')], shortRow ? [cell('a2')] : [cell('a2'), cell('b2')]],
				grid: wide ? [1500, 1500, 1500, 1500] : [1500, 1500],
			} as unknown as Table,
			{ type: 'paragraph', id: 'after', runs: [{ text: 'After' }] },
		],
	};
	return editor;
}

function tableOf(editor: DocxEditorElement): Node | undefined {
	const found: Node[] = [];
	viewOf(editor).state.doc.descendants((node) => {
		if (node.type.name === 'table') found.push(node);
		return !found.length;
	});
	return found[0];
}
/** The rows as text: cells apart by `|`, an empty one as `-`. */
const rowsOf = (editor: DocxEditorElement): string[] =>
	tableOf(editor)?.children.map((row) =>
		row.children.map((item) => item.textContent || '-').join('|'),
	) ?? [];
const run = (editor: DocxEditorElement, at: string, command: TableCommand) => {
	caretIn(editor, at);
	expect(executeTableCommand(viewOf(editor), command)).toBe(true);
};

export function deleteRange(
	editor: DocxEditorElement,
	first: string,
	last: string,
	command: 'deleteRow' | 'deleteColumn',
) {
	caretIn(editor, first);
	const view = viewOf(editor);
	const from = view.state.selection.from;
	caretIn(editor, last);
	view.dispatch(
		view.state.tr.setSelection(
			TextSelection.create(view.state.doc, from, view.state.selection.from + 1),
		),
	);
	expect(executeTableCommand(view, command)).toBe(true);
}

/** Puts the caret at the start of the text block that says `text`. */
function caretIn(editor: DocxEditorElement, text: string): void {
	const view = viewOf(editor);
	let at: number | undefined;
	view.state.doc.descendants((node, pos) => {
		if (node.isTextblock && node.textContent === text) at ??= pos + 1;
	});
	if (at === undefined) throw new Error(`no ${text}`);
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
const type = (editor: DocxEditorElement, at: string, text: string) => {
	caretIn(editor, at);
	viewOf(editor).dispatch(viewOf(editor).state.tr.insertText(text));
};
const press = (editor: DocxEditorElement, key: 'Mod-z' | 'Mod-y') => {
	const view = viewOf(editor);
	editorBindings[key]!(view.state, view.dispatch, view);
};

export function enterRoom(hub: MemoryHub, id: number, name = id) {
	const doc = new Y.Doc();
	doc.clientID = id;
	const session = createCollabSession({
		doc,
		roomId: 'tables',
		provider: transportProvider({ transport: hub.createTransport('tables') }),
		user: { name: 'user ' + name },
		heartbeatMs: 0,
		teardown: false,
	});
	sessions.push(session);
	return session;
}

export { viewOf, mount, tableOf, rowsOf, run, caretIn, type, press };
