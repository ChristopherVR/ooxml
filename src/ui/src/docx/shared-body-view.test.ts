// @vitest-environment jsdom
// A co-author's editor can put any value in the body: the page still draws what is left.
import { afterEach, describe, expect, it } from 'vitest';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument } from 'ooxml-core/docx';
import { Fragment } from 'prosemirror-model';
import type { DocxEditorElement } from './index';
import './index';
import type { EditorCore } from './editor-core';
import { entryCopyOptions, withoutOutsideFields } from './glossary-copy';
import { WRONG_VALUES } from './__fixtures__/wrong-values';

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const viewOf = (editor: DocxEditorElement) =>
	(editor as unknown as { core: EditorCore }).core.view!;

function room(): [DocxEditorElement, DocxEditorElement] {
	const hub = createMemoryHub();
	const joined = ['Ada', 'Bob'].map((name) =>
		createCollabSession({
			roomId: 'values',
			provider: transportProvider({ transport: hub.createTransport('values') }),
			user: { name },
			heartbeatMs: 0,
			teardown: false,
		}),
	);
	sessions.push(...joined);
	const open = (session: CollabSession, initializeIfEmpty: boolean) => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editors.push(editor);
		editor.documentModel = {
			...createDocument(),
			blocks: [
				{ type: 'paragraph', id: 'p1', runs: [{ text: 'one', bold: true }] },
				{
					type: 'table',
					id: 't1',
					rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c1', runs: [{ text: 'cell' }] }] }]],
				},
				{ type: 'paragraph', id: 'p2', runs: [{ text: 'two' }] },
			],
		};
		editor.startYjsCollaboration(session, { documentId: 'source', initializeIfEmpty });
		return editor;
	};
	return [open(joined[0]!, true), open(joined[1]!, false)];
}

describe('a page two people have open', () => {
	it.each(WRONG_VALUES)('is drawn with %s, and takes what is typed next', (_name, type, attrs) => {
		const [ada, bob] = room();
		const { tr, doc } = viewOf(ada).state;
		for (const [name, value] of Object.entries(attrs)) {
			if (type === 'doc') tr.setDocAttribute(name, value);
			doc.descendants((node, pos) => {
				if (node.type.name === type) tr.setNodeAttribute(pos, name, value);
			});
		}
		viewOf(ada).dispatch(tr);
		viewOf(ada).dispatch(viewOf(ada).state.tr.insertText('X', 1));
		for (const editor of [ada, bob]) {
			expect(viewOf(editor).state.doc.textContent).toBe('Xonecelltwo');
			expect(viewOf(editor).dom.textContent).toContain('Xone');
		}
		viewOf(bob).dispatch(viewOf(bob).state.tr.insertText('Y', 1));
		expect(viewOf(ada).state.doc.textContent).toBe('YXonecelltwo');
	});

	it.each([
		['is no list', { bookmarkAnchors: { length: 1 }, bookmarks: { length: 1 } }],
		['holds nothing', { bookmarkAnchors: [null, { name: 'b', edge: 'start', offset: 'x' }] }],
		['is before the text', { bookmarkAnchors: [{ name: 'b', edge: 'start', offset: -1 }] }],
	])('takes a building block where a bookmark list %s', async (_name, attrs) => {
		const [ada, bob] = room();
		const view = viewOf(ada);
		const { tr } = view.state;
		for (const [name, value] of Object.entries(attrs)) tr.setNodeAttribute(0, name, value);
		view.dispatch(tr);
		const { schema } = view.state;
		const before = view.state.doc.child(0);
		const inserted = withoutOutsideFields(
			Fragment.from(
				before.type.create({ ...before.attrs, id: 'new' }, [
					// Half a field is not taken over: the anchors are then moved.
					schema.nodes.fieldMarker!.create({ kind: 'begin' }),
					schema.text('a'),
				]),
			),
			() => {},
		);
		expect(inserted.firstChild!.childCount).toBe(1);
		expect(inserted.firstChild!.textContent).toBe('a');
		const { usedBookmarks } = entryCopyOptions(view, ada.documentModel!, false, () => {});
		expect(usedBookmarks).toEqual(new Set());
		expect(bob.documentModel!.blocks[0]).not.toHaveProperty('bookmarkAnchors.anchors.0');
	});
});
