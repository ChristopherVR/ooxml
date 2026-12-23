// @vitest-environment jsdom
// A list made in a room is the same list for everybody in it.
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, resolveNumberingLevel } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	LIST_NOT_SHARED_MESSAGE,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { MAX_ROOM_LISTS } from 'ooxml-core/docx/shared-lists';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement } from './index';
import './index';
import type { EditorCore } from './editor-core';
import { runListAction, type ListAction } from './list-commands';

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const viewOf = (editor: DocxEditorElement): EditorView => coreOf(editor).view!;

function room() {
	const hub = createMemoryHub();
	return (name: string, creator = false, before?: (editor: DocxEditorElement) => void) => {
		const session = createCollabSession({
			roomId: 'word',
			provider: transportProvider({ transport: hub.createTransport('word') }),
			user: { name },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editors.push(editor);
		before?.(editor);
		editor.startYjsCollaboration(session, {
			documentId: 'source',
			...(creator && { initializeIfEmpty: true }),
		});
		return editor;
	};
}
const makeList = (editor: DocxEditorElement, kind: ListAction) =>
	runListAction(viewOf(editor), kind, coreOf(editor).model);
/** The marker text of the first paragraph's level, as this editor knows it. */
function marker(editor: DocxEditorElement): string | undefined {
	const { numId } = viewOf(editor).state.doc.firstChild!.attrs;
	const catalog = coreOf(editor).model.numberingCatalog;
	return numId == null || !catalog
		? undefined
		: resolveNumberingLevel(catalog, String(numId), 0)?.lvlText;
}

describe('a list made in a room', () => {
	it('is the same list for a co-author, and for one who joins later', async () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		makeList(a, 'number');
		await Promise.resolve();
		expect(marker(a)).toBe('%1.');
		expect(marker(b)).toBe('%1.');
		expect(marker(join('Eve'))).toBe('%1.');
	});

	it('has a definition for the co-author who made it while the other made one too', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		makeList(a, 'bullet');
		makeList(b, 'number');
		expect(marker(a)).toBe('%1.');
		expect(marker(b)).toBe('%1.');
		expect(Object.keys(coreOf(a).model.numberingCatalog!.nums)).toHaveLength(2);
	});

	it('is not shared once the room is full, and its maker is told so once', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		const { doc } = coreOf(a).collab.yjs!.session;
		const lists = doc.getMap('docx:lists');
		doc.transact(() => {
			for (let index = 0; index < MAX_ROOM_LISTS; index++) lists.set(`x${index}`, '');
		});
		const warnings: unknown[] = [];
		for (const editor of [a, b])
			editor.addEventListener('document-warning', (event) =>
				warnings.push((event as CustomEvent).detail),
			);
		makeList(a, 'number');
		makeList(a, 'bullet');
		expect(marker(a)).toBe('•');
		expect(warnings).toEqual([LIST_NOT_SHARED_MESSAGE]);
		expect(marker(b)).toBeUndefined();
	});

	it('has its own marks for who had another list of that number before joining', () => {
		const join = room();
		join('Ada', true, (editor) => makeList(editor, 'bullet'));
		const bob = join('Bob', false, (editor) => {
			makeList(editor, 'number');
			expect(viewOf(editor).state.doc.firstChild!.attrs.numId).toBe(1);
			expect(marker(editor)).toBe('%1.');
		});
		expect(viewOf(bob).state.doc.firstChild!.attrs.numId).toBe(1);
		expect(marker(bob)).toBe('•');
		expect(Object.keys(coreOf(bob).model.numberingCatalog!.nums)).toEqual(['1']);
	});

	it('is shared when it was made in an opened file before the file was', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>One</w:t></w:r></w:p></w:body></w:document>',
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const [first, second] = [await loadDocx(bytes), await loadDocx(bytes)];
		const join = room();
		join('Ada', true, (editor) => {
			editor.setLoadedDocument(first);
			makeList(editor, 'bullet');
		});
		expect(marker(join('Bob', false, (editor) => editor.setLoadedDocument(second)))).toBe('•');
	});

	it('stays defined when its maker undoes it, and after leaving', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		makeList(a, 'number');
		coreOf(a).collab.yjs!.undo();
		expect(viewOf(b).state.doc.firstChild!.attrs.numId).toBeNull();
		makeList(a, 'bullet');
		b.stopCollaboration(true);
		expect(marker(b)).toBe('•');
	});
});
