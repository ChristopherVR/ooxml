// @vitest-environment jsdom
// Who joins a room gets its document. What they had changed before is gone then, and they are told.
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { CHANGES_REPLACED_MESSAGE, type MemoryHub } from 'ooxml-core/collab';
import {
	createDocument,
	ensureListDefinition,
	saveDocx,
	type DocumentModel,
	type Paragraph,
} from 'ooxml-core/docx';
import type { RecoveryEntry } from '../files/recovery-store';
import type { EditorCore } from './editor-core';
import type { DocxEditorElement } from './index';
import './index';
import { runListAction } from './list-commands';
import { closeRooms, roomHub, sessionIn } from './room.test-util';

const editors: DocxEditorElement[] = [];
afterEach(() => {
	vi.restoreAllMocks();
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	closeRooms();
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const viewOf = (editor: DocxEditorElement): EditorView => coreOf(editor).view!;
const textOf = (editor: DocxEditorElement) => viewOf(editor).state.doc.textContent;
const barOf = (editor: DocxEditorElement) => editor.shadowRoot!.querySelector('.dve-left-out');
const type = (editor: DocxEditorElement, text: string) =>
	viewOf(editor).dispatch(viewOf(editor).state.tr.insertText(text, 1));

const saying = (text: string): DocumentModel => ({
	...createDocument(),
	blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text }] }],
});
const SOURCE = { documentId: 'source', initializeIfEmpty: true };
const share = (editor: DocxEditorElement, hub: MemoryHub, name: string) =>
	editor.startYjsCollaboration(sessionIn(hub, name), SOURCE);

/** An editor with a file, which says "one" if nothing else is said, and what it warns of. */
function mount(open = saying('one')) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = open;
	const warnings: string[] = [];
	editor.addEventListener('document-warning', ({ detail }) => warnings.push(detail));
	return { editor, warnings };
}
/** A room that somebody made of the file, and typed in. */
function madeRoom(typed = 'A', open?: DocumentModel) {
	const hub = roomHub();
	const { editor, warnings } = mount(open);
	share(editor, hub, 'Ada');
	if (typed) type(editor, typed);
	expect(warnings).toEqual([]);
	return { hub, ada: editor };
}

describe('joining a room with changes that are not in it', () => {
	it('says so at once, in a bar', () => {
		const { hub } = madeRoom();
		const { editor, warnings } = mount();
		type(editor, 'X');
		share(editor, hub, 'Bob');
		expect(textOf(editor)).toBe('Aone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
		expect(barOf(editor)).not.toBeNull();
	});

	it('leaves it to a host that says so itself', () => {
		const { hub } = madeRoom();
		const { editor } = mount();
		editor.addEventListener('document-warning', (event) => event.preventDefault());
		type(editor, 'X');
		share(editor, hub, 'Bob');
		expect(barOf(editor)).toBeNull();
	});

	const listed = (): DocumentModel => {
		const { catalog, numId } = ensureListDefinition(undefined, 'bullet');
		const [block] = saying('one').blocks;
		return {
			...createDocument(),
			numberingCatalog: catalog,
			blocks: [{ ...(block as Paragraph), numbering: { numId, level: 0 } }],
		};
	};
	const commented = (resolved: boolean): DocumentModel => ({
		...saying('one'),
		comments: [{ id: 'c', author: 'Ada', text: 'x', resolved }],
	});
	const margins = (editor: DocxEditorElement, preset: string) =>
		coreOf(editor).pages.changePageSetup('margin', preset);
	const set = (name: string, value: unknown) => (editor: DocxEditorElement) =>
		viewOf(editor).dispatch(viewOf(editor).state.tr.setDocAttribute(name, value));
	it.each<[string, (editor: DocxEditorElement) => void | Promise<void>, DocumentModel | undefined]>(
		[
			[
				'how a paragraph stands',
				(editor) =>
					viewOf(editor).dispatch(viewOf(editor).state.tr.setNodeAttribute(0, 'align', 'center')),
				undefined,
			],
			['the margins', (editor) => margins(editor, 'narrow'), undefined],
			['the page colour', set('pageColor', 'FF0000'), undefined],
			['Track Changes', set('trackChanges', true), undefined],
			[
				'bullets to numbers',
				(editor) => runListAction(viewOf(editor), 'number', coreOf(editor).model),
				listed(),
			],
			[
				'a comment to resolved',
				(editor) =>
					editor.applyDocumentModel({
						...editor.documentModel!,
						comments: commented(true).comments!,
					}),
				commented(false),
			],
			[
				'the whole text, as the assistant does',
				async (editor) => editor.replaceContent(await saveDocx(saying('better'))),
				undefined,
			],
		],
	)('says so to who changed %s', async (_what, change, open) => {
		const { hub } = madeRoom('', open);
		const { editor, warnings } = mount(open);
		await change(editor);
		expect(warnings).toEqual([]);
		share(editor, hub, 'Bob');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});

	it('says so for a recovered copy', async () => {
		const { hub } = madeRoom('');
		const { editor: eve, warnings } = mount();
		const bytes = await saveDocx(saying('Xone'));
		const entry: RecoveryEntry = { name: 'a.docx', bytes, savedAt: 1 };
		const { openBytes } = eve as unknown as {
			openBytes(...open: [Uint8Array, string, undefined, RecoveryEntry]): Promise<void>;
		};
		await openBytes.call(eve, bytes, 'a.docx', undefined, entry);
		expect(textOf(eve)).toBe('Xone');
		share(eve, hub, 'Eve');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});
});

describe('joining a room says nothing', () => {
	it('to who changed nothing, or changed it back', () => {
		const { hub } = madeRoom();
		const { editor: bob, warnings: first } = mount();
		share(bob, hub, 'Bob');
		const { editor: eve, warnings: second } = mount();
		type(eve, 'X');
		const { state, dispatch } = viewOf(eve);
		expect(undo(state, dispatch)).toBe(true);
		for (const preset of ['narrow', 'normal']) coreOf(eve).pages.changePageSetup('margin', preset);
		share(eve, hub, 'Eve');
		expect([textOf(bob), textOf(eve)]).toEqual(['Aone', 'Aone']);
		expect([first, second]).toEqual([[], []]);
	});

	it('to who saved the changes, whether the room is of that file or not', () => {
		for (const typed of ['', 'X']) {
			const { hub } = madeRoom(typed);
			const { editor, warnings } = mount();
			type(editor, 'X');
			editor.markClean();
			type(editor, 'Y');
			viewOf(editor).dispatch(viewOf(editor).state.tr.delete(1, 2));
			share(editor, hub, 'Bob');
			expect(textOf(editor)).toBe(`${typed}one`);
			expect(warnings).toEqual([]);
		}
	});

	it('when the room has the same changes', () => {
		const change = (editor: DocxEditorElement) => {
			type(editor, 'X');
			const { view, model, pages } = coreOf(editor);
			runListAction(view!, 'number', model);
			pages.changePageSetup('margin', 'narrow');
		};
		const { hub, ada } = madeRoom('');
		change(ada);
		const { editor, warnings } = mount();
		change(editor);
		share(editor, hub, 'Bob');
		expect(warnings).toEqual([]);
	});

	it('for what a room writes otherwise, such as a comment on a field', async () => {
		const file = join(
			import.meta.dirname,
			'../../../core/docx/__fixtures__/word-comment-field-link.docx',
		);
		const bytes = new Uint8Array(await readFile(file));
		const open = async () => {
			const { editor, warnings } = mount();
			await editor.load(bytes, 'a.docx');
			type(editor, 'X');
			return { editor, warnings };
		};
		const hub = roomHub();
		share((await open()).editor, hub, 'Ada');
		const { editor, warnings } = await open();
		share(editor, hub, 'Bob');
		expect(warnings).toEqual([]);
	});
});

describe('joining a room again', () => {
	/** Ada and Bob in a room; Bob typed there and left it. */
	function left() {
		const { hub, ada } = madeRoom();
		const { editor: bob, warnings } = mount();
		share(bob, hub, 'Bob');
		type(bob, 'B');
		bob.stopCollaboration();
		type(ada, 'C');
		return { hub, bob, warnings };
	}

	it('says nothing, as the room has it all, until something changed outside', () => {
		const { hub, bob, warnings } = left();
		share(bob, hub, 'Bob');
		expect(textOf(bob)).toBe('CBAone');
		expect(warnings).toEqual([]);
		bob.stopCollaboration();
		type(bob, 'X');
		share(bob, hub, 'Bob');
		expect(textOf(bob)).toBe('CBAone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});

	it.each([
		['nothing', () => {}, []],
		[
			'so',
			(editor: DocxEditorElement) => viewOf(editor).dispatch(viewOf(editor).state.tr.delete(1, 2)),
			[CHANGES_REPLACED_MESSAGE],
		],
	])('says %s about what was deleted out of reach of the others', (_says, change, expected) => {
		let online = true;
		const hub = roomHub(() => online);
		const { editor: ada } = mount();
		share(ada, hub, 'Ada');
		const { editor: bob, warnings } = mount();
		const session = sessionIn(hub, 'Bob');
		bob.startYjsCollaboration(session, SOURCE);
		online = false;
		change(bob);
		bob.stopCollaboration();
		// Else it still sends what was deleted.
		session.destroy();
		online = true;
		share(bob, hub, 'Bob');
		expect(textOf(bob)).toBe('one');
		expect(warnings).toEqual(expected);
	});

	it('says so when it is another room of that name', () => {
		const { bob, warnings } = left();
		share(bob, madeRoom().hub, 'Bob');
		expect(textOf(bob)).toBe('Aone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});

	it.each([
		['nothing', undefined, []],
		['so', 'X', [CHANGES_REPLACED_MESSAGE]],
	])('after a failed start says %s to who typed %s since', (_says, typed, expected) => {
		const hub = roomHub();
		const { editor, warnings } = mount();
		type(editor, 'A');
		runListAction(viewOf(editor), 'number', coreOf(editor).model);
		vi.spyOn(coreOf(editor).parts, 'render').mockImplementationOnce(() => {
			throw new Error('not drawn');
		});
		const session = sessionIn(hub, 'Ada');
		expect(() => editor.startYjsCollaboration(session, SOURCE)).toThrow('not drawn');
		if (typed) type(editor, typed);
		editor.startYjsCollaboration(session, SOURCE);
		expect(textOf(editor)).toBe('Aone');
		expect(warnings).toEqual(expected);
	});
});
