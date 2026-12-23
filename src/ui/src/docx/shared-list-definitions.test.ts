// @vitest-environment jsdom
// A list made in a room is the same list for everybody in it.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import {
	createDocument,
	createListDefinition,
	loadDocx,
	resolveNumberingLevel,
	type DocumentModel,
	type NumberingCatalog,
	type Paragraph,
	type ParagraphStyleDefinition,
} from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	LIST_NOT_RECEIVED_MESSAGE,
	LIST_NOT_SHARED_MESSAGE,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { MAX_ROOM_LISTS } from 'ooxml-core/docx/shared-lists';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement } from './index';
import './index';
import type { EditorCore } from './editor-core';
import { modelToDoc } from './model-adapter';
import { runListAction, type ListAction } from './list-commands';
import { LIST_WAIT_MS } from './shared-list-definitions';
import { withoutUnknownLists } from './word-paste';

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
	vi.useRealTimers();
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
/** Adds a paragraph as an editor does whose list `numId` the others do not know. */
function addItem(editor: DocxEditorElement, numId: number) {
	const { doc, tr } = viewOf(editor).state;
	const item = doc.firstChild!.type.create({ id: '', numId, ilvl: 0 });
	viewOf(editor).dispatch(tr.insert(doc.content.size, item));
}
const LEVELS = '{"levels":[{"level":0,"start":1,"numFmt":"decimal","lvlText":"%1."}]}';
/** Puts as many lists in the room of `editor` as it takes. */
function fillRoom(editor: DocxEditorElement) {
	const { doc } = coreOf(editor).collab.yjs!.session;
	const lists = doc.getMap('docx:lists');
	doc.transact(() => {
		for (let index = 0; index < MAX_ROOM_LISTS; index++)
			lists.set(`${2 ** 30 + index}.${LEVELS}`, true);
	});
}
const numIdOf = (editor: DocxEditorElement): number | null =>
	viewOf(editor).state.doc.firstChild!.attrs.numId;
/** The marker text of the first paragraph's level, as this editor knows it. */
function marker(editor: DocxEditorElement): string | undefined {
	const numId = numIdOf(editor);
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
		fillRoom(a);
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
			expect(numIdOf(editor)).toBe(1);
			expect(marker(editor)).toBe('%1.');
		});
		// Ada's list was number 1 too, until she shared the document.
		expect(numIdOf(bob)).toBeGreaterThanOrEqual(2 ** 30);
		expect(marker(bob)).toBe('•');
		expect(Object.keys(coreOf(bob).model.numberingCatalog!.nums)).toEqual([String(numIdOf(bob))]);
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

	it('leaves the lists of a `documentModel` that both were given as they are', () => {
		const level = { start: 1, numFmt: 'decimal' as const };
		const lists = ['Heading1', 'Heading2'].reduce<NumberingCatalog | undefined>(
			(catalog, paragraphStyleId, index) =>
				createListDefinition(catalog, [
					{ ...level, level: 0, lvlText: `${index + 1}-%1`, paragraphStyleId },
				]).catalog,
			undefined,
		)!;
		const heading = (index: number): ParagraphStyleDefinition => ({
			id: `Heading${index}`,
			name: `heading ${index}`,
			formatting: {},
			numbering: { numId: index, level: 0 },
		});
		const given: DocumentModel = {
			...createDocument(),
			numberingCatalog: lists,
			paragraphStyles: {
				docDefaults: {},
				styles: { Heading1: heading(1), Heading2: heading(2) },
				warnings: [],
			},
		};
		const join = room();
		const open = (editor: DocxEditorElement) => (editor.documentModel = structuredClone(given));
		const both = [join('Ada', true, open), join('Bob', false, open)];
		for (const editor of both) {
			const { numberingCatalog, paragraphStyles } = coreOf(editor).model;
			expect(numberingCatalog).toMatchObject({
				nums: lists.nums,
				abstractNums: lists.abstractNums,
			});
			expect(paragraphStyles!.styles.Heading1!.numbering).toEqual({ numId: 1, level: 0 });
			expect(paragraphStyles!.styles.Heading2!.numbering).toEqual({ numId: 2, level: 0 });
		}
		const { doc } = coreOf(both[0]!).collab.yjs!.session;
		expect([doc.getMap('docx:lists').size, doc.getMap('docx:list-links').size]).toEqual([0, 0]);
	});

	it('stays defined when its maker undoes it, and after leaving', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		makeList(a, 'number');
		coreOf(a).collab.yjs!.undo();
		expect(numIdOf(b)).toBeNull();
		makeList(a, 'bullet');
		b.stopCollaboration(true);
		expect(marker(b)).toBe('•');
	});
});

describe('a list whose definition does not come', () => {
	beforeEach(() => void vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] }));
	const LONG = 3 * LIST_WAIT_MS;
	/** Out of the numbers of the full room, and defined nowhere. */
	const UNKNOWN = 2 ** 31 - 5;
	const warningsOf = (editor: DocxEditorElement) => {
		const warnings: string[] = [];
		editor.addEventListener('document-warning', ({ detail }) => warnings.push(detail));
		return warnings;
	};

	it('is told to the others once, after a wait, and not to who made it', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		const [ada, bob] = [warningsOf(a), warningsOf(b)];
		fillRoom(a);
		makeList(a, 'number');
		vi.advanceTimersByTime(LIST_WAIT_MS - 1);
		expect(bob).toEqual([]);
		vi.advanceTimersByTime(LONG);
		expect(bob).toEqual([LIST_NOT_RECEIVED_MESSAGE]);
		makeList(a, 'bullet');
		vi.advanceTimersByTime(LONG);
		expect(bob).toEqual([LIST_NOT_RECEIVED_MESSAGE]);
		expect(ada).toEqual([LIST_NOT_SHARED_MESSAGE]);
		// Also to who joins then.
		const eve = warningsOf(join('Eve'));
		vi.advanceTimersByTime(LONG);
		expect(eve).toEqual([LIST_NOT_RECEIVED_MESSAGE]);
	});

	it.each([
		['of an earlier version', 7],
		['that was refused', UNKNOWN],
	])('is told for one %s', (_name, numId) => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		const warnings = warningsOf(a);
		if (numId === UNKNOWN)
			coreOf(b).collab.yjs!.session.doc.getMap('docx:lists').set(`${numId}.{"levels":[]}`, true);
		addItem(b, numId);
		vi.advanceTimersByTime(LONG);
		expect(warnings).toEqual([LIST_NOT_RECEIVED_MESSAGE]);
	});

	it('is not told when it comes late', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		const warnings = [warningsOf(a), warningsOf(b)];
		addItem(b, UNKNOWN);
		vi.advanceTimersByTime(1.5 * LIST_WAIT_MS);
		const { doc } = coreOf(b).collab.yjs!.session;
		doc.getMap('docx:lists').set(`${UNKNOWN}.${LEVELS}`, true);
		vi.advanceTimersByTime(LONG);
		expect(warnings).toEqual([[], []]);
	});

	it('is not told while the room is out of reach, when it can still come', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		const warnings = warningsOf(a);
		addItem(b, UNKNOWN);
		vi.advanceTimersByTime(1.5 * LIST_WAIT_MS);
		const { session } = coreOf(a).collab.yjs!;
		session.disconnect();
		vi.advanceTimersByTime(LONG);
		expect(warnings).toEqual([]);
		session.connect();
		vi.advanceTimersByTime(LONG);
		expect(warnings).toEqual([LIST_NOT_RECEIVED_MESSAGE]);
	});

	it('is not told for one that the opened file names without a definition', () => {
		const join = room();
		const open = (editor: DocxEditorElement) =>
			(editor.documentModel = {
				...createDocument(),
				blocks: [
					{ type: 'paragraph', id: 'p', runs: [{ text: 'x' }], numbering: { numId: 5, level: 0 } },
				],
			});
		const warnings = [join('Ada', true, open), join('Bob', false, open)].map(warningsOf);
		vi.advanceTimersByTime(LONG);
		expect(warnings).toEqual([[], []]);
	});

	it('is told by the host when it says so', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		a.addEventListener('document-warning', (event) => event.preventDefault());
		addItem(b, UNKNOWN);
		vi.advanceTimersByTime(LONG);
		const bars = [a, b].map((editor) => editor.shadowRoot!.querySelector('.dve-left-out'));
		expect(bars.map(Boolean)).toEqual([false, true]);
	});
});

describe('the number of a list made in a room', () => {
	const numbersOf = ({ blocks, numberingCatalog }: DocumentModel) => ({
		text: (blocks as Paragraph[]).map(({ numbering }) => numbering?.numId),
		lists: Object.keys(numberingCatalog?.nums ?? {}),
		definitions: Object.keys(numberingCatalog?.abstractNums ?? {}),
	});

	it('is small and the same in the file of everybody, whoever made a list first', async () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		makeList(a, 'number');
		const { type, attrs } = viewOf(b).state.doc.firstChild!;
		viewOf(b).dispatch(viewOf(b).state.tr.insert(0, type.create({ ...attrs, id: '' })));
		makeList(b, 'bullet');
		await Promise.resolve();
		const [ada, bob] = [numbersOf(a.documentModel!), numbersOf(b.documentModel!)];
		expect(ada).toEqual(bob);
		expect([...ada.text].sort()).toEqual([1, 2]);
		expect(ada).toMatchObject({ lists: ['1', '2'], definitions: ['0', '1'] });
		for (const editor of [a, b]) {
			const zip = await JSZip.loadAsync(await editor.saveBytes({ copy: true }));
			const text = await zip.file('word/document.xml')!.async('string');
			const numbers = [...text.matchAll(/<w:numId w:val="(\d+)"/g)].map(([, id]) => Number(id));
			expect(numbers).toEqual(ada.text);
			expect(await zip.file('word/numbering.xml')!.async('string')).not.toContain('roomId');
		}
	});

	/** The numbers that the text of the saved file names. */
	async function inFile(editor: DocxEditorElement): Promise<number[]> {
		const zip = await JSZip.loadAsync(await editor.saveBytes({ copy: true }));
		const text = await zip.file('word/document.xml')!.async('string');
		return [...text.matchAll(/<w:numId w:val="(\d+)"/g)].map(([, id]) => Number(id));
	}

	it('is not that of a list which an earlier version made and nobody else knows', async () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		// That version gives a list the next free number, and only its own editor the definition.
		const { doc, tr } = viewOf(b).state;
		const theirs = doc.firstChild!.type.create({ id: '', numId: 1, ilvl: 0 });
		viewOf(b).dispatch(tr.insert(doc.content.size, theirs));
		makeList(a, 'number');
		await Promise.resolve();
		for (const editor of [a, b, join('Eve')]) {
			expect(numbersOf(editor.documentModel!)).toMatchObject({ text: [1, 0], lists: ['1'] });
			expect(await inFile(editor)).toEqual([1, 0]);
		}
	});

	it('is not one that the text of the file names without a definition', async () => {
		const zip = new JSZip();
		const numbered = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p>${numbered}<w:r><w:t>Two</w:t></w:r></w:p></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const [first, second] = [await loadDocx(bytes), await loadDocx(bytes)];
		const join = room();
		const a = join('Ada', true, (editor) => editor.setLoadedDocument(first));
		const b = join('Bob', false, (editor) => editor.setLoadedDocument(second));
		makeList(a, 'number');
		await Promise.resolve();
		for (const editor of [a, b]) {
			expect(numbersOf(editor.documentModel!)).toMatchObject({ text: [2, 1], lists: ['2'] });
			expect(await inFile(editor)).toEqual([2, 1]);
		}
	});

	it('goes back into the document as the list it was, once the room is left', () => {
		const join = room();
		const a = join('Ada', true);
		makeList(a, 'number');
		a.stopCollaboration(true);
		const numId = numIdOf(a);
		const model = JSON.parse(JSON.stringify(a.documentModel)) as DocumentModel;
		expect(numbersOf(model).text).toEqual([1]);
		const [first] = model.blocks as [Paragraph];
		a.applyDocumentModel({ ...model, blocks: [first, { ...first, id: 'more' }] });
		viewOf(a).state.doc.forEach(({ attrs }) => expect(attrs.numId).toBe(numId));
		expect(marker(a)).toBe('%1.');
		expect(numbersOf(a.documentModel!)).toMatchObject({ text: [1, 1], lists: ['1'] });
	});

	it('stays with a paragraph that somebody drags who does not have the list', () => {
		const join = room();
		const [a, b] = [join('Ada', true), join('Bob')];
		addItem(b, 7);
		const view = viewOf(a);
		const { doc } = view.state;
		const slice = doc.slice(doc.firstChild!.nodeSize, doc.content.size);
		const put = () => {
			let result = slice;
			view.someProp('transformPasted', (change) => void (result = change(result, view, false)));
			return result.content.firstChild!.attrs.numId;
		};
		expect(put()).toBeNull();
		view.dragging = { slice, move: true };
		expect(put()).toBe(7);
		view.dragging = null;
	});

	it('is not pasted into a document that does not have the list', () => {
		const a = room()('Ada', true);
		makeList(a, 'number');
		const { doc } = viewOf(a).state;
		const slice = doc.slice(0, doc.content.size);
		expect(withoutUnknownLists(slice, coreOf(a).model, doc)).toBe(slice);
		const other = createDocument();
		const pasted = withoutUnknownLists(slice, other, modelToDoc(other));
		expect(pasted.content.firstChild!.attrs).toMatchObject({ numId: null, ilvl: null });
		expect(pasted.openStart).toBe(slice.openStart);
	});
});
