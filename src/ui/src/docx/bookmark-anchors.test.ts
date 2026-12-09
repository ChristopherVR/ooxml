// @vitest-environment jsdom
// Bookmarks edited in the body editor follow Word's rules (measured with Word's COM automation:
// Selection.TypeText, Delete and TypeParagraph at bookmark edges) and are saved where they are.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from 'ooxml-core/docx';
import { trackChangesPlugin } from 'ooxml-core/docx/ui';
import { history, undo } from 'prosemirror-history';
import { Slice } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { splitBlock, joinBackward } from 'prosemirror-commands';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { addBookmark, bookmarkRanges, deleteBookmark } from './bookmark-commands';
import { assignMissingParagraphIds, docToModel, modelToDoc } from './model-adapter';
import { EditorView } from 'prosemirror-view';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;

async function open(bodyXml: string, tracked = false) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	let state = EditorState.create({
		doc: modelToDoc(loaded.model),
		plugins: [
			history(),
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
	// As the editor does, a paragraph a split copied its id to gets a new one.
	const dispatch = (tr: Transaction) => {
		state = state.apply(tr);
		const repaired = assignMissingParagraphIds(state);
		if (repaired) state = state.apply(repaired);
	};
	const apply = (edit: (tr: Transaction, state: EditorState) => Transaction | void) => {
		const tr = state.tr;
		dispatch(edit(tr, state) ?? tr);
	};
	const command = (fn: (state: EditorState, dispatch: (tr: Transaction) => void) => boolean) => {
		fn(state, dispatch);
	};
	return {
		loaded,
		apply,
		command,
		get state() {
			return state;
		},
		set state(next) {
			state = next;
		},
		/** Each bookmark's text. */
		texts: () =>
			Object.fromEntries(
				bookmarkRanges(state.doc).map(({ name, from, to }) => [
					name,
					state.doc.textBetween(from, to, '¶'),
				]),
			),
		/** The saved paragraphs with `[name` and `name]` at the bookmark markers. */
		async saved() {
			const bytes = await loaded.save(docToModel(state.doc, loaded.model));
			const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
			const names = new Map<string, string>();
			const ids = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)"/g)].map(([, id]) => id);
			expect(new Set(ids).size).toBe(ids.length);
			return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(([paragraph]) =>
				[
					...paragraph.matchAll(
						/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/>|<w:bookmarkEnd w:id="(\d+)"\/>|<w:t[^>]*>([^<]*)<\/w:t>|<w:delText[^>]*>([^<]*)<\/w:delText>/g,
					),
				]
					.map(([, id, name, endId, text, deleted]) => {
						if (name) {
							names.set(id!, name);
							return `[${name}`;
						}
						if (endId) return `${names.get(endId) ?? `?${endId}`}]`;
						return text ?? (deleted !== undefined ? `{-${deleted}}` : '');
					})
					.join(''),
			);
		},
	};
}

/** "Hello world here" with "world" bookmarked: positions 7 to 12 in the editor. */
const HELLO = `<w:p>${run('Hello ')}${start(1, 'bm')}${run('world')}${end(1)}${run(' here')}</w:p>`;

describe('bookmarks follow their text in the editor', () => {
	it('takes in text typed at its start or inside, not at its end', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.insertText('X', 7));
		editor.apply((tr) => tr.insertText('Z', 10));
		editor.apply((tr) => tr.insertText('Y', 14));
		expect(editor.texts()).toEqual({ bm: 'XwoZrld' });
		expect(await editor.saved()).toEqual(['Hello [bmXwoZrldbm]Y here']);
	});

	it('is deleted with all of its text, and comes back on undo', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.delete(6, 13));
		expect(editor.texts()).toEqual({});
		expect(await editor.saved()).toEqual(['Hellohere']);
		editor.command(undo);
		expect(editor.texts()).toEqual({ bm: 'world' });
		expect(await editor.saved()).toEqual(['Hello [bmworldbm] here']);
	});

	it('is deleted when typing replaces all of its text', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.insertText('Q', 7, 12));
		expect(editor.texts()).toEqual({});
	});

	it('keeps what is left when part of its text is deleted', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.delete(5, 9));
		expect(editor.texts()).toEqual({ bm: 'rld' });
		expect(await editor.saved()).toEqual(['Hell[bmrldbm] here']);
	});

	it('keeps an empty bookmark before text typed at it, and deletes it inside a deletion', async () => {
		const editor = await open(
			`<w:p>${run('Hello ')}${start(1, 'bm')}${end(1)}${run('world')}</w:p>`,
		);
		editor.apply((tr) => tr.insertText('X', 7));
		expect(await editor.saved()).toEqual(['Hello [bmbm]Xworld']);
		// A deletion that ends at the bookmark keeps it.
		editor.apply((tr) => tr.delete(6, 7));
		expect(editor.texts()).toEqual({ bm: '' });
		editor.apply((tr) => tr.delete(5, 8));
		expect(editor.texts()).toEqual({});
	});

	it('spans two paragraphs after Enter inside it, and keeps out one made at its end', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.setSelection(TextSelection.create(tr.doc, 9)));
		editor.command(splitBlock);
		expect(editor.texts()).toEqual({ bm: 'wo¶rld' });
		expect(await editor.saved()).toEqual(['Hello [bmwo', 'rldbm] here']);
		const second = await open(HELLO);
		second.apply((tr) => tr.setSelection(TextSelection.create(tr.doc, 12)));
		second.command(splitBlock);
		expect(await second.saved()).toEqual(['Hello [bmworldbm]', ' here']);
	});

	it('takes in a paragraph mark made at its start', async () => {
		const editor = await open(HELLO);
		editor.apply((tr) => tr.setSelection(TextSelection.create(tr.doc, 7)));
		editor.command(splitBlock);
		expect(editor.texts()).toEqual({ bm: '¶world' });
	});

	it('carries an end into the paragraph it is joined to', async () => {
		const editor = await open(
			`<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('Three')}${end(3)}${run(' four')}</w:p>`,
		);
		editor.apply((tr) => tr.setSelection(TextSelection.create(tr.doc, 10)));
		editor.command(joinBackward);
		expect(editor.texts()).toEqual({ span: 'twoThree' });
		expect(await editor.saved()).toEqual(['One [spantwoThreespan] four']);
	});

	it('does not copy a bookmark with pasted text', async () => {
		const editor = await open(HELLO + `<w:p>${run('Next')}</w:p>`);
		const view = new EditorView(document.createElement('div'), { state: editor.state });
		const copied = editor.state.doc.slice(0, editor.state.doc.child(0).nodeSize);
		const pasted = view.someProp('transformPasted', (transform) =>
			transform(copied, view, false),
		) as Slice;
		editor.apply((tr) => tr.replace(tr.doc.content.size, tr.doc.content.size, pasted));
		expect(bookmarkRanges(editor.state.doc).map((range) => range.name)).toEqual(['bm']);
		view.destroy();
	});

	it('moves with its text when the text is cut and pasted, once', async () => {
		const editor = await open(HELLO + `<w:p>${run('Next')}</w:p>`);
		const cut = editor.state.doc.slice(7, 12);
		editor.apply((tr) => tr.setSelection(TextSelection.create(tr.doc, 7, 12)));
		editor.apply((tr) => tr.deleteSelection().setMeta('uiEvent', 'cut'));
		expect(editor.texts()).toEqual({});
		const paste = () =>
			editor.apply((tr) =>
				tr
					.setSelection(TextSelection.create(tr.doc, tr.doc.content.size - 1))
					.replaceSelection(cut)
					.setMeta('uiEvent', 'paste'),
			);
		paste();
		expect(editor.texts()).toEqual({ bm: 'world' });
		// The name is taken now: a second paste of the same text brings no second bookmark.
		paste();
		expect(await editor.saved()).toEqual(['Hello  here', 'Next[bmworldbm]world']);
		// Undoing the pastes and the cut puts the bookmark back where it was.
		for (let step = 0; step < 3; step++) editor.command(undo);
		expect(await editor.saved()).toEqual(['Hello [bmworldbm] here', 'Next']);
	});

	it('keeps a bookmark whose text is deleted as a tracked change', async () => {
		const editor = await open(HELLO, true);
		editor.apply((tr) => tr.delete(7, 12));
		expect(editor.texts()).toEqual({ bm: 'world' });
		expect(await editor.saved()).toEqual(['Hello [bm{-world}bm] here']);
	});
});

describe('bookmark markers at one place', () => {
	it('keep the order Word wrote them in when other text is edited (23-ompi)', async () => {
		// Word ends "c" between "a" and "b", all after the last character.
		const marked = `<w:p>${start(1, 'a')}${start(2, 'b')}${run('Heading ')}${start(3, 'c')}${run('text')}${end(1)}${end(3)}${end(2)}</w:p>`;
		const editor = await open(`<w:p>${run('Hello')}</w:p>${marked}`);
		editor.apply((tr) => tr.insertText('X', 6));
		const bytes = await editor.loaded.save(docToModel(editor.state.doc, editor.loaded.model));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(marked);
	});
});

/**
 * A paragraph whose bookmark markers the parser cannot place among its runs (a content control
 * nested in another, as Word's forms write it): the writer keeps its markers where they are.
 */
const sdt = (id: number, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const NESTED = `<w:p>${run('Je ')}${sdt(1, sdt(2, run('nom')))}${run(' sous ')}${start(5, 'Texte2')}${run('champ')}${end(5)}${run(' fin')}</w:p>`;

describe('bookmarks of a paragraph whose markers were not placed', () => {
	const paragraphXml = async (editor: Awaited<ReturnType<typeof open>>) => {
		const bytes = await editor.loaded.save(docToModel(editor.state.doc, editor.loaded.model));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(([paragraph]) => paragraph);
	};

	it('are not spread over the paragraph by an edit elsewhere (107)', async () => {
		const editor = await open(`<w:p>${run('Hello')}</w:p>${NESTED}`);
		editor.apply((tr) => tr.insertText('X', 6));
		const [first, nested] = await paragraphXml(editor);
		expect(first).toContain('HelloX');
		expect(nested).toBe(NESTED);
	});

	it('stay around their text when the paragraph itself is edited', async () => {
		const editor = await open(`<w:p>${run('Hello')}</w:p>${NESTED}`);
		editor.apply((tr) => tr.insertText('X', 6));
		const end = editor.state.doc.content.size - 1;
		editor.apply((tr) => tr.insertText('Z', end));
		expect((await editor.saved())[1]).toBe('Je nom sous [Texte2champTexte2] finZ');
	});
});

describe('bookmarks of paragraphs an edit does not touch', () => {
	it('stay as Word wrote them, whatever their names (105, 128, 140)', async () => {
		// Two bookmarks of one name, and a bookmark whose start is in an earlier paragraph.
		const first = `<w:p>${start(1, 'dup')}${run('One')}${end(1)}${start(3, 'span')}</w:p>`;
		const later = `<w:p>${run('Two')}${end(3)}${start(2, 'dup')}${run('Three')}${end(2)}</w:p>`;
		const editor = await open(`${first}<w:p>${run('Edit')}</w:p>${later}`);
		const at = editor.state.doc.child(0).nodeSize + 3;
		editor.apply((tr) => tr.insertText('X', at));
		const bytes = await editor.loaded.save(docToModel(editor.state.doc, editor.loaded.model));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(first);
		expect(xml).toContain(later);
		expect(xml).toContain('EdXit');
	});
});

describe('bookmarks an edit sends to a paragraph it does not touch', () => {
	const cell = (inner: string) =>
		`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${inner}</w:p></w:tc></w:tr></w:tbl>`;
	/** Deletes the paragraphs `first` to `last` (child indexes of the body) whole. */
	const deleteParagraphs = (
		editor: Awaited<ReturnType<typeof open>>,
		first: number,
		last = first,
	) =>
		editor.apply((tr, state) => {
			let from = 0;
			for (let index = 0; index < first; index++) from += state.doc.child(index).nodeSize;
			let to = from;
			for (let index = first; index <= last; index++) to += state.doc.child(index).nodeSize;
			return tr.delete(from, to);
		});

	it('keeps a start whose paragraph is deleted right before a table', async () => {
		// The start goes to the first paragraph of the first cell, past the table, row and cell.
		const editor = await open(
			`<w:p>${run('Keep')}</w:p><w:p>${start(1, 'b')}${run('Gone')}</w:p>${cell(`${run('Cell')}${end(1)}`)}<w:p>${run('After')}</w:p>`,
		);
		deleteParagraphs(editor, 1);
		expect(await editor.saved()).toEqual(['Keep', '[bCellb]', 'After']);
	});

	it('keeps a start when several paragraphs before a table are deleted', async () => {
		const editor = await open(
			`<w:p>${run('Keep')}</w:p><w:p>${start(1, 'b')}${run('Gone')}</w:p><w:p>${run('Also gone')}</w:p>${cell(`${run('Cell')}${end(1)}`)}<w:p>${run('After')}</w:p>`,
		);
		deleteParagraphs(editor, 1, 2);
		expect(await editor.saved()).toEqual(['Keep', '[bCellb]', 'After']);
	});
});

describe('the Bookmark commands on a selection', () => {
	it('adds a bookmark around the selection and saves it there', async () => {
		const editor = await open(`<w:p>${run('Hello world here')}</w:p>`);
		const view = new EditorView(document.createElement('div'), { state: editor.state });
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 7, 12)));
		expect(addBookmark(view, 'Place')).toBe('added');
		editor.state = view.state;
		expect(editor.texts()).toEqual({ Place: 'world' });
		expect(await editor.saved()).toEqual(['Hello [PlaceworldPlace] here']);
		expect(deleteBookmark(view, 'Place')).toBe(true);
		editor.state = view.state;
		expect(await editor.saved()).toEqual(['Hello world here']);
		view.destroy();
	});
});
