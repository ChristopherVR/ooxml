// @vitest-environment jsdom
// Lists that are one attribute of a document (comment threads, headers and footers) in a step
// session: undo takes back this person's entries only, and nobody's text is lost with them.
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument, sectionsOf, type Comment, type Paragraph } from 'ooxml-core/docx';
import {
	commentAnchors,
	commentThreadsFromDoc,
	removeCommentThread,
	replyToComment,
	updateCommentThreads,
} from 'ooxml-core/docx/ui';
import JSZip from 'jszip';
import type { EditorView } from 'prosemirror-view';
import { TextSelection } from 'prosemirror-state';
import { CollaborationAuthority, DocxEditorElement } from './index';
import { addComment } from './comment-commands';
import { wordCommentThreads } from './comments-panel';
import { editorBindings } from './editor-commands';
import { modelToDoc } from './model-adapter';
import { headerFooterTransaction } from './parts-story-writes';
import { renderStoryPreview } from './story-render';

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
});
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const paragraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
});

function pair() {
	const [a, b] = ['a', 'b'].map((clientId) => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editors.push(editor);
		const model = { ...createDocument(), blocks: [paragraph('p1', 'First text')] };
		const [section] = sectionsOf(model);
		editor.documentModel = {
			...model,
			sections: [
				{
					...section!,
					headers: { default: { partName: 'word/header1.xml', blocks: [paragraph('h', 'H')] } },
					footers: { default: { partName: 'word/footer1.xml', blocks: [paragraph('f', 'F')] } },
				},
			],
		};
		return { editor, clientId };
	}) as [
		{ editor: DocxEditorElement; clientId: string },
		{ editor: DocxEditorElement; clientId: string },
	];
	const authority = new CollaborationAuthority({
		sessionId: 'lists',
		doc: modelToDoc(a.editor.documentModel!),
	});
	for (const { editor, clientId } of [a, b])
		editor.startCollaboration({ sessionId: 'lists', clientId });
	const both = [a.editor, b.editor];
	return {
		both,
		ada: viewOf(a.editor),
		bob: viewOf(b.editor),
		meet() {
			for (let round = 0; round < 4; round++)
				for (const sender of both) {
					const pending = sender.getPendingCollaboration();
					if (!pending) continue;
					const result = authority.submit(pending);
					if (result.status === 'rejected') throw new Error(result.reason);
					for (const editor of both)
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
		},
	};
}
const press = (view: EditorView, key: 'Mod-z' | 'Mod-y') =>
	expect(editorBindings[key]!(view.state, view.dispatch, view)).toBe(true);
const threads = (view: EditorView) => commentThreadsFromDoc(view.state.doc)!;
const comment = (view: EditorView, at: number, to = at + 2) => {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at, to)));
	addComment(view, 'Ada', 'question', () => 'root');
};
const reply = (view: EditorView, author = 'Bob', id = 'reply') =>
	updateCommentThreads(
		view,
		replyToComment(threads(view), 'root', author, 'answer', () => id),
	);
const kept = async ({ both }: ReturnType<typeof pair>) => {
	for (const editor of both) {
		const view = viewOf(editor);
		expect(threads(view).map(({ id }) => id)).toEqual(['root', 'reply']);
		expect(commentAnchors(view)).toHaveLength(1);
		expect(wordCommentThreads(threads(view))[0]!.comments.map(({ text }) => text)).toEqual([
			'question',
			'answer',
		]);
		const zip = await JSZip.loadAsync(await editor.saveBytes());
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.split('<w:commentReference ')).toHaveLength(3);
	}
	expect(both[0]!.documentModel!.blocks).toEqual(both[1]!.documentModel!.blocks);
};

describe('a comment that somebody else answered', () => {
	it.each([
		['text', 2, 4],
		['a point', 7, 7],
	])('stays on %s when its author undoes it, and over redo and undo', async (_on, from, to) => {
		const people = pair();
		comment(people.ada, from, to);
		people.meet();
		reply(people.bob);
		people.meet();
		press(people.ada, 'Mod-z');
		people.meet();
		await kept(people);
		press(people.ada, 'Mod-y');
		people.meet();
		await kept(people);
		press(people.ada, 'Mod-z');
		people.meet();
		await kept(people);
	});

	it.each([0, 1])('stays when it is deleted while the answer is written (%i)', async (first) => {
		const people = pair();
		comment(people.ada, 2);
		people.meet();
		reply(people.ada, 'Ada', 'older');
		people.meet();
		const [deleting, answering] = first ? [people.bob, people.ada] : [people.ada, people.bob];
		removeCommentThread(deleting, 'root');
		reply(answering);
		people.meet();
		await kept(people);
	});

	it('goes when nobody else answered it', () => {
		const people = pair();
		comment(people.ada, 2);
		people.meet();
		people.bob.dispatch(people.bob.state.tr.insertText('typed', 8));
		people.meet();
		press(people.ada, 'Mod-z');
		people.meet();
		for (const view of [people.ada, people.bob]) {
			expect(threads(view)).toEqual([]);
			expect(commentAnchors(view)).toEqual([]);
		}
	});
});

it('shows an answer whose comment is gone as a comment of its own', () => {
	const comments: Comment[] = [
		{ id: '1', author: 'Ada', text: 'first' },
		{ id: '2', author: 'Bob', text: 'answer', parentId: '1' },
		{ id: '3', author: 'Bob', text: 'orphan', parentId: '9' },
		{ id: '4', author: 'Cy', text: 'to an answer', parentId: '2' },
		{ id: '5', author: 'Cy', text: 'to itself', parentId: '5' },
	];
	expect(wordCommentThreads(comments).map((thread) => thread.comments.map(({ id }) => id))).toEqual(
		[['1', '2'], ['3'], ['4'], ['5']],
	);
});

it('takes notes and comments of a peer that hold no such thing without failing', async () => {
	const { both, ada } = pair();
	const send = (version: number, attr: string, value: unknown) =>
		expect(
			both[0]!.receiveCollaboration({
				protocol: 1,
				sessionId: 'lists',
				batchId: String(version + 1),
				version,
				clientId: 'mallory',
				steps: [{ stepType: 'docAttr', attr, value: JSON.stringify(value) }],
			}),
		).toBe('applied');
	const cell = { paragraphs: [] };
	const run = { text: 'note', image: 5, ruby: 5, equation: 5, commentIds: 5, revision: null };
	const blocks = [
		{ type: 'table', id: 't', rows: [[cell], []] },
		{ type: 'paragraph', id: 'n', runs: [run, { text: 'x', color: 'x', fieldCode: 5 }] },
	];
	send(0, 'noteParts', { footnotes: [{ id: '1', blocks }], constructor: [{ id: '1' }] });
	send(1, 'commentThreads', [
		null,
		{ id: 'c', author: 'M', text: 'comment', displayRuns: 5, date: 5, parentId: 5 },
		{ id: 'd', author: 'M', text: 'other', displayRuns: [null] },
	]);
	expect(threads(ada)).toEqual([
		{ id: 'c', author: 'M', text: 'comment' },
		{ id: 'd', author: 'M', text: 'other' },
	]);
	const notes = both[0]!.documentModel!.footnotes!;
	expect(notes[0]!.blocks[1]).toMatchObject({ runs: [{ text: 'note' }, { text: 'x' }] });
	expect(renderStoryPreview(notes[0]!.blocks, both[0]!.documentModel!).textContent).toBe('notex');
	await both[0]!.saveBytes();
});

describe('headers and footers', () => {
	const write = (view: EditorView, kind: 'headers' | 'footers', text: string) => {
		const editor = editors.find((item) => viewOf(item) === view)!;
		const blocks = [paragraph(kind[0]!, text)];
		view.dispatch(
			headerFooterTransaction(view.state, editor.documentModel!, kind, 'default', 0, blocks),
		);
	};
	const texts = ({ both }: ReturnType<typeof pair>) =>
		both.map((editor) =>
			(['headers', 'footers'] as const)
				.map(
					(kind) =>
						(editor.documentModel!.sections![0]![kind]!.default!.blocks[0] as Paragraph).runs[0]!
							.text,
				)
				.join(),
		);

	it("undoes this person's edit and keeps the other's", () => {
		const people = pair();
		write(people.ada, 'headers', 'by Ada');
		people.meet();
		write(people.bob, 'footers', 'by Bob');
		people.meet();
		press(people.ada, 'Mod-z');
		people.meet();
		expect(texts(people)).toEqual(['H,by Bob', 'H,by Bob']);
		press(people.ada, 'Mod-y');
		people.meet();
		expect(texts(people)).toEqual(['by Ada,by Bob', 'by Ada,by Bob']);
	});

	it("takes back their own words of one that the other changed since, and leaves the other's", () => {
		const people = pair();
		write(people.ada, 'headers', 'by Ada');
		people.meet();
		write(people.bob, 'headers', 'by Bob');
		people.meet();
		press(people.ada, 'Mod-z');
		people.meet();
		// Bob wrote his name over that of Ada; the rest was still hers.
		const [one, two] = texts(people);
		expect(['BobH,F', 'HBob,F']).toContain(one);
		expect(two).toBe(one);
	});

	it('keeps both edits made at once', () => {
		const people = pair();
		write(people.ada, 'headers', 'by Ada');
		write(people.bob, 'footers', 'by Bob');
		people.meet();
		expect(texts(people)).toEqual(['by Ada,by Bob', 'by Ada,by Bob']);
	});

	it.each(['5', '[5]', '[null]', '{', 'null', '[{"headers":{"default":5}}]', '[{"headers":5}]'])(
		'takes malformed ones of a peer without failing: %s',
		async (value) => {
			const { both } = pair();
			const [editor] = both;
			expect(
				editor!.receiveCollaboration({
					protocol: 1,
					sessionId: 'lists',
					batchId: '1',
					version: 0,
					clientId: 'mallory',
					steps: [{ stepType: 'docAttr', attr: 'sectionParts', value }],
				}),
			).toBe('applied');
			await editor!.saveBytes();
		},
	);
});
