// @vitest-environment jsdom
// Two people who write in one footnote, endnote, header or footer at the same time, in a Yjs room and
// in a step session: every letter of both is kept, undo takes back one's own, and the file has it all.
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument, loadDocx, type Block, type DocumentModel } from 'ooxml-core/docx';
import { CollaborationAuthority, DocxEditorElement } from './index';
import type { EditorCore } from './editor-core';
import { editorBindings } from './editor-commands';
import { modelToDoc } from './model-adapter';
import { headerFooterTransaction, notesTransaction } from './parts-story-writes';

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

const paragraph = (id: string, text: string): Block => ({
	type: 'paragraph',
	id,
	runs: text ? [{ text }] : [],
});
const notes = { footnotes: 'footnote', endnotes: 'endnote' } as const;
const source = (): DocumentModel => {
	const model = createDocument();
	const reference = (kind: 'footnote' | 'endnote') => ({
		text: '',
		noteReference: { kind, id: '2' },
	});
	return {
		...model,
		blocks: [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [{ text: 'Body' }, reference('footnote'), reference('endnote')],
			},
			paragraph('p2', 'End'),
		],
		footnotes: [{ id: '2', blocks: [paragraph('f1', 'footnotes text')] }],
		endnotes: [{ id: '2', blocks: [paragraph('e1', 'endnotes text')] }],
	} as DocumentModel;
};
type Story = 'footnotes' | 'endnotes' | 'headers' | 'footers';
const STORIES: readonly Story[] = ['footnotes', 'endnotes', 'headers', 'footers'];
/** One of each attribute. */
const TWO: readonly Story[] = ['footnotes', 'headers'];

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = source();
	const view = viewOf(editor);
	for (const [kind, id] of [
		['headers', 'h1'],
		['footers', 'g1'],
	] as const)
		view.dispatch(
			headerFooterTransaction(view.state, editor.documentModel!, kind, 'default', 0, [
				paragraph(id, `${kind} text`),
			]),
		);
	return editor;
}

const blocksOf = (model: DocumentModel, story: Story): Block[] =>
	story in notes
		? model[story as 'footnotes']!.find(({ id }) => id === '2')!.blocks
		: model.sections![0]![story as 'headers']!.default!.blocks;
const textOf = (model: DocumentModel, story: Story): string =>
	blocksOf(model, story)
		.map((block) =>
			block.type === 'paragraph' ? block.runs.map(({ text }) => text).join('') : '[table]',
		)
		.join('\n');
const shown = (editor: DocxEditorElement, story: Story) => textOf(editor.documentModel!, story);

function rewrite(
	editor: DocxEditorElement,
	story: Story,
	change: (blocks: Block[]) => Block[],
): void {
	const view = viewOf(editor);
	const model = editor.documentModel!;
	const blocks = change(structuredClone(blocksOf(model, story)));
	view.dispatch(
		story in notes
			? notesTransaction(view.state, model, notes[story as 'footnotes'], new Map([['2', blocks]]))
			: headerFooterTransaction(view.state, model, story as 'headers', 'default', 0, blocks),
	);
}
/** Types `text` before or after the text of the story's first paragraph. */
const type = (editor: DocxEditorElement, story: Story, text: string, before = false) =>
	rewrite(editor, story, (blocks) => {
		const [first] = blocks;
		if (first?.type !== 'paragraph') throw new Error('no paragraph');
		if (before) first.runs.unshift({ text });
		else first.runs.push({ text });
		return blocks;
	});
const step = (editor: DocxEditorElement, key: 'Mod-z' | 'Mod-y') => {
	const view = viewOf(editor);
	editorBindings[key]!(view.state, view.dispatch, view);
};

interface Pair {
	a: DocxEditorElement;
	b: DocxEditorElement;
	meet(): Promise<void>;
}
function yjsPair(ids: readonly [number, number] = [5_000_001, 5_000_002]): Pair {
	let online = true;
	const hub = createMemoryHub({ filter: () => online });
	const enter = (id: number) => {
		const doc = new Y.Doc();
		doc.clientID = id;
		const session = createCollabSession({
			doc,
			roomId: 'stories',
			provider: transportProvider({ transport: hub.createTransport('stories') }),
			user: { name: `user ${id}` },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	};
	const [first, second] = [enter(ids[0]), enter(ids[1])];
	const [a, b] = [mount(), mount()];
	a.startYjsCollaboration(first, { documentId: 'source', initializeIfEmpty: true });
	b.startYjsCollaboration(second, { documentId: 'source' });
	online = false;
	return {
		a,
		b,
		async meet() {
			online = true;
			for (let round = 0; round < 3; round++) {
				a.resyncCollaboration();
				b.resyncCollaboration();
				await new Promise((resolve) => setTimeout(resolve, 0));
			}
			online = false;
		},
	};
}
function stepPair(order: readonly [number, number] = [1, 2]): Pair {
	const [a, b] = [mount(), mount()];
	const authority = new CollaborationAuthority({
		sessionId: 'stories',
		doc: modelToDoc(a.documentModel!),
	});
	a.startCollaboration({ sessionId: 'stories', clientId: 'a' });
	b.startCollaboration({ sessionId: 'stories', clientId: 'b' });
	const senders = order[0] < order[1] ? [a, b] : [b, a];
	return {
		a,
		b,
		async meet() {
			for (let round = 0; round < 5; round++)
				for (const sender of senders) {
					const pending = sender.getPendingCollaboration();
					if (!pending) continue;
					const result = authority.submit(pending);
					if (result.status === 'rejected') continue;
					for (const editor of [a, b])
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
		},
	};
}

for (const [name, pair] of [
	['Yjs room', yjsPair],
	['step session', stepPair],
] as const)
	describe(`two people in one story of a ${name}`, () => {
		const agree = async ({ a, b, meet }: Pair, story: Story, text: string) => {
			await meet();
			expect([shown(a, story), shown(b, story)]).toEqual([text, text]);
			const attrs = [a, b].map((editor) => viewOf(editor).state.doc.attrs);
			for (const attribute of ['noteParts', 'sectionParts'])
				expect(attrs[0]![attribute]).toBe(attrs[1]![attribute]);
		};

		for (const story of STORIES)
			it.each(
				TWO.includes(story)
					? ([
							[1, 2],
							[2, 1],
						] as const)
					: ([[1, 2]] as const),
			)(`keep what both type in the ${story} (%i, %i)`, async (one, two) => {
				const both = pair([5_000_000 + one, 5_000_000 + two]);
				const { a, b } = both;
				type(a, story, 'Ada ', true);
				type(b, story, ' Bob');
				await agree(both, story, `Ada ${story} text Bob`);
				// Once more, on what they made together, a letter at a time.
				for (const letter of 'xyz') type(a, story, letter);
				for (const letter of '321') type(b, story, letter, true);
				await agree(both, story, `123Ada ${story} text Bobxyz`);
				for (const editor of [a, b]) {
					const { model } = await loadDocx(await editor.saveBytes());
					const saved =
						story in notes
							? model[story as 'footnotes']!.map((note) =>
									textOf({ ...model, [story]: [{ ...note, id: '2' }] }, story),
								)
							: [textOf(model, story)];
					expect(saved.map((text) => text.trim())).toContain(`123Ada ${story} text Bobxyz`);
				}
			});

		it.each(TWO)('take back only their own of the %s', async (story) => {
			const both = pair();
			const { a, b } = both;
			type(a, story, 'Ada ', true);
			await agree(both, story, `Ada ${story} text`);
			type(b, story, ' Bob');
			await agree(both, story, `Ada ${story} text Bob`);
			step(a, 'Mod-z');
			await agree(both, story, `${story} text Bob`);
			step(a, 'Mod-y');
			await agree(both, story, `Ada ${story} text Bob`);
			step(b, 'Mod-z');
			await agree(both, story, `Ada ${story} text`);
		});

		it.each(TWO)('take back their own of the %s after typing apart', async (story) => {
			const both = pair();
			const { a, b } = both;
			type(a, story, 'Ada ', true);
			type(b, story, ' Bob');
			await agree(both, story, `Ada ${story} text Bob`);
			step(b, 'Mod-z');
			await agree(both, story, `Ada ${story} text`);
			step(a, 'Mod-z');
			await agree(both, story, `${story} text`);
			step(b, 'Mod-y');
			await agree(both, story, `${story} text Bob`);
		});

		it('keep a paragraph that one adds beside what the other types', async () => {
			const both = pair();
			const { a, b } = both;
			rewrite(a, 'headers', (blocks) => [...blocks, paragraph('new', 'second')]);
			type(b, 'headers', '!');
			await agree(both, 'headers', 'headers text!\nsecond');
		});

		it('keep what the other wrote in a paragraph whose author takes it back', async () => {
			const both = pair();
			const { a, b } = both;
			rewrite(a, 'footnotes', (blocks) => [...blocks, paragraph('new', 'second')]);
			await agree(both, 'footnotes', 'footnotes text\nsecond');
			rewrite(b, 'footnotes', ([first, added]) => {
				if (added?.type === 'paragraph') added.runs.push({ text: ' by Bob' });
				return [first!, added!];
			});
			await agree(both, 'footnotes', 'footnotes text\nsecond by Bob');
			step(a, 'Mod-z');
			await agree(both, 'footnotes', 'footnotes text\n by Bob');
			const ids = blocksOf(a.documentModel!, 'footnotes').map(({ id }) => id);
			expect(ids.every(Boolean)).toBe(true);
			await a.saveBytes();
		});

		it('keep what one wrote in two places around a word that the other deletes', async () => {
			const both = pair();
			const { a, b } = both;
			type(a, 'headers', ' and more');
			await agree(both, 'headers', 'headers text and more');
			// Two edits within half a second are one step to undo.
			await new Promise((resolve) => setTimeout(resolve, 600));
			type(b, 'headers', 'Bob ', true);
			type(b, 'headers', '!');
			rewrite(a, 'headers', () => [paragraph('h1', 'headers and more')]);
			await agree(both, 'headers', 'Bob headers and more!');
			step(a, 'Mod-z');
			await agree(both, 'headers', 'Bob headers text and more!');
		});

		it('keep what one typed before their connection came back', async () => {
			const both = pair();
			const { a, b } = both;
			type(a, 'footnotes', 'Ada ', true);
			await agree(both, 'footnotes', 'Ada footnotes text');
			type(a, 'footnotes', '1');
			type(b, 'footnotes', '2', true);
			if (name === 'Yjs room') b.reconnectCollaboration();
			await agree(both, 'footnotes', '2Ada footnotes text1');
		});

		it('keep a header that one removes, or not, the same for both', async () => {
			const both = pair();
			const { a, b, meet } = both;
			const view = viewOf(a);
			const parts = JSON.parse(String(view.state.doc.attrs.sectionParts)) as { headers?: object }[];
			delete parts[0]!.headers;
			view.dispatch(view.state.tr.setDocAttribute('sectionParts', JSON.stringify(parts)));
			type(b, 'headers', '!');
			await meet();
			const [one, two] = [a, b].map((editor) => viewOf(editor).state.doc.attrs.sectionParts);
			expect(one).toBe(two);
			await a.saveBytes();
		});
	});
