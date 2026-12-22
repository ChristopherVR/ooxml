import { Schema, type Mark } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { history, undo } from 'prosemirror-history';
import { createDocument, loadDocx, saveDocx } from '../../../docx';
import { CollaborationClient } from '../../../docx/ui/collaboration';
import { NotePartsStep, restoreNoteParts } from '../../../docx/ui/note-parts';
import { runPropertiesMark } from '../../../docx/ui/run-extra-mark';
import type { SecurityCase } from '../case';

const schema = new Schema({
	nodes: { doc: { content: 'text*', attrs: { noteParts: { default: null } } }, text: {} },
});
const note = { id: '1', blocks: [{ type: 'paragraph', runs: [{ text: 'mine' }] }] };

// Run properties and notes that a peer of a step session or a room puts into the document.
export const cases: readonly SecurityCase[] = [
	{
		// The first four threw while the received steps were applied, or when the notes were read.
		name: 'malformed notes in a step a peer sends are left out and never throw',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			return ['{"footnotes":[null]}', '{"footnotes":5}', '[5]', '{', 'null'].map((value) => {
				const client = new CollaborationClient({ sessionId: 's', clientId: 'a' });
				let state = EditorState.create({ schema, plugins: [client.plugin] });
				state = state.apply(
					state.tr.step(new NotePartsStep(JSON.stringify({ footnotes: [note] }))),
				);
				const received = client.receive(state, {
					protocol: 1,
					sessionId: 's',
					batchId: '1',
					version: 0,
					clientId: 'mallory',
					steps: [{ stepType: 'docAttr', attr: 'noteParts', value }],
				});
				if (received.status === 'applied') state = state.apply(received.transaction);
				const own = restoreNoteParts(state.doc.attrs.noteParts, {}).footnotes?.length ?? 0;
				const peers = Object.keys(restoreNoteParts(value, {})).length;
				return `${received.status} ${own} ${peers}`;
			});
		},
		expected: ['applied 1 1', 'applied 1 0', 'applied 1 0', 'applied 1 0', 'applied 1 0'],
	},
	{
		// Each threw: the list names while a step was merged or undone, the rest when notes were saved.
		name: 'list names and note runs of a peer that are none are left out and never throw',
		limits: { ms: 1_500, heapMb: 128 },
		async run() {
			const client = new CollaborationClient({ sessionId: 's', clientId: 'a' });
			let state = EditorState.create({ schema, plugins: [client.plugin, history()] });
			state = state.apply(state.tr.step(new NotePartsStep(JSON.stringify({ footnotes: [note] }))));
			const blocks = [
				{
					type: 'paragraph',
					runs: [{ text: 'peer', image: 5, ruby: 5, revision: null, commentIds: 5, ligatures: 5 }],
				},
			];
			const received = client.receive(state, {
				protocol: 1,
				sessionId: 's',
				batchId: '1',
				version: 0,
				clientId: 'mallory',
				steps: [
					{
						stepType: 'docAttr',
						attr: 'noteParts',
						value: `{"footnotes":[{"id":"2","blocks":${JSON.stringify(blocks)}}],"constructor":[{"id":"1"}],"__proto__":[{"id":"1"}]}`,
					},
				],
			});
			if (received.status === 'applied') state = state.apply(received.transaction);
			const ids = () =>
				restoreNoteParts(state.doc.attrs.noteParts, {})
					.footnotes?.map(({ id }) => id)
					.join() ?? '';
			const seen = [ids()];
			undo(state, (tr) => (state = state.apply(tr)));
			seen.push(ids());
			const model = { ...createDocument(), ...restoreNoteParts(state.doc.attrs.noteParts, {}) };
			const saved = await loadDocx(await saveDocx(model));
			const [block] = saved.model.footnotes?.[0]?.blocks ?? [];
			seen.push(block?.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : '');
			return seen;
		},
		expected: ['2,1', '2', 'peer'],
	},
	{
		// Each made every later save throw, so the document could not be saved any more.
		name: 'note paragraphs, tables and cells of a peer with bad values still save',
		limits: { ms: 1_500, heapMb: 128 },
		async run() {
			const paragraph = { type: 'paragraph', id: 'n', runs: [{ text: 'peer' }] };
			const seen: string[] = [];
			for (const block of [
				{ ...paragraph, align: 5 },
				{ ...paragraph, markRevision: null },
				{ ...paragraph, bookmarks: 5 },
				{ ...paragraph, sourceParagraphPropertiesXml: 5 },
				{ type: 'table', id: 't', grid: 5, rows: [[{ paragraphs: [paragraph] }]] },
				{ type: 'table', id: 't', rows: [[{ paragraphs: [paragraph], gridSpan: 'x' }]] },
				// This one ran out of memory instead.
				{ type: 'table', id: 't', rows: [[{ paragraphs: [paragraph], gridSpan: 1e9 }]] },
			]) {
				const value = JSON.stringify({ footnotes: [{ id: '1', blocks: [block, paragraph] }] });
				const model = { ...createDocument(), ...restoreNoteParts(value, {}) };
				const saved = await loadDocx(await saveDocx(model));
				const texts = JSON.stringify(saved.model.footnotes).match(/"peer"/g);
				seen.push(`${block.type} ${texts?.length ?? 0}`);
			}
			return seen;
		},
		expected: [...Array.from({ length: 4 }, () => 'paragraph 2'), 'table 2', 'table 2', 'table 2'],
	},
	{
		// Each made the next change that crossed another one empty the list for everybody.
		name: 'names of entries a peer makes up do not empty the notes of others',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			return [['x:1'], [':1'], [{}, null]].map((own) => {
				const text = (id: string) => ({ ...note, id });
				const value = JSON.stringify({ footnotes: [text('1'), text('2')] });
				const doc = schema.node('doc', { noteParts: value });
				const client = new CollaborationClient({ sessionId: 's', clientId: 'a' });
				let state = EditorState.create({ doc, plugins: [client.plugin] });
				const mine = JSON.stringify({ footnotes: [text('1'), text('2'), text('3')] });
				state = state.apply(state.tr.step(new NotePartsStep(mine)));
				const received = client.receive(state, {
					protocol: 1,
					sessionId: 's',
					batchId: '1',
					version: 0,
					clientId: 'mallory',
					steps: [{ stepType: 'docAttr', attr: 'noteParts', value, own }],
				});
				if (received.status === 'applied') state = state.apply(received.transaction);
				const notes = restoreNoteParts(state.doc.attrs.noteParts, {}).footnotes ?? [];
				return notes.map(({ id }) => id).join();
			});
		},
		expected: ['1,2,3', '1,2,3', '1,2,3'],
	},
	{
		// The first two threw when the text was drawn or saved, the others wrote invalid XML.
		name: 'text effects of a peer that are none are neither drawn nor saved',
		limits: { ms: 1_500, heapMb: 128 },
		async run() {
			const seen: string[] = [];
			for (const props of [
				{ stylisticSets: 5 },
				{ stylisticSets: [null] },
				{ textFill: 5 },
				{ textFill: { color: { srgb: 'red' } } },
			]) {
				const drawn = runPropertiesMark.toDOM?.({ attrs: { props } } as unknown as Mark, true);
				const { style } = (drawn as unknown as [string, { style?: string }])[1];
				const model = createDocument();
				const run = { text: 'a', ...props } as never;
				model.blocks = [{ type: 'paragraph', id: 'p', runs: [run] }];
				const plain = createDocument();
				plain.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'a' }] }];
				const same = (await saveDocx(model)).length === (await saveDocx(plain)).length;
				seen.push(`${style ?? 'no style'}, ${same ? 'as plain text' : 'written'}`);
			}
			return seen;
		},
		expected: Array.from({ length: 4 }, () => 'no style, as plain text'),
	},
];
