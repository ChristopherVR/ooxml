import { Schema, type Mark } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { createDocument, saveDocx } from '../../../docx';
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
