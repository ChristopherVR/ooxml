// @vitest-environment jsdom
// Generated sessions of three people in a Yjs room who add, cut, paste, move, undo and redo notes,
// now and then offline. Whenever all of them are in step, every reference has its note, at each of
// them. `NOTE_SEEDS=1000` runs more of them than the unit suite does.
import { afterEach, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createDocument } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { WordYjsCollaboration } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { docToModel, modelToDoc } from './model-adapter';
import { insertNote } from './note-commands';
import { schema } from './schema';

const SEEDS = Number(process.env.NOTE_SEEDS ?? 40);
const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const stop of cleanup.splice(0).reverse()) stop();
});

function sequence(seed: number): () => number {
	let state = seed * 7919 + 1;
	return () => (state = (Math.imul(state, 48271) >>> 0) % 2147483647) / 2147483647;
}

const source = {
	...createDocument(),
	blocks: ['First', 'Second', 'Third'].map((text, index) => ({
		type: 'paragraph' as const,
		id: `p${index}`,
		runs: [{ text }],
	})),
};

interface Person {
	session: CollabSession;
	room: WordYjsCollaboration;
	view: EditorView;
	clipboard?: Node | undefined;
}

function people(online: () => boolean): Person[] {
	const hub = createMemoryHub({ filter: online });
	const initial = modelToDoc(source);
	return [1, 2, 3]
		.map((clientID) => {
			const doc = new Y.Doc();
			doc.clientID = clientID;
			const session = createCollabSession({
				roomId: 'seeds',
				doc,
				provider: transportProvider({ transport: hub.createTransport('seeds') }),
				user: { name: `user ${clientID}` },
				heartbeatMs: 0,
				teardown: false,
			});
			cleanup.push(() => session.destroy());
			return session;
		})
		.map((session, index) => {
			const room = new WordYjsCollaboration(session, initial, {
				documentId: 'source',
				initializeIfEmpty: index === 0,
			});
			cleanup.push(() => room.destroy());
			const view = new EditorView(document.createElement('div'), {
				state: EditorState.create(room.state(schema)),
			});
			cleanup.push(() => view.destroy());
			return { session, room, view };
		});
}

function references(doc: Node): { at: number; node: Node }[] {
	const found: { at: number; node: Node }[] = [];
	doc.descendants((node, at) => {
		if (node.type.name === 'noteReference') found.push({ at, node });
	});
	return found;
}

function act(person: Person, next: () => number) {
	const { view, room } = person;
	const pick = <T>(items: readonly T[]): T | undefined => items[Math.floor(next() * items.length)];
	const places: number[] = [];
	view.state.doc.descendants((node, at) => {
		if (node.isTextblock) for (let i = 0; i <= node.content.size; i++) places.push(at + 1 + i);
	});
	const place = pick(places)!;
	const { tr } = view.state;
	const choice = next();
	if (choice < 0.25) {
		view.dispatch(tr.setSelection(TextSelection.create(tr.doc, place)));
		insertNote(view, docToModel(view.state.doc, source), next() < 0.7 ? 'footnote' : 'endnote');
	} else if (choice < 0.5) {
		const reference = pick(references(tr.doc));
		if (!reference) return;
		person.clipboard = reference.node;
		view.dispatch(tr.delete(reference.at, reference.at + 1));
	} else if (choice < 0.7) {
		if (!person.clipboard) return;
		view.dispatch(tr.insert(place, person.clipboard));
		person.clipboard = undefined;
	} else if (choice < 0.8) {
		const reference = pick(references(tr.doc));
		if (!reference) return;
		tr.delete(reference.at, reference.at + 1);
		view.dispatch(tr.insert(tr.mapping.map(place), reference.node));
	} else if (choice < 0.9) room.undo();
	else if (choice < 0.95) room.redo();
	else room.stopCapturing();
}

/** The references of `doc` whose note the document does not hold. */
function without(doc: Node): string[] {
	const model = docToModel(doc, source);
	return references(doc)
		.filter(
			({ node: { attrs } }) =>
				!(attrs.kind === 'endnote' ? model.endnotes : model.footnotes)?.some(
					(note) => note.id === attrs.id,
				),
		)
		.map(({ node: { attrs } }) => `${attrs.kind}s:${attrs.id}`);
}

/** A note is gone for good when its adding was undone: no record holds it then. */
function expectNotes({ view, room, session }: Person, where: string) {
	const recorded = session.doc.getMap('docx:notes');
	for (const doc of [view.state.doc, room.state(schema).doc])
		expect(
			without(doc).filter((key) => recorded.has(key)),
			where,
		).toEqual([]);
}

it(
	`gives every reference its note in ${SEEDS} generated sessions`,
	{ timeout: 1_800_000 },
	async () => {
		for (let seed = 0; seed < SEEDS; seed++) {
			const next = sequence(seed);
			let online = true;
			const all = people(() => online);
			for (let round = 0; round < 8; round++) {
				online = next() < 0.4;
				for (let step = Math.floor(next() * 6); step >= 0; step--) {
					const person = all[Math.floor(next() * all.length)]!;
					act(person, next);
					expectNotes(person, `seed ${seed}, round ${round}, step ${step}`);
				}
				online = true;
				// Two rounds: what the first brings to one, the second takes on to the others.
				for (let pass = 0; pass < 2; pass++) {
					for (const { room } of all) room.resync();
					await Promise.resolve();
					await Promise.resolve();
				}
				for (const [index, { view }] of all.entries()) {
					const where = `seed ${seed}, round ${round}, person ${index}`;
					expectNotes(all[index]!, where);
					expect(view.state.doc.attrs.noteParts, where).toBe(
						all[0]!.view.state.doc.attrs.noteParts,
					);
				}
			}
			for (const stop of cleanup.splice(0).reverse()) stop();
		}
	},
);
