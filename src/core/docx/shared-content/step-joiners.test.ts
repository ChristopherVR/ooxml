// A step session that people join and leave while lists that crossed are on their way: who joins can
// begin with a document that lacks somebody's change. All end with one text that has every letter
// once, a note that was deleted last stays deleted, and nobody goes on correcting the others.
import { history } from 'prosemirror-history';
import { Schema, type Node } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { CollaborationAuthority, CollaborationClient, type StepBatch } from '../ui/collaboration';
import { provideStoryMerge } from '../ui/list-step';
import { NotePartsStep } from '../ui/note-parts';
import { mergeStories } from './index';

beforeAll(() => provideStoryMerge(mergeStories));
afterAll(() => provideStoryMerge(undefined));

const schema = new Schema({
	nodes: {
		doc: { content: 'text*', attrs: { noteParts: { default: null } } },
		text: {},
	},
});
type Notes = Record<string, string>;
const write = (notes: Notes) =>
	JSON.stringify({
		footnotes: Object.entries(notes).map(([id, text]) => ({
			id,
			blocks: [{ type: 'paragraph', id: `p${id}`, runs: [{ text }] }],
		})),
	});
interface Written {
	footnotes: { id: string; blocks: { runs: { text: string }[] }[] }[];
}
const notesOf = (doc: Node): Notes =>
	Object.fromEntries(
		(JSON.parse(String(doc.attrs.noteParts)) as Written).footnotes
			.map(({ id, blocks }): [string, string] => [
				id,
				blocks.flatMap(({ runs }) => runs.map(({ text }) => text)).join(''),
			])
			.sort(([a], [b]) => (a < b ? -1 : 1)),
	);

class Person {
	readonly client: CollaborationClient;
	readonly inbox: StepBatch[] = [];
	/** What each step this person wrote did to which note, until it is sent. */
	readonly done: [id: string, deleted: boolean][] = [];
	state: EditorState;
	constructor(name: string, authority: CollaborationAuthority) {
		this.client = new CollaborationClient({
			sessionId: 's',
			clientId: name,
			version: authority.currentVersion,
		});
		this.state = EditorState.create({
			doc: authority.doc,
			plugins: [history({ newGroupDelay: 0 }), this.client.plugin],
		});
	}
	get notes(): Notes {
		return notesOf(this.state.doc);
	}
	/** Whether nothing of this person is on its way. */
	get isDone(): boolean {
		return !this.client.pendingStepCount(this.state);
	}
	set(id: string, text: string | undefined): void {
		const { [id]: _old, ...notes } = this.notes;
		const next = text === undefined ? notes : { ...notes, [id]: text };
		this.state = this.state.apply(this.state.tr.step(new NotePartsStep(write(next))));
		this.done.push([id, text === undefined]);
	}
	receive(): void {
		const result = this.client.receive(this.state, this.inbox.shift()!);
		if (result.status !== 'applied') throw new Error(result.status);
		this.state = this.state.apply(result.transaction);
	}
}

function generated(seed: number, deletes: boolean) {
	let value = seed * 7919 + 1;
	const random = (below: number) => (value = (value * 48271) % 2147483647) % below;
	const doc = schema.node('doc', { noteParts: write({ a: 'note', b: 'text' }) });
	const authority = new CollaborationAuthority({ sessionId: 's', doc });
	let names = 0;
	const join = () => new Person(`p${names++}`, authority);
	const people = [join(), join(), join()];
	/** Whether the last change of a note that the server got deleted it. */
	const deleted = new Map<string, boolean>();
	const send = (person: Person): boolean => {
		const pending = person.client.createPendingBatch(person.state);
		const result = pending && authority.submit(JSON.parse(JSON.stringify(pending)));
		if (result?.status !== 'accepted') return false;
		for (const { inbox } of people) inbox.push(result.batch);
		// Those that only put entries back are about nothing.
		for (const step of result.batch.steps)
			if ((step as { own?: unknown[] }).own?.length) deleted.set(...person.done.shift()!);
		return true;
	};
	let letters = '';
	for (let step = 0; step < 50; step++) {
		const person = people[random(people.length)]!;
		const action = random(100);
		const ids = Object.keys(person.notes);
		const id = ids[random(ids.length || 1)];
		if (action < 30) send(person);
		else if (action < 62) {
			if (person.inbox.length) person.receive();
		} else if (action < 66) people.push(join());
		else if (action < 69) {
			if (people.length > 2 && person.isDone) people.splice(people.indexOf(person), 1);
		} else if (!id) continue;
		else if (deletes && action < 74) person.set(id, undefined);
		else {
			const text = person.notes[id]!;
			const at = random(text.length + 1);
			const letter = String.fromCharCode(0x4e00 + letters.length);
			letters += letter;
			person.set(id, text.slice(0, at) + letter + text.slice(at));
		}
	}
	for (let round = 0; ; round++) {
		if (round === 30) throw new Error(`Session ${seed} never comes to rest`);
		let busy = false;
		for (const person of people) {
			busy = send(person) || busy;
			for (; person.inbox.length; busy = true) person.receive();
		}
		if (!busy) break;
	}
	const notes = notesOf(authority.doc);
	for (const person of people) expect(person.notes, `session ${seed}`).toEqual(notes);
	return { notes, letters, deleted };
}
const sorted = (text: string) => [...text].sort().join('');

it('keeps every letter once', () => {
	for (let seed = 0; seed < 60; seed++) {
		const { notes, letters } = generated(seed, false);
		expect(sorted(notes.a! + notes.b!), `session ${seed}`).toBe(sorted(`notetext${letters}`));
	}
});

it('leaves a note deleted that somebody deleted last', () => {
	for (let seed = 0; seed < 60; seed++) {
		const { notes, deleted } = generated(seed, true);
		for (const [id, isGone] of deleted)
			expect(Object.hasOwn(notes, id), `note ${id} of session ${seed}`).toBe(!isGone);
	}
});
