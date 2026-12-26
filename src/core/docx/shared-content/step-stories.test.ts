// Notes, headers and footers that several people write in at once in a step session, with batches in
// flight: everybody ends with one text, which has every letter typed and none twice.
import { history, undo } from 'prosemirror-history';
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
const parts = (text: string) =>
	JSON.stringify({
		footnotes: [{ id: '2', blocks: [{ type: 'paragraph', id: 'p', runs: [{ text }] }] }],
	});
const textOf = (doc: Node): string =>
	JSON.parse(String(doc.attrs.noteParts))
		.footnotes[0].blocks[0].runs.map((run: { text: string }) => run.text)
		.join('');

class Person {
	readonly client: CollaborationClient;
	readonly inbox: StepBatch[] = [];
	state: EditorState;
	constructor(
		readonly name: string,
		private readonly authority: CollaborationAuthority,
	) {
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
	get text(): string {
		return textOf(this.state.doc);
	}
	write(text: string): void {
		this.state = this.state.apply(this.state.tr.step(new NotePartsStep(parts(text))));
	}
	undo(): void {
		undo(this.state, (tr) => (this.state = this.state.apply(tr)));
	}
	send(): StepBatch | undefined {
		const pending = this.client.createPendingBatch(this.state);
		const result = pending && this.authority.submit(JSON.parse(JSON.stringify(pending)));
		return result?.status === 'accepted' ? result.batch : undefined;
	}
	receive(): void {
		const result = this.client.receive(this.state, this.inbox.shift()!);
		if (result.status !== 'applied') throw new Error(result.status);
		this.state = this.state.apply(result.transaction);
	}
}
function session(count: number) {
	const doc = schema.node('doc', { noteParts: parts('note') });
	const authority = new CollaborationAuthority({ sessionId: 's', doc });
	const people = Array.from({ length: count }, (_, index) => new Person(`p${index}`, authority));
	const send = (person: Person) => {
		const batch = person.send();
		if (batch) for (const { inbox } of people) inbox.push(batch);
		return Boolean(batch);
	};
	return {
		people,
		send,
		join: () => people[people.push(new Person(`p${people.length}`, authority)) - 1]!,
		settle() {
			for (let round = 0; round < 40; round++) {
				let busy = false;
				for (const person of people) {
					busy = send(person) || busy;
					for (; person.inbox.length; busy = true) person.receive();
				}
				if (!busy) return textOf(authority.doc);
			}
			throw new Error('The session never comes to rest');
		},
	};
}

it('keeps every letter once, whatever is in flight', () => {
	let seed = 11;
	const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
	for (let round = 0; round < 60; round++) {
		const { people, send, settle } = session(2 + (round % 2));
		let typed = 0;
		for (let step = 0; step < 14; step++) {
			const person = people[random(people.length)]!;
			const action = random(5);
			if (action < 3) {
				const at = random(person.text.length + 1);
				const letter = String.fromCharCode(0x4e00 + typed++);
				person.write(person.text.slice(0, at) + letter + person.text.slice(at));
			} else if (action === 3) send(person);
			else if (person.inbox.length) person.receive();
		}
		const text = settle();
		for (const person of people) expect(person.text).toBe(text);
		const letters = Array.from({ length: typed }, (_, index) =>
			String.fromCharCode(0x4e00 + index),
		);
		expect([...text].sort().join(''), `round ${round}`).toBe(
			[...'note', ...letters].sort().join(''),
		);
	}
});

it('agrees when people undo while everything is in flight', () => {
	let seed = 5;
	const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
	for (let round = 0; round < 60; round++) {
		const { people, send, settle } = session(3);
		for (let step = 0; step < 16; step++) {
			const person = people[random(3)]!;
			const action = random(6);
			const at = random(person.text.length + 1);
			if (action < 2)
				person.write(`${person.text.slice(0, at)}${step % 10}${person.text.slice(at)}`);
			else if (action === 2) person.undo();
			else if (action === 3) send(person);
			else if (person.inbox.length) person.receive();
		}
		const text = settle();
		for (const person of people) expect(person.text).toBe(text);
		// Nobody deleted a letter of what was there first, and undoing takes no letter of others.
		expect(text.replace(/\d/g, '')).toBe('note');
	}
});

it('comes to rest with somebody who joined between two changes that crossed', () => {
	const { people, send, settle, join } = session(3);
	const [a, b, c] = people as [Person, Person, Person];
	a.write('noteA');
	b.write('noteB');
	c.write('noteC');
	const crossing = [b, c].map((person) => person.client.createPendingBatch(person.state));
	expect(crossing).not.toContain(null);
	send(a);
	send(b);
	for (const person of people) while (person.inbox.length) person.receive();
	const late = join();
	const text = settle();
	expect(people.map((person) => person.text)).toEqual([text, text, text, text]);
	for (const letter of 'ABC') expect(text.split(letter)).toHaveLength(2);
	late.write(`${late.text}!`);
	expect(settle()).toBe(`${text}!`);
});

it('takes back only what the person typed, with batches in flight', () => {
	for (const early of [false, true]) {
		const { people, send, settle } = session(2);
		const [a, b] = people as [Person, Person];
		a.write('Anote');
		b.write('noteB');
		send(a);
		if (early) a.undo();
		send(b);
		expect(settle()).toBe(early ? 'noteB' : 'AnoteB');
		if (!early) a.undo();
		expect(settle()).toBe('noteB');
		b.undo();
		expect(settle()).toBe('note');
	}
});
