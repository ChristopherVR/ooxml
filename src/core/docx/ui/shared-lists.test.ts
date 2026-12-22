// Lists that are one attribute of the document (comments, notes, headers and footers) in a step
// session with batches in flight: everybody ends with what each person did last, and none of the
// whole lists that cross on their way takes another one's change back.
import { history, redo, undo } from 'prosemirror-history';
import { Schema, type Node } from 'prosemirror-model';
import { EditorState, type Transaction } from 'prosemirror-state';
import { DocAttrStep } from 'prosemirror-transform';
import { describe, expect, it } from 'vitest';
import { CollaborationAuthority, CollaborationClient, type StepBatch } from './collaboration';
import { SectionPartsStep } from './header-footer-history';
import { ListAttrStep, receivedStep } from './list-step';
import { NotePartsStep } from './note-parts';
import { parseSectionParts } from './section-part-data';
import { confirmLists } from './shared-lists';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'text*',
			attrs: {
				commentThreads: { default: null },
				noteParts: { default: null },
				sectionParts: { default: null },
			},
		},
		text: {},
	},
});
type Attribute = 'commentThreads' | 'noteParts' | 'sectionParts';
const ATTRIBUTES: Attribute[] = ['commentThreads', 'noteParts', 'sectionParts'];
const blocks = (text: string) => [{ type: 'paragraph', id: 'p', runs: [{ text }] }];
const SLOTS = ['first', 'default', 'even'];

/** The entries of an attribute as text by id, which is all these tests compare. */
type Entries = Record<string, string>;
const write: Record<Attribute, (entries: Entries) => ListAttrStep> = {
	commentThreads: (entries) =>
		new ListAttrStep(
			'commentThreads',
			JSON.stringify(Object.entries(entries).map(([id, text]) => ({ id, author: 'A', text }))),
		),
	noteParts: (entries) =>
		new NotePartsStep(
			JSON.stringify({
				footnotes: Object.entries(entries).map(([id, text]) => ({ id, blocks: blocks(text) })),
			}),
		),
	sectionParts: (entries) =>
		new SectionPartsStep(
			JSON.stringify([
				{
					endsAtBlockId: 'p',
					headers: Object.fromEntries(
						Object.entries(entries).map(([slot, text]) => [
							slot,
							{ partName: `word/${slot}.xml`, blocks: blocks(text) },
						]),
					),
				},
			]),
		),
};
function entriesOf(doc: Node, attribute: Attribute): Entries {
	const value = JSON.parse(String(doc.attrs[attribute]));
	const text = (part: { blocks: ReturnType<typeof blocks> }) => part.blocks[0]!.runs[0]!.text;
	const pairs: [string, string][] =
		attribute === 'commentThreads'
			? value.map((comment: { id: string; text: string }) => [comment.id, comment.text])
			: attribute === 'noteParts'
				? value.footnotes.map((note: { id: string }) => [note.id, text(note as never)])
				: Object.entries(value[0].headers ?? {}).map(([slot, part]) => [slot, text(part as never)]);
	return Object.fromEntries(pairs.sort(([a], [b]) => (a < b ? -1 : 1)));
}
const all = (doc: Node) =>
	Object.fromEntries(ATTRIBUTES.map((attribute) => [attribute, entriesOf(doc, attribute)]));

type Effect = { attribute: Attribute; id: string; text: string | undefined };
class Person {
	readonly client: CollaborationClient;
	state: EditorState;
	readonly inbox: StepBatch[] = [];
	confirmed = 0;
	/** What each step this person made themselves did, by its number among all of their steps. */
	readonly done = new Map<number, Effect[]>();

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
	does(change: (state: EditorState, dispatch: (tr: Transaction) => void) => void) {
		const before = all(this.state.doc);
		const number = this.confirmed + this.client.pendingStepCount(this.state);
		change(this.state, (tr) => (this.state = this.state.apply(tr)));
		const after = all(this.state.doc);
		const effects = ATTRIBUTES.flatMap((attribute) => {
			const [was, is] = [before[attribute]!, after[attribute]!];
			return [...new Set([...Object.keys(was), ...Object.keys(is)])]
				.filter((id) => was[id] !== is[id])
				.map((id) => ({ attribute, id, text: is[id] }));
		});
		if (effects.length) this.done.set(number, effects);
	}
	set(attribute: Attribute, id: string, text: string | undefined) {
		this.does((state, dispatch) => {
			const { [id]: _old, ...entries } = entriesOf(state.doc, attribute);
			const next = text === undefined ? entries : { ...entries, [id]: text };
			dispatch(state.tr.step(write[attribute](next)));
		});
	}
	send(): StepBatch | undefined {
		const pending = this.client.createPendingBatch(this.state);
		if (!pending) return undefined;
		const result = this.authority.submit(JSON.parse(JSON.stringify(pending)));
		if (result.status !== 'accepted') {
			if (result.status !== 'duplicate') throw new Error(result.status);
			return undefined;
		}
		return result.batch;
	}
	receive() {
		const batch = this.inbox.shift();
		if (!batch) return;
		const result = this.client.receive(this.state, batch);
		if (result.status !== 'applied') throw new Error(`${this.name}: ${result.status}`);
		if (batch.clientId === this.name) this.confirmed += batch.steps.length;
		this.state = this.state.apply(result.transaction);
	}
}

/** `strip`: a server or editors of an earlier version, which know no more than the whole list. */
function session(names: string[], strip = false) {
	const start = write.commentThreads({ a: 'A0', b: 'B0', c: 'C0' });
	const doc = schema.node('doc', {
		commentThreads: start.value,
		noteParts: write.noteParts({ a: 'A0', b: 'B0', c: 'C0' }).value,
		sectionParts: write.sectionParts({ first: 'A0', default: 'B0', even: 'C0' }).value,
	});
	const authority = new CollaborationAuthority({ sessionId: 's', doc });
	const people = names.map((name) => new Person(name, authority));
	const expected = all(doc);
	const counts = new Map<string, number>();
	const plain = (batch: StepBatch): StepBatch => ({
		...batch,
		steps: batch.steps.map((step) => {
			const { own: _own, ...rest } = step as Record<string, unknown>;
			return rest;
		}),
	});
	return {
		people,
		expected,
		authority,
		join(name: string) {
			const person = new Person(name, authority);
			people.push(person);
			return person;
		},
		send(person: Person) {
			const batch = person.send();
			if (!batch) return false;
			for (const { inbox } of people) inbox.push(strip ? plain(batch) : batch);
			let count = counts.get(person.name) ?? 0;
			for (const _step of batch.steps)
				for (const { attribute, id, text } of person.done.get(count++) ?? [])
					expected[attribute] = Object.fromEntries([
						...Object.entries(expected[attribute]!).filter(([key]) => key !== id),
						...(text === undefined ? [] : [[id, text]]),
					]);
			counts.set(person.name, count);
			return true;
		},
		settle() {
			for (let round = 0; round < 60; round++) {
				let busy = false;
				for (const person of people) {
					busy = this.send(person) || busy;
					while (person.inbox.length) {
						person.receive();
						busy = true;
					}
				}
				if (!busy) return;
			}
			throw new Error('The session never comes to rest');
		},
	};
}
const sorted = (entries: Record<string, Entries>) =>
	Object.fromEntries(
		Object.entries(entries).map(([name, list]) => [
			name,
			Object.fromEntries(Object.entries(list).sort(([a], [b]) => (a < b ? -1 : 1))),
		]),
	);

type Again = (ada: Person, attribute: Attribute, id: string) => void;
const AGAIN: [name: string, again: Again, text: string | undefined][] = [
	['edits it again', (ada, attribute, id) => ada.set(attribute, id, 'A2'), 'A2'],
	['deletes it', (ada, attribute, id) => ada.set(attribute, id, undefined), undefined],
	['undoes it', (ada) => ada.does(undo), 'A0'],
];
describe.each([false, true])('one changes an entry again while a change is in flight', (strip) => {
	// Without knowing what a step is about, going back looks like a list written too early.
	it.each(strip ? AGAIN.slice(0, 2) : AGAIN)(
		`and %s (earlier version: ${strip})`,
		(_name, again, text) => {
			for (const attribute of ATTRIBUTES) {
				const [own, other] = attribute === 'sectionParts' ? ['first', 'default'] : ['a', 'b'];
				const room = session(['ada', 'bob', 'cy'], strip);
				const [ada, bob] = room.people as [Person, Person];
				ada.set(attribute, own!, 'A1');
				bob.set(attribute, other!, 'B1');
				room.send(ada);
				room.send(bob);
				// Bob has Ada's first change, and has not sent what puts it back on his list.
				bob.receive();
				bob.receive();
				again(ada, attribute, own!);
				ada.receive();
				ada.receive();
				room.send(ada);
				room.settle();
				for (const { state } of room.people) {
					const entries = entriesOf(state.doc, attribute);
					expect(entries[own!]).toBe(text);
					expect(entries[other!]).toBe('B1');
				}
			}
		},
	);
});

const SEEDS = Number(process.env.LIST_SEEDS ?? 60);
function random(seed: number): () => number {
	let state = seed * 7919 + 1;
	return () => (state = (Math.imul(state, 48271) >>> 0) % 2147483647) / 2147483647;
}
function generated(seed: number, strip: boolean) {
	const next = random(seed);
	const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
	const room = session(['ada', 'bob', 'cy'], strip);
	let serial = 0;
	for (let step = 0; step < 40; step++) {
		if (step === 20) room.join('dee');
		const person = pick(room.people);
		const choice = next();
		if (choice < 0.3) room.send(person);
		else if (choice < 0.6) person.receive();
		else if (choice < 0.7) person.does(undo);
		else if (choice < 0.75) person.does(redo);
		else {
			const attribute = pick(ATTRIBUTES);
			const id = pick(attribute === 'sectionParts' ? SLOTS : ['a', 'b', 'c', `${step}`]);
			person.set(attribute, id, next() < 0.2 ? undefined : `${person.name} ${++serial}`);
		}
	}
	room.settle();
	return room;
}

it(
	`ends with what each person did last in ${SEEDS} generated sessions`,
	{ timeout: 600_000 },
	() => {
		for (let seed = 0; seed < SEEDS; seed++) {
			const { people, authority, expected } = generated(seed, false);
			for (const { state, name } of people)
				expect(all(state.doc), `${name} of ${seed}`).toEqual(sorted(expected));
			expect(all(authority.doc)).toEqual(sorted(expected));
		}
	},
);

it('agrees at everybody where a server knows whole lists only', { timeout: 600_000 }, () => {
	for (let seed = 0; seed < SEEDS; seed++) {
		const { people, authority } = generated(seed, true);
		for (const { state, name } of people)
			expect(all(state.doc), `${name} of ${seed}`).toEqual(all(authority.doc));
	}
});

describe('a header part that several sections use', () => {
	const part = (text: string, partName = 'word/header1.xml') => ({
		partName,
		blocks: blocks(text),
	});
	const sections = (first: object, last: object) =>
		JSON.stringify([
			{ endsAtBlockId: 'a', headers: { default: first } },
			{ endsAtBlockId: 'b', headers: { default: last } },
		]);
	const contents = (value: unknown) =>
		parseSectionParts(value)!.map(({ headers }) => JSON.stringify(headers?.default?.blocks));

	it('has one content where a peer sends two', () => {
		const [first, last] = contents(sections(part('one'), part('two')));
		expect(last).toBe(first);
	});

	it('has the content changed last where the use of it by one section changed alone', () => {
		const doc = schema.node('doc', { sectionParts: sections(part('0'), part('0')) });
		const authority = new CollaborationAuthority({ sessionId: 's', doc });
		const [ada, bob] = ['ada', 'bob'].map((name) => new Person(name, authority));
		const set = (person: Person, value: string) => {
			person.state = person.state.apply(person.state.tr.step(new SectionPartsStep(value)));
		};
		set(ada!, sections(part('0'), part('own', 'word/header2.xml')));
		set(bob!, sections(part('new'), part('new')));
		for (let round = 0; round < 6; round++)
			for (const person of [ada!, bob!]) {
				const batch = person.send();
				for (const { inbox } of [ada!, bob!]) if (batch) inbox.push(batch);
				for (const to of [ada!, bob!]) while (to.inbox.length) to.receive();
			}
		for (const { state } of [ada!, bob!]) {
			const [first, last] = contents(state.doc.attrs.sectionParts);
			expect(first).toContain('new');
			expect(last).toBe(first);
		}
	});

	it.each(['the removal', 'the addition'])(
		'keeps its text when it leaves its last section and enters another, %s on top',
		(last) => {
			const headers = { default: { partName: 'word/header1.xml', blocks: blocks('kept') } };
			const base = JSON.stringify([
				{ endsAtBlockId: 'a', headers },
				{ endsAtBlockId: 'b' },
				{ endsAtBlockId: 'z' },
			]);
			const removed = JSON.stringify([{ endsAtBlockId: 'b' }, { endsAtBlockId: 'z' }]);
			const added = JSON.stringify([
				{ endsAtBlockId: 'a', headers },
				{ endsAtBlockId: 'b', headers },
				{ endsAtBlockId: 'z' },
			]);
			const [current, value] = last === 'the removal' ? [added, removed] : [removed, added];
			const doc = schema.node('doc', { sectionParts: current });
			const { doc: next } = new ListAttrStep('sectionParts', value, base).apply(doc);
			expect(parseSectionParts(next!.attrs.sectionParts)).toMatchObject([
				{ endsAtBlockId: 'b', headers },
				{ endsAtBlockId: 'z' },
			]);
		},
	);

	it('is left out where its name leads out of the package', () => {
		for (const name of ['../../evil.xml', 'word/../../evil.xml', 'word\\..\\evil.xml', ''])
			expect(parseSectionParts(sections(part('x', name), part('y')))![0]!.headers).toEqual({});
		expect(parseSectionParts(sections(part('x'), part('x')))![0]!.headers).toBeDefined();
	});
});

describe('what a peer says its step is about', () => {
	it.each([[['x:1']], [[':1']], [['footnotes:1']], [[{}, null]], [['constructor:1', 5]]])(
		"%j empties nobody's lists",
		(own) => {
			for (const attribute of ATTRIBUTES) {
				const room = session(['ada', 'bob', 'mallory']);
				const [ada, bob, mallory] = room.people as [Person, Person, Person];
				const batch = {
					...mallory.client.createPendingBatch(
						mallory.state.apply(
							mallory.state.tr.step(
								new ListAttrStep(attribute, mallory.state.doc.attrs[attribute]),
							),
						),
					)!,
				};
				const steps = batch.steps.map((step) => ({ ...(step as object), own }));
				const result = room.authority.submit({ ...batch, steps });
				if (result.status !== 'accepted') throw new Error(result.status);
				for (const { inbox } of [ada, bob]) inbox.push(result.batch);
				ada.receive();
				bob.receive();
				// Two changes that cross make everybody put the lists together again.
				const [first, second] = attribute === 'sectionParts' ? ['first', 'even'] : ['a', 'c'];
				ada.set(attribute, first!, 'A1');
				bob.set(attribute, second!, 'C1');
				room.people.pop();
				room.settle();
				for (const { state } of room.people)
					expect(Object.values(entriesOf(state.doc, attribute)).sort()).toEqual(['A1', 'B0', 'C1']);
			}
		},
	);

	it('is read for the lists only, by the names their entries have', () => {
		const read = (attr: string, own: unknown) =>
			receivedStep(new DocAttrStep(attr, '[]'), { own }) as ListAttrStep;
		expect([...read('commentThreads', [':1', 'x:1', null, 1]).own!]).toEqual([':1']);
		expect([...read('noteParts', [':1', 'endnotes:2', 'x']).own!]).toEqual(['endnotes:2']);
		expect([...read('sectionParts', ['ends:', 'headers:default:', ':1']).own!]).toEqual([
			'ends:',
			'headers:default:',
		]);
		expect(read('constructor', [':1'])).not.toBeInstanceOf(ListAttrStep);
	});

	it('is remembered up to a limit, the last changes first', () => {
		const step = (from: number, count: number) =>
			new ListAttrStep(
				'commentThreads',
				'[]',
				undefined,
				new Set(Array.from({ length: count }, (_, index) => `:${from + index}`)),
			);
		const doc = schema.node('doc', { commentThreads: '[]' });
		const first = confirmLists({}, [step(0, 9_000)], [doc]);
		const last = confirmLists(first, [step(9_000, 9_000)], [doc]);
		const keys = [...last.commentThreads!.keys()];
		expect(keys).toHaveLength(10_000);
		expect([keys[0], keys.at(-1)]).toEqual([':8000', ':17999']);
		// What was remembered before is not touched: a transaction can be thrown away.
		expect(first.commentThreads!.size).toBe(9_000);
	});
});
