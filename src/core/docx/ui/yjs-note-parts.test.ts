import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { SharedNoteParts } from './yjs-note-parts';

const note = (id: string, text = id) => ({ id, blocks: [{ type: 'paragraph', runs: [{ text }] }] });
const ODD: unknown[] = [5, null, 'text', [], {}, { id: 1, blocks: [] }, { id: '3' }];

/** A fixed sequence of numbers below 1. */
function sequence(seed: number): () => number {
	let state = seed;
	return () => (state = (Math.imul(state, 48271) >>> 0) % 2147483647) / 2147483647;
}

function room(seed: number) {
	const next = sequence(seed + 1);
	const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
	const ids = ['1', '2', '3', '__proto__', '\ud800'];
	const some = () => (next() < 0.7 ? note(pick(ids), pick(['x', 'y'])) : pick(ODD));
	const list = () => (next() < 0.8 ? Array.from({ length: 4 }, some) : pick(ODD));
	const doc = new Y.Doc();
	const body = doc.getXmlFragment('body');
	for (const id of ids) {
		if (next() < 0.5) continue;
		const reference = new Y.XmlElement('noteReference');
		reference.setAttribute('kind', pick(['footnote', 'endnote']));
		reference.setAttribute('id', id);
		body.push([reference]);
	}
	const attributes = doc.getMap('attributes');
	attributes.set(
		'noteParts',
		next() < 0.9
			? JSON.stringify({ endnotes: list(), footnotes: list() })
			: pick(['{', 'null', '5']),
	);
	const records = doc.getMap<string>('records');
	const recorded = doc.getMap<true>('recorded');
	for (const kind of ['footnotes', 'endnotes', 'others'])
		for (const id of ids) {
			const key = `${kind}:${id}`;
			if (next() < 0.4) recorded.set(key, true);
			if (next() < 0.5)
				records.set(
					key,
					next() < 0.9 ? JSON.stringify(next() < 0.6 ? note(id, 'z') : some()) : '{',
				);
		}
	return { doc, attributes, notes: new SharedNoteParts(attributes, records, recorded, body) };
}

it('settles any content of a room at once', () => {
	for (let seed = 0; seed < 500; seed++) {
		const { doc, attributes, notes } = room(seed);
		const value = notes.value();
		notes.settle();
		expect(attributes.get('noteParts'), `seed ${seed}`).toBe(value);
		expect(notes.value(), `seed ${seed}`).toBe(value);
		let writes = 0;
		doc.on('update', () => writes++);
		notes.settle();
		expect(writes, `seed ${seed}`).toBe(0);
	}
});
