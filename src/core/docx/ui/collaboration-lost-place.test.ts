// A step session where one deletes the place in which another writes: what is left of the other's
// changes arrives, and their editor goes on.
import { Schema, type Node } from 'prosemirror-model';
import { EditorState, type Transaction } from 'prosemirror-state';
import { expect, it } from 'vitest';
import { CollaborationAuthority, CollaborationClient } from './collaboration';

const schema = new Schema({
	nodes: { doc: { content: 'p+' }, p: { content: 'text*' }, text: {} },
});
const paragraph = (text: string) => schema.node('p', null, text ? schema.text(text) : undefined);
const texts = (doc: Node) => doc.children.map((node) => node.textContent);

function session() {
	const doc = schema.node('doc', null, ['one', 'two', 'three'].map(paragraph));
	const authority = new CollaborationAuthority({ sessionId: 's', doc });
	const people = ['a', 'b'].map((clientId) => {
		const client = new CollaborationClient({ sessionId: 's', clientId });
		return { client, state: EditorState.create({ doc, plugins: [client.plugin] }) };
	});
	const send = (person: (typeof people)[number]) => {
		const pending = person.client.createPendingBatch(person.state);
		const result = pending && authority.submit(JSON.parse(JSON.stringify(pending)));
		if (result?.status === 'accepted')
			for (const other of people) {
				const received = other.client.receive(other.state, result.batch);
				if (received.status !== 'applied') throw new Error(JSON.stringify(received));
				other.state = other.state.apply(received.transaction);
			}
		return result?.status;
	};
	const [a, b] = people as [(typeof people)[number], (typeof people)[number]];
	const edit = (person: typeof a, change: (tr: Transaction) => Transaction) =>
		(person.state = person.state.apply(change(person.state.tr)));
	return { a, b, send, edit, authority };
}

it('keeps what has a place of a batch, whose author has one part in a deleted paragraph', () => {
	const { a, b, send, edit, authority } = session();
	edit(a, (tr) => tr.delete(5, 10));
	edit(b, (tr) => tr.insertText('X', 7).insertText('Y', 1));
	// On its way before the deletion reaches its author.
	b.client.createPendingBatch(b.state);
	expect(send(a)).toBe('accepted');
	expect(send(b)).toBe('accepted');
	for (const doc of [a.state.doc, b.state.doc, authority.doc])
		expect(texts(doc)).toEqual(['Yone', 'three']);
	expect(b.client.hasPendingAck).toBe(false);
});

it('still waits for the answer to typing whose paragraph its author deleted since', () => {
	const { a, b, send, edit, authority } = session();
	edit(a, (tr) => tr.insertText('X', 1));
	const sent = a.client.createPendingBatch(a.state);
	edit(a, (tr) => tr.delete(0, 6));
	edit(b, (tr) => tr.insertText('Y', 11));
	expect(send(b)).toBe('accepted');
	// The deletion takes the typing out of the document, but the server is yet to put it there.
	expect(a.client.createPendingBatch(a.state)).toBe(sent);
	expect(send(a)).toBe('accepted');
	expect(send(a)).toBe('accepted');
	expect(send(a)).toBeUndefined();
	for (const doc of [a.state.doc, b.state.doc, authority.doc])
		expect(texts(doc)).toEqual(['two', 'Ythree']);
});

it('sends what was written in a long time without a connection in parts that a server takes', () => {
	const { a, b, send, edit, authority } = session();
	for (let count = 0; count < 1201; count++) edit(a, (tr) => tr.insertText('x', 1));
	for (let count = 0; count < 3; count++) edit(a, (tr) => tr.insertText('y'.repeat(400_000), 1));
	let batches = 0;
	while (a.client.createPendingBatch(a.state)) {
		expect(send(a)).toBe('accepted');
		batches++;
	}
	expect(batches).toBe(4);
	for (const doc of [a.state.doc, b.state.doc, authority.doc])
		expect(texts(doc)[0]).toHaveLength(3 + 1201 + 1_200_000);
});

it('goes on after a batch of which nothing has a place, with what was typed since', () => {
	const { a, b, send, edit, authority } = session();
	edit(a, (tr) => tr.delete(5, 10));
	edit(b, (tr) => tr.insertText('X', 7));
	b.client.createPendingBatch(b.state);
	edit(b, (tr) => tr.insertText('Y', 1));
	send(a);
	send(b);
	for (const doc of [a.state.doc, b.state.doc, authority.doc])
		expect(texts(doc)).toEqual(['Yone', 'three']);
	expect(send(b)).toBeUndefined();
});
