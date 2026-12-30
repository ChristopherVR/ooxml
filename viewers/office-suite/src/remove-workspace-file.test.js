import { test } from 'node:test';
import assert from 'node:assert/strict';
import { removeCopy } from './remove-workspace-file.js';

function workspace() {
	const confirmed = { id: 'deck', revision: 4 };
	const deck = { ...confirmed };
	const child = { id: 'book', revision: 2, parent: { id: 'deck', revision: 4 } };
	const attempts = [];
	const store = {
		listInfo: async () => [child, { ...deck }],
		remove: async (id, revision) => {
			attempts.push({ id, revision });
			if (revision !== deck.revision) throw new Error('This file changed in another session.');
			return [deck, child];
		},
	};
	const sessions = {
		sessions: new Map(),
		lock: () => () => {},
	};
	const remove = (stillOpen = () => true) => removeCopy(confirmed, { store, sessions }, stillOpen);
	return { attempts, child, deck, remove, sessions, store };
}

test('a clean editor reloading a concurrent save cannot authorize deleting it', async () => {
	const { attempts, deck, remove, sessions } = workspace();
	const open = { doc: { ...deck }, saved: 3 };
	sessions.sessions.set(deck.id, open);
	sessions.save = async () => {
		deck.revision++;
		open.doc = { ...deck };
		open.saved = 0;
		return deck;
	};
	await assert.rejects(remove(), /changed in another session/u);
	assert.deepEqual(attempts, [{ id: deck.id, revision: 4 }]);
	await assert.rejects(remove(), /changed in another session/u);
	assert.equal(attempts.length, 1);
});

test('removing a closed parent includes a saved embedded edit, even on retry', async () => {
	const { attempts, child, deck, remove, sessions, store } = workspace();
	const open = { doc: child, saved: 0 };
	sessions.sessions.set(child.id, open);
	sessions.save = async (id) => {
		assert.equal(id, child.id);
		if (open.saved === 0) {
			open.saved = 3;
			child.revision++;
			child.parent.revision = ++deck.revision;
		}
		return child;
	};
	const commit = store.remove;
	store.remove = async () => {
		throw new Error('Interrupted');
	};
	await assert.rejects(remove(), /Interrupted/u);
	store.remove = commit;
	const { removed } = await remove();
	assert.deepEqual(attempts, [{ id: deck.id, revision: 5 }]);
	assert.deepEqual(removed, [deck, child]);
});

test('cancel during save keeps the file and releases its input lock', async () => {
	const { attempts, deck, remove, sessions } = workspace();
	let visible = true;
	let unlocked = false;
	sessions.sessions.set(deck.id, { doc: deck, saved: 0 });
	sessions.lock = () => () => {
		unlocked = true;
	};
	sessions.save = async () => {
		visible = false;
		return deck;
	};
	assert.equal(await remove(() => visible), undefined);
	assert.deepEqual(attempts, []);
	assert.equal(unlocked, true);
});
