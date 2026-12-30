import assert from 'node:assert/strict';
import { test } from 'node:test';

import { OpenTabs, TabMemory, parseTabs } from './open-tabs.js';
import { TabRestore } from './restore-tabs.js';

class Store {
	items = new Map();
	getItem = (key) => this.items.get(key) ?? null;
	setItem = (key, value) => void this.items.set(key, value);
	removeItem = (key) => void this.items.delete(key);
}
/** A lock manager for exclusive locks, shared by the windows of a test. */
class Locks {
	held = new Map();
	waiting = [];
	request(name, options, work) {
		if (this.held.has(name)) {
			return new Promise(() => this.waiting.push(() => this.request(name, options, work)));
		}
		this.held.set(name, true);
		return Promise.resolve(work({ name })).then(() => this.closeWindow(name));
	}
	closeWindow(name) {
		this.held.delete(name);
		this.waiting.shift()?.();
	}
}
const KEY = 'tabs';
function windowOf({ local, locks, session = new Store(), enabled = () => true }) {
	const sessions = {
		sessions: new Map(),
		update() {},
		close(id) {
			this.sessions.delete(id);
		},
	};
	const tabs = new OpenTabs(sessions);
	const memory = new TabMemory({
		key: KEY,
		local: () => local,
		session: () => session,
		locks,
		enabled,
	});
	const files = ['a', 'b', 'c'].map((id) => ({ id, name: `${id}.docx` }));
	const restore = new TabRestore({ memory, tabs, list: async () => files });
	const save = (active, view = active ? 'editor' : 'home') =>
		memory.save({ ids: tabs.ids, active, view, chat: false, teams: false });
	return { sessions, tabs, memory, restore, save, session, files };
}
const state = (value) =>
	JSON.stringify({ active: null, view: 'home', chat: false, teams: false, ...value });

test('a stored state keeps only what is well formed', () => {
	assert.equal(parseTabs('nonsense'), null);
	assert.equal(parseTabs('{"ids":3}'), null);
	assert.deepEqual(
		parseTabs(JSON.stringify({ ids: ['a', 'a', 4, '<b>'], active: 'gone', view: 'editor' })),
		{ ids: ['a'], active: null, view: 'home', chat: false, teams: false, opening: null },
	);
	assert.equal(
		parseTabs(JSON.stringify({ ids: Array.from({ length: 90 }, (_, i) => String(i)) })).ids.length,
		50,
	);
});

test('parked tabs share one order with open documents', () => {
	const { tabs, sessions } = windowOf({ local: new Store() });
	sessions.sessions.set('b', { doc: { id: 'b', name: 'open.docx' } });
	tabs.park([{ id: 'a' }, { id: 'b', name: 'stored.docx' }, { id: 'c' }]);
	assert.deepEqual(tabs.ids, ['a', 'b', 'c']);
	assert.equal(tabs.doc('b').name, 'open.docx');
	tabs.move('c', 0);
	assert.deepEqual(tabs.ids, ['c', 'a', 'b']);
	// Its editor opened: the tab stays where it was.
	sessions.sessions.set('a', { doc: { id: 'a' } });
	assert.deepEqual(tabs.ids, ['c', 'a', 'b']);
	assert.equal(tabs.parked.has('a'), false);
	tabs.sync([{ id: 'x' }]);
	assert.deepEqual(tabs.ids, ['a', 'b']);
	tabs.close('a');
	assert.deepEqual(tabs.ids, ['b']);
});

test('a new visit brings back the tabs, their order and the active one', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['c', 'gone', 'a'], active: 'a', view: 'editor' }));
	const { restore, tabs } = windowOf({ local, locks: new Locks() });
	assert.equal(await restore.begin(null), null);
	await restore.park();
	assert.deepEqual(tabs.ids, ['c', 'a']);
	assert.deepEqual(restore.first(), { view: 'editor', id: 'a' });
});

test('a removed active document leads to Home', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['gone', 'a'], active: 'gone', view: 'editor' }));
	const { restore } = windowOf({ local, locks: new Locks() });
	await restore.begin(null);
	await restore.park();
	assert.equal(restore.first(), undefined);
});

test('an address wins, and its document joins the tabs', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['a'], active: 'a', view: 'editor' }));
	const { restore, tabs, sessions } = windowOf({ local, locks: new Locks() });
	assert.equal(await restore.begin('b'), 'b');
	sessions.sessions.set('b', { doc: { id: 'b' } });
	await restore.park();
	assert.deepEqual(tabs.ids, ['a', 'b']);
});

test('a page reloaded while a document opens returns to it, not to the tab before', async () => {
	const begin = (value, ...args) => {
		const session = new Store();
		session.setItem(KEY, state({ ids: ['b'], active: 'b', view: 'editor', ...value }));
		return windowOf({ local: new Store(), locks: new Locks(), session }).restore.begin(...args);
	};
	// The address still names the document before, whose tab was closed meanwhile.
	assert.equal(await begin({}, 'a', true), 'b');
	// Following a link in the same window is not a reload.
	assert.equal(await begin({}, 'a', false), 'a');
	// A document that never finished opening is not opened again.
	assert.equal(await begin({ opening: 'b' }, 'a', true), null);
});

test('a second window neither takes over the tabs nor writes them until the first closes', async () => {
	const local = new Store();
	const locks = new Locks();
	const saved = state({ ids: ['a', 'b'], active: 'a', view: 'editor' });
	local.setItem(KEY, saved);
	const first = windowOf({ local, locks });
	await first.restore.begin(null);
	await first.restore.park();
	const second = windowOf({ local, locks });
	await second.restore.begin(null);
	await second.restore.park();
	assert.deepEqual(second.tabs.ids, []);
	second.tabs.park([{ id: 'c' }]);
	second.save('c');
	assert.equal(local.getItem(KEY), saved);
	locks.closeWindow(KEY);
	// Closing the first window alone does not replace its tabs.
	assert.equal(local.getItem(KEY), saved);
	second.save(null);
	assert.deepEqual(parseTabs(local.getItem(KEY)).ids, ['c']);
});

test('closing a window during a start ends that start and hands the tabs on', async () => {
	const local = new Store();
	const locks = new Locks();
	local.setItem(KEY, state({ ids: ['a'], active: 'a', view: 'editor' }));
	const closing = windowOf({ local, locks });
	await closing.restore.begin(null);
	await closing.restore.park();
	void closing.restore.open('a', () => new Promise(() => {}));
	closing.memory.leave();
	const next = windowOf({ local, locks });
	await next.restore.begin(null);
	await next.restore.park();
	assert.deepEqual(next.restore.first(), { view: 'editor', id: 'a' });
	// The closed window no longer writes the profile's tabs.
	closing.save(null);
	assert.equal(parseTabs(local.getItem(KEY)).active, 'a');
});

test('a reload brings back the tabs of the same window, whoever owns the last ones', async () => {
	const local = new Store();
	const locks = new Locks();
	locks.held.set(KEY, true);
	const session = new Store();
	session.setItem(KEY, state({ ids: ['b'], active: 'b', view: 'editor' }));
	const { restore, tabs } = windowOf({ local, locks, session });
	await restore.begin(null);
	await restore.park();
	assert.deepEqual(tabs.ids, ['b']);
	// The address of a reload says Home, so Home it is.
	assert.equal(restore.first(), undefined);
});

test('a start that never finished opening its document is followed by one on Home', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['a', 'b'], active: 'b', view: 'editor' }));
	const crashed = windowOf({ local, locks: new Locks() });
	await crashed.restore.begin(null);
	await crashed.restore.park();
	void crashed.restore.open('b', () => new Promise(() => {}));
	assert.equal(parseTabs(local.getItem(KEY)).opening, 'b');

	// The same window after a reload: its address names the document again.
	const reloaded = windowOf({ local, locks: new Locks(), session: crashed.session });
	assert.equal(await reloaded.restore.begin('b'), null);
	await reloaded.restore.park();
	assert.deepEqual(reloaded.tabs.ids, ['a', 'b']);
	assert.equal(reloaded.restore.failed().name, 'b.docx');
	reloaded.save(null);
	assert.equal(parseTabs(local.getItem(KEY)).opening, null);
});

test('a link to the document is followed in a new window even after a failed start', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['b'], active: 'b', view: 'editor', opening: 'b' }));
	const { restore } = windowOf({ local, locks: new Locks() });
	assert.equal(await restore.begin('b'), 'b');
});

test('an open that reports a failure ends the start', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['a'], active: 'a', view: 'editor' }));
	const { restore } = windowOf({ local, locks: new Locks() });
	await restore.begin(null);
	await restore.park();
	await assert.rejects(
		restore.open('a', () => Promise.reject(new Error('damaged'))),
		/damaged/u,
	);
	assert.equal(parseTabs(local.getItem(KEY)).opening, null);
});

test('turned off, nothing is brought back or kept', async () => {
	const local = new Store();
	local.setItem(KEY, state({ ids: ['a'], active: 'a', view: 'editor' }));
	let isOn = false;
	const { restore, tabs, memory, save, session } = windowOf({
		local,
		locks: new Locks(),
		enabled: () => isOn,
	});
	await restore.begin(null);
	await restore.park();
	assert.deepEqual(tabs.ids, []);
	memory.reset();
	assert.equal(local.getItem(KEY), null);
	isOn = true;
	memory.reset();
	tabs.park([{ id: 'b' }]);
	save('b');
	assert.deepEqual(parseTabs(local.getItem(KEY)).ids, ['b']);
	isOn = false;
	memory.reset();
	assert.equal(local.getItem(KEY), null);
	assert.equal(session.getItem(KEY), null);
});

test('without a lock manager each window keeps only its own tabs', async () => {
	const local = new Store();
	const saved = state({ ids: ['a'], active: 'a', view: 'editor' });
	local.setItem(KEY, saved);
	const { restore, tabs, save, session } = windowOf({ local, locks: undefined });
	await restore.begin(null);
	await restore.park();
	assert.deepEqual(tabs.ids, []);
	tabs.park([{ id: 'b' }]);
	save('b');
	assert.equal(local.getItem(KEY), saved);
	assert.deepEqual(parseTabs(session.getItem(KEY)).ids, ['b']);
});
