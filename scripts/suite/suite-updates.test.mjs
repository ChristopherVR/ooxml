import assert from 'node:assert/strict';
import { test } from 'node:test';

test('a failed service worker registration can be retried without duplicating a successful setup', async (t) => {
	const previous = new Map();
	const events = [];
	const intervals = [];
	const deferred = Promise.withResolvers();
	const setGlobal = (key, value) => {
		previous.set(key, Object.getOwnPropertyDescriptor(globalThis, key));
		Object.defineProperty(globalThis, key, { configurable: true, writable: true, value });
	};
	const reg = { update: async () => events.push('update') };
	let calls = 0;
	setGlobal('navigator', {
		serviceWorker: {
			ready: new Promise(() => {}),
			addEventListener() {},
			register() {
				events.push('register');
				return ++calls === 1 ? deferred.promise : Promise.resolve(reg);
			},
		},
	});
	setGlobal('document', {
		body: { dataset: {} },
		querySelector: () => null,
		addEventListener(name) {
			events.push(name);
		},
	});
	setGlobal('location', { href: 'http://localhost/', protocol: 'http:' });
	setGlobal('setInterval', (fn, delay) => intervals.push({ fn, delay }));
	t.after(() => {
		for (const [key, descriptor] of previous)
			if (descriptor) Object.defineProperty(globalThis, key, descriptor);
			else delete globalThis[key];
	});

	const { checkForUpdates, registerWorker } =
		await import('../../viewers/office-suite/src/updates.js');
	const first = registerWorker();
	assert.equal(registerWorker(), first, 'Simultaneous callers should share one attempt');
	const rejects = assert.rejects(first, /temporarily unavailable/u);
	deferred.reject(new Error('temporarily unavailable'));
	await rejects;
	assert.deepEqual(events, ['register']);

	assert.equal(await checkForUpdates(), false);
	assert.equal(await checkForUpdates(), false);
	assert.deepEqual(events, ['register', 'register', 'visibilitychange', 'update', 'update']);
	assert.equal(intervals.length, 1, 'The successful registration installs only one update timer');
});
