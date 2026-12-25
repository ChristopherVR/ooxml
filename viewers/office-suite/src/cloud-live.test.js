import assert from 'node:assert/strict';
import test from 'node:test';
import { createStorageSession } from 'ooxml-core/embedding';
import { SuiteCloudStorage, cloudSaveLabel } from './cloud-files.js';
import { liveLabel, liveStorage } from './cloud-live.js';

const encode = (value) => new TextEncoder().encode(JSON.stringify(value));
const decode = (value) => JSON.parse(new TextDecoder().decode(value));
const merge = ({ base, local, remote }) => {
	const [from, mine, theirs] = [base.bytes, local, remote.bytes].map(decode);
	const result = {};
	for (const key of Object.keys({ ...mine, ...theirs })) {
		if (mine[key] !== from[key] && theirs[key] !== from[key] && mine[key] !== theirs[key])
			return { status: 'unresolved', issues: [key] };
		result[key] = mine[key] === from[key] ? theirs[key] : mine[key];
	}
	return { status: 'merged', bytes: encode(result) };
};

/** One open library document over one cloud file that somebody else can change. */
function setup({ pending, live = true, parentOpen = false } = {}) {
	const start = { a: 0, b: 0 };
	let remote = {
		file: {
			driveId: 'd',
			itemId: 'i',
			name: 'Plan.xlsx',
			kind: 'xlsx',
			eTag: 'v1',
			access: 'write',
		},
		bytes: encode(start),
	};
	let locked = false;
	let failCommit = false;
	/** `lost`: the file is stored, and nobody hears of it. */
	let failSave = '';
	let fileName = 'Plan.xlsx';
	const watched = [];
	const stale = new Error('stale');
	const client = {
		read: async () => structuredClone(remote),
		latest: async () => structuredClone(remote.file),
		sameContent: (a, b) => a.eTag === b.eTag,
		isConflict: (error) => error === stale,
		watch(file) {
			watched.push(file.itemId);
			return () => watched.splice(watched.indexOf(file.itemId), 1);
		},
		saveCopy: async (file, bytes) => ({ file: { ...file, itemId: 'copy', eTag: 'v1' }, bytes }),
		async save(file, bytes) {
			if (locked) throw Object.assign(new Error('locked'), { code: 'locked' });
			if (failSave === 'offline') throw new Error('unreachable');
			if (file.eTag !== remote.file.eTag) throw stale;
			remote = {
				file: { ...file, eTag: `v${Number(file.eTag.slice(1)) + 1}` },
				bytes: bytes.slice(),
			};
			if (failSave === 'lost') throw new Error('no answer');
			return structuredClone(remote.file);
		},
	};
	let record = {
		id: '1',
		kind: 'xlsx',
		name: 'Plan.xlsx',
		revision: 1,
		bytes: pending ? encode(pending) : remote.bytes,
		cloud: { file: { ...remote.file }, baseline: remote.bytes, pending: Boolean(pending) },
	};
	const commits = [];
	const store = {
		get: async () => structuredClone(record),
		async create() {},
		async commit([{ document, expected }], reason) {
			if (failCommit) throw new Error('disk full');
			if (record.revision !== expected) throw new Error('changed in another session');
			record = structuredClone(document);
			commits.push(reason);
		},
	};
	/** One tab of the app that has the document open. */
	function openTab() {
		const session = {
			doc: structuredClone(record),
			pending: Promise.resolve(),
			version: 0,
			saved: 0,
		};
		const sessions = {
			sessions: new Map([['1', session]]),
			update() {},
			liveChanged() {},
			async nameToSave() {
				if (!fileName) throw new Error('Save a copy.');
				return fileName;
			},
			async reload(doc) {
				session.loads = (session.loads ?? 0) + 1;
				session.doc = structuredClone(doc);
				session.version = session.saved = 0;
			},
			readOnly: async (doc) => doc.cloud.file.access !== 'write',
			queue(target, work) {
				const result = target.pending.then(work);
				target.pending = result.catch(() => {});
				return result;
			},
		};
		if (parentOpen) sessions.sessions.set('2', { doc: { id: '2', parent: { id: '1' } } });
		const cloud = new SuiteCloudStorage({
			store,
			client,
			createSession: createStorageSession,
			merge,
			live,
			adopted: (doc) => sessions.reload(doc),
			conflict: async () => 'copy',
		});
		const storage = liveStorage(cloud, sessions, session);
		return {
			storage,
			session,
			sessions,
			save(values) {
				session.version += 1;
				return storage.saveLive(encode(values), { reason: 'save', isAutomatic: true });
			},
			/** File > Save, as the sessions do it (see session.js). */
			appSave: (values) =>
				sessions.queue(session, async () => {
					session.version = 1;
					await session.settle();
					const { doc } = session;
					const next = {
						...doc,
						bytes: encode(values),
						cloud: { ...doc.cloud, pending: true },
						revision: doc.revision + 1,
					};
					await store.commit([{ document: next, expected: doc.revision }], 'Saved');
					Object.assign(session, { doc: next, saved: session.version });
					session.doc = await cloud.save(next, session.connection());
				}),
		};
	}
	return {
		...openTab(),
		openTab,
		watched,
		failSaves(value) {
			failSave = value;
		},
		commits,
		store,
		record: () => ({
			...record,
			bytes: decode(record.bytes),
			baseline: decode(record.cloud.baseline),
		}),
		remote: () => decode(remote.bytes),
		changeRemotely(values) {
			remote = {
				file: { ...remote.file, eTag: `v${Number(remote.file.eTag.slice(1)) + 1}` },
				bytes: encode(values),
			};
		},
		rename: (value) => (fileName = value),
		lock: (value) => (locked = value),
		failCommits: (value) => (failCommit = value),
	};
}

test('a host that did not ask for live changes gets the storage it always had', () => {
	assert.deepEqual(setup({ live: false }).storage, {});
});

test('what others store reaches the library with the version it is based on', async () => {
	const { storage, session, record, changeRemotely } = setup();
	changeRemotely({ a: 0, b: 2 });
	const version = await storage.live.pull(undefined);
	assert.deepEqual(record().baseline, { a: 0, b: 0 });
	version.shown();
	await session.pending;
	const saved = record();
	assert.deepEqual(
		[saved.bytes, saved.baseline],
		[
			{ a: 0, b: 2 },
			{ a: 0, b: 2 },
		],
	);
	assert.equal(saved.cloud.file.eTag, 'v2');
	assert.equal(saved.cloud.pending, false);
});

test('unsaved edits and a newer version never part: a crash afterwards loses neither', async () => {
	const { storage, session, record, changeRemotely, lock, save, remote } = setup();
	lock(true);
	await assert.rejects(save({ a: 1, b: 0 }), { code: 'locked' });
	assert.deepEqual(
		[record().bytes, record().baseline],
		[
			{ a: 1, b: 0 },
			{ a: 0, b: 0 },
		],
	);
	assert.equal(record().cloud.pending, true);
	changeRemotely({ a: 0, b: 2 });
	const version = await storage.live.pull(encode({ a: 1, b: 0 }));
	version.shown();
	await session.pending;
	assert.deepEqual(
		[record().bytes, record().baseline],
		[
			{ a: 1, b: 2 },
			{ a: 0, b: 2 },
		],
	);
	assert.equal(record().cloud.pending, true);
	lock(false);
	await save({ a: 1, b: 2 });
	assert.deepEqual(remote(), { a: 1, b: 2 });
	assert.equal(record().cloud.pending, false);
});

test('a save that included edits of others is kept once the editor shows them', async () => {
	const { session, record, changeRemotely, save, remote } = setup();
	changeRemotely({ a: 0, b: 2 });
	assert.ok((await save({ a: 1, b: 0 })).stored);
	// Not shown yet: the library has the user's bytes and the version they were made from.
	assert.deepEqual(
		[record().bytes, record().baseline],
		[
			{ a: 1, b: 0 },
			{ a: 0, b: 0 },
		],
	);
	assert.deepEqual(remote(), { a: 1, b: 2 });
	// Edited on instead of showing it: the next save combines again.
	const next = await save({ a: 5, b: 0 });
	assert.deepEqual(remote(), { a: 5, b: 2 });
	next.stored.shown();
	await session.pending;
	assert.deepEqual(
		[record().bytes, record().baseline],
		[
			{ a: 5, b: 2 },
			{ a: 5, b: 2 },
		],
	);
});

test('edits of an earlier visit that never reached the cloud are not overwritten', async () => {
	const { storage, changeRemotely } = setup({ pending: { a: 7, b: 0 } });
	changeRemotely({ a: 0, b: 2 });
	const version = await storage.live.pull(undefined);
	assert.deepEqual(decode(version.bytes), { a: 7, b: 2 });
	assert.equal(version.hasUnsaved, true);
});

test("the app's own Save in between wins over a version shown late", async () => {
	const { storage, session, record, changeRemotely } = setup();
	changeRemotely({ a: 0, b: 2 });
	const version = await storage.live.pull(undefined);
	session.doc = {
		...session.doc,
		cloud: { ...session.doc.cloud, file: { ...session.doc.cloud.file, eTag: 'v9' } },
	};
	version.shown();
	await session.pending;
	assert.equal(record().cloud.file.eTag, 'v1');
	assert.equal(session.doc.cloud.file.eTag, 'v9');
});

test('a library that cannot be written keeps bytes and version of before', async () => {
	const { storage, session, record, changeRemotely, failCommits, save, remote } = setup();
	changeRemotely({ a: 0, b: 2 });
	failCommits(true);
	(await storage.live.pull(undefined)).shown();
	await session.pending;
	assert.deepEqual(
		[record().bytes, record().baseline],
		[
			{ a: 0, b: 0 },
			{ a: 0, b: 0 },
		],
	);
	failCommits(false);
	await save({ a: 3, b: 2 });
	assert.deepEqual(remote(), { a: 3, b: 2 });
	assert.deepEqual(record().baseline, { a: 3, b: 2 });
});

test('nothing is saved while an embedded document of the file is open, or as another type', async () => {
	await assert.rejects(setup({ parentOpen: true }).save({ a: 1, b: 0 }), { code: 'locked' });
	const other = setup();
	other.rename('Plan.xlsm');
	await assert.rejects(other.save({ a: 1, b: 0 }), /format/u);
	assert.deepEqual(other.remote(), { a: 0, b: 0 });
});

test('a save with the content of before a reload is refused quietly and overwrites nothing', async () => {
	const { appSave, save, storage, changeRemotely, remote } = setup();
	changeRemotely({ a: 0, b: 2 });
	// The app combines and loads the result while the editor's own save and question wait.
	const saved = appSave({ a: 1, b: 0 });
	await Promise.all([
		saved,
		assert.rejects(save({ a: 1, b: 0 }), { code: 'busy' }),
		assert.rejects(storage.live.pull(encode({ a: 1, b: 0 })), { code: 'busy' }),
	]);
	assert.deepEqual(remote(), { a: 1, b: 2 });
});

test('what the library could not take is written before anything builds on it', async () => {
	const { storage, session, record, changeRemotely, failCommits } = setup();
	changeRemotely({ a: 1, b: 2 });
	failCommits(true);
	(await storage.live.pull(undefined)).shown();
	await session.pending;
	changeRemotely({ a: 1, b: 2, c: 3 });
	// Still full: the editor is given the newest version all the same.
	const version = await storage.live.pull(undefined);
	assert.deepEqual(decode(version.bytes), { a: 1, b: 2, c: 3 });
	failCommits(false);
	version.shown();
	await session.pending;
	assert.deepEqual(record().baseline, { a: 1, b: 2, c: 3 });
	assert.deepEqual(record().bytes, { a: 1, b: 2, c: 3 });
});

test("the app's own Save goes on from a stored version that was not shown", async () => {
	const { save, appSave, changeRemotely, remote } = setup();
	changeRemotely({ a: 0, b: 2 });
	assert.ok((await save({ a: 1, b: 0 })).stored);
	// The user has taken the edit back meanwhile.
	await appSave({ a: 0, b: 0 });
	assert.deepEqual(remote(), { a: 0, b: 2 });
});

test('a stored file the library could not note keeps its version for the next save', async () => {
	const { save, record, remote, failCommits, lock, store } = setup();
	const { commit } = store;
	let count = 0;
	store.commit = (...input) =>
		(count += 1) === 2 ? Promise.reject(new Error('full')) : commit(...input);
	await save({ a: 1, b: 0 });
	assert.deepEqual(remote(), { a: 1, b: 0 });
	assert.equal(record().cloud.pending, true);
	failCommits(false);
	lock(true);
	await assert.rejects(save({ a: 0, b: 0 }), { code: 'locked' });
	// After a crash now, taking the edit back is still an edit.
	assert.deepEqual(record().bytes, { a: 0, b: 0 });
	assert.deepEqual(record().baseline, { a: 1, b: 0 });
});

test('edits that may only be saved as a copy are never combined or kept as pending', async () => {
	const { storage, record, remote, changeRemotely, rename } = setup();
	rename('');
	changeRemotely({ a: 0, b: 2 });
	await assert.rejects(storage.live.pull(encode({ a: 1, b: 0 })), { code: 'busy' });
	assert.equal(record().cloud.pending, false);
	assert.deepEqual(record().bytes, { a: 0, b: 0 });
	// Without edits, the changes of others are shown as ever.
	assert.deepEqual(decode((await storage.live.pull(undefined)).bytes), { a: 0, b: 2 });
	assert.deepEqual(remote(), { a: 0, b: 2 });
});

test('a save without an answer is known after the document was opened again', async () => {
	const { save, openTab, failSaves, remote } = setup();
	failSaves('lost');
	await assert.rejects(save({ a: 1, b: 0 }), /no answer/u);
	failSaves('');
	await openTab().save({ a: 0, b: 0 });
	assert.deepEqual(remote(), { a: 0, b: 0 });
});

test('two tabs with one file save in turn and lose neither edit', async () => {
	const { save, openTab, record, remote, session } = setup();
	const other = openTab();
	await save({ a: 1, b: 0 });
	const { stored } = await other.save({ a: 0, b: 2 });
	assert.deepEqual(decode(stored.bytes), { a: 1, b: 2 });
	stored.shown();
	await other.session.pending;
	assert.deepEqual(remote(), { a: 1, b: 2 });
	(await save({ a: 3, b: 0 })).stored.shown();
	await session.pending;
	assert.deepEqual(remote(), { a: 3, b: 2 });
	assert.deepEqual(record().cloud.pending, false);
});

test('a tab waits while the other one has edits it could not send', async () => {
	const { save, openTab, failSaves, record, remote } = setup();
	const other = openTab();
	failSaves('offline');
	await assert.rejects(save({ a: 1, b: 0 }));
	failSaves('');
	await assert.rejects(other.save({ a: 0, b: 2 }), { code: 'locked' });
	assert.deepEqual(record().bytes, { a: 1, b: 0 });
	await save({ a: 1, b: 0 });
	await other.save({ a: 0, b: 2 });
	assert.deepEqual(remote(), { a: 1, b: 2 });
});

test('edits that another tab has sent are taken back by the tab that made them', async () => {
	const { save, openTab, failSaves, remote } = setup();
	failSaves('offline');
	await assert.rejects(save({ a: 1, b: 0 }));
	failSaves('');
	// It has the pending edits from the library, sends them and goes on.
	const other = openTab();
	await other.save({ a: 1, b: 5 });
	await save({ a: 0, b: 0 });
	assert.deepEqual(remote(), { a: 0, b: 5 });
});

test('a tab hears that another one has sent what both had', async () => {
	const { save, openTab, failSaves, session } = setup();
	failSaves('offline');
	await assert.rejects(save({ a: 1, b: 0 }));
	const other = openTab();
	failSaves('');
	await save({ a: 1, b: 0 });
	other.session.version = 0;
	await other.session.settle();
	assert.equal(other.session.doc.cloud.pending, false);
	assert.equal(other.session.doc.cloud.file.eTag, session.doc.cloud.file.eTag);
});

test('the file that is followed is the one that is saved, a copy too', async () => {
	const { storage, appSave, watched, changeRemotely } = setup();
	const stop = storage.live.watch(() => {});
	await new Promise((resolve) => setTimeout(resolve, 20));
	assert.deepEqual(watched, ['i']);
	changeRemotely({ a: 9, b: 0 });
	// Both changed the same: the user keeps a copy.
	await appSave({ a: 1, b: 0 });
	await storage.live.pull(undefined);
	await new Promise((resolve) => setTimeout(resolve, 20));
	assert.deepEqual(watched, ['copy']);
	stop();
	assert.deepEqual(watched, []);
});

test('the status says what live changes do', () => {
	const doc = { cloud: { providerLabel: 'OneDrive', pending: true } };
	const label = (value, edited, state) =>
		cloudSaveLabel(value, edited, liveLabel('OneDrive', { state }));
	assert.match(label(doc, true, 'locked'), /waiting to save to OneDrive/u);
	assert.equal(label(doc, true, 'pending'), 'Unsaved changes');
	assert.equal(label({ cloud: { pending: false } }, false, 'live'), 'Saved to OneDrive');
	assert.equal(cloudSaveLabel({}, false, 'x'), 'Saved to this device');
});
