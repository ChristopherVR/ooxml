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
	let fileName = 'Plan.xlsx';
	const stale = new Error('stale');
	const client = {
		read: async () => structuredClone(remote),
		latest: async () => structuredClone(remote.file),
		sameContent: (a, b) => a.eTag === b.eTag,
		isConflict: (error) => error === stale,
		watch: () => () => {},
		async save(file, bytes) {
			if (locked) throw Object.assign(new Error('locked'), { code: 'locked' });
			if (file.eTag !== remote.file.eTag) throw stale;
			remote = {
				file: { ...file, eTag: `v${Number(file.eTag.slice(1)) + 1}` },
				bytes: bytes.slice(),
			};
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
		async commit([{ document, expected }], reason) {
			if (failCommit) throw new Error('disk full');
			assert.equal(record.revision, expected);
			record = structuredClone(document);
			commits.push(reason);
		},
	};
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
		nameToSave: async () => fileName,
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
	});
	const storage = liveStorage(cloud, sessions, session);
	return {
		storage,
		session,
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
		save: (values) => storage.saveLive(encode(values), { reason: 'save', isAutomatic: true }),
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

test('the status says what live changes do', () => {
	const doc = { cloud: { providerLabel: 'OneDrive', pending: true } };
	const label = (value, edited, state) =>
		cloudSaveLabel(value, edited, liveLabel('OneDrive', { state }));
	assert.match(label(doc, true, 'locked'), /waiting to save to OneDrive/u);
	assert.equal(label(doc, true, 'pending'), 'Unsaved changes');
	assert.equal(label({ cloud: { pending: false } }, false, 'live'), 'Saved to OneDrive');
	assert.equal(cloudSaveLabel({}, false, 'x'), 'Saved to this device');
});
