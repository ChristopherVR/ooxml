import assert from 'node:assert/strict';
import { test } from 'node:test';

import { DiskFiles, digestOf } from './disk-files.js';
import { DiskChangedError, sameStamp } from './disk-target.js';

const bytes = (text) => new TextEncoder().encode(text);
const text = (value) => new TextDecoder().decode(value);

/** A disk with named files, a library and the questions' answers. */
function setup(answers = {}) {
	const disk = new Map();
	let clock = 1;
	const put = (name, content) => disk.set(name, { bytes: bytes(content), modified: clock++ });
	const stamp = (file) => ({ size: file.bytes.length, modified: file.modified });
	const read = (name) => {
		const file = disk.get(name);
		if (!file) throw Object.assign(new Error('gone'), { name: 'NotFoundError' });
		return file;
	};
	const calls = [];
	const targets = {
		permission: 'granted',
		readStamp: async ({ path }) => stamp(read(path)),
		readTarget: async ({ path }) => ({ bytes: read(path).bytes, stamp: stamp(read(path)) }),
		async writeTarget({ path }, content, expected) {
			targets.beforeWrite?.();
			if (expected && !sameStamp(expected, stamp(read(path)))) throw new DiskChangedError('x');
			calls.push(`write ${path}`);
			disk.set(path, { bytes: content, modified: clock++ });
			return stamp(read(path));
		},
		mayWrite: async () => (targets.permission === 'granted' ? 'granted' : 'prompt'),
		async askToWrite() {
			calls.push('ask');
			return targets.permission;
		},
		sameTarget: async (a, b) => a?.path === b?.path,
		pickToSave: async (name) => {
			calls.push(`pick ${name}`);
			return answers.pick && { target: { path: answers.pick }, name: answers.pick };
		},
	};
	const library = new Map();
	const edited = new Set();
	const store = {
		get: async (id) => library.get(id) ?? Promise.reject(new Error('Document not found')),
		listInfo: async () => [...library.values()],
		async create(name, content) {
			const doc = { id: `doc-${library.size + 1}`, name, bytes: content, revision: 1 };
			library.set(doc.id, doc);
			return doc;
		},
		async commit(changes) {
			for (const { document, expected } of changes) {
				assert.equal(library.get(document.id).revision, expected);
				library.set(document.id, document);
			}
		},
	};
	const sessions = {
		sessions: new Map(),
		isEdited: (id) => edited.has(id),
		save: (id) => store.get(id),
		reload: async (doc) => calls.push(`reload ${text(doc.bytes)}`),
		withLocalEdits: (_id, replace) => replace(),
	};
	const saved = new Map();
	const records = {
		get: async (id) => saved.get(id),
		getAll: async () => [...saved.values()],
		put: async (record) => void saved.set(record.id, record),
		delete: async (id) => void saved.delete(id),
	};
	const questions = {};
	for (const name of ['changed', 'reopened', 'format'])
		questions[name] = async () => {
			calls.push(name);
			return answers[name];
		};
	const files = new DiskFiles({
		store,
		sessions,
		records,
		disk: targets,
		ask: questions,
		changed: () => {},
		lock: (_name, work) => Promise.resolve().then(work),
	});
	const onDisk = (name) => text(disk.get(name).bytes);
	/** Opens a file as the picker does: reuses the document that is linked to it. */
	async function open(name) {
		const target = { path: name };
		const file = { target, name, ...(await targets.readTarget(target)) };
		const id = await files.find(target);
		return files.open(id ? await store.get(id) : await store.create(name, file.bytes), file);
	}
	/** An edit of the document that Save writes to the library. */
	async function edit(id, content) {
		edited.add(id);
		return async () => {
			edited.delete(id);
			const doc = library.get(id);
			library.set(id, { ...doc, bytes: bytes(content), revision: doc.revision + 1 });
			return library.get(id);
		};
	}
	return { put, disk, onDisk, targets, library, saved, files, calls, open, edit, store };
}

test('Save writes the library and then the file it was opened from', async () => {
	const { put, open, files, edit, onDisk, calls } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	assert.equal(files.label(doc), 'Saved to brief.docx on disk');
	const next = await files.save(doc.id, await edit(doc.id, 'two'));
	assert.equal(onDisk('brief.docx'), 'two');
	assert.equal(files.label(next), 'Saved to brief.docx on disk');
	assert.deepEqual(calls, ['ask', 'write brief.docx']);
	// Nothing changed: no question and no write.
	await files.save(doc.id, async () => next);
	assert.deepEqual(calls, ['ask', 'write brief.docx']);
});

test('a refused permission keeps the edits in the library and is not asked for again', async () => {
	const { put, open, files, edit, onDisk, calls, targets, library } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	targets.permission = 'denied';
	let next = await files.save(doc.id, await edit(doc.id, 'two'));
	assert.equal(text(library.get(doc.id).bytes), 'two');
	assert.equal(onDisk('brief.docx'), 'one');
	assert.match(files.label(next), /^File on disk needs your permission; brief\.docx/u);
	next = await files.save(doc.id, await edit(doc.id, 'three'));
	assert.deepEqual(calls, ['ask']);
	targets.permission = 'granted';
	next = await files.save(doc.id, async () => next, { again: true });
	assert.equal(onDisk('brief.docx'), 'three');
	assert.equal(files.label(next), 'Saved to brief.docx on disk');
});

test('a library save by anything but the command leaves the file behind, and says so', async () => {
	const { put, open, files, edit, onDisk } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	const next = await (await edit(doc.id, 'two'))();
	assert.equal(await files.check(next), false);
	assert.equal(files.label(next), 'File on disk is behind; brief.docx is saved to this device');
	assert.equal(onDisk('brief.docx'), 'one');
	// The next Save brings the file up to date without a new edit.
	await files.save(doc.id, async () => next);
	assert.equal(onDisk('brief.docx'), 'two');
});

test('a file that another app changed is never replaced without an answer', async () => {
	const { put, open, files, edit, onDisk, calls } = setup({ changed: undefined });
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	put('brief.docx', 'theirs');
	const next = await files.save(doc.id, await edit(doc.id, 'mine'));
	assert.equal(onDisk('brief.docx'), 'theirs');
	assert.match(files.label(next), /^File on disk was changed; brief\.docx/u);
	assert.deepEqual(calls, ['ask', 'changed']);
});

test('a file of the same size with another content is a change too', async () => {
	const { put, open, files, edit, onDisk, calls } = setup({ changed: undefined });
	put('brief.docx', 'aaa');
	const doc = await open('brief.docx');
	put('brief.docx', 'bbb');
	await files.save(doc.id, await edit(doc.id, 'ccc'));
	assert.equal(onDisk('brief.docx'), 'bbb');
	assert.ok(calls.includes('changed'));
});

test('a new date alone is no change, and neither is a file that already has the edits', async () => {
	const { put, open, files, edit, onDisk, calls } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	put('brief.docx', 'one');
	await files.save(doc.id, await edit(doc.id, 'two'));
	assert.equal(onDisk('brief.docx'), 'two');
	put('brief.docx', 'three');
	await files.save(doc.id, await edit(doc.id, 'three'));
	assert.deepEqual(calls, ['ask', 'write brief.docx', 'ask']);
});

test('replacing accepts only the version the user was asked about', async () => {
	const answers = { changed: 'overwrite' };
	const { put, open, files, edit, onDisk, calls, targets } = setup(answers);
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	put('brief.docx', 'theirs');
	let isRaced = false;
	targets.beforeWrite = () => {
		if (isRaced) return;
		isRaced = true;
		put('brief.docx', 'even newer');
	};
	await files.save(doc.id, await edit(doc.id, 'mine'));
	assert.equal(onDisk('brief.docx'), 'mine');
	assert.deepEqual(calls, ['ask', 'changed', 'changed', 'write brief.docx']);
});

test('opening the version on disk keeps the edits as a separate library file', async () => {
	const { put, open, files, edit, onDisk, library } = setup({ changed: 'disk' });
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	put('brief.docx', 'theirs');
	const next = await files.save(doc.id, await edit(doc.id, 'mine'));
	assert.equal(text(next.bytes), 'theirs');
	assert.equal(onDisk('brief.docx'), 'theirs');
	const copy = [...library.values()].find((entry) => entry.id !== doc.id);
	assert.equal(copy.name, 'brief (local edits).docx');
	assert.equal(text(copy.bytes), 'mine');
	assert.equal(files.label(next), 'Saved to brief.docx on disk');
});

test('keeping both saves the edits as a new file and links that one', async () => {
	const { put, open, files, edit, onDisk, library } = setup({ changed: 'both', pick: 'mine.docx' });
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	put('brief.docx', 'theirs');
	await files.save(doc.id, await edit(doc.id, 'mine'));
	assert.equal(onDisk('brief.docx'), 'theirs');
	assert.equal(onDisk('mine.docx'), 'mine');
	assert.equal(library.get(doc.id).name, 'mine.docx');
	assert.equal(files.name(doc.id), 'mine.docx');
});

test('opening the same file again reuses its document and takes a newer version', async () => {
	const { put, open, library, calls } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	assert.equal((await open('brief.docx')).id, doc.id);
	put('brief.docx', 'newer');
	const next = await open('brief.docx');
	assert.equal(next.id, doc.id);
	assert.equal(text(next.bytes), 'newer');
	assert.equal(library.size, 1);
	assert.deepEqual(calls, ['reload newer']);
});

test('reopening asks when both versions changed, and Save still guards the kept one', async () => {
	const { put, open, files, edit, onDisk, calls } = setup({ reopened: 'keep' });
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	await (
		await edit(doc.id, 'mine')
	)();
	put('brief.docx', 'theirs');
	const kept = await open('brief.docx');
	assert.equal(text(kept.bytes), 'mine');
	await files.save(doc.id, async () => kept);
	assert.equal(onDisk('brief.docx'), 'theirs');
	assert.deepEqual(calls, ['reopened', 'ask', 'changed']);
});

test('a copy that a connected folder linked without a file never replaces it unasked', async () => {
	const { put, files, saved, store, onDisk, calls } = setup({ reopened: 'keep' });
	put('brief.docx', 'theirs');
	const doc = await store.create('brief.docx', bytes('mine'));
	saved.set(doc.id, { id: doc.id, folderId: 'f', folderName: 'Work', path: 'brief.docx' });
	const target = { path: 'brief.docx' };
	await files.open(doc, { target, name: 'brief.docx', bytes: bytes('theirs') });
	await files.save(doc.id, async () => doc);
	assert.equal(onDisk('brief.docx'), 'theirs');
	assert.deepEqual(calls, ['reopened', 'ask', 'changed']);
	await files.unlink(doc.id);
	assert.deepEqual(saved.get(doc.id), {
		id: doc.id,
		folderId: 'f',
		folderName: 'Work',
		path: 'brief.docx',
	});
});

test('a document whose file type changed goes to Save as', async () => {
	const { put, open, files, onDisk, calls, library } = setup({ format: 'later' });
	put('budget.xlsx', 'one');
	const doc = await open('budget.xlsx');
	const next = { ...doc, name: 'budget.xlsm', bytes: bytes('macros'), revision: 2 };
	library.set(doc.id, next);
	await files.check(next);
	await files.save(doc.id, async () => next);
	assert.equal(onDisk('budget.xlsx'), 'one');
	assert.deepEqual(calls, ['ask', 'format']);
	assert.match(files.label(next), /^File on disk needs another type; budget\.xlsx/u);
});

test('a moved file and a failed write keep the library copy and explain it', async () => {
	const { put, disk, open, files, edit, targets, library } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	targets.beforeWrite = () => {
		throw new DOMException('Private diagnostic', 'NoModificationAllowedError');
	};
	await assert.rejects(
		files.save(doc.id, await edit(doc.id, 'two')),
		/could not write brief\.docx on disk\. Your changes are saved in the library/u,
	);
	assert.equal(text(library.get(doc.id).bytes), 'two');
	assert.match(files.label(library.get(doc.id)), /^File on disk was not written/u);
	disk.delete('brief.docx');
	await assert.rejects(
		files.save(doc.id, async () => library.get(doc.id)),
		/brief\.docx was moved or deleted/u,
	);
});

test('a file that is gone when the permission is asked for is reported as moved', async () => {
	const { put, open, files, edit, targets, library } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	targets.permission = 'missing';
	const save = await edit(doc.id, 'two');
	await assert.rejects(files.save(doc.id, save), /brief\.docx was moved or deleted/u);
	assert.match(files.label(library.get(doc.id)), /^File on disk was not found/u);
});

test('a document that a cloud service took over no longer writes its file', async () => {
	const { put, open, files, edit, onDisk, library, saved } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	library.set(doc.id, { ...doc, cloud: {} });
	await files.save(doc.id, await edit(doc.id, 'two'));
	assert.equal(onDisk('brief.docx'), 'one');
	assert.equal(saved.has(doc.id), false);
});

test('a link that another window removed is not followed', async () => {
	const { put, open, files, edit, onDisk, saved } = setup();
	put('brief.docx', 'one');
	const doc = await open('brief.docx');
	saved.delete(doc.id);
	const next = await files.save(doc.id, await edit(doc.id, 'two'));
	assert.equal(onDisk('brief.docx'), 'one');
	assert.equal(files.label(next), undefined);
});

test('Save as moves a file from the document that had it, and refuses another extension', async () => {
	const answers = { pick: 'brief.docx' };
	const { put, open, files, store, saved, onDisk } = setup(answers);
	put('brief.docx', 'one');
	const first = await open('brief.docx');
	const second = await store.create('notes.docx', bytes('notes'));
	await files.saveAs(second.id);
	assert.equal(onDisk('brief.docx'), 'notes');
	assert.equal(saved.has(first.id), false);
	assert.equal(files.label(first), undefined);
	answers.pick = 'notes.docm';
	await assert.rejects(files.saveAs(second.id), /Keep the \.docx extension/u);
	answers.pick = undefined;
	await files.saveAs(second.id);
	assert.equal(files.name(second.id), 'brief.docx');
});

test('a connected or embedded document is never linked', async () => {
	const { files, store, saved } = setup({ pick: 'x.docx' });
	const doc = await store.create('cloud.docx', bytes('one'));
	const file = { target: { path: 'cloud.docx' }, name: 'cloud.docx', bytes: bytes('one') };
	await files.open({ ...doc, cloud: {} }, file);
	await files.open({ ...doc, parent: {} }, file);
	assert.equal(saved.size, 0);
	doc.cloud = {};
	await assert.rejects(files.saveAs(doc.id), /saved with the file it belongs to/u);
});

test('the digest is a SHA-256 in hexadecimal', async () => {
	assert.equal(
		await digestOf(bytes('abc')),
		'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad',
	);
});
