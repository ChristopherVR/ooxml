import assert from 'node:assert/strict';
import test from 'node:test';
import { listEmbeddedPackages, readEmbeddedPackage, writeZipIncremental } from 'ooxml-core/opc';
import { WorkspaceCopyError } from './errors.js';
import { exportSnapshot } from './export-snapshot.js';
import { createStarter } from './starters.js';

function workspace(...files) {
	const sessions = new Map();
	const locks = new Set();
	const store = {
		get: async (id) => files.find((file) => file.id === id),
		listInfo: async () => files.map(({ id, parent }) => ({ id, parent })),
	};
	return {
		sessions,
		locks,
		store,
		lock(ids) {
			for (const id of ids) locks.add(id);
			return () => ids.forEach((id) => locks.delete(id));
		},
		isEdited(id) {
			const s = sessions.get(id);
			return s.version !== s.saved;
		},
		open(doc, edited) {
			const session = {
				doc,
				version: edited ? 1 : 0,
				saved: 0,
				editor: {
					save({ copy }) {
						assert.equal(copy, true);
						assert.ok(locks.has(doc.id));
						return edited ?? doc.bytes;
					},
				},
			};
			sessions.set(doc.id, session);
			return session;
		},
		copy(id, entry) {
			return exportSnapshot(this, id, entry, (s) => s.doc.name);
		},
	};
}

const file = { id: 'a', name: 'Plan.docx', revision: 2, bytes: Uint8Array.of(12, 34) };

test('Home preserves the stored bytes even if the open tab shows an earlier clean revision', async () => {
	const ws = workspace(file);
	const old = { ...file, name: 'Draft.docx', revision: 1, bytes: Uint8Array.of(5) };
	const session = ws.open(old);
	session.editor.save = () => assert.fail('An unedited library export needs no serialization.');
	assert.equal(await ws.copy(file.id, file), file);
	await assert.rejects(ws.copy(file.id, old), /changed in another window/);
	assert.equal(ws.locks.size, 0);
});

test('a list from before a save elsewhere asks for another try, without naming a tab', async () => {
	const ws = workspace(file);
	await assert.rejects(ws.copy(file.id, { ...file, revision: 1 }), /since the list was shown/);
	assert.equal(ws.locks.size, 0);
});

test('a stale draft can be rescued from the editor without replacing the newer library file', async () => {
	const ws = workspace(file);
	const old = { ...file, revision: 1 };
	const edited = Uint8Array.of(77);
	const session = ws.open(old, edited);
	await assert.rejects(ws.copy(file.id, file), /changed in another window/);
	session.editor.requiresSignatureCopy = () => true;
	const output = await ws.copy(file.id);
	assert.equal(output.name, 'Plan-copy.docx');
	assert.equal(output.bytes, edited);
	assert.equal(session.doc, old);
	assert.equal(ws.isEdited(old.id), true);
	assert.equal(ws.locks.size, 0);
});

test('a copy includes unsaved edits through a closed parent without writing to the library', async () => {
	const deck = await createStarter('project-update');
	const [sheet] = await listEmbeddedPackages(deck);
	const path = 'word/embeddings/update.pptx';
	const bytes = await writeZipIncremental(null, new Map([[path, deck]]));
	const root = { ...file, bytes };
	const middle = {
		id: 'b',
		name: 'update.pptx',
		revision: 1,
		bytes: deck,
		parent: { id: root.id, revision: root.revision, path },
	};
	const child = {
		...sheet,
		id: 'c',
		revision: 1,
		parent: { id: middle.id, revision: middle.revision, path: sheet.path },
	};
	const ws = workspace(root, middle, child);
	const edited = await createStarter('budget');
	const open = ws.open(child, edited);
	const unrelated = ws.open({ ...file, id: 'other' });
	unrelated.preview = true;
	const output = await ws.copy(root.id, root);
	const nested = await readEmbeddedPackage(output.bytes, path);
	assert.deepEqual((await readEmbeddedPackage(nested.bytes, sheet.path)).bytes, edited);
	assert.deepEqual((await readEmbeddedPackage(root.bytes, path)).bytes, deck);
	assert.equal(ws.isEdited(child.id), true);
	assert.equal(ws.locks.size, 0);
	open.preview = true;
	await assert.rejects(ws.copy(root.id, root), /suggested changes in the embedded file/);
	open.preview = false;
	open.editor.requiresMacroCopy = () => true;
	await assert.rejects(ws.copy(root.id, root), WorkspaceCopyError);
	open.editor.requiresMacroCopy = () => false;
	open.doc = { ...child, parent: { ...child.parent, revision: 0 } };
	await assert.rejects(ws.copy(root.id, root), WorkspaceCopyError);
	open.doc = { ...child, bytes: edited };
	await assert.rejects(ws.copy(root.id, root), WorkspaceCopyError);
	assert.equal(ws.locks.size, 0);
});

test('edits, suggestions and closure during serialization cancel the operation and release input', async () => {
	for (const change of [
		(s) => s.version++,
		(s) => (s.preview = true),
		(s) => (s.incomplete = true),
		(s, ws) => ws.sessions.delete(s.doc.id),
	]) {
		const ws = workspace(file);
		const session = ws.open(file, file.bytes);
		session.editor.save = () => {
			change(session, ws);
			return file.bytes;
		};
		await assert.rejects(ws.copy(file.id, file), /changed|suggestions|did not finish loading/);
		assert.equal(ws.locks.size, 0);
	}
});

test('a browser abort while preparing a download is reported and leaves the tab usable', async () => {
	const ws = workspace(file);
	const session = ws.open(file, file.bytes);
	session.editor.save = () => {
		throw new DOMException('Interrupted', 'AbortError');
	};
	await assert.rejects(ws.copy(file.id, file), /could not prepare a copy/);
	assert.equal(ws.locks.size, 0);
});
