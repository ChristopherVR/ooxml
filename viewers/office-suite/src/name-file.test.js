import { test } from 'node:test';
import assert from 'node:assert/strict';
import { renameSavedFile } from './name-file.js';

function workspace() {
	const deck = {
		id: 'deck',
		revision: 5,
		name: 'Plan.pptx',
		bytes: Uint8Array.of(1),
		cloud: { file: { name: 'Original.pptx' }, pending: false },
	};
	const child = {
		id: 'child',
		name: 'Data.xlsx',
		revision: 6,
		bytes: Uint8Array.of(2),
		parent: { id: deck.id, revision: 5, path: 'embedded/data.xlsx' },
	};
	const nested = {
		id: 'nested',
		name: 'Notes.docx',
		revision: 2,
		bytes: Uint8Array.of(3),
		parent: { id: child.id, revision: 6, path: 'embedded/notes.docx' },
	};
	const stale = { ...child, id: 'stale', parent: { ...child.parent, revision: 4 } };
	const unrelated = { ...child, id: 'other', parent: { ...child.parent, id: 'another' } };
	const files = [nested, stale, unrelated, child, deck];
	const commits = [];
	const store = {
		listInfo: async () => files.map(({ id, revision, parent }) => ({ id, revision, parent })),
		get: async (id) => files.find((f) => f.id === id),
		commit: async (changes) => commits.push(changes),
	};
	const labels = [];
	const open = (doc) => ({
		doc,
		version: 12,
		saved: 10,
		node: { setAttribute: (...args) => labels.push(args) },
		editor: { rename: (name) => labels.push(name) },
	});
	const current = open(deck);
	const workbook = open(child);
	const sessions = {
		sessions: new Map([
			[deck.id, current],
			[child.id, workbook],
		]),
	};
	const rename = () => renameSavedFile(deck, 'Next.pptx', store, sessions);
	return { deck, child, nested, labels, commits, store, current, workbook, rename };
}

test('rename advances only matching embedded links in one write, keeping edits and cloud metadata', async () => {
	const { deck, child, nested, labels, commits, current, workbook, rename } = workspace();
	const renamed = await rename();
	assert.deepEqual(renamed, { ...deck, name: 'Next.pptx', revision: 6 });
	assert.deepEqual(commits, [
		[
			{ document: renamed, expected: 5 },
			{
				document: { ...child, revision: 7, parent: { ...child.parent, revision: 6 } },
				expected: 6,
			},
			{
				document: { ...nested, revision: 3, parent: { ...nested.parent, revision: 7 } },
				expected: 2,
			},
		],
	]);
	assert.equal(current.doc, renamed);
	assert.equal(workbook.doc, commits[0][1].document);
	for (const session of [current, workbook]) {
		assert.equal(session.version, 12);
		assert.equal(session.saved, 10);
	}
	assert.deepEqual(labels, [['aria-label', 'Next.pptx'], 'Next.pptx']);
});

test('a failed rename leaves every tab at its old revision, ready for a retry', async () => {
	const { deck, child, labels, store, current, workbook, rename } = workspace();
	const commit = store.commit;
	store.commit = async () => {
		throw new Error('changed in another session');
	};
	await assert.rejects(rename(), /another session/u);
	assert.equal(current.doc, deck);
	assert.equal(workbook.doc, child);
	assert.deepEqual(labels, []);
	store.commit = commit;
	await rename();
	assert.equal(current.doc.name, 'Next.pptx');
});

test('a changed, unavailable or previewing child blocks a parent rename before writing', async () => {
	for (const change of [
		{ preview: true },
		{ incomplete: true },
		{ loading: true },
		{ doc: { revision: 22 } },
	]) {
		const { commits, rename, workbook } = workspace();
		Object.assign(workbook, change);
		await assert.rejects(rename(), /no longer ready/u);
		assert.deepEqual(commits, []);
	}
	const { commits, store, child, rename } = workspace();
	store.get = async () => ({ ...child, revision: 22 });
	await assert.rejects(rename(), /embedded file changed/u);
	assert.deepEqual(commits, []);
});
