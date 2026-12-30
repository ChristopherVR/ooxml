import assert from 'node:assert/strict';
import test from 'node:test';
import { compareProject } from './project-compare.js';

const file = (name, n, id = name) => ({
	id,
	kind: 'docx',
	name: name + '.docx',
	revision: 1,
	bytes: new Uint8Array([1, n]),
	size: 2,
});
function setup(docs) {
	const project = { id: 'p', name: 'Book', files: docs.filter((d) => !d.parent).map((d) => d.id) };
	const open = new Set();
	const reads = [];
	const store = {
		async listInfo() {
			return docs.map((d) => ({ ...d, bytes: undefined }));
		},
		async get(id) {
			reads.push(id);
			return docs.find((d) => d.id === id);
		},
	};
	const options = {
		store,
		library: () => ({ projects: [project] }),
		isEdited: (id) => open.has(id),
	};
	return {
		store,
		open,
		project,
		reads,
		compare: (files, current) => compareProject(files, project, options, current),
	};
}

test('a comparison separates same-name edits, renamed copies and files missing from either side', async () => {
	const saved = [file('Budget', 1), file('Outline', 2), file('Agenda', 3), file('Minutes', 4)];
	const { compare, reads, project } = setup(saved);
	const incoming = [file('BUDGET', 9), file('Intro', 2), file('Agenda', 3), file('New', 5)];
	const result = await compare(incoming);
	assert.deepEqual(
		result.items.map((i) => [i.state, i.saved?.id]),
		[
			['different', 'Budget'],
			['same', 'Outline'],
			['same', 'Agenda'],
			['new', undefined],
		],
	);
	assert.deepEqual(
		result.onlySaved.map((i) => i.id),
		['Minutes'],
	);
	assert.deepEqual(reads, project.files);
	assert.equal(await result.current(), true);
	assert.equal(incoming[1].name, 'Intro.docx');
	assert.equal(saved[1].name, 'Outline.docx');
});

test('ambiguous copies and unsaved changes in a file or embedded editor stay selected', async () => {
	const docs = [
		file('One', 1),
		file('Two', 1),
		file('Draft', 3),
		file('Child', 4),
		{ ...file('Inside', 5), parent: { id: 'Draft' } },
	];
	const { open, compare } = setup(docs);
	open.add('Inside');
	open.add('Child');
	const result = await compare([
		file('Unnamed', 1),
		file('One', 1),
		file('Draft', 3),
		file('Child', 4),
	]);
	assert.deepEqual(
		result.items.map((i) => i.state),
		['multiple', 'same', 'same', 'same'],
	);
	assert.deepEqual(
		result.items.map((i) => i.canSkip),
		[false, true, false, false],
	);
	assert.equal(await result.current(), true);
	open.clear();
	assert.equal(await result.current(), false);
});

test('comparison stops on cancellation or a stale read and rechecks before a bulk selection', async () => {
	const docs = [file('Draft', 1), file('Costs', 2)];
	const { store, project, compare, reads } = setup(docs);
	assert.equal(await compare([file('Draft', 1)], () => false), undefined);
	assert.equal(reads.length, 0);
	const result = await compare([file('Draft', 1)]);
	docs[0].revision++;
	assert.equal(await result.current(), false);
	const next = await compare([file('Draft', 1)]);
	project.files.pop();
	assert.equal(await next.current(), false);
	store.get = async () => ({ ...docs[0], revision: 12 });
	await assert.rejects(compare([file('Draft', 1)]));
});

test('comparison rejects oversized saved files before reading any bytes', async () => {
	const { reads, compare } = setup([{ ...file('Book', 1), size: 129 * 1024 * 1024 }]);
	await assert.rejects(compare([file('Book', 1)]));
	assert.deepEqual(reads, []);
});

test('a file removed from the workspace leaves the rest of its project comparable', async () => {
	const docs = [file('Budget', 1), file('Agenda', 2)];
	const { project, compare } = setup(docs);
	project.files.push(...Array.from({ length: 100 }, (_, i) => 'removed-' + i));
	const result = await compare([file('Budget', 3), file('Agenda', 2)]);
	assert.deepEqual(
		result.items.map((i) => i.state),
		['different', 'same'],
	);
	assert.equal(await result.current(), true);
	docs.pop();
	assert.equal(await result.current(), false);
});
