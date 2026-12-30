import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readProjects, projectKey } from './project-store.js';

function memory() {
	const saved = new Map();
	return {
		getItem: (key) => saved.get(key) ?? null,
		setItem: (key, value) => saved.set(key, value),
	};
}
test('projects hold unique references across sessions and stay in one local profile', () => {
	const storage = memory();
	const library = readProjects(storage, 'a');
	const p = library.save({ name: '  Launch  ', files: ['doc', 'book', 'doc'] });
	assert.deepEqual(p, { id: p.id, name: 'Launch', files: ['doc', 'book'] });
	assert.deepEqual(readProjects(storage, 'a').projects, [p]);
	assert.deepEqual(readProjects(storage, 'b').projects, []);
	assert.throws(() => library.save({ name: 'LAUNCH', files: [] }), /in use/);
	assert.throws(() => library.save({ name: '   ', files: [] }), /project name/);
	assert.throws(() => library.save({ name: 'a'.repeat(81), files: [] }), /80 characters/);
	const second = library.save({ name: 'Budget', files: ['book'] });
	library.save({ ...p, name: 'Review', files: ['doc'] });
	assert.deepEqual(
		library.projects.map((item) => item.name),
		['Review', 'Budget'],
	);
	library.remove(p.id);
	assert.deepEqual(readProjects(storage, 'a').projects, [second]);
});
test('a stale project form cannot overwrite another window or revive a deleted group', () => {
	const storage = memory();
	const first = readProjects(storage, 'a');
	const project = first.save({ name: 'Work', files: ['book'] });
	const second = readProjects(storage, 'a');
	first.remove(project.id);
	assert.throws(() => second.save(project), /another window/);
	assert.deepEqual(readProjects(storage, 'a').projects, []);
});
test('invalid or denied storage preserves the last saved projects', () => {
	const storage = memory();
	for (const damaged of ['{', '{}', '[null]', '[{"id":"a","name":"abc","files":[null]}]']) {
		storage.setItem(projectKey('local'), damaged);
		assert.throws(() => readProjects(storage, 'local'), /Could not read/);
		assert.equal(storage.getItem(projectKey('local')), damaged);
	}
	const library = readProjects(storage, 'valid');
	const saved = library.save({ name: 'One', files: ['file'] });
	storage.setItem = () => {
		throw new Error('private browser message');
	};
	assert.throws(() => library.remove(saved.id), /could not be saved/);
	assert.deepEqual(library.projects, [saved]);
	storage.getItem = () => {
		throw new Error('private browser message');
	};
	assert.throws(() => readProjects(storage, 'a'), /Could not read/);
});
