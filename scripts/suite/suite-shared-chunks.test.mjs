import assert from 'node:assert/strict';
import { test } from 'node:test';
import { sharedChunkGroups } from './suite-shared-chunks.mjs';

function chunk(fileName, imports = [], dynamicImports = [], extra = {}) {
	return {
		type: 'chunk',
		fileName,
		imports,
		dynamicImports,
		moduleIds: [fileName + '.ts'],
		...extra,
	};
}

function entry(file, imports, dynamic) {
	return chunk(file, imports, dynamic, { isEntry: true });
}

function editor(extra = []) {
	return [
		entry('home', [], ['editor', ...extra]),
		chunk('editor', ['one', 'two', 'styles.css'], ['dialog']),
		chunk('dialog', ['one'], ['editor']),
		chunk('one', [], [], { moduleIds: ['one.ts', 'other.ts'] }),
		chunk('two'),
		{ type: 'asset', fileName: 'styles.css' },
	];
}

test('a dialog reached through an editor already has the helpers the editor loaded', () => {
	const names = sharedChunkGroups(editor());
	assert.deepEqual([...names.keys()].sort(), ['one.ts', 'other.ts', 'two.ts']);
	assert.equal(new Set(names.values()).size, 1);
});

test('another way to open the dialog keeps helpers out of unrelated first loads', () => {
	assert.equal(sharedChunkGroups(editor(['dialog'])).size, 0);
});

test('a worker starts its own graph even if the page has the helper cached', () => {
	assert.equal(sharedChunkGroups([...editor(), entry('worker', ['one'])]).size, 0);
});

test('a lazy entry outside the known page graph gets an independent first load', () => {
	assert.equal(
		sharedChunkGroups([...editor(), chunk('plugin', [], ['outside']), chunk('outside', ['one'])])
			.size,
		0,
	);
});

test('dynamic import targets, named chunks, virtual modules and unused files stay separate', () => {
	const names = sharedChunkGroups([
		entry('app', ['lazy', 'adapter', 'package', 'virtual'], ['lazy']),
		chunk('lazy'),
		chunk('adapter', [], [], { facadeModuleId: '/adapter.ts' }),
		chunk('package', [], [], { name: 'opc' }),
		chunk('virtual', [], [], { moduleIds: ['helper.ts', '\0runtime'] }),
		chunk('orphan'),
		chunk('other-orphan'),
	]);
	assert.equal(names.size, 0);
});

test('a group cannot introduce a circular import through a file that needs its own URL', () => {
	const names = sharedChunkGroups([
		entry('app', ['before'], ['dialog']),
		chunk('before', ['separate']),
		chunk('separate', ['after'], [], { name: 'opc' }),
		chunk('after'),
		chunk('dialog', ['closer', 'title']),
		chunk('closer'),
		chunk('title'),
	]);
	assert.deepEqual([...names.keys()].sort(), ['closer.ts', 'title.ts']);
	assert.equal(names.get('closer.ts'), names.get('title.ts'));
});

test('a static cycle and imports repeated by different entries terminate and agree', () => {
	const first = entry('editor', ['one']);
	const next = entry('preview', ['two']);
	const names = sharedChunkGroups([first, next, chunk('one', ['two']), chunk('two', ['one'])]);
	assert.equal(names.size, 2);
	assert.equal(names.get('one.ts'), names.get('two.ts'));
});
