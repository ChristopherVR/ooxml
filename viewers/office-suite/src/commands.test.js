import assert from 'node:assert/strict';
import { test } from 'node:test';
import { commandShortcut } from './command-trigger.js';
import { matching, readyEditor, sameContext } from './commands.js';
import { lockInput } from './session-lock.js';

test('a label prefix wins over an alias and words can arrive in any order', () => {
	const actions = [
		{ label: 'New workbook', keywords: 'blank Excel xlsx' },
		{ label: 'Browse templates', keywords: 'create starter' },
		{ label: 'Create project', keywords: 'new' },
	];
	const labels = (query) => matching(actions, query).map((item) => item.label);
	assert.deepEqual(labels('create'), ['Create project', 'Browse templates']);
	assert.deepEqual(labels(' Excel   NEW '), ['New workbook']);
	assert.deepEqual(labels('['), []);
	assert.deepEqual(labels(' '), ['New workbook', 'Browse templates', 'Create project']);
});

test('only plain unhandled Alt+Q opens the command dialog', () => {
	const shortcut = {
		altKey: true,
		key: 'q',
		composedPath: () => [],
		getModifierState: () => false,
	};
	assert.equal(commandShortcut(shortcut, false), true);
	for (const blocked of [
		{ ctrlKey: true, altKey: false, key: 'k' },
		{ ctrlKey: true },
		{ metaKey: true },
		{ shiftKey: true },
		{ isComposing: true },
		{ defaultPrevented: true },
		{ repeat: true },
		{ getModifierState: () => true },
		{ composedPath: () => [{ matches: () => true }] },
	])
		assert.equal(commandShortcut({ ...shortcut, ...blocked }, false), false);
	// Option+Q on a Mac arrives as a symbol, and some browsers report Option as AltGraph.
	const option = { ...shortcut, key: 'œ', code: 'KeyQ', getModifierState: () => true };
	assert.equal(commandShortcut(option, true), true);
	assert.equal(commandShortcut(option, false), false);
	assert.equal(commandShortcut({ ...option, metaKey: true }, true), false);
});

test('hidden, loading, incomplete, preview, embedded and locked editors never offer file actions', () => {
	const node = Object.assign(new EventTarget(), { setAttribute() {}, removeAttribute() {} });
	const session = { editor: {}, node };
	assert.equal(readyEditor(undefined), false);
	assert.equal(readyEditor(session), true);
	for (const flag of ['incomplete', 'preview', 'object', 'loading'])
		assert.equal(readyEditor({ ...session, [flag]: true }), false);
	node.hidden = true;
	assert.equal(readyEditor(session), false);
	node.hidden = false;
	const release = lockInput(node);
	try {
		assert.equal(readyEditor(session), false);
	} finally {
		release();
	}
	assert.equal(readyEditor(session), true);
});

test('a reopened file with the same id cannot receive the original command', () => {
	const before = { view: 'editor', session: { doc: { id: 'abc' } }, project: 'april' };
	assert.equal(sameContext(before, { ...before }), true);
	for (const changed of [
		{ view: 'home' },
		{ project: 'may' },
		{ kind: 'xlsx' },
		{ session: { doc: { id: 'abc' } } },
	])
		assert.equal(sameContext(before, { ...before, ...changed }), false);
});
