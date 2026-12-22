import assert from 'node:assert/strict';
import { test } from 'node:test';

import { openEditor } from './session-open.js';

function setup({ incomplete = false } = {}) {
	const log = [];
	const session = { loading: true };
	const editor = {
		setCloudReadOnly: (on) => log.push(`read-only ${on}`),
		incomplete: () => incomplete,
	};
	const mounted = Promise.withResolvers();
	let editable;
	const ready = openEditor(session, {
		mount: (early) => {
			editable = early;
			return mounted.promise;
		},
		readOnly: async () => false,
		shown: (early) => log.push(early ? 'shown early' : 'shown'),
		discard: () => log.push('discarded'),
	});
	return { log, session, editor, mounted, ready, editable: () => editable(editor) };
}
const turn = () => new Promise((resolve) => setTimeout(resolve, 0));

test('edits count once the first slides can be edited, while ready waits for the rest', async () => {
	const { log, session, editor, mounted, ready, editable } = setup();
	let whole = false;
	void ready.then(() => (whole = true));
	editable();
	await turn();
	assert.equal(session.loading, false);
	assert.equal(session.editor, editor);
	// The read-only state of a connected file comes before the first edit.
	assert.deepEqual(log, ['read-only false', 'shown early']);
	assert.equal(whole, false);
	mounted.resolve(editor);
	assert.equal(await ready, session);
	assert.equal(session.incomplete, false);
	assert.deepEqual(log, ['read-only false', 'shown early']);
});

test('a document that opens whole is shown once', async () => {
	const { log, session, editor, mounted, ready } = setup();
	mounted.resolve(editor);
	await ready;
	assert.equal(session.loading, false);
	assert.deepEqual(log, ['read-only false', 'shown']);
});

test('an edited presentation whose load failed stays, marked incomplete', async () => {
	const { log, session, editor, mounted, ready, editable } = setup({ incomplete: true });
	editable();
	mounted.resolve(editor);
	await ready;
	assert.equal(session.incomplete, true);
	assert.equal(log.includes('discarded'), false);
});

test('a failure without edits closes the tab', async () => {
	const { log, mounted, ready, editable } = setup();
	editable();
	mounted.reject(new Error('broken'));
	await assert.rejects(ready, /broken/u);
	assert.equal(log.at(-1), 'discarded');
});

test('a tab closed while its document loads discards the editor, as an abort', async () => {
	for (const settle of ['resolve', 'reject']) {
		const { log, session, editor, mounted, ready } = setup();
		session.closed = true;
		mounted[settle](settle === 'resolve' ? editor : new Error('destroyed'));
		await assert.rejects(ready, { name: 'AbortError' });
		assert.deepEqual(log, ['discarded']);
		// Discarding disposes the editor it knows.
		if (settle === 'resolve') assert.equal(session.editor, editor);
	}
});
