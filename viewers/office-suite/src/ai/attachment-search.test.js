import assert from 'node:assert/strict';
import { test } from 'node:test';
import { attachedCopies } from './attachment-search.js';

const source = { id: 'source', name: 'Brief.docx', kind: 'docx', revision: 5 };
test('a reply checks only the original file id, kind and saved revision in this library', () => {
	const linked = { ...source, id: 'linked', name: 'Data.xlsx', kind: 'xlsx' };
	const files = [source, linked, { ...source, id: 'unrelated' }];
	assert.deepEqual(attachedCopies([linked, source, linked], files), {
		scope: [linked, source],
		skipped: [],
	});
	for (const different of [
		{ id: 'different' },
		{ kind: 'pptx' },
		{ revision: 6 },
		{ parent: { id: 'other' } },
	]) {
		assert.deepEqual(attachedCopies([source], [{ ...source, ...different }]), {
			scope: [],
			skipped: [source.name],
		});
	}
	assert.deepEqual(attachedCopies([{ ...source, parent: { id: 'other' } }], files).scope, []);
	assert.deepEqual(attachedCopies([{ ...source, revision: undefined }], files).scope, []);
});
