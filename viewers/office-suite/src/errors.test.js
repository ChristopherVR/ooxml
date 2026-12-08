import { test } from 'node:test';
import assert from 'node:assert/strict';
import { suiteErrorMessage } from './errors.js';

test('keeps action messages and converts unavailable app chunks to recovery advice', () => {
	assert.equal(suiteErrorMessage(new Error('The export failed.')), 'The export failed.');
	assert.equal(
		suiteErrorMessage(
			new TypeError('Failed to fetch dynamically imported module: https://example.test/module.js'),
		),
		'Could not load part of the app. Check your connection, then reload the app.',
	);
});

test('does not expose raw rejection values, markup, stack text or credentials', () => {
	const fallback = 'Try again.';
	for (const error of [
		'private data',
		new Error('First line\n    at file'),
		new Error('Cannot access <w:t>contents</w:t>'),
		new Error('Authorization: Bearer secret-value'),
		new Error('Could not save C:\\Users\\name\\file.docx'),
	])
		assert.equal(suiteErrorMessage(error, fallback), fallback);
	assert.equal(
		suiteErrorMessage(new Error('Could not open https://example.test/private?q=value')),
		'Could not open [address]',
	);
});
