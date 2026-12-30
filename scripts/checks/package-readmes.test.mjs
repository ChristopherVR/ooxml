import assert from 'node:assert/strict';
import test from 'node:test';
import { checkPackageReadmes } from './package-readmes.mjs';

test('published READMEs match their product guides and fit the registry', () => {
	assert.deepEqual(checkPackageReadmes(), []);
});
