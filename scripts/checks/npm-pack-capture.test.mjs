import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { npmPackCapture } from './npm-pack-capture.mjs';

test('allows a complete npm JSON manifest larger than Node’s default buffer', () => {
	const createManifest =
		'console.log(JSON.stringify(Array.from({length: 12000}, (_, index) => ({path: "dist/" + index + ".d.ts", size: 1, description: "file metadata for a package smoke test"}))));';
	const args = ['-e', createManifest];
	const defaultCapture = spawnSync(process.execPath, args, { encoding: 'utf8' });
	assert.equal(defaultCapture.error?.code, 'ENOBUFS');

	const completed = spawnSync(process.execPath, args, {
		encoding: 'utf8',
		...npmPackCapture(['pack', '--json']),
	});
	assert.ifError(completed.error);
	assert.equal(completed.status, 0);
	const manifest = JSON.parse(completed.stdout);
	assert.equal(manifest.length, 12000);
	assert.equal(manifest.at(-1).path, 'dist/11999.d.ts');
	assert.deepEqual(npmPackCapture(['install', '--json']), {});
	assert.deepEqual(npmPackCapture(['pack', '--ignore-scripts']), {});
});
