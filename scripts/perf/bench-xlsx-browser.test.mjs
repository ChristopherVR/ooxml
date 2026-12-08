import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const script = fileURLToPath(new URL('./bench-xlsx-browser.mjs', import.meta.url));

test('rejects invalid counts before trying to build or launch the suite', () => {
	for (const [option, value] of [
		['--rows', '0'],
		['--rows', '8001'],
		['--runs', '31'],
		['--runs', '1e1'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, new RegExp(`${option} must be an integer`, 'u'));
	}
});
