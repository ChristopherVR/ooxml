import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { benchmarkXml, verifyWordBody, wordBodyFixture } from './bench-xml.mjs';

const script = fileURLToPath(new URL('./bench-xml.mjs', import.meta.url));

test('builds deterministic namespaced Word notes and changes only the middle paragraph', () => {
	const { source, target, expectedOutput } = wordBodyFixture(3);
	assert.deepEqual(wordBodyFixture(3), wordBodyFixture(3));
	assert.equal(target, 1);
	assert.match(source, /<w:document xmlns:w=/u);
	assert.equal(source.match(/<w:p>/gu).length, 3);
	assert.match(expectedOutput, /Case 2: <\/w:t><\/w:r><w:r><w:t>Review complete &amp;/u);
	assert.equal(
		expectedOutput.replace(
			'Review complete &amp; filed &lt;today&gt; Zürich',
			'Outstanding &amp; scheduled \u2014 Zürich',
		),
		source,
	);
});

test('rejects invalid sizes and counts before resolving the built XML engine', () => {
	for (const [option, value] of [
		['--runs', '0'],
		['--runs', '1e1'],
		['--paragraphs', '16001'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, new RegExp(`${option} must be an integer`, 'u'));
	}
});

test('validates parse, save and reopen on a small Word body without a prior build', async () => {
	const entry = fileURLToPath(new URL('../../src/core/xml/index.ts', import.meta.url));
	const { outputFiles } = await build({
		entryPoints: [entry],
		bundle: true,
		platform: 'node',
		format: 'esm',
		write: false,
	});
	const xml = await import(
		`data:text/javascript;base64,${Buffer.from(outputFiles[0].contents).toString('base64')}`
	);
	const fixture = wordBodyFixture(5);
	const results = await benchmarkXml(xml, { paragraphs: 5, runs: 2 });
	assert.equal(results.fixture.paragraphs, 5);
	assert.notEqual(results.fixture.sha256, results.output.sha256);
	assert.equal(results.runs, 2);
	assert.equal(results.readOnlyImplementation, 'lite');
	assert.deepEqual(Object.keys(results.timing), [
		'readOnlyOpen',
		'editableOpen',
		'editAndSerialize',
		'reopen',
	]);

	const missing = xml.parseReadOnlyXml(fixture.expectedOutput.replace(/<w:p>.*?<\/w:p>/u, ''));
	assert.throws(() => verifyWordBody(xml, missing, 5, fixture), /Paragraph count changed/u);
	const original = xml.parseReadOnlyXml(fixture.source);
	assert.throws(() => verifyWordBody(xml, original, 5, fixture), /Note changed at case 3/u);
	await assert.rejects(
		benchmarkXml({ ...xml, buildXml: () => fixture.source }, { paragraphs: 5, runs: 1 }),
		/Serialization changed markup outside the edit/u,
	);
});
