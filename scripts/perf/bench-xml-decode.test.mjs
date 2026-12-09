import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { benchmarkXmlDecode, xmlDecodeCases } from './bench-xml-decode.mjs';

const script = fileURLToPath(new URL('./bench-xml-decode.mjs', import.meta.url));

test('independent platform decoders verify all six reproducible byte-order fixtures', () => {
	const cases = xmlDecodeCases(4);
	assert.deepEqual(cases, xmlDecodeCases(4));
	assert.equal(cases.length, 6);
	const utf8 = cases.find((entry) => entry.encoding === 'utf-8' && !entry.bom);
	assert.ok(utf8);
	for (const { encoding, bom, input, strict, resaved } of cases) {
		assert.equal(new TextDecoder(encoding, { fatal: true }).decode(input), strict);
		assert.equal(strict.match(/<w:p>/gu).length, 4);
		assert.match(strict, /Zürich · Αθήνα · 台北 · 𝄞 · UTF-16/u);
		assert.equal(
			resaved.toString('utf8'),
			encoding === 'utf-8' && bom ? '\uFEFF' + utf8.strict : utf8.strict,
		);
	}
});

test('invalid workload bounds fail before the production bundle is imported', () => {
	for (const [option, value] of [
		['--runs', '0'],
		['--runs', '1e1'],
		['--paragraphs', '16001'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, new RegExp(option + ' must be an integer', 'u'));
	}
});

test('measures real XML decode and normalization, rejecting incorrect saved text', async () => {
	const { outputFiles } = await build({
		entryPoints: [fileURLToPath(new URL('../../src/core/xml/decode.ts', import.meta.url))],
		bundle: true,
		platform: 'node',
		format: 'esm',
		write: false,
	});
	const xml = await import(
		'data:text/javascript;base64,' + Buffer.from(outputFiles[0].contents).toString('base64')
	);
	const options = { paragraphs: 8, runs: 2 };
	const result = await benchmarkXmlDecode(xml, options);
	assert.equal(result.cases.length, 6);
	assert.equal(result.warmRunsPerCase, 2);
	const utf8 = result.cases.find((row) => row.encoding === 'utf-8' && !row.bom);
	const be = result.cases.find((row) => row.encoding === 'utf-16be' && !row.bom);
	assert.ok(utf8 && be);
	assert.ok(be.input.bytes > utf8.input.bytes);
	assert.equal(be.resaved.sha256, utf8.resaved.sha256);
	assert.notEqual(be.strictRead.sha256OfUtf8Text, utf8.strictRead.sha256OfUtf8Text);
	assert.deepEqual(Object.keys(be.timing.warm), ['strictRead', 'normalizeForSave']);
	await assert.rejects(
		benchmarkXmlDecode(
			{
				...xml,
				decodeXmlPartText: (bytes) => xml.decodeXmlPartText(bytes).replace('台北', 'missing'),
			},
			options,
		),
		/UTF-8 resave changed/u,
	);
});
