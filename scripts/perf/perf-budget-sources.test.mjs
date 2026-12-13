import assert from 'node:assert/strict';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { measurementReport } from './perf-budgets.mjs';
import { chunkSourceSizes, requestedChunkSources } from './perf-budget-routes.mjs';

test('a chunk reports stable local sources, combining query variants without naming private paths', () => {
	const root = resolve('checkout');
	const info = (renderedLength) => ({ renderedLength });
	const module = (name) => join(root, 'src', name);
	assert.deepEqual(
		chunkSourceSizes(root, {
			modules: {
				[module('z.js')]: info(20),
				[module('a.js')]: info(15),
				[module('a.js') + '?raw']: info(5),
				[module('trimmed.js')]: info(0),
				[module('unknown.js')]: info(undefined),
				[resolve('outside', 'private.js')]: info(10),
				'\0virtual:arbitrary-data': info(5),
				'relative/non-module.js': info(5),
			},
		}),
		{
			sources: [
				{ source: 'src/a.js', renderedLength: 20 },
				{ source: 'src/z.js', renderedLength: 20 },
			],
			otherRenderedLength: 20,
		},
	);
});

test('per-chunk attribution is bounded and retains the remaining length', () => {
	const root = resolve('checkout');
	const modules = Object.fromEntries(
		Array.from({ length: 15 }, (_, i) => [join(root, 'src', i + '.js'), { renderedLength: i + 1 }]),
	);
	const report = chunkSourceSizes(root, { modules });
	assert.equal(report.sources.length, 12);
	assert.deepEqual(report.sources[0], { source: 'src/14.js', renderedLength: 15 });
	assert.equal(report.otherRenderedLength, 6);
});

test('source data contains only the bundled assets actually requested, once each', () => {
	const chunk = { sources: [], otherRenderedLength: 90 };
	assert.deepEqual(
		requestedChunkSources(
			{ first: ['boot.js', 'site.js'], second: ['shared.js', 'boot.js'] },
			new Map([
				['shared.js', chunk],
				['boot.js', chunk],
				['unused.js', chunk],
			]),
		),
		{ 'boot.js': chunk, 'shared.js': chunk },
	);
});

test('source reports do not change the default, sizes or legacy filename output', async () => {
	const sizes = { 'suite/route/home': 10 };
	const assets = [{ file: 'boot.js', gzipBytes: 10 }];
	const run = (flags, capture) =>
		measurementReport(flags, ({ onRoute, onChunk }) => {
			assert.equal(typeof onChunk === 'function', capture);
			onChunk?.({ fileName: 'boot.js', modules: { '\0virtual': { renderedLength: 42 } } });
			onChunk?.({ fileName: 'unused.js', modules: {} });
			onRoute('home', ['boot.js'], () => assets);
			return sizes;
		});
	const sources = { 'boot.js': { sources: [], otherRenderedLength: 42 } };
	assert.deepEqual(await run([], false), sizes);
	assert.deepEqual(await run(['--asset-sources'], true), { sizes, sources });
	assert.deepEqual(await run(['--files', '--asset-sizes', '--asset-sources'], true), {
		sizes,
		files: { home: ['boot.js'] },
		assets: { home: assets },
		sources,
	});
});
