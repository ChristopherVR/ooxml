import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { inspectArchitecturePdf } from './bench-visio-browser-pdf.mjs';

const script = fileURLToPath(new URL('./bench-visio-browser-pdf.mjs', import.meta.url));

function architecturePdf() {
	const background = ['NIMBUSWRIGHT', 'Aerie platform architecture', 'Fictitious sample content'];
	const page = (...labels) => ({
		width: 1224,
		height: 792,
		spans: [...background, ...labels].map((text) => ({ text })),
		paths: [{ points: [3, 4] }],
		rules: [{ length: 5 }],
		images: [],
		links: [],
		notes: [],
	});
	const pages = [
		page('Logical architecture', '1 of 2', 'Edge devices', 'Partner feeds'),
		page('Deployment network', '2 of 2', 'Application subnet', 'Address plan'),
	];
	const reader = (subset) => ({
		pageCount: subset.length,
		page: async (index) => subset[index],
	});
	return { pages, reader };
}

test('invalid run counts fail before building the suite or launching Chromium', () => {
	for (const value of ['0', '31', '1e1']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/u);
	}
});

test('fingerprints the actual vector work and compares a range to its full-export page', async () => {
	const { pages, reader } = architecturePdf();
	const all = await inspectArchitecturePdf(reader(pages), 'all');
	assert.equal(all.length, 2);
	assert.deepEqual(await inspectArchitecturePdf(reader(pages.slice(1)), 'range'), all.slice(1));
	assert.equal(all[1].vectorPaths, 1);
	assert.equal(all[1].vectorRules, 1);
	assert.equal(all[1].textSpans, 7);
	pages[1].paths[0].points[1] += 4;
	const changed = await inspectArchitecturePdf(reader(pages), 'all');
	assert.notEqual(changed[1].sha256, all[1].sha256);
});

test('rejects blank or raster pages, an omitted background, and the wrong page or order', async () => {
	const { pages, reader } = architecturePdf();
	await assert.rejects(
		inspectArchitecturePdf(reader(pages.slice(1)), 'all'),
		/wrong foreground pages/u,
	);
	await assert.rejects(
		inspectArchitecturePdf(reader(pages.slice(0, 1)), 'range'),
		/Deployment network/u,
	);
	await assert.rejects(
		inspectArchitecturePdf(reader([...pages].reverse()), 'all'),
		/Logical architecture/u,
	);
	pages[1].images = [{ data: Uint8Array.of(1, 2) }];
	await assert.rejects(inspectArchitecturePdf(reader(pages), 'all'), /picture fallback/u);
	pages[1].images = [];
	pages[1].spans[0].invisible = true;
	await assert.rejects(inspectArchitecturePdf(reader(pages), 'all'), /NIMBUSWRIGHT/u);
	pages[1].paths = [];
	await assert.rejects(inspectArchitecturePdf(reader(pages), 'all'), /No vector drawing/u);
});
