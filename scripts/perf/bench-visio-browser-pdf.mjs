import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { readArchitectureFixture } from './bench-visio.mjs';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const PDF = new URL('src/core/dist/pdf/index.mjs', ROOT);
const FILE = 'platform-architecture';
const VIEWPORT = { width: 1600, height: 950 };
const FOREGROUND = [
	{ name: 'Logical architecture', number: '1 of 2', labels: ['Edge devices', 'Partner feeds'] },
	{ name: 'Deployment network', number: '2 of 2', labels: ['Application subnet', 'Address plan'] },
];
const BACKGROUND = ['NIMBUSWRIGHT', 'Aerie platform architecture', 'Fictitious sample content'];
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export async function inspectArchitecturePdf(reader, selection) {
	assert.ok(selection === 'all' || selection === 'range', 'Unknown Visio export scope');
	const expected = selection === 'all' ? FOREGROUND : [FOREGROUND[1]];
	assert.equal(reader.pageCount, expected.length, 'The PDF contains the wrong foreground pages');
	const pages = [];
	for (const [index, { name, number, labels }] of expected.entries()) {
		const { width, height, spans, paths, rules, images, links, notes } = await reader.page(index);
		assert.deepEqual([width, height], [1224, 792], 'Unexpected page dimensions: ' + name);
		assert.ok(paths.length && rules.length, 'No vector drawing on page: ' + name);
		assert.equal(images.length, 0, 'Unexpected picture fallback on page: ' + name);
		const visible = spans.filter(({ artifact, invisible }) => !artifact && !invisible);
		const text = new Set(visible.map(({ text: label }) => label.trim()));
		for (const label of [name, number, ...labels, ...BACKGROUND])
			assert.ok(text.has(label), 'Missing visible label on ' + name + ': ' + label);
		pages.push({
			name,
			width,
			height,
			textSpans: visible.length,
			vectorPaths: paths.length,
			vectorRules: rules.length,
			imageCount: images.length,
			sha256: sha256(JSON.stringify({ width, height, visible, paths, rules, links })),
			notes,
		});
	}
	return pages;
}

async function exportPdf(page, viewer, expected) {
	const report = viewer.locator('[data-pdf-report]');
	const create = viewer.locator('[data-backstage-action="export-pdf"]').first();
	await create.waitFor({ state: 'visible' });
	const start = performance.now();
	const [download] = await Promise.all([page.waitForEvent('download'), create.click()]);
	const path = await download.path();
	const wallMs = performance.now() - start;
	assert.equal(download.suggestedFilename(), FILE + '.pdf');
	await report.waitFor({ state: 'visible' });
	assert.deepEqual(
		(await report.innerText())
			.split('\n')
			.map((line) => line.trim())
			.filter(Boolean),
		[
			'PDF created: ' + expected.length + ' page(s)',
			...expected.map(({ name }) => name + ': drawn as vectors with selectable text.'),
		],
		'The Visio export report differs from the requested vector pages',
	);
	return { wallMs, bytes: readFileSync(path) };
}

async function exerciseVisio(browser, url, input) {
	const context = await browser.newContext({
		acceptDownloads: true,
		serviceWorkers: 'block',
		locale: 'en-US',
		viewport: VIEWPORT,
	});
	try {
		await context.route('**/*', (route) =>
			new URL(route.request().url()).origin === url ? route.continue() : route.abort(),
		);
		await context.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
			localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
		});
		const page = await context.newPage();
		page.setDefaultTimeout(90_000);
		const errors = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto(url + '/apps/visio/');
		await page.locator('#create-new svg').waitFor();
		const viewer = page.locator('visio-viewer');
		await page.locator('#file-input').setInputFiles({
			name: FILE + '.vsdx',
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: input,
		});
		await viewer.locator('svg.paper text').filter({ hasText: 'Edge devices' }).first().waitFor();

		await viewer.locator('office-ui-ribbon .file').click();
		await viewer.locator('[data-backstage-item="export"]').click();
		const scope = viewer.locator('[data-pdf-scope]');
		assert.equal(await scope.inputValue(), 'all');
		const firstAll = await exportPdf(page, viewer, FOREGROUND);
		const repeatAll = await exportPdf(page, viewer, FOREGROUND);
		await scope.selectOption('range');
		await viewer.locator('[data-pdf-from]').fill('2');
		await viewer.locator('[data-pdf-to]').fill('2');
		const secondPage = await exportPdf(page, viewer, [FOREGROUND[1]]);

		assert.deepEqual(errors, [], 'The Visio editor raised uncaught errors');
		assert.equal(await page.locator('#workspace-error-panel').isVisible(), false);
		return { firstAll, repeatAll, secondPage };
	} finally {
		await context.close();
	}
}

async function benchmark(browser, url, openPdf, input, runs) {
	const samples = [];
	const hashes = {};
	let firstPass;
	let verified;
	for (let run = 0; run <= runs; run++) {
		const result = await exerciseVisio(browser, url, input);
		const all = await inspectArchitecturePdf(await openPdf(result.firstAll.bytes), 'all');
		const repeat = await inspectArchitecturePdf(await openPdf(result.repeatAll.bytes), 'all');
		const range = await inspectArchitecturePdf(await openPdf(result.secondPage.bytes), 'range');
		assert.deepEqual(repeat, all, 'Repeated full export did not preserve the visible drawing');
		assert.deepEqual(range, all.slice(1), 'The range export did not reproduce page two');
		verified ??= { all, range };
		assert.deepEqual({ all, range }, verified, 'The visible output changed between samples');
		const row = {};
		for (const [phase, { wallMs, bytes }] of Object.entries(result)) {
			row[phase] = wallMs;
			(hashes[phase] ??= new Map()).set(sha256(bytes), bytes.byteLength);
		}
		if (run === 0) firstPass = row;
		else samples.push(row);
	}
	return {
		runs,
		verifiedDownloads: 3 * (runs + 1),
		output: verified,
		pdfFiles: Object.fromEntries(
			Object.entries(hashes).map(([phase, files]) => [
				phase,
				[...files].map(([sha256, bytes]) => ({ sha256, bytes })),
			]),
		),
		firstPassWallMs: Object.fromEntries(
			Object.entries(firstPass).map(([phase, wallMs]) => [phase, Number(wallMs.toFixed(2))]),
		),
		timingWallMs: Object.fromEntries(
			Object.keys(firstPass).map((phase) => [phase, summarize(samples.map((row) => row[phase]))]),
		),
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const { input, info: fixture } = readArchitectureFixture();
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const { openPdf } = await import(PDF.href);
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-visio-browser-pdf-'));
	try {
		await buildSuite(site, { logLevel: 'error' });
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const results = await benchmark(browser, server.url, openPdf, input, runs);
				console.log(
					JSON.stringify(
						{
							benchmark: 'visio-browser-architecture-pdf-v1',
							revision,
							metadata: {
								node: process.version,
								chromium: browser.version(),
								platform: process.platform,
								osRelease: release(),
								arch: process.arch,
								cpu: cpus()[0]?.model.trim(),
								logicalCpus: availableParallelism(),
								viewport: VIEWPORT,
								lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
								suiteEntrySha256: sha256(readFileSync(join(site, 'suite.js'))),
							},
							fixture,
							...results,
						},
						null,
						2,
					),
				);
			} finally {
				await browser.close();
			}
		} finally {
			server.close();
		}
	} finally {
		rmSync(site, { recursive: true, force: true });
	}
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
