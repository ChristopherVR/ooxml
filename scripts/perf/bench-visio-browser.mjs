import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { assertDrawing, readArchitectureFixture, verifySavedParts } from './bench-visio.mjs';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const VISIO = new URL('src/core/dist/visio/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const NAME = 'platform-architecture.vsdx';
const ORIGINAL = 'Application subnet';
const EDITED = 'Reviewed subnet';
const VIEWPORT = { width: 1440, height: 900 };
const TIMEOUT_MS = 90000;
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function changedArchiveParts(before, after) {
	assert.ok(before && after, 'Both inputs must be readable VSDX archives');
	assert.deepEqual(after.order, before.order, 'ZIP parts or their order changed');
	return before.order.filter((name) => {
		const a = before.entries.get(name);
		const b = after.entries.get(name);
		assert.ok(a && b, 'Missing VSDX part: ' + name);
		return (
			a.crc !== b.crc ||
			a.uncompressedSize !== b.uncompressedSize ||
			a.method !== b.method ||
			Buffer.compare(a.compressedData, b.compressedData) !== 0
		);
	});
}

async function checkDownload(bytes, original, originalArchive, engine) {
	const reopened = await engine.parseVsdx(bytes);
	assertDrawing(reopened, EDITED);
	assert.deepEqual(reopened.pages[0], original.pages[0], 'The first foreground page changed');
	assert.deepEqual(reopened.pages[2], original.pages[2], 'The background page changed');
	const archive = engine.indexZipArchive(bytes);
	const changed = changedArchiveParts(originalArchive, archive);
	return {
		pages: reopened.pages.length,
		shapes: reopened.pages.reduce((count, page) => count + page.shapes.length, 0),
		connectors: reopened.pages.reduce((count, page) => count + page.connectors.length, 0),
		editedLabel: EDITED,
		changedParts: changed,
		...verifySavedParts(originalArchive, archive, changed),
	};
}

async function elapsed(action, ready) {
	const start = performance.now();
	await action();
	await ready();
	return performance.now() - start;
}

async function framesAfterVisible(locator) {
	await locator.waitFor({ state: 'visible' });
	await locator.evaluate(
		() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
	);
}

async function exerciseVisio(browser, url, input) {
	const context = await browser.newContext({
		acceptDownloads: true,
		serviceWorkers: 'block',
		locale: 'en-US',
		viewport: VIEWPORT,
	});
	try {
		await context.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
			localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
		});
		const page = await context.newPage();
		page.setDefaultTimeout(TIMEOUT_MS);
		const errors = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto(url + '/apps/visio/');
		await page.locator('#create-new svg').waitFor();
		const viewer = page.locator('visio-viewer');
		const paper = viewer.locator('svg.paper');
		const tabs = viewer.locator('.page-tabs');
		const open = await elapsed(
			() =>
				page.locator('#file-input').setInputFiles({
					name: NAME,
					mimeType: 'application/vnd.ms-visio.drawing',
					buffer: input,
				}),
			() => framesAfterVisible(paper.locator('text').filter({ hasText: 'Edge devices' }).first()),
		);
		await tabs.getByRole('tab', { name: 'Logical architecture', selected: true }).waitFor();
		const shape = paper.locator('[data-page-id="1"][data-shape-id="3"]');
		const label = (text) => shape.locator('text').filter({ hasText: text }).first();
		const switchPage = await elapsed(
			() => tabs.getByRole('tab', { name: 'Deployment network', exact: true }).click(),
			() => framesAfterVisible(label(ORIGINAL)),
		);
		await tabs.getByRole('tab', { name: 'Deployment network', selected: true }).waitFor();

		await label(ORIGINAL).dblclick();
		const edit = viewer.locator('#edit-text');
		await edit.fill(EDITED);
		const commitText = await elapsed(
			() => edit.press('Escape'),
			() => framesAfterVisible(label(EDITED)),
		);
		await edit.waitFor({ state: 'detached' });

		await page.locator('#actions-more').click();
		const copy = page
			.locator('#actions-menu')
			.getByRole('menuitem', { name: 'Download', exact: true });
		await copy.waitFor({ state: 'visible' });
		const start = performance.now();
		const [download] = await Promise.all([page.waitForEvent('download'), copy.click()]);
		const path = await download.path();
		const downloadCopy = performance.now() - start;
		assert.equal(download.suggestedFilename(), NAME);
		assert.deepEqual(errors, [], 'The Visio editor raised uncaught errors');
		assert.equal(await page.getByRole('region', { name: 'Office errors' }).isVisible(), false);
		return { timings: { open, switchPage, commitText, downloadCopy }, bytes: readFileSync(path) };
	} finally {
		await context.close();
	}
}

async function benchmark(browser, url, engine, input, runs) {
	const original = await engine.parseVsdx(input);
	const originalArchive = engine.indexZipArchive(input);
	assertDrawing(original, ORIGINAL);
	const timings = [];
	const byteSizes = new Set();
	const rawHashes = new Set();
	let fingerprint;
	for (let run = 0; run <= runs; run++) {
		const { bytes, timings: sample } = await exerciseVisio(browser, url, input);
		const checked = await checkDownload(bytes, original, originalArchive, engine);
		fingerprint ??= checked;
		assert.deepEqual(checked, fingerprint, 'The downloaded VSDX changed across samples');
		if (run === 0) continue;
		timings.push(sample);
		byteSizes.add(bytes.byteLength);
		rawHashes.add(sha256(bytes));
	}
	return {
		runs,
		warmups: 1,
		output: {
			...fingerprint,
			verifiedDownloads: runs,
			byteSizes: [...byteSizes],
			rawHashes: [...rawHashes],
		},
		timingWallMs: Object.fromEntries(
			Object.keys(timings[0]).map((key) => [key, summarize(timings.map((sample) => sample[key]))]),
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
	const { parseVsdx } = await import(VISIO.href);
	const { indexZipArchive } = await import(OPC.href);
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-visio-browser-'));
	try {
		await buildSuite(site, { logLevel: 'error' });
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const results = await benchmark(
					browser,
					server.url,
					{ parseVsdx, indexZipArchive },
					input,
					runs,
				);
				console.log(
					JSON.stringify(
						{
							benchmark: 'visio-browser-architecture-review-v1',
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
