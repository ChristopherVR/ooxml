import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { assertWorkbook, createOrderReviewFixture } from './bench-xlsx.mjs';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const XLSX = new URL('src/core/dist/xlsx/index.mjs', ROOT);
const TIMEOUT_MS = 90000;
const FILE = 'Order review.xlsx';
const VIEWPORT = { width: 1440, height: 900 };
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

async function elapsed(action, ready) {
	const started = performance.now();
	await action();
	await ready();
	return performance.now() - started;
}

async function visibleNextFrame(locator) {
	await locator.waitFor({ state: 'visible' });
	// Give an already-visible grid change a repaint opportunity, not a compositor fence.
	await locator.evaluate(
		() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
	);
}

async function exerciseExcel(browser, url, bytes) {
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
		await page.goto(url + '/apps/excel/');
		await page.locator('#create-new svg').waitFor();
		const editor = page.locator('xlsx-editor');
		const grid = editor.locator('[part="grid"]');
		const tabs = editor.locator('[part="sheet-tabs"]');
		// Target the painted cell text, not the parallel accessibility grid.
		const cell = (text) => grid.getByText(text, { exact: true }).and(grid.locator('.xg-tx'));
		const open = await elapsed(
			() =>
				page.locator('#file-input').setInputFiles({
					name: FILE,
					mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
					buffer: Buffer.from(bytes),
				}),
			() => visibleNextFrame(cell('Customer 1 & Co.')),
		);
		await tabs.getByRole('tab', { name: 'Orders', exact: true, selected: true }).waitFor();
		const switchToReview = await elapsed(
			() => tabs.getByRole('tab', { name: 'Review', exact: true }).click(),
			() => visibleNextFrame(cell('Pending review')),
		);
		await tabs.getByRole('tab', { name: 'Review', exact: true, selected: true }).waitFor();

		const nameBox = editor.locator('[part="name-box"]');
		await nameBox.click();
		await page.keyboard.press('ControlOrMeta+A');
		await page.keyboard.type('B1');
		await page.keyboard.press('Enter');
		assert.equal(await nameBox.inputValue(), 'B1', 'The review note must be the selected cell');
		await grid.focus();
		await page.keyboard.type('Reviewed');
		const commitReview = await elapsed(
			() => page.keyboard.press('Enter'),
			() => visibleNextFrame(cell('Reviewed')),
		);

		await editor
			.locator('[part="ribbon"]')
			.getByRole('button', { name: 'File', exact: true })
			.click();
		const backstage = editor.locator('[part="backstage"]');
		await backstage.getByRole('button', { name: 'Export', exact: true }).click();
		const save = backstage.getByRole('button', { name: 'Save a copy as XLSX', exact: true });
		await save.waitFor({ state: 'visible' });
		const start = performance.now();
		const [download] = await Promise.all([page.waitForEvent('download'), save.click()]);
		const path = await download.path();
		const exportCopy = performance.now() - start;
		assert.equal(download.suggestedFilename(), FILE);
		assert.deepEqual(errors, [], 'The Excel editor raised uncaught errors');
		return {
			timings: { open, switchToReview, commitReview, exportCopy },
			output: readFileSync(path),
		};
	} finally {
		await context.close();
	}
}

function count(value, maximum, option) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(`${option} must be an integer between 1 and ${maximum}`);
	return parsed;
}

async function benchmark(browser, url, engine, { rows, runs }) {
	const { bytes, cells, columns } = await createOrderReviewFixture(engine, rows);
	const timings = [];
	const outputBytes = new Set();
	const outputHashes = new Set();
	for (let run = 0; run <= runs; run++) {
		const { output, timings: sample } = await exerciseExcel(browser, url, bytes);
		assertWorkbook(await engine.loadXlsx(output), rows, 1);
		if (run === 0) continue;
		timings.push(sample);
		outputBytes.add(output.byteLength);
		outputHashes.add(sha256(output));
	}
	return {
		runs,
		warmups: 1,
		fixture: { rows, columns, cells, bytes: bytes.byteLength, sha256: sha256(bytes) },
		output: {
			verifiedCells: cells,
			reviewCell: 'Review!B1',
			reviewValue: 'Reviewed',
			byteSizes: [...outputBytes],
			rawHashes: [...outputHashes],
		},
		timingWallMs: Object.fromEntries(
			Object.keys(timings[0]).map((key) => [key, summarize(timings.map((sample) => sample[key]))]),
		),
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			rows: { type: 'string', default: '5000' },
			runs: { type: 'string', default: '5' },
		},
	});
	const rows = count(values.rows, 8000, '--rows');
	const runs = count(values.runs, 30, '--runs');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const engine = await import(XLSX.href);
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-xlsx-browser-'));
	try {
		await buildSuite(site, { logLevel: 'error' });
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const results = await benchmark(browser, server.url, engine, { rows, runs });
				console.log(
					JSON.stringify(
						{
							benchmark: 'xlsx-browser-order-review-v1',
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
