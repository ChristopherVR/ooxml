import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { inspectReportPdf, readTechnicalReportFixture, REPORT_TITLE } from './bench-docx-pdf.mjs';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const PDF = new URL('src/core/dist/pdf/index.mjs', ROOT);
const VIEWPORT = { width: 1440, height: 900 };
const TIMEOUT_MS = 90000;
const NAME = 'technical-report';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export async function verifyReportDownload(reader) {
	const summary = await inspectReportPdf(reader);
	const pages = [];
	for (let index = 0; index < reader.pageCount; index++) {
		const { spans, width, height, links, images } = await reader.page(index);
		pages.push({
			width,
			height,
			text: spans
				.filter(({ artifact, invisible }) => !artifact && !invisible)
				.map(({ text }) => text),
			links: links.map(({ uri }) => uri),
			images: images.map(({ data }) => (data ? sha256(data) : null)),
		});
	}
	return { ...summary, semanticSha256: sha256(JSON.stringify(pages)) };
}

async function framesAfterVisible(locator) {
	await locator.waitFor({ state: 'visible' });
	// A browser rendering opportunity, not a compositor presentation fence.
	await locator.evaluate(
		() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
	);
}

async function exportPdf(page, editor) {
	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Export' }).click();
	const create = editor.locator('[data-backstage-page="export"]').getByRole('button', {
		name: 'Create PDF',
		exact: true,
	});
	const options = editor.locator('.dve-pdf-options-dialog');
	await create.waitFor({ state: 'visible' });
	const optionsStart = performance.now();
	await create.click();
	await framesAfterVisible(options);
	const optionsMs = performance.now() - optionsStart;

	const confirm = options.getByRole('button', { name: 'Export', exact: true });
	assert.ok(await options.getByRole('radio', { name: 'All', exact: true }).isChecked());
	assert.ok(
		await options
			.getByRole('checkbox', { name: 'Document structure tags for accessibility' })
			.isChecked(),
	);
	const downloadStart = performance.now();
	const [download] = await Promise.all([page.waitForEvent('download'), confirm.click()]);
	const path = await download.path();
	const downloadMs = performance.now() - downloadStart;
	assert.equal(download.suggestedFilename(), NAME + '.pdf');
	await options.waitFor({ state: 'hidden' });
	return { optionsMs, downloadMs, bytes: readFileSync(path) };
}

async function exerciseWord(browser, url, input) {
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
		await page.goto(url + '/apps/word/');
		await page.locator('#create-new svg').waitFor();
		const editor = page.locator('docx-editor');
		const openStart = performance.now();
		await page.locator('#file-input').setInputFiles({
			name: NAME + '.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: input,
		});
		await framesAfterVisible(
			editor.locator('[contenteditable="true"]').getByText(REPORT_TITLE, { exact: true }).first(),
		);
		const openMs = performance.now() - openStart;
		const first = await exportPdf(page, editor);
		const repeat = await exportPdf(page, editor);
		assert.deepEqual(errors, [], 'The Word editor raised uncaught errors');
		assert.equal(await page.getByRole('region', { name: 'Office errors' }).isVisible(), false);
		return { openMs, first, repeat };
	} finally {
		await context.close();
	}
}

async function benchmark(browser, url, openPdf, input, runs) {
	const samples = [];
	const byteSizes = new Set();
	const rawHashes = new Set();
	let fingerprint;
	for (let run = 0; run <= runs; run++) {
		const { openMs, first, repeat } = await exerciseWord(browser, url, input);
		for (const { bytes } of [first, repeat]) {
			const checked = await verifyReportDownload(await openPdf(bytes));
			fingerprint ??= checked;
			assert.deepEqual(checked, fingerprint, 'PDF content changed across cold or warm exports');
			if (run > 0) {
				byteSizes.add(bytes.byteLength);
				rawHashes.add(sha256(bytes));
			}
		}
		if (run > 0)
			samples.push({
				open: openMs,
				firstOptions: first.optionsMs,
				firstExport: first.downloadMs,
				repeatOptions: repeat.optionsMs,
				repeatExport: repeat.downloadMs,
			});
	}
	return {
		runs,
		warmups: 1,
		output: {
			...fingerprint,
			verifiedDownloads: runs * 2,
			byteSizes: [...byteSizes],
			rawHashes: [...rawHashes],
		},
		timingWallMs: Object.fromEntries(
			Object.keys(samples[0]).map((key) => [key, summarize(samples.map((sample) => sample[key]))]),
		),
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const { input, info: fixture } = readTechnicalReportFixture();
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const { openPdf } = await import(PDF.href);
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-word-browser-pdf-'));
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
							benchmark: 'docx-browser-report-pdf-v1',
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
