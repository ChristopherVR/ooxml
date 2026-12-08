/**
 * Build core and UI, then run: node scripts/perf/bench-pptx-browser-pdf.mjs [--runs 5].
 * Needs Playwright Chromium. Fresh browser contexts bypass the start chooser and PWA cache.
 * Times sample navigation to a rendered slide and PDF confirmation to completed download.
 * Suite build, browser launch, ribbon navigation and PDF validation are not timed.
 */
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const PDF = new URL('src/core/dist/pdf/index.mjs', ROOT);
const FIXTURE = 'samples/pptx/product-launch-keynote.pptx';
const FIXTURE_SHA256 = '17d920f94d279f1b1b0922b3585b7e5c8a5b1c650c2be08c1ecc09f5bf51eefa';
const DECK = 'product-launch-keynote';
const SLIDES = 13;
const TITLES = ['Meet Aerie.', 'About half the error, at every lead time'];
const TIMEOUT_MS = 120_000;
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export async function inspectKeynotePdf(reader) {
	assert.equal(reader.pageCount, SLIDES, 'The PDF lost slides');
	const pages = [];
	for (let index = 0; index < reader.pageCount; index++) {
		const { spans, images, notes, width, height, rules, paths, links } = await reader.page(index);
		const text = spans
			.filter(({ artifact, invisible }) => !artifact && !invisible)
			.map((span) => span.text)
			.join(' ')
			.replace(/\s+/gu, ' ')
			.trim();
		assert.ok(text, 'No searchable slide text on page ' + (index + 1));
		assert.ok(width > height, 'Expected a landscape slide on page ' + (index + 1));
		pages.push({
			text,
			images: images.map(({ data, ...placement }) => ({
				...placement,
				sha256: data && sha256(data),
			})),
			notes,
			width,
			height,
			rules,
			paths,
			links,
		});
	}
	for (const title of TITLES)
		assert.ok(
			pages.some(({ text }) => text.includes(title)),
			'The PDF lost slide title: ' + title,
		);
	const imageCount = pages.reduce((count, { images }) => count + images.length, 0);
	assert.ok(
		pages.some(({ images }) => images.some(({ sha256 }) => sha256)),
		'The PDF lost its pictures',
	);
	return {
		pages: pages.length,
		imageCount,
		semanticSha256: sha256(JSON.stringify(pages)),
		readerNotes: [...new Set(pages.flatMap(({ notes }) => notes))],
	};
}

async function exportKeynote(browser, url) {
	const context = await browser.newContext({
		acceptDownloads: true,
		serviceWorkers: 'block',
		viewport: { width: 1600, height: 950 },
		locale: 'en-US',
	});
	try {
		await context.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
			localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
		});
		const page = await context.newPage();
		page.setDefaultTimeout(TIMEOUT_MS);
		const errors = [];
		page.on('pageerror', (failure) => errors.push(failure.message));
		const start = performance.now();
		await page.goto(url + '/apps/powerpoint/?sample=' + DECK);
		await page.locator('#tabs [data-open]').filter({ hasText: DECK }).first().waitFor();
		await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'Ready');
		await page.locator('[data-pptx-element="true"]').first().waitFor();
		const openWallMs = performance.now() - start;
		await page
			.getByRole('toolbar', { name: 'Presentation toolbar' })
			.getByRole('tab', { name: 'File', exact: true })
			.click();
		const backstage = page.getByRole('dialog', { name: 'File', exact: true });
		await backstage.getByRole('button', { name: 'Export', exact: true }).first().click();
		await backstage
			.getByRole('button', { name: /create pdf/iu })
			.first()
			.click();
		const confirm = page
			.locator('pptx-ui-pdf-export-dialog office-ui-dialog-footer')
			.locator('button[data-action="insert"]');
		await confirm.waitFor();
		const exportStart = performance.now();
		const [download] = await Promise.all([page.waitForEvent('download'), confirm.click()]);
		const completedPath = await download.path();
		const exportWallMs = performance.now() - exportStart;
		assert.deepEqual(errors, [], 'The editor raised uncaught errors');
		assert.match(download.suggestedFilename(), /\.pdf$/u);
		return { openWallMs, exportWallMs, bytes: readFileSync(completedPath) };
	} finally {
		await context.close();
	}
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 50)
		throw new RangeError('--runs must be an integer between 1 and 50');
	const input = readFileSync(new URL(FIXTURE, ROOT));
	assert.equal(sha256(input), FIXTURE_SHA256, 'The benchmark fixture changed');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const { openPdf } = await import(PDF.href);
	const site = mkdtempSync(join(tmpdir(), 'ooxml-pptx-pdf-'));
	try {
		const { buildSuite } = await import('../suite/build-suite.mjs');
		await buildSuite(site, { logLevel: 'error' });
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const samples = [];
				const byteSizes = new Set();
				const rawHashes = new Set();
				let fingerprint;
				for (let run = 0; run <= runs; run++) {
					const { bytes, ...timings } = await exportKeynote(browser, server.url);
					const result = await inspectKeynotePdf(await openPdf(bytes));
					if (fingerprint)
						assert.deepEqual(result, fingerprint, 'The downloaded PDF changed across samples');
					fingerprint = result;
					if (run > 0) {
						samples.push(timings);
						byteSizes.add(bytes.byteLength);
						rawHashes.add(sha256(bytes));
					}
				}
				console.log(
					JSON.stringify(
						{
							benchmark: 'pptx-browser-keynote-pdf-v1',
							revision,
							metadata: {
								node: process.version,
								chromium: browser.version(),
								platform: process.platform,
								osRelease: release(),
								arch: process.arch,
								cpu: cpus()[0]?.model,
								logicalCpus: availableParallelism(),
								lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
								suiteEntrySha256: sha256(readFileSync(join(site, 'suite.js'))),
							},
							fixture: { path: FIXTURE, bytes: input.byteLength, sha256: FIXTURE_SHA256 },
							runs,
							warmups: 1,
							output: { ...fingerprint, byteSizes: [...byteSizes], rawHashes: [...rawHashes] },
							timing: {
								openWallMs: summarize(samples.map(({ openWallMs }) => openWallMs)),
								exportWallMs: summarize(samples.map(({ exportWallMs }) => exportWallMs)),
							},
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
