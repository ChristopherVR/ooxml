/**
 * Run with node scripts/perf/bench-pptx-browser-animation.mjs [--runs 5].
 * Times opening the fixture and the first real ribbon preview in cold Chromium contexts.
 * Building the site, selecting the shape and saving/inspecting the result are not timed.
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
import JSZip from 'jszip';
import { summarize } from './benchmark-timing.mjs';
import { gzipBytes, serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const FIXTURE = 'e2e/pptx/fixtures/effect-sound-gallery.pptx';
const FIXTURE_SHA256 = '794e0b1da5fa30a0963c7a6201650987cd2d87e47d070ec6c04f0f39c8952f1e';
const FILE = 'Animation.pptx';
const SHAPE = 'ANIMATE ME TOO';
const VIEWPORT = { width: 1440, height: 900 };
const CAPTURE = '/src/core/pptx/core/services/animation-behavior-captures.json';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

/** Validate the specific fixture before comparing saved output across repeated runs. */
export function readFixtureTiming(xml, durationMs = 500) {
	const timingStart = xml.indexOf('<p:timing>');
	const timingEnd = xml.indexOf('</p:timing>', timingStart);
	assert.ok(timingStart >= 0 && timingEnd > timingStart, 'The saved slide lost its timing tree');
	const timing = xml.slice(timingStart, timingEnd + '</p:timing>'.length);
	assert.ok(xml.includes('<a:t>' + SHAPE + '</a:t>'), 'The saved slide lost the target shape');
	assert.ok(
		[...timing.matchAll(/<p:cTn [^>]*>/gu)].some(([tag]) =>
			[' presetClass="entr"', ' presetID="10"', ' dur="' + durationMs + '"'].every((part) =>
				tag.includes(part),
			),
		),
		'The saved slide lost the ' + durationMs + ' ms Fade entrance preset',
	);
	assert.ok(
		timing
			.split('<p:animEffect ')
			.slice(1)
			.some((effect) => {
				const tag = effect.slice(0, effect.indexOf('>'));
				const end = effect.indexOf('</p:animEffect>');
				return (
					tag.includes('transition="in"') &&
					tag.includes('filter="fade"') &&
					end >= 0 &&
					effect.slice(0, end).includes('<p:spTgt spid="2"')
				);
			}),
		'The saved animation no longer targets shape 2',
	);
	return sha256(timing);
}

export function firstObservedPhase(file, phases) {
	return Object.entries(phases).find(([, assets]) => assets.has(file))?.[0] ?? null;
}

async function readPptxTiming(bytes, durationMs) {
	const zip = await JSZip.loadAsync(bytes);
	const slide = zip.file('ppt/slides/slide1.xml');
	assert.ok(slide, 'The exported presentation lost its slide');
	return readFixtureTiming(await slide.async('string'), durationMs);
}

async function previewInSuite(browser, url, bytes) {
	const ctx = await browser.newContext({
		acceptDownloads: true,
		serviceWorkers: 'block',
		viewport: VIEWPORT,
		locale: 'en-US',
	});
	try {
		await ctx.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
			localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
		});
		const page = await ctx.newPage();
		page.setDefaultTimeout(90_000);
		const phases = { landing: new Set(), open: new Set(), setup: new Set(), preview: new Set() };
		let phase = 'landing';
		const origin = new URL(url).origin;
		const script = (request) => {
			const path = new URL(request.url());
			return path.origin === origin && /\.[cm]?js$/u.test(path.pathname)
				? decodeURIComponent(path.pathname.slice(1))
				: undefined;
		};
		page.on('request', (request) => {
			const file = script(request);
			if (file && phase) phases[phase].add(file);
		});
		const errors = [];
		page.on('pageerror', (error) => errors.push(error.message));
		page.on('response', (response) => {
			if (script(response.request()) && response.status() >= 400)
				errors.push('HTTP ' + response.status() + ' for ' + script(response.request()));
		});
		await page.goto(url + '/apps/powerpoint/');
		await page.locator('#create-new svg').waitFor();
		phase = 'open';
		const openStart = performance.now();
		await page.locator('#file-input').setInputFiles({
			name: FILE,
			mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
			buffer: bytes,
		});
		await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'Ready');
		const target = page.locator('[data-pptx-element="true"]').filter({ hasText: SHAPE }).first();
		await target.waitFor();
		const openWallMs = performance.now() - openStart;
		phase = 'setup';
		const toolbar = page.getByRole('toolbar', { name: 'Presentation toolbar' });
		await target.click();
		await toolbar.getByRole('tab', { name: 'Animations', exact: true }).click();
		const preview = toolbar.getByRole('button', { name: 'Preview', exact: true });
		await preview.waitFor();
		assert.ok(await preview.isEnabled(), 'Preview is disabled for the authored animation');
		await target.evaluate((element) => {
			const id = element.getAttribute('data-element-id');
			if (!id) throw new Error('The canvas shape must identify its animation target');
			const doc = element.ownerDocument;
			function record(event) {
				const target = event.target;
				if (
					target instanceof HTMLElement &&
					target.getAttribute('data-element-id') === id &&
					target.closest('[data-pptx-viewport]') &&
					event.animationName.startsWith('pptx-')
				) {
					doc.documentElement.dataset.benchmarkPreview = event.animationName;
					doc.removeEventListener('animationstart', record, true);
				}
			}
			doc.addEventListener('animationstart', record, true);
		});
		phase = 'preview';
		const previewStart = performance.now();
		await preview.click();
		await page.locator('html[data-benchmark-preview]').waitFor({ state: 'attached' });
		const previewWallMs = performance.now() - previewStart;
		phase = undefined;
		assert.ok(await toolbar.isVisible(), 'Preview left the editor');

		// Change the authored effect after the timed preview. An untouched imported copy cannot
		// satisfy the check on our downloaded output.
		const duration = toolbar.locator('[data-ribbon-control="animations.timing.duration"]');
		await duration.fill('0.75');
		await duration.press('Tab');
		await toolbar.getByRole('tab', { name: 'File', exact: true }).click();
		const backstage = page.getByRole('dialog', { name: 'File', exact: true });
		await backstage.getByRole('button', { name: 'Save', exact: true }).click();
		await backstage.waitFor({ state: 'hidden' });
		// The suite saves into its workspace; download its saved copy from Home.
		await page.locator('#tabs [data-home]').click();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('button', { name: 'Download ' + FILE, exact: true }).click(),
		]);
		assert.equal(download.suggestedFilename(), FILE);
		const timingSha256 = await readPptxTiming(readFileSync(await download.path()), 750);
		assert.deepEqual(errors, [], 'The editor reported an error');
		return { openWallMs, previewWallMs, phases, timingSha256 };
	} finally {
		await ctx.close();
	}
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const fixture = readFileSync(new URL(FIXTURE, ROOT));
	assert.equal(sha256(fixture), FIXTURE_SHA256, 'The benchmark fixture changed');
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-pptx-preview-'));
	const captureFiles = new Set();
	try {
		await buildSuite(site, {
			logLevel: 'error',
			onChunk(chunk) {
				if (
					Object.keys(chunk.modules).some((id) =>
						id.replaceAll('\\', '/').split('?')[0].endsWith(CAPTURE),
					)
				)
					captureFiles.add(chunk.fileName);
			},
		});
		const captureAssets = [...captureFiles].sort().map((file) => ({
			file,
			gzipBytes: gzipBytes(readFileSync(join(site, file))),
		}));
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const timings = [];
				const observed = [];
				let fingerprint;
				for (let run = 0; run <= runs; run++) {
					const { phases, timingSha256, ...timing } = await previewInSuite(
						browser,
						server.url,
						fixture,
					);
					fingerprint ??= timingSha256;
					assert.equal(timingSha256, fingerprint, 'Saved timing changed across runs');
					if (run) {
						timings.push(timing);
						observed.push(
							Object.fromEntries(
								captureAssets.map(({ file }) => [file, firstObservedPhase(file, phases)]),
							),
						);
					}
				}
				console.log(
					JSON.stringify(
						{
							benchmark: 'pptx-browser-animation-preview-v1',
							revision: execFileSync('git', ['rev-parse', 'HEAD'], {
								cwd: ROOT,
								encoding: 'utf8',
							}).trim(),
							metadata: {
								node: process.version,
								chromium: browser.version(),
								platform: process.platform,
								osRelease: release(),
								arch: process.arch,
								cpu: cpus()[0]?.model,
								logicalCpus: availableParallelism(),
								viewport: VIEWPORT,
								lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
								suiteEntrySha256: sha256(readFileSync(join(site, 'suite.js'))),
							},
							fixture: { path: FIXTURE, bytes: fixture.length, sha256: FIXTURE_SHA256 },
							runs,
							warmups: 1,
							output: { timingSha256: fingerprint },
							timing: {
								openWallMs: summarize(timings.map((item) => item.openWallMs)),
								previewWallMs: summarize(timings.map((item) => item.previewWallMs)),
							},
							captureAssets,
							firstObservedPhaseByRun: observed,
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
