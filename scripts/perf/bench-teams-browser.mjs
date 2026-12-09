import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism, cpus, release, tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { createTeamsSearchFixture, SEARCH_QUERIES } from './bench-teams-search.mjs';
import { summarize } from './benchmark-timing.mjs';
import { serveSuite } from './perf-budget-routes.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/teams/index.mjs', ROOT);
const WORKSPACE = 'office-suite';
const VIEWPORT = { width: 1440, height: 900 };
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const snippet = (message) => message.slice(0, 100);

export function verifyVisibleHits(actual, expected) {
	const labels = expected.map(([, channel, , author, message]) =>
		[author, 'in # ' + channel, snippet(message)].join(' '),
	);
	assert.deepEqual(actual, labels, 'Rendered Teams search results differed');
	return { hits: actual.length, sha256: sha256(JSON.stringify(actual)) };
}

async function visibleNextFrame(locator) {
	await locator.waitFor({ state: 'visible' });
	await locator.evaluate(
		() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
	);
}

async function elapsed(action, ready) {
	const start = performance.now();
	await action();
	await ready();
	return performance.now() - start;
}

async function exerciseTeams(browser, url, { data, initial, expected }) {
	const context = await browser.newContext({
		serviceWorkers: 'block',
		locale: 'en-US',
		viewport: VIEWPORT,
	});
	try {
		const bootstrap = url + '/benchmark-setup';
		await context.route('**/*', (route) => {
			const request = route.request().url();
			if (request === bootstrap)
				return route.fulfill({
					contentType: 'text/html',
					body: '<!doctype html><title>Benchmark setup</title>',
				});
			return new URL(request).origin === url ? route.continue() : route.abort();
		});
		await context.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
		});
		const page = await context.newPage();
		page.setDefaultTimeout(30_000);
		await page.goto(bootstrap);
		await page.evaluate(
			(entries) => {
				localStorage.setItem('suite-user-id', 'benchmark-reader');
				localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
				for (const [key, value] of entries) localStorage.setItem(key, value);
			},
			[...data],
		);

		const errors = [];
		page.on('pageerror', (error) => errors.push(error.message));
		const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
		const results = page.getByRole('list', { name: 'Search results', exact: true });
		const buttons = results.getByRole('button');
		const heading = (channel) => page.getByRole('heading', { name: '# ' + channel, exact: true });
		const timings = {
			restore: await elapsed(
				() => page.goto(url + '/apps/teams/', { waitUntil: 'commit' }),
				() =>
					visibleNextFrame(
						initial.message
							? page.getByText(initial.message, { exact: true })
							: heading(initial.channelName),
					),
			),
		};
		await heading(initial.channelName).waitFor({ state: 'visible' });

		async function query(name) {
			const wanted = expected[name][0];
			const ready = wanted
				? buttons.first().getByText(snippet(wanted[4]), { exact: true })
				: results.getByText('No results', { exact: true });
			timings[name] = await elapsed(
				() => search.fill(SEARCH_QUERIES[name]),
				() => visibleNextFrame(ready),
			);
			return verifyVisibleHits(
				await buttons.evaluateAll((items) =>
					items.map((item) => item.innerText.replace(/\s+/gu, ' ').trim()),
				),
				expected[name],
			);
		}

		const broad = await query('broad');
		const narrow = await query('narrow');
		const author = await query('author');
		const miss = await query('miss');
		timings.clear = await elapsed(
			() => search.fill(''),
			() => results.waitFor({ state: 'detached' }),
		);
		assert.equal(await search.inputValue(), '');

		// Prepare the same broad result list outside the navigation timing. Choose a
		// different channel, so the browser has to render that channel and the thread.
		const target = expected.broad.find(([, channel]) => channel !== initial.channelName);
		assert.ok(target, 'The fixture has no result in a different channel');
		const [, channel, , sender, message] = target;
		await search.fill(SEARCH_QUERIES.broad);
		const hit = buttons.filter({ has: page.getByText(snippet(message), { exact: true }) });
		await hit.waitFor({ state: 'visible' });
		const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
		const match = thread.locator('[data-highlight="true"]').filter({ hasText: message });
		timings.openResult = await elapsed(
			() => hit.click(),
			() => visibleNextFrame(match),
		);
		await heading(channel).waitFor({ state: 'visible' });
		assert.equal(await match.evaluate((item) => item.matches(':focus')), true);
		assert.deepEqual(errors, [], 'The Teams editor raised uncaught errors');
		return {
			timings,
			output: { broad, narrow, author, miss, cleared: true, opened: { channel, sender, message } },
		};
	} finally {
		await context.close();
	}
}

async function benchmark(browser, url, fixture, runs) {
	const { timings: first, output } = await exerciseTeams(browser, url, fixture);
	const timings = [];
	for (let run = 0; run < runs; run++) {
		const sample = await exerciseTeams(browser, url, fixture);
		assert.deepEqual(sample.output, output, 'The visible output changed between samples');
		timings.push(sample.timings);
	}
	return {
		runs,
		verifiedContexts: runs + 1,
		fixture: fixture.info,
		output,
		firstWallMs: Object.fromEntries(
			Object.entries(first).map(([key, time]) => [key, Number(time.toFixed(2))]),
		),
		timingWallMs: Object.fromEntries(
			Object.keys(first).map((key) => [key, summarize(timings.map((sample) => sample[key]))]),
		),
	};
}

function count(value, maximum, option) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(option + ' must be an integer between 1 and ' + maximum);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			rows: { type: 'string', default: '600' },
			runs: { type: 'string', default: '5' },
		},
	});
	const rows = count(values.rows, 950, '--rows');
	const runs = count(values.runs, 30, '--runs');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { chromium } = createRequire(new URL('e2e/a11y/package.json', ROOT))('@playwright/test');
	const fixture = await createTeamsSearchFixture(await import(ENTRY.href), rows, WORKSPACE);
	const { buildSuite } = await import('../suite/build-suite.mjs');
	const site = mkdtempSync(join(tmpdir(), 'ooxml-teams-browser-'));
	try {
		await buildSuite(site, { logLevel: 'error' });
		const server = await serveSuite(site);
		try {
			const browser = await chromium.launch();
			try {
				const results = await benchmark(browser, server.url, fixture, runs);
				console.log(
					JSON.stringify(
						{
							benchmark: 'teams-browser-workspace-search-v1',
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
