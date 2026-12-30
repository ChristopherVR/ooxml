/**
 * What each first screen and each New command downloads, read from the browser's request list
 * against a served build (`bun run preview:suite`, or SUITE_URL):
 * - the start page loads a single sheet and the workspace adds one (no `@import` chain);
 * - the home and the product landing pages load neither the Teams core nor the package tooling;
 * - New in each app loads neither the automation bundle nor the SmartArt definitions, which
 *   wait for an assistant request or a SmartArt;
 * - a new Word document, Excel workbook or Visio drawing loads no chart engine, which waits for a
 *   document with a chart; a new Word document or workbook no SmartArt engine or SmartArt UI, which
 *   wait for a document with SmartArt or Insert > SmartArt; and a new drawing no legacy binary
 *   reader, which waits for a .vsd file;
 * - no new document loads the collaboration runtime (Yjs), which waits for a document to be
 *   shared;
 * - a new PowerPoint deck loads no symbol face data, which waits for text in a symbol font, and no
 *   chart engine, which waits for a deck with a chart or Insert > Chart.
 */
import { createRequire } from 'node:module';
import assert from 'node:assert/strict';
const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium } = require('@playwright/test');
const base = (process.env.SUITE_URL ?? 'http://127.0.0.1:8123').replace(/\/$/, '');

/** Chunks (by the module they are named after) a screen must not request. */
const TEAMS_CORE = /\/suite-assets\/teams-/;
const PACKAGE_TOOLING = /\/suite-assets\/(opc|jszip|yjs|xpath)-/;
const AUTOMATION = /\/suite-assets\/automation-/;
const SMARTART_DEFINITIONS = /\/suite-assets\/builtin-/;
/** Engines a blank document of a product must not download, found by text only they contain. */
const COLLABORATION = ['the collaboration runtime', 'Yjs was already imported'];
const ENGINES = {
	docx: [
		['the chart engine', 'data-chart-series'],
		['the SmartArt layout engine', 'DIAGRAM_LAYOUT_FAILED'],
		['the SmartArt loader', 'DIAGRAM_DRAWING_ABSENT'],
		['the SmartArt picker', 'office-ui-smartart-picker'],
		COLLABORATION,
	],
	// Excel's grid names `data-chart-series` itself; this text is the chart painter's own.
	xlsx: [
		['the chart engine', 'charts are not drawn'],
		['the SmartArt layout engine', 'DIAGRAM_LAYOUT_FAILED'],
		['the SmartArt loader', 'DIAGRAM_DRAWING_ABSENT'],
		['the SmartArt picker', 'office-ui-smartart-picker'],
		COLLABORATION,
	],
	pptx: [
		COLLABORATION,
		// The start of the bundled symbol face's woff2 data (`src/ui/src/fonts/assets`).
		['the symbol face data', 'data:font/woff2;base64,d09GMgABAAAAATQE'],
		// The class of the frame a chart the engine cannot draw gets (`dom/elements/chart.ts`).
		['the chart engine', 'pptxv-placeholder pptxv-chart-placeholder'],
	],
	vsdx: [
		['the chart engine', 'data-chart-series'],
		['the legacy binary readers', 'PowerPoint Document'],
		COLLABORATION,
	],
};

const browser = await chromium.launch();
const failures = [];
/** Loads `path` in a fresh context, runs `then`, and returns every URL the page requested. */
async function requests(path, then = async () => {}) {
	const context = await browser.newContext({ serviceWorkers: 'block' });
	if (path !== '/')
		await context.addInitScript(() => {
			globalThis.ooxmlSkipStart = true;
		});
	const page = await context.newPage();
	page.setDefaultTimeout(60000);
	const urls = [];
	const errors = [];
	page.on('request', (request) => urls.push(request.url()));
	page.on('pageerror', (error) => errors.push(error.message));
	try {
		await page.goto(base + path, { waitUntil: 'load' });
		await then(page);
		// Late lazy loads (an idle prefetch, a ribbon built after the first paint) still count.
		await page.waitForTimeout(1500);
		assert.deepEqual(errors, [], `${path}: page errors`);
		return urls;
	} finally {
		await context.close();
	}
}
/** Fails a screen that downloaded a script holding any of the `engines` marker texts. */
async function checkEngines(name, urls, engines) {
	const scripts = urls.filter((url) => /\.m?js$/.test(new URL(url).pathname));
	for (const url of scripts) {
		const text = await (await fetch(url)).text();
		for (const [label, marker] of engines)
			if (text.includes(marker)) failures.push(`${name} requested ${label}: ${url}`);
	}
}
function check(name, urls, rules) {
	for (const [label, pattern] of rules) {
		const found = urls.filter((url) => pattern.test(url));
		if (found.length) failures.push(`${name} requested ${label}: ${found.join(', ')}`);
	}
	console.log(`${name}: ${urls.length} requests`);
}

try {
	const chooser = await requests('/', (page) => page.locator('.start-center').waitFor());
	const sheets = chooser.filter((url) => new URL(url).pathname.endsWith('.css'));
	if (sheets.length !== 1)
		failures.push(`the start page requested ${sheets.length} stylesheets: ${sheets.join(', ')}`);
	check('the start page', chooser, [['the Teams core', TEAMS_CORE]]);

	const landing = [
		['the home', '/?suite#/'],
		['the Word landing page', '/apps/word/'],
		['the Excel landing page', '/apps/excel/'],
		['the PowerPoint landing page', '/apps/powerpoint/'],
		['the Visio landing page', '/apps/visio/'],
	];
	for (const [name, path] of landing) {
		const urls = await requests(path, (page) => page.locator('#create-new svg').waitFor());
		const css = urls.filter((url) => new URL(url).pathname.endsWith('.css'));
		if (
			css.length !== 2 ||
			!css.includes(sheets[0]) ||
			!css.some((url) => /\/panels-[\da-f]+\.css$/u.test(url))
		)
			failures.push(`${name} needs the shared sheet and workspace styles: ${css.join(', ')}`);
		check(name, urls, [
			['the Teams core', TEAMS_CORE],
			['the package tooling', PACKAGE_TOOLING],
			['the automation bundle', AUTOMATION],
		]);
	}

	const editors = {
		docx: 'docx-editor',
		xlsx: 'xlsx-editor',
		pptx: '.pptxv, [class*=pptx]',
		vsdx: 'visio-viewer',
	};
	for (const [kind, ready] of Object.entries(editors)) {
		const urls = await requests('/?suite#/', async (page) => {
			await page.locator(`#create-row button[data-create="${kind}"]`).click();
			await page.locator(ready).first().waitFor({ state: 'attached' });
			await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'Ready');
		});
		check(`New ${kind}`, urls, [
			['the automation bundle', AUTOMATION],
			['the SmartArt definitions', SMARTART_DEFINITIONS],
		]);
		await checkEngines(`New ${kind}`, urls, ENGINES[kind] ?? []);
	}
} finally {
	await browser.close();
}
assert.deepEqual(failures, [], failures.join('\n'));
console.log('Request checks passed');
