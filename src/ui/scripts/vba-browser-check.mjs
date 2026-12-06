#!/usr/bin/env bun
/**
 * Drives the VBA elements (`ooxml-ui/vba`) in a real Chromium: keyboard paths, focus trapping and
 * return in the dialogs, accessible names, axe in light, dark and forced colours, and typing in a
 * 5,000-line module (the latency and highlight numbers are printed). Bundles
 * `src/vba/__fixtures__/demo.ts` with Bun and serves it; the elements are not reachable from the
 * suite until the products mount them, when the a11y gates (e2e/a11y) take these checks over.
 *
 *   bun scripts/vba-browser-check.mjs [--port 8291] [--shots <dir>]
 */
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, rmSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const UI = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const ROOT = resolve(UI, '../..');
const arg = (name, fallback) => {
	const at = process.argv.indexOf(name);
	return at > 0 ? process.argv[at + 1] : fallback;
};
const PORT = Number(arg('--port', process.env.VBA_UI_PORT ?? 8291));
const SHOTS = arg('--shots', join(tmpdir(), 'vba-browser-check'));
const require = createRequire(join(ROOT, 'e2e/a11y/package.json'));
const { chromium } = require('@playwright/test');
const AXE = readFileSync(require.resolve('axe-core/axe.min.js'), 'utf8');

const sources = {
	name: 'vba-demo-sources',
	setup(build) {
		build.onResolve({ filter: /\.css\?raw$/ }, (args) => ({
			path: resolve(dirname(args.importer), args.path.replace(/\?raw$/, '')),
			namespace: 'raw-css',
		}));
		build.onLoad({ filter: /.*/, namespace: 'raw-css' }, async (args) => ({
			contents: `export default ${JSON.stringify(await readFile(args.path, 'utf8'))};`,
			loader: 'js',
		}));
		build.onResolve({ filter: /^ooxml-core\// }, (args) => ({
			path: join(ROOT, 'src/core', args.path.slice('ooxml-core/'.length), 'index.ts'),
		}));
	},
};

const out = join(tmpdir(), `vba-demo-${process.pid}`);
rmSync(out, { recursive: true, force: true });
const built = await Bun.build({
	entrypoints: [join(UI, 'src/vba/__fixtures__/demo.ts')],
	outdir: out,
	target: 'browser',
	naming: 'demo.js',
	plugins: [sources],
});
if (!built.success) throw new AggregateError(built.logs, 'The VBA demo did not build');
const html = readFileSync(join(UI, 'src/vba/__fixtures__/demo.html'), 'utf8');
const script = readFileSync(join(out, 'demo.js'), 'utf8');
const server = Bun.serve({
	port: PORT,
	hostname: '127.0.0.1',
	fetch(request) {
		const path = new URL(request.url).pathname;
		if (path === '/demo.js')
			return new Response(script, { headers: { 'content-type': 'text/javascript' } });
		return new Response(html, { headers: { 'content-type': 'text/html' } });
	},
});
mkdirSync(SHOTS, { recursive: true });

const results = [];
const metrics = {};
const browser = await chromium.launch({ headless: true });
const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
const errors = [];
page.on('pageerror', (error) => errors.push(String(error)));

/** Name of the deep focused element: its aria-label, its text, or its tag. */
const focused = () =>
	page.evaluate(() => {
		let node = document.activeElement;
		while (node?.shadowRoot?.activeElement) node = node.shadowRoot.activeElement;
		if (!node || node === document.body) return 'body';
		const label =
			node.getAttribute('aria-label') || node.id || node.textContent?.trim().slice(0, 40);
		return `${node.localName}:${label}`;
	});
const inside = (selector) =>
	page.evaluate((selector) => {
		const host = document.querySelector(selector);
		let node = document.activeElement;
		while (node) {
			if (node === host) return true;
			if (node.shadowRoot?.activeElement) {
				node = node.shadowRoot.activeElement;
				if (host?.contains(node) || host?.shadowRoot?.contains(node)) return true;
				continue;
			}
			return host?.contains(node) ?? false;
		}
		return false;
	}, selector);
const status = () => page.locator('#log').textContent();

/** The page's accessibility tree as YAML (the elements' hosts may be `display: contents`). */
const snap = () => page.locator('body').ariaSnapshot();

async function check(name, run) {
	// Start clean: a failed check must not leave a modal open over the next one (removing a
	// message dialog answers it).
	await page.evaluate(() => {
		globalThis.vbaDemo.macros.open = false;
		globalThis.vbaDemo.editor.modal = false;
		for (const box of document.querySelectorAll('office-ui-vba-msgbox, office-ui-vba-inputbox'))
			box.remove();
	});
	try {
		await run();
		results.push({ name, ok: true });
	} catch (error) {
		results.push({ name, ok: false, error: String(error?.message ?? error).slice(0, 600) });
	}
}

async function axe(label) {
	await page.evaluate(AXE);
	const violations = await page.evaluate(async () => {
		const result = await globalThis.axe.run(document, {
			runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'wcag22aa'] },
			resultTypes: ['violations'],
		});
		return result.violations
			.filter((v) => v.impact === 'critical' || v.impact === 'serious')
			.map(
				(v) =>
					`${v.id}: ${v.nodes
						.slice(0, 3)
						.map((n) => n.target.flat().join(' >> '))
						.join(' | ')}`,
			);
	});
	assert.deepEqual(violations, [], `${label}: axe violations`);
}

await page.goto(`http://127.0.0.1:${PORT}/`);
await page.waitForFunction(() => globalThis.vbaDemo);

await check('Macros dialog: focus, Tab trap, names, Escape returns focus', async () => {
	await page.locator('#open-macros').focus();
	await page.keyboard.press('Enter');
	await page.waitForTimeout(50);
	assert.match(await focused(), /^input:name/);
	const snapshot = await page
		.locator('office-ui-vba-macros-dialog office-ui-dialog')
		.first()
		.ariaSnapshot();
	for (const name of [
		'dialog "Macro"',
		'combobox "Macro name:"',
		'listbox "Macros"',
		'option "Hello"',
		'button "Run"',
		'button "Step Into"',
		'combobox "Macros in:"',
	])
		assert.ok(snapshot.includes(name), `missing ${name} in\n${snapshot}`);
	for (let i = 0; i < 14; i++) {
		await page.keyboard.press('Tab');
		assert.ok(
			await inside('office-ui-vba-macros-dialog'),
			`Tab ${i + 1} left the dialog: ${await focused()}`,
		);
	}
	await page.locator('office-ui-vba-macros-dialog #name').focus();
	await page.keyboard.press('Control+A');
	await page.keyboard.type('Re');
	await page.keyboard.press('ArrowDown');
	assert.equal(await page.locator('office-ui-vba-macros-dialog #name').inputValue(), 'Report');
	await page.keyboard.press('Escape');
	assert.match(await focused(), /^button:open-macros/);
	await page.keyboard.press('Enter');
	await page.waitForTimeout(50);
	await page.keyboard.press('Enter');
	assert.equal(await status(), 'run:Hello');
});

await check('Macros dialog: Options sub-dialog keeps and returns focus', async () => {
	await page.locator('#open-macros').click();
	await page.locator('office-ui-vba-macros-dialog [data-command="options"]').click();
	await page.waitForTimeout(50);
	assert.match(await focused(), /^input:shortcut/);
	await page.keyboard.press('Escape');
	await page.waitForTimeout(50);
	assert.match(await focused(), /^button:Options/);
	await page.keyboard.press('Escape');
});

await check('MsgBox: default button, Tab trap, Escape answers Cancel', async () => {
	await page.locator('#open-msgbox').click();
	await page.waitForTimeout(50);
	assert.equal(await focused(), 'button:No');
	const snapshot = await page.locator('office-ui-vba-msgbox dialog').ariaSnapshot();
	assert.ok(snapshot.includes('alertdialog "Book1"'), snapshot);
	assert.ok(snapshot.includes('img "Question"'), snapshot);
	const seen = new Set();
	for (let i = 0; i < 6; i++) {
		await page.keyboard.press('Tab');
		seen.add(await focused());
	}
	assert.deepEqual([...seen].sort(), ['button:Cancel', 'button:No', 'button:Yes']);
	await page.keyboard.press('Escape');
	await page.waitForTimeout(50);
	assert.equal(await status(), 'msgbox:2');
	assert.match(await focused(), /^button:open-msgbox/);
});

await check('InputBox: types, Enter returns text', async () => {
	await page.locator('#open-inputbox').click();
	await page.waitForTimeout(50);
	assert.match(await focused(), /^input:/);
	await page.keyboard.type('Bob');
	await page.keyboard.press('Enter');
	await page.waitForTimeout(50);
	assert.equal(await status(), 'inputbox:Bob');
});

await check('Trust bar: Enable Content, Details by keyboard, Escape closes details', async () => {
	const bar = page.locator('office-ui-vba-trust-bar');
	const snapshot = await snap();
	for (const name of ['button "Enable Content"', 'button "Details"', 'button "Close"'])
		assert.ok(snapshot.includes(name), snapshot);
	await bar.locator('button.details').focus();
	await page.keyboard.press('Enter');
	assert.equal(await bar.locator('button.details').getAttribute('aria-expanded'), 'true');
	assert.ok((await bar.locator('#details').textContent()).includes('Workbook_Open'));
	await page.keyboard.press('Escape');
	assert.equal(await bar.locator('button.details').getAttribute('aria-expanded'), 'false');
	assert.match(await focused(), /^button:Details/);
	await bar.locator('office-ui-message-bar button.action').click();
	assert.equal(await status(), 'enable');
});

await check('Editor: tree keys, F6 regions, F5 runs, names', async () => {
	const editor = page.locator('office-ui-vba-editor');
	const snapshot = await snap();
	for (const name of [
		'region "Visual Basic Editor - VBAProject"',
		'tree "Project Explorer"',
		'toolbar "Standard"',
		'textbox "Module1 (Code)"',
		'tab "Immediate"',
	])
		assert.ok(snapshot.includes(name), `missing ${name} in\n${snapshot.slice(0, 2000)}`);
	await page.evaluate(() => globalThis.vbaDemo.editor.codePane.focusCode());
	await page.keyboard.press('F6');
	assert.match(await focused(), /^button:tab-immediate/);
	await page.keyboard.press('F6');
	assert.match(await focused(), /^button:/);
	await page.keyboard.press('F6');
	assert.match(await focused(), /^div:.?Module1/);
	await page.keyboard.press('ArrowUp');
	assert.match(await focused(), /^div:.?Modules/);
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('Enter');
	assert.match(await focused(), /^textarea:Module1 \(Code\)/);
	await page.evaluate(() => globalThis.vbaDemo.editor.codePane.reveal(5));
	await page.keyboard.press('F5');
	assert.equal(await status(), 'run:Hello');
	assert.ok((await editor.locator('.immediate-log').textContent()).includes('Ran Hello'));
	await page.keyboard.press('Escape');
	await page.keyboard.press('Tab');
	assert.doesNotMatch(await focused(), /^textarea/);
});

await check(
	'Editor as a modal dialog: Tab stays inside, Escape closes, focus returns',
	async () => {
		await page.locator('#open-modal').click();
		await page.waitForTimeout(50);
		assert.equal(await page.locator('office-ui-vba-editor .window').getAttribute('role'), 'dialog');
		await page.locator('office-ui-vba-editor .title .close').focus();
		for (let i = 0; i < 30; i++) {
			await page.keyboard.press('Shift+Tab');
			if ((await focused()).startsWith('textarea')) break;
			assert.ok(
				await inside('office-ui-vba-editor'),
				`Shift+Tab ${i + 1} left the editor: ${await focused()}`,
			);
		}
		await page.locator('office-ui-vba-editor .title .close').focus();
		await page.keyboard.press('Escape');
		assert.equal(await status(), 'editor-close');
		assert.match(await focused(), /^button:open-modal/);
	},
);

for (const mode of ['light', 'dark']) {
	await check(`axe and look, ${mode}`, async () => {
		await page.evaluate((mode) => globalThis.vbaDemo.theme(mode), mode);
		await page.locator('#open-macros').click();
		await page.waitForTimeout(100);
		await page.screenshot({ path: join(SHOTS, `macros-${mode}.png`) });
		await axe(`macros ${mode}`);
		await page.keyboard.press('Escape');
		await page.evaluate(() => {
			globalThis.vbaDemo.trust.detailsOpen = true;
			globalThis.vbaDemo.editor.appendImmediate('Hello from Debug.Print');
		});
		await page.screenshot({ path: join(SHOTS, `editor-${mode}.png`) });
		await axe(`editor ${mode}`);
		await page.evaluate(() => (globalThis.vbaDemo.trust.detailsOpen = false));
		const answer = page.evaluate(() =>
			globalThis.vbaDemo.showVbaMsgBox({
				prompt: 'Overwrite the file?',
				title: 'Book1',
				buttons: 4 + 48,
			}),
		);
		await page.waitForTimeout(100);
		await page.screenshot({ path: join(SHOTS, `msgbox-${mode}.png`) });
		await axe(`msgbox ${mode}`);
		await page.keyboard.press('Enter');
		assert.equal(await answer, 6);
	});
}

await check('forced colours: axe and look', async () => {
	await page.evaluate(() => globalThis.vbaDemo.theme('light'));
	await page.emulateMedia({ forcedColors: 'active' });
	await page.locator('#open-macros').click();
	await page.waitForTimeout(100);
	await page.screenshot({ path: join(SHOTS, 'macros-forced.png') });
	await axe('macros forced colours');
	await page.keyboard.press('Escape');
	await page.screenshot({ path: join(SHOTS, 'editor-forced.png') });
	const overlay = await page.evaluate(() => {
		const pane = globalThis.vbaDemo.editor.codePane;
		return getComputedStyle(pane.shadowRoot.querySelector('.overlay')).display;
	});
	assert.equal(overlay, 'none');
	await page.emulateMedia({ forcedColors: 'none' });
});

await check('5,000-line module: typing latency and highlight cost', async () => {
	const load = await page.evaluate(() => {
		const began = performance.now();
		globalThis.vbaDemo.loadBigModule(5000);
		return performance.now() - began;
	});
	metrics.loadMs = Math.round(load * 10) / 10;
	metrics.fullHighlight = await page.evaluate(() => globalThis.vbaDemo.timeFullHighlight(5000));
	metrics.windowHighlightAvgMs = await page.evaluate(() =>
		globalThis.vbaDemo.timeWindowHighlight(100, 500),
	);
	await page.evaluate(() => globalThis.vbaDemo.editor.codePane.reveal(4000, 5));
	assert.equal(
		await page.evaluate(
			() => globalThis.vbaDemo.editor.codePane.shadowRoot.querySelectorAll('.line').length < 200,
		),
		true,
	);
	// Latency: keydown to the next frame after the redraw, for each of 60 keystrokes.
	await page.evaluate(() => {
		const area = globalThis.vbaDemo.editor.codePane.shadowRoot.querySelector('textarea');
		globalThis.vbaLatency = [];
		globalThis.vbaWork = [];
		area.addEventListener('keydown', () => {
			const began = performance.now();
			requestAnimationFrame(() =>
				setTimeout(() => globalThis.vbaLatency.push(performance.now() - began), 0),
			);
		});
		area.addEventListener('input', () =>
			queueMicrotask(() => globalThis.vbaWork.push(globalThis.vbaDemo.editor.codePane.metrics)),
		);
	});
	await page.keyboard.type("' typing in a long module ", { delay: 30 });
	await page.keyboard.type('Dim x As Long: x = 42 + 1', { delay: 30 });
	await page.waitForTimeout(200);
	const sample = await page.evaluate(() => ({
		latency: globalThis.vbaLatency,
		work: globalThis.vbaWork,
	}));
	const sorted = (list) => [...list].sort((a, b) => a - b);
	const pct = (list, p) =>
		Math.round(sorted(list)[Math.min(list.length - 1, Math.floor(list.length * p))] * 10) / 10;
	const latency = sample.latency;
	const input = sample.work.map((w) => w.inputMs);
	const highlight = sample.work.map((w) => w.highlightMs);
	metrics.keystrokes = latency.length;
	metrics.latencyMs = { median: pct(latency, 0.5), p95: pct(latency, 0.95), max: pct(latency, 1) };
	metrics.inputWorkMs = { median: pct(input, 0.5), p95: pct(input, 0.95), max: pct(input, 1) };
	metrics.windowHighlightMs = {
		median: pct(highlight, 0.5),
		max: pct(highlight, 1),
		lines: sample.work.at(-1)?.highlightLines,
	};
	assert.ok(metrics.latencyMs.p95 < 50, `p95 keystroke latency ${metrics.latencyMs.p95} ms`);
	const value = await page.evaluate(() => globalThis.vbaDemo.editor.codePane.value);
	assert.equal(value.split('\r\n').length, 5000);
	assert.ok(value.includes("' typing in a long module Dim x As Long: x = 42 + 1"));
	await page.keyboard.press('Control+z');
	await page.screenshot({ path: join(SHOTS, 'editor-5000.png') });
});

await browser.close();
server.stop(true);
rmSync(out, { recursive: true, force: true });
assert.deepEqual(errors, [], 'page errors');

for (const result of results)
	console.log(
		`${result.ok ? 'ok  ' : 'FAIL'} ${result.name}${result.ok ? '' : `\n     ${result.error}`}`,
	);
console.log(JSON.stringify({ metrics, screenshots: SHOTS }, null, '\t'));
if (results.some((result) => !result.ok)) process.exit(1);
