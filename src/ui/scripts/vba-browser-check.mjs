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
import { mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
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
const SHOTS = arg('--shots', '') || mkdtempSync(join(tmpdir(), 'vba-shots-'));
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

const out = mkdtempSync(join(tmpdir(), 'vba-demo-'));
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
	// Typing selects (and scrolls to) the first match, as Office does; Down then takes it.
	assert.equal(
		await page
			.locator('office-ui-vba-macros-dialog [role="option"][aria-selected="true"]')
			.textContent(),
		'Report',
	);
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

await check('InputBox: types, OK before Cancel, Enter returns text', async () => {
	await page.locator('#open-inputbox').click();
	await page.waitForTimeout(50);
	assert.match(await focused(), /^input:/);
	await page.keyboard.press('Tab');
	assert.equal(await focused(), 'button:OK');
	await page.keyboard.press('Tab');
	assert.equal(await focused(), 'button:Cancel');
	await page.keyboard.press('Shift+Tab');
	await page.keyboard.press('Shift+Tab');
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

/** Keydown-to-next-frame latency of typing `text` into the code pane, in ms (sorted). */
async function typingLatency(text) {
	await page.evaluate(() => {
		const area = globalThis.vbaDemo.editor.codePane.shadowRoot.querySelector('textarea');
		const pane = globalThis.vbaDemo.editor.codePane;
		globalThis.vbaLatency = [];
		globalThis.vbaHandler = [];
		// The pane's own work for an input: from the textarea's input event (a capture listener runs
		// before the pane's) to the pane's change event.
		if (!pane.vbaTimed) {
			pane.vbaTimed = true;
			area.addEventListener('input', () => (globalThis.vbaBegan = performance.now()), {
				capture: true,
			});
			pane.addEventListener('office-vba-code-change', () =>
				globalThis.vbaHandler.push(performance.now() - globalThis.vbaBegan),
			);
		}
		area.onkeydown = () => {
			const began = performance.now();
			requestAnimationFrame(() =>
				setTimeout(() => globalThis.vbaLatency.push(performance.now() - began), 0),
			);
		};
	});
	await page.keyboard.type(text, { delay: 40 });
	await page.waitForTimeout(150);
	const list = await page.evaluate(() => globalThis.vbaLatency);
	const handler = await page.evaluate(() => globalThis.vbaHandler);
	const work =
		Math.round([...handler].sort((a, b) => a - b)[Math.floor(handler.length / 2)] * 10) / 10;
	const sorted = [...list].sort((a, b) => a - b);
	const at = (p) =>
		Math.round(sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * p))] * 10) / 10;
	return {
		keystrokes: list.length,
		median: at(0.5),
		p95: at(0.95),
		max: at(1),
		paneWorkMedian: work,
	};
}

await check(
	"Editor: a module opened by keyboard starts at the top; F5 is the confirmation's",
	async () => {
		await page.evaluate(() => {
			const editor = globalThis.vbaDemo.editor;
			const source = Array.from({ length: 5000 }, (_, i) => `Debug.Print ${i}`).join('\r\n');
			const big = { id: 'Big', name: 'Big', kind: 'standard', source, procedures: [] };
			editor.project = { ...editor.project, modules: [...editor.project.modules, big] };
			editor.openModule('Module1');
		});
		const tree = page.locator('office-ui-vba-editor office-ui-vba-project-tree');
		await tree.locator('[data-row="module-Module1"]').click();
		await page.keyboard.press('ArrowDown');
		await page.keyboard.press('Enter');
		const opened = await page.evaluate(() => {
			const pane = globalThis.vbaDemo.editor.codePane;
			return {
				module: pane.dataset.module,
				caret: pane.caret,
				top: pane.shadowRoot.querySelector('textarea').scrollTop,
			};
		});
		assert.deepEqual(opened, { module: 'Big', caret: { line: 1, column: 1 }, top: 0 });
		await page.locator('office-ui-vba-editor [data-tool="remove"]').click();
		await page.waitForTimeout(50);
		await page.evaluate(() => (document.querySelector('#log').textContent = ''));
		await page.keyboard.press('F5');
		await page.keyboard.press('F6');
		assert.equal(await status(), '');
		assert.match(await focused(), /^button:/);
		await page.keyboard.press('Escape');
		await page.waitForTimeout(50);
		await page.evaluate(() => {
			const editor = globalThis.vbaDemo.editor;
			editor.project = {
				...editor.project,
				modules: editor.project.modules.filter((m) => m.id !== 'Big'),
			};
			editor.openModule('Module1');
		});
	},
);

await check(
	'Editor: tree click selects, double click opens; Object and Procedure boxes',
	async () => {
		const editor = page.locator('office-ui-vba-editor');
		const tree = editor.locator('office-ui-vba-project-tree');
		const group = tree.locator('[data-row="group-document"]');
		await group.click();
		assert.equal(await group.getAttribute('aria-expanded'), 'true');
		await tree.locator('[data-row="module-ThisWorkbook"]').click();
		assert.equal(
			await editor.locator('#properties-title').textContent(),
			'Properties - ThisWorkbook',
		);
		assert.equal(
			await page.evaluate(() => globalThis.vbaDemo.editor.codePane.dataset.module),
			'Module1',
		);
		await tree.locator('[data-row="module-ThisWorkbook"]').dblclick();
		const pane = editor.locator('office-ui-vba-code-pane[data-module="ThisWorkbook"]');
		const objects = await pane.locator('select.object option').allTextContents();
		assert.deepEqual(objects, ['(General)', 'Workbook']);
		await pane.locator('select.object').selectOption('Workbook');
		assert.deepEqual(await pane.locator('select.procedure option').allTextContents(), [
			'Open (Sub)',
			'BeforeClose (Sub)',
		]);
		assert.ok((await snap()).includes('combobox "Object"'));
		await page.evaluate(() => globalThis.vbaDemo.editor.openModule('Module1'));
	},
);

await check(
	'Editor: Immediate statements, splitters, hiding the bottom panel, 200% zoom',
	async () => {
		const editor = page.locator('office-ui-vba-editor');
		const input = editor.locator('.immediate-input input');
		await input.focus();
		await page.keyboard.type('?1 + 1');
		await page.keyboard.press('Enter');
		assert.equal(await status(), 'immediate:?1 + 1');
		const log = await editor.locator('.immediate-log').textContent();
		assert.ok(log.includes('?1 + 1') && log.includes('(the demo has no evaluator)'), log);
		await page.keyboard.press('ArrowUp');
		assert.equal(await input.inputValue(), '?1 + 1');
		await input.fill('');
		const side = editor.locator('.splitter.vertical');
		const width = async () => (await editor.locator('.side').boundingBox()).width;
		const before = await width();
		await side.focus();
		await page.keyboard.press('ArrowRight');
		await page.keyboard.press('ArrowRight');
		assert.equal(await side.getAttribute('aria-valuenow'), '288');
		assert.ok((await width()) > before + 20);
		const bottom = editor.locator('.splitter.horizontal');
		const box = await bottom.boundingBox();
		const was = Number(await bottom.getAttribute('aria-valuenow'));
		await page.mouse.move(box.x + 40, box.y + box.height / 2);
		await page.mouse.down();
		await page.mouse.move(box.x + 40, box.y - 60, { steps: 5 });
		await page.mouse.up();
		const now = Number(await bottom.getAttribute('aria-valuenow'));
		assert.ok(now >= was + 50, `bottom panel ${was} -> ${now}`);
		const code = async () =>
			(await editor.locator('office-ui-vba-code-pane:not([hidden]) textarea').boundingBox()).height;
		const tall = await code();
		await editor.locator('button.collapse').click();
		assert.equal(await editor.locator('button.collapse').getAttribute('aria-expanded'), 'false');
		assert.ok((await code()) > tall + 40);
		await editor.locator('#tab-immediate').click();
		assert.equal(await editor.locator('button.collapse').getAttribute('aria-expanded'), 'true');
		await side.focus();
		await page.keyboard.press('Home');
		// 200% zoom: half the CSS pixels. The code must keep a usable share of the window.
		await page.setViewportSize({ width: 640, height: 450 });
		await page.waitForTimeout(100);
		const zoomed = await editor
			.locator('office-ui-vba-code-pane:not([hidden]) textarea')
			.boundingBox();
		await page.screenshot({ path: join(SHOTS, 'editor-zoom-200.png') });
		await page.setViewportSize({ width: 1280, height: 900 });
		assert.ok(zoomed.height >= 100 && zoomed.width >= 240, JSON.stringify(zoomed));
		metrics.zoom200CodeArea = {
			width: Math.round(zoomed.width),
			height: Math.round(zoomed.height),
		};
	},
);

await check('Find bar: the labels keep their distance from the fields', async () => {
	await page.evaluate(() => globalThis.vbaDemo.editor.codePane.openFind(true));
	const gaps = await page.evaluate(() => {
		const root = globalThis.vbaDemo.editor.codePane.shadowRoot;
		return [...root.querySelectorAll('.find label:not(.check)')].map((label) => {
			const text = label.querySelector('span').getBoundingClientRect();
			const field = label.querySelector('input').getBoundingClientRect();
			return field.left - text.right;
		});
	});
	await page.screenshot({ path: join(SHOTS, 'find-bar.png') });
	await page.keyboard.press('Escape');
	assert.ok(gaps.length === 2 && gaps.every((gap) => gap >= 6), JSON.stringify(gaps));
});

await check('Trust bar on a phone: the actions get a row of their own', async () => {
	await page.setViewportSize({ width: 375, height: 700 });
	await page.waitForTimeout(100);
	const rows = await page.evaluate(() => {
		const bar = document.querySelector('office-ui-vba-trust-bar').shadowRoot;
		const message = bar.querySelector('office-ui-message-bar').shadowRoot;
		const text = message.querySelector('.text').getBoundingClientRect();
		const action = message.querySelector('button.action').getBoundingClientRect();
		const close = message.querySelector('button.close').getBoundingClientRect();
		return {
			textBottom: text.bottom,
			actionTop: action.top,
			closeTop: close.top,
			textTop: text.top,
		};
	});
	await page.screenshot({ path: join(SHOTS, 'trust-phone.png') });
	await page.setViewportSize({ width: 1280, height: 900 });
	assert.ok(rows.actionTop >= rows.textBottom - 1, JSON.stringify(rows));
	assert.ok(rows.closeTop < rows.textBottom, JSON.stringify(rows));
});

await check('Long lines and big modules: a keystroke stays cheap', async () => {
	await page.evaluate(() => {
		const line = 'x = 1 + '.repeat(250_000);
		globalThis.vbaDemo.loadModule(`Sub Long()\r\n${line}\r\nEnd Sub`);
		globalThis.vbaDemo.editor.codePane.reveal(2, 1);
	});
	metrics.longLine2MB = await typingLatency('abcdefghij');
	await page.evaluate(() => {
		const row = "    total = total + i ' a line of about fifty characters";
		globalThis.vbaDemo.loadModule(Array.from({ length: 60_000 }, () => row).join('\r\n'));
		globalThis.vbaDemo.editor.codePane.reveal(30_000, 5);
	});
	metrics.module3MB = await typingLatency('abcdefghij');
	metrics.module3MB.bytes = await page.evaluate(
		() => globalThis.vbaDemo.editor.codePane.value.length,
	);
	assert.ok(metrics.longLine2MB.p95 < 100, JSON.stringify(metrics.longLine2MB));
	assert.ok(metrics.module3MB.p95 < 100, JSON.stringify(metrics.module3MB));
	await page.evaluate(() => globalThis.vbaDemo.loadBigModule(17));
});

/**
 * Scroll the demo's code pane (or the standalone one) right by `scroll` pixels with `line` as its
 * line 2, and compare what the overlay draws in the middle of the viewport with where the same
 * text sits in the full line laid out in the pane's font (what the transparent textarea holds).
 */
async function longLineColumns(line, scroll, standalone = false) {
	return page.evaluate(
		async ({ line, scroll, standalone }) => {
			const frame = () => new Promise((done) => requestAnimationFrame(() => done()));
			const pane = standalone ? globalThis.vbaStandalone : globalThis.vbaDemo.editor.codePane;
			if (standalone) pane.value = `Sub A()\n${line}\nEnd Sub`;
			else globalThis.vbaDemo.loadModule(`Sub A()\r\n${line}\r\nEnd Sub`);
			await frame();
			const area = pane.shadowRoot.querySelector('textarea');
			area.scrollLeft = scroll;
			area.dispatchEvent(new Event('scroll'));
			await frame();
			await frame();
			const drawn = [...pane.shadowRoot.querySelectorAll('.layer .line')].find(
				(row) => row.style.top === '19px',
			);
			const style = getComputedStyle(area);
			const mirror = document.createElement('div');
			mirror.style.cssText =
				'position: fixed; left: 0; top: 0; white-space: pre; visibility: hidden';
			for (const name of ['fontFamily', 'fontSize', 'fontWeight', 'letterSpacing', 'tabSize'])
				mirror.style[name] = style[name];
			mirror.textContent = line;
			document.body.append(mirror);
			/** The character of `element` under viewport x: its left edge and the text from it. */
			const at = (element, x) => {
				const range = document.createRange();
				const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
				for (let node = walker.nextNode(); node; node = walker.nextNode())
					for (let index = 0; index < node.data.length; index++) {
						range.setStart(node, index);
						range.setEnd(node, index + 1);
						const box = range.getBoundingClientRect();
						if (box.left <= x && x < box.right)
							return { left: box.left, text: node.data.slice(index, index + 8) };
					}
				return null;
			};
			const box = area.getBoundingClientRect();
			const x = box.left + box.width / 2;
			// Where column 0 of the textarea's text is on screen.
			const origin =
				box.left + area.clientLeft + Number.parseFloat(style.paddingLeft) - area.scrollLeft;
			const want = at(mirror, x - origin);
			const got = drawn ? at(drawn, x) : null;
			mirror.remove();
			return {
				scrollLeft: area.scrollLeft,
				want: want && { left: Math.round((want.left + origin) * 10) / 10, text: want.text },
				got: got && { left: Math.round(got.left * 10) / 10, text: got.text },
			};
		},
		{ line, scroll, standalone },
	);
}

function assertColumns(result) {
	assert.ok(result.got, `the overlay draws nothing mid-viewport: ${JSON.stringify(result)}`);
	assert.equal(result.got.text, result.want.text, JSON.stringify(result));
	assert.ok(Math.abs(result.got.left - result.want.left) < 1.5, JSON.stringify(result));
}

await check('Long lines with tabs and wide characters: the overlay matches the text', async () => {
	// Distinct text everywhere, so a shifted overlay cannot match by accident.
	const counted = (piece, length = 1500) =>
		Array.from({ length }, (_, index) => piece(index)).join('');
	const lines = {
		ascii: counted((index) => `${index.toString(36)}.`),
		tabs: counted((index) => `\t${index.toString(36)}`),
		wide: counted((index) => String.fromCharCode(0x4e00 + (index % 400)), 2400),
		mixed: counted((index) => (index % 7 ? `${index.toString(36)}.` : `é${index}`)),
	};
	metrics.longLineColumns = {};
	for (const [kind, line] of Object.entries(lines)) {
		const result = await longLineColumns(line, kind === 'wide' ? 15_000 : 34_000);
		metrics.longLineColumns[kind] = result;
		assertColumns(result);
	}
	await page.screenshot({ path: join(SHOTS, 'long-line-wide.png') });
	await page.evaluate(() => globalThis.vbaDemo.loadBigModule(17));
});

await check('A pane created hidden measures its columns when shown', async () => {
	await page.evaluate(async () => {
		const frame = () => new Promise((done) => requestAnimationFrame(() => done()));
		const box = document.createElement('div');
		box.id = 'hidden-pane';
		box.hidden = true;
		box.style.cssText = 'position: fixed; left: 0; bottom: 0; width: 800px; height: 200px';
		const pane = document.createElement('office-ui-vba-code-pane');
		pane.style.cssText = 'display: block; width: 800px; height: 200px';
		pane.label = 'Hidden';
		box.append(pane);
		document.body.append(box);
		globalThis.vbaStandalone = pane;
		await frame();
		box.hidden = false;
		await frame();
		await frame();
	});
	const line = Array.from({ length: 1500 }, (_, index) => `${index.toString(36)}.`).join('');
	const result = await longLineColumns(line, 30_000, true);
	await page.evaluate(() => document.getElementById('hidden-pane')?.remove());
	metrics.hiddenPane = result;
	assertColumns(result);
});

await check('An input method composition is one undo step', async () => {
	await page.evaluate(() => globalThis.vbaDemo.loadModule('Sub A()\r\n    x = 1\r\nEnd Sub'));
	await page.evaluate(() => globalThis.vbaDemo.editor.codePane.reveal(2, 10));
	const value = () => page.evaluate(() => globalThis.vbaDemo.editor.codePane.value);
	await page.keyboard.type(' ');
	const before = await value();
	const composed = before.replace('x = 1 ', 'x = 1 漢字');
	const cdp = await page.context().newCDPSession(page);
	for (const text of ['k', 'か', 'かn', 'かん', 'かんじ'])
		await cdp.send('Input.imeSetComposition', {
			text,
			selectionStart: text.length,
			selectionEnd: text.length,
		});
	await cdp.send('Input.insertText', { text: '漢字' });
	await cdp.detach();
	assert.equal(await value(), composed);
	await page.keyboard.press('Control+z');
	assert.equal(await value(), before);
	await page.keyboard.press('Control+y');
	assert.equal(await value(), composed);
	await page.evaluate(() => globalThis.vbaDemo.loadBigModule(17));
});

for (const mode of ['light', 'dark']) {
	await check(`axe and look, ${mode}`, async () => {
		await page.evaluate((mode) => globalThis.vbaDemo.theme(mode), mode);
		await page.locator('#open-macros').click();
		await page.waitForTimeout(100);
		await page.screenshot({ path: join(SHOTS, `macros-${mode}.png`) });
		await axe(`macros ${mode}`);
		metrics[`disabledContrast-${mode}`] = await page.evaluate(() => {
			const probe = document.createElement('canvas').getContext('2d');
			const rgb = (color) => {
				probe.clearRect(0, 0, 1, 1);
				probe.fillStyle = color;
				probe.fillRect(0, 0, 1, 1);
				return [...probe.getImageData(0, 0, 1, 1).data.slice(0, 3)];
			};
			const lum = (c) =>
				c
					.map((v) => v / 255)
					.map((v) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
					.reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i], 0);
			const root = globalThis.vbaDemo.macros.shadowRoot;
			const button = root.querySelector('[data-command="step-into"]');
			const box = root.querySelector('office-ui-dialog').shadowRoot.querySelector('[part~="box"]');
			const [a, b] = [
				lum(rgb(getComputedStyle(button).color)),
				lum(rgb(getComputedStyle(box).backgroundColor)),
			];
			return Math.round(((Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)) * 100) / 100;
		});
		assert.ok(
			metrics[`disabledContrast-${mode}`] >= 4.5,
			`disabled text ${metrics[`disabledContrast-${mode}`]}:1`,
		);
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
