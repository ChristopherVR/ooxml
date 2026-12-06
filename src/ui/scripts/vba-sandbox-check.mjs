#!/usr/bin/env bun
/**
 * Runs macros through the sandboxed host (`ooxml-ui/vba/host`) in a real Chromium, under the
 * site's own Content Security Policy: a macro runs and talks to host objects and dialogs, a
 * runaway macro is stopped by the page's deadline (its frame removed) and the next run starts a new
 * Worker, and a Worker that tries the network is refused by the frame's policy. Needs the built
 * Worker script (`bun run --cwd src/core build`).
 *
 *   bun scripts/vba-sandbox-check.mjs [--port 8292]
 */
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const UI = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const ROOT = resolve(UI, '../..');
const at = process.argv.indexOf('--port');
const PORT = Number(at > 0 ? process.argv[at + 1] : (process.env.VBA_UI_PORT ?? 8292));
const require = createRequire(join(ROOT, 'e2e/a11y/package.json'));
const { chromium } = require('@playwright/test');
const { CONTENT_SECURITY_POLICY } = await import(
	pathToFileURL(join(ROOT, 'scripts/checks/csp.mjs')).href
);
const { VBA_WORKER_SOURCE } = await import(
	pathToFileURL(join(ROOT, 'src/core/dist/vba/worker-source/index.mjs')).href
);
assert.ok(VBA_WORKER_SOURCE, 'build ooxml-core first: the Worker script is missing');

const out = mkdtempSync(join(tmpdir(), 'vba-sandbox-'));
const built = await Bun.build({
	entrypoints: [join(UI, 'src/vba/host/__fixtures__/sandbox.ts')],
	outdir: out,
	target: 'browser',
	naming: 'sandbox.js',
	plugins: [
		{
			name: 'core-sources',
			setup(build) {
				build.onResolve({ filter: /^ooxml-core\// }, (args) => ({
					path: join(ROOT, 'src/core', args.path.slice('ooxml-core/'.length), 'index.ts'),
				}));
			},
		},
	],
});
if (!built.success) throw new AggregateError(built.logs, 'The sandbox page did not build');
const script = readFileSync(join(out, 'sandbox.js'), 'utf8');
let probes = 0;
const server = Bun.serve({
	port: PORT,
	hostname: '127.0.0.1',
	fetch(request) {
		const path = new URL(request.url).pathname;
		const headers = { 'content-security-policy': CONTENT_SECURITY_POLICY };
		if (path === '/sandbox.js')
			return new Response(script, { headers: { ...headers, 'content-type': 'text/javascript' } });
		if (path === '/worker.js')
			return new Response(VBA_WORKER_SOURCE, {
				headers: { ...headers, 'content-type': 'text/plain' },
			});
		if (path === '/probe') {
			probes++;
			return new Response('reached', { headers: { 'access-control-allow-origin': '*' } });
		}
		return new Response(
			'<!doctype html><html><head><meta charset="utf-8"><script type="module" src="/sandbox.js"></script></head><body></body></html>',
			{ headers: { ...headers, 'content-type': 'text/html' } },
		);
	},
});

const browser = await chromium.launch({ headless: true });
const page = await browser.newPage();
const errors = [];
page.on('pageerror', (error) => errors.push(String(error)));
page.on('console', (message) => {
	if (message.type() === 'error') errors.push(message.text());
});
const results = [];
const check = async (name, run) => {
	try {
		await run();
		results.push(`ok   ${name}`);
	} catch (error) {
		results.push(`FAIL ${name}: ${error.message}`);
	}
};
try {
	await page.goto(`http://127.0.0.1:${PORT}/`);
	await page.waitForFunction(() => globalThis.vbaSandbox);

	await check(
		'a macro runs in the sandbox with host objects, dialogs and Debug.Print',
		async () => {
			const outcome = await page.evaluate(async () => {
				const { VbaRunner, VbaHostObjects, createVbaSandboxChannel } = globalThis.vbaSandbox;
				const workerSource = await (await fetch('/worker.js')).text();
				const objects = new VbaHostObjects();
				objects.defineClass({ name: 'App', members: [{ name: 'Title', get: true, let: true }] });
				let title = 'Book1';
				const app = objects.add('App', {
					get: () => ({ t: 'string', v: title }),
					let: (_member, _args, value) => {
						title = value.v;
					},
				});
				const printed = [];
				const runner = new VbaRunner({
					start: () => createVbaSandboxChannel({ workerSource }),
					objects,
					ui: { msgBox: () => 6, inputBox: () => 'typed' },
					debug: (text) => printed.push(text),
				});
				await runner.load({
					modules: [
						{
							name: 'Module1',
							kind: 'standard',
							source:
								'Function Go() As String\r\nApp.Title = App.Title & "!"\r\nDebug.Print MsgBox("Go?", vbYesNo)\r\nGo = InputBox("Name") & App.Title\r\nEnd Function\r\n',
						},
					],
					globals: [{ name: 'App', object: app }],
				});
				const result = await runner.run('Go');
				const frames = document.querySelectorAll('iframe[sandbox]').length;
				runner.dispose();
				return {
					result,
					printed,
					title,
					frames,
					after: document.querySelectorAll('iframe').length,
				};
			});
			assert.equal(outcome.result.status, 'completed', JSON.stringify(outcome.result));
			assert.deepEqual(outcome.result.value, { t: 'string', v: 'typedBook1!' });
			assert.match(outcome.printed.join(''), /6/);
			assert.equal(outcome.frames, 1);
			assert.equal(outcome.after, 0, 'dispose removes the frame');
		},
	);

	await check(
		'a runaway macro is stopped by the deadline and the next run starts again',
		async () => {
			const outcome = await page.evaluate(async () => {
				const { VbaRunner, createVbaSandboxChannel } = globalThis.vbaSandbox;
				const workerSource = await (await fetch('/worker.js')).text();
				let started = 0;
				const runner = new VbaRunner({
					// The Worker's own time check is far off; only the page's deadline can stop it.
					limits: { maxMillis: 300, graceMillis: 200, maxSteps: 1e12 },
					start: () => {
						started++;
						return createVbaSandboxChannel({
							workerSource: workerSource.replaceAll('isCancelled:', 'isCancelled:()=>!1,_x:'),
						});
					},
				});
				await runner.load({
					modules: [
						{
							name: 'Module1',
							kind: 'standard',
							source:
								'Sub Spin()\r\nDo\r\nLoop\r\nEnd Sub\r\nFunction One() As Long\r\nOne = 1\r\nEnd Function\r\n',
						},
					],
				});
				const since = performance.now();
				const spun = await runner.run('Spin');
				const took = performance.now() - since;
				const frames = document.querySelectorAll('iframe').length;
				const one = await runner.run('One');
				runner.dispose();
				return { spun, took, frames, one, started };
			});
			assert.equal(outcome.spun.status, 'stopped', JSON.stringify(outcome.spun));
			assert.equal(outcome.frames, 0, 'the frame of the stopped Worker is gone');
			assert.equal(outcome.started, 2);
			assert.ok(outcome.took < 3000, `stopped after ${outcome.took} ms`);
			assert.deepEqual(outcome.one.value, { t: 'long', v: 1 });
		},
	);

	await check('the Worker cannot reach the network', async () => {
		const outcome = await page.evaluate(async (port) => {
			const { createVbaSandboxChannel } = globalThis.vbaSandbox;
			const workerSource = `onmessage = (event) => {
				const port = event.ports[0];
				const send = (message) => port.postMessage({ type: 'fault', message });
				fetch('http://127.0.0.1:${'${port}'}/probe').then(() => send('fetched'), () => send('blocked'));
			};`.replace('${port}', String(port));
			const channel = await createVbaSandboxChannel({ workerSource });
			const message = await new Promise((resolve) => channel.onMessage(resolve));
			channel.terminate();
			return message;
		}, PORT);
		assert.deepEqual(outcome, { type: 'fault', message: 'blocked' });
		assert.equal(probes, 0, 'the probe was never requested');
	});

	await check('the frame cannot reach the page', async () => {
		const reached = await page.evaluate(async () => {
			const { createVbaSandboxChannel } = globalThis.vbaSandbox;
			const workerSource = `onmessage = (event) => event.ports[0].postMessage({ type: 'fault', message: String(typeof document) });`;
			const channel = await createVbaSandboxChannel({ workerSource });
			const frame = document.querySelector('iframe');
			let access = 'blocked';
			try {
				access = String(frame.contentWindow.document.body);
			} catch {}
			const message = await new Promise((resolve) => channel.onMessage(resolve));
			channel.terminate();
			return { access, message };
		});
		assert.equal(reached.access, 'blocked');
		assert.deepEqual(reached.message, { type: 'fault', message: 'undefined' });
	});
} finally {
	await browser.close();
	server.stop(true);
	rmSync(out, { recursive: true, force: true });
}
console.log(results.join('\n'));
const relevant = errors.filter((text) => !/probe|Content Security Policy|connect-src/.test(text));
if (relevant.length) console.log(`page errors:\n${relevant.join('\n')}`);
if (results.some((line) => line.startsWith('FAIL')) || relevant.length) process.exit(1);
