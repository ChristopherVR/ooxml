import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import {
	existsSync,
	mkdirSync,
	mkdtempSync,
	readFileSync,
	readdirSync,
	rmSync,
	writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, before, test } from 'node:test';
import vm from 'node:vm';
import { parse } from 'parse5';
import { buildPwa } from './build-pwa.mjs';

const SHELL = `<!doctype html><html><head><meta charset="utf-8" />
<meta name="ooxml-root" content="./" />
<script src="appearance-init.js"></script>
<link rel="stylesheet" href="styles.css" />
<link rel="stylesheet" href="themes.css" />
<link rel="stylesheet" href="start.css" />
<link rel="stylesheet" href="workspace.css" />
<script type="module" src="suite.js"></script>
</head><body></body></html>`;
const ORIGIN = 'https://pages.test/ooxml/';
/** Two deploys: B renames the boot chunk, as a later build whose chunk names changed does. */
const builds = {};

async function deploy(boot) {
	const out = mkdtempSync(join(tmpdir(), 'pwa-'));
	mkdirSync(join(out, 'suite-assets'));
	const files = {
		'index.html': SHELL,
		'appearance-init.js': 'document.documentElement.dataset.theme = "light";',
		'styles.css': 'body { margin: 0 }',
		'themes.css': ':root { color-scheme: light }',
		'start.css': '.start-screen { display: block }',
		'workspace.css': "@import url('./panes.css');",
		'panes.css': '.pane { display: grid }',
		'suite.js': `import './suite-assets/${boot}';\n`,
		// The boot chunk imports a shared chunk and, later, the workspace module (as bundles do).
		[`suite-assets/${boot}`]:
			`import{s as e}from"./shared-1.js";globalThis.booted = ${JSON.stringify(boot)};` +
			'const t=()=>import(`./main-1.js`);',
		'suite-assets/shared-1.js': 'export const s = 1;',
		'suite-assets/main-1.js':
			'import"./dep-1.js";const e=()=>import("./editor-1.js"),r=()=>import("./remove-workspace-file-1.js"),h=()=>import("./version-history-dialog-1.js");',
		'suite-assets/dep-1.js': 'export const d = 1;',
		'suite-assets/remove-workspace-file-1.js':
			'import "./remove-helper-1.js"; export const removeWorkspaceFile = () => true;',
		'suite-assets/remove-helper-1.js': 'export const helper = true;',
		'suite-assets/version-history-dialog-1.js':
			'import "./version-history-helper-1.js"; export const openVersionHistory = () => true;',
		'suite-assets/version-history-helper-1.js': 'export const helper = true;',
		// An editor: loaded only when a document opens.
		'suite-assets/editor-1.js':
			'import "./editor-part-1.js"; export const sort = () => import("./rule-dialogs-1.js"), save = () => import("./smartart-save-merge-1.js");',
		'suite-assets/editor-part-1.js': 'export const part = true;',
		'suite-assets/rule-dialogs-1.js':
			'import "./editor-part-1.js"; import "./rule-helper-1.js"; export const sortDialog = true;',
		'suite-assets/rule-helper-1.js': 'export const helper = true;',
		'suite-assets/smartart-save-merge-1.js':
			'import "./editor-part-1.js"; import "./smartart-helper-1.js"; export const merge = true;',
		'suite-assets/smartart-helper-1.js': 'export const helper = true;',
		// What an editor loads when it first saves; its name says nothing.
		'suite-assets/Ab12Cd3.js': 'import "./Ef45Gh6.js"; export const inspect = true;',
		'suite-assets/Ef45Gh6.js': 'export const helper = true;',
		'suite-assets/xlsx-locale-de-DE123.js': 'export const home = "Start";',
		'suite-assets/xlsx-locale-fr-FR123.js': 'export const home = "Accueil";',
	};
	for (const [name, text] of Object.entries(files)) writeFileSync(join(out, name), text);
	await buildPwa(out, { saving: ['Ab12Cd3.js'] });
	return out;
}
before(async () => {
	builds.A = await deploy('boot-1.js');
	builds.B = await deploy('boot-2.js');
});
after(() => {
	for (const out of Object.values(builds)) rmSync(out, { recursive: true, force: true });
});

const read = (out, name) => readFileSync(join(out, name));
const sri = (out, name) =>
	`sha384-${createHash('sha384').update(read(out, name)).digest('base64')}`;
const path = (href) => new URL(href).pathname.slice(new URL(ORIGIN).pathname.length);
/** The site as the host serves `out`: 404 for a missing file. */
const site = (out) => (href) =>
	existsSync(join(out, path(href)))
		? new Response(read(out, path(href)))
		: new Response('', { status: 404 });
const offline = () => {
	throw new TypeError('Failed to fetch');
};

test('the suite and standalone apps declare URL-encoded share targets', () => {
	for (const dir of [
		'',
		'apps/word',
		'apps/excel',
		'apps/powerpoint',
		'apps/visio',
		'apps/teams',
	]) {
		const manifest = JSON.parse(read(builds.A, join(dir, 'manifest.webmanifest')));
		assert.deepEqual(manifest.share_target, {
			action: './',
			method: 'GET',
			enctype: 'application/x-www-form-urlencoded',
			params: { title: 'title', text: 'text', url: 'open' },
		});
	}
});

test('every shell script and style tag carries the integrity of the file it loads', () => {
	const shell = readdirSync(builds.A).find((name) => /^shell-[0-9a-f]+\.css$/u.test(name));
	const panels = readdirSync(builds.A).find((name) => /^panels-[0-9a-f]+\.css$/u.test(name));
	const attribute = (node, name) => node.attrs?.find((attr) => attr.name === name)?.value;
	const assets = (node) => {
		if (node.tagName === 'template') return assets(node.content);
		if (
			node.tagName === 'script' ||
			(node.tagName === 'link' && attribute(node, 'rel') === 'stylesheet')
		)
			return [node];
		return (node.childNodes ?? []).flatMap(assets);
	};
	for (const page of ['index.html', 'apps/word/index.html']) {
		const html = read(builds.A, page).toString();
		const tags = assets(parse(html));
		const loads = tags.map(
			(tag) =>
				(attribute(tag, 'src') ?? attribute(tag, 'href')).match(/^(?:\.\.\/\.\.\/)?([^?]+)/u)[1],
		);
		assert.deepEqual(loads, ['appearance-init.js', shell, panels, 'suite.js'], page);
		assert.equal(html.includes('<template id="workspace-styles">'), page === 'index.html');
		if (page !== 'index.html') assert.ok(html.includes(`href="../../${panels}"`));
		for (const [i, tag] of tags.entries())
			assert.equal(attribute(tag, 'integrity'), sri(builds.A, loads[i]), `${page}: ${loads[i]}`);
		const preloads = [];
		const walk = (node) => {
			if (node.tagName === 'link' && attribute(node, 'rel') === 'modulepreload')
				preloads.push(attribute(node, 'href'));
			for (const child of node.childNodes ?? []) walk(child);
		};
		walk(parse(html));
		const graph = ['boot-1.js', 'shared-1.js', 'main-1.js', 'dep-1.js'];
		// The preloads come first, so they download beside the first scripts.
		assert.ok(
			html.indexOf('rel="modulepreload"') < html.indexOf('appearance-init.js'),
			`${page}: preloads before the first script`,
		);
		if (page === 'index.html')
			// The root's start screen needs the boot chunk and its imports, not the workspace module.
			assert.deepEqual(
				preloads,
				['suite-assets/boot-1.js', 'suite-assets/shared-1.js'],
				`${page}: modulepreload the boot chunk and its imports`,
			);
		else
			assert.deepEqual(
				[...preloads].sort(),
				graph.map((chunk) => `../../suite-assets/${chunk}`).sort(),
				`${page}: a product page preloads the workspace graph`,
			);
	}
});

/** The workers' clock; a test moves it forward to let time pass. */
const clock = { now: Date.now() };
/** How long the worker keeps a mark whose client it does not list (MARK_GRACE). */
const MARK_GRACE = 60_000;

/**
 * A deploy's sw.js run against an in-memory Cache Storage, network and set of open windows, as a
 * browser would. `stores` is Cache Storage, shared by every worker of the origin.
 */
function worker(out, { network = site(out), stores = new Map(), clients = [] } = {}) {
	/** Every response Cache Storage handed the worker. */
	const matched = new WeakSet();
	const open = async (name) => {
		if (!stores.has(name)) stores.set(name, new Map());
		const store = stores.get(name);
		return {
			match: async (href) => {
				const response = store.get(href)?.clone();
				if (response) matched.add(response);
				return response;
			},
			put: async (href, response) => void store.set(href, response),
			delete: async (href) => store.delete(href),
			keys: async () => [...store.keys()].map((url) => ({ url })),
		};
	};
	const listeners = {};
	const self = {
		location: { href: `${ORIGIN}sw.js`, origin: new URL(ORIGIN).origin },
		addEventListener: (type, listener) => (listeners[type] = listener),
		skipWaiting: async () => {},
		clients: { claim: async () => {}, matchAll: async () => clients.map((id) => ({ id })) },
	};
	const fetches = [];
	const context = {
		self,
		caches: {
			open,
			keys: async () => [...stores.keys()],
			delete: async (name) => stores.delete(name),
		},
		fetch: async (input) => {
			const href = typeof input === 'string' ? input : input.url;
			fetches.push(href);
			return network(href);
		},
		crypto: globalThis.crypto,
		btoa,
		URL,
		Map,
		Set,
		Promise,
		Response,
		TextEncoder,
		JSON,
		Date: { now: () => clock.now },
		setTimeout,
		Uint8Array,
		Error,
		String,
		Object,
		Array,
	};
	vm.runInNewContext(read(out, 'sw.js').toString(), context);
	const run = async (type, event = {}) => {
		const waited = [];
		let responded;
		listeners[type]({
			...event,
			waitUntil: (promise) => waited.push(promise),
			respondWith: (promise) => (responded = promise),
		});
		await Promise.all(waited);
		return responded && (await responded);
	};
	const name = `ooxml-app-/ooxml/-${
		read(out, 'sw.js')
			.toString()
			.match(/VERSION="(\w+)"/u)[1]
	}`;
	return { run, stores, fetches, matched, name, cache: () => stores.get(name) };
}

const request = (url) => ({ method: 'GET', mode: 'no-cors', url });
const navigate = (url, resultingClientId = '') => ({
	request: { method: 'GET', mode: 'navigate', url },
	resultingClientId,
});
const chunk = (name, clientId) => ({ request: request(`${ORIGIN}suite-assets/${name}`), clientId });
const appKeys = (stores) => [...stores.keys()].filter((key) => key.startsWith('ooxml-app-'));

/** Build A installed, active and serving one open window, `w1`. */
async function runningA(clients = ['w1']) {
	const a = worker(builds.A, { clients });
	await a.run('install');
	await a.run('activate');
	await a.run('fetch', navigate(`${ORIGIN}index.html?suite`, 'w1'));
	return a;
}

test('workspace file actions and their imports are installed for a first offline use', async () => {
	const app = await runningA();
	const down = worker(builds.A, { network: offline, stores: app.stores, clients: ['w1'] });
	for (const name of [
		'remove-workspace-file-1.js',
		'remove-helper-1.js',
		'version-history-dialog-1.js',
		'version-history-helper-1.js',
	]) {
		assert.ok(app.fetches.includes(`${ORIGIN}suite-assets/${name}`), `${name} is installed`);
		const response = await down.run('fetch', chunk(name, 'w1'));
		assert.equal(await response.text(), read(builds.A, `suite-assets/${name}`).toString());
	}
	assert.deepEqual(
		down.fetches,
		[],
		'first use of either file action can load without the network',
	);
});

test('the dialogs Excel loads on demand are installed without the editor they belong to', async () => {
	const app = await runningA();
	const installed = (name) => app.fetches.includes(`${ORIGIN}suite-assets/${name}`);
	for (const name of ['rule-dialogs-1.js', 'rule-helper-1.js'])
		assert.ok(installed(name), `${name} is installed`);
	for (const name of ['editor-1.js', 'editor-part-1.js'])
		assert.ok(!installed(name), `${name} is saved when Excel first opens`);
});

test('the code PowerPoint saves SmartArt with is installed, so an offline save works', async () => {
	const app = await runningA();
	for (const name of ['smartart-save-merge-1.js', 'smartart-helper-1.js'])
		assert.ok(app.fetches.includes(`${ORIGIN}suite-assets/${name}`), `${name} is installed`);
});

test('the code of a first save is stored, so an open editor can save offline', () => {
	const worker = String(read(builds.A, 'sw.js'));
	const precache = JSON.parse(/const PRECACHE=(\[.*?\]);/u.exec(worker)[1]);
	for (const name of ['Ab12Cd3.js', 'Ef45Gh6.js'])
		assert.ok(precache.includes(`suite-assets/${name}`), name);
	assert.ok(!precache.includes('suite-assets/editor-1.js'));
});

test('Excel language files remain available on demand and cache only after use', async () => {
	const app = await runningA();
	const german = 'xlsx-locale-de-DE123.js';
	const french = 'xlsx-locale-fr-FR123.js';
	assert.equal(
		app.fetches.some((href) => href.includes('xlsx-locale-')),
		false,
	);
	app.fetches.length = 0;
	const response = await app.run('fetch', chunk(german, 'w1'));
	assert.equal(await response.text(), read(builds.A, `suite-assets/${german}`).toString());
	assert.deepEqual(app.fetches, [`${ORIGIN}suite-assets/${german}`]);

	const down = worker(builds.A, { network: offline, stores: app.stores, clients: ['w1'] });
	const saved = await down.run('fetch', chunk(german, 'w1'));
	assert.equal(await saved.text(), read(builds.A, `suite-assets/${german}`).toString());
	await assert.rejects(down.run('fetch', chunk(french, 'w1')), /Failed to fetch/u);
});

test('the worker serves a saved file only while it is the one the build shipped', async () => {
	const { run, fetches, cache } = await runningA();
	const store = cache();
	const suite = [...store.keys()].find((href) => /suite\.js\?v=/u.test(href));
	assert.ok(suite, 'suite.js is saved at install');

	fetches.length = 0;
	const genuine = await run('fetch', { request: request(suite) });
	assert.equal(await genuine.text(), read(builds.A, 'suite.js').toString());
	assert.deepEqual(fetches, [], 'a genuine copy comes from the cache');

	store.set(suite, new Response('globalThis.changed = true;'));
	const served = await run('fetch', { request: request(suite) });
	assert.equal(await served.text(), read(builds.A, 'suite.js').toString());
	assert.deepEqual(fetches, [suite], 'a changed copy is fetched again');
	assert.equal(
		await store.get(suite).text(),
		read(builds.A, 'suite.js').toString(),
		'and replaced',
	);
});

test('a saved file is served as the bytes the worker checked, not streamed from the cache', async () => {
	const { run, fetches, matched, cache } = await runningA();
	const suite = [...cache().keys()].find((href) => /suite\.js\?v=/u.test(href));
	cache().set(
		suite,
		new Response(read(builds.A, 'suite.js'), {
			status: 200,
			statusText: 'OK',
			headers: { 'content-type': 'text/javascript' },
		}),
	);
	fetches.length = 0;
	const served = await run('fetch', { request: request(suite) });
	assert.deepEqual(fetches, [], 'it comes from the cache');
	// Chromium cancels some scripts it streams from Cache Storage entries when a reload asks for
	// a few hundred at once, which failed the reloaded window's import of an editor.
	assert.equal(matched.has(served), false, 'a new response, not the entry Cache Storage returned');
	assert.equal(await served.text(), read(builds.A, 'suite.js').toString());
	assert.equal(served.status, 200);
	assert.equal(served.statusText, 'OK');
	assert.equal(served.headers.get('content-type'), 'text/javascript');
});

test('a changed saved shell is not served when the network is down', async () => {
	const online = await runningA();
	const page = `${ORIGIN}index.html`;
	online.cache().set(page, new Response('<meta name="ooxml-root"><script>changed()</script>'));
	const down = worker(builds.A, { network: offline, stores: online.stores });
	const served = await down.run('fetch', navigate(page)).catch((error) => error);
	assert.ok(served instanceof TypeError, 'the browser shows its own offline page');
	assert.equal(online.cache().has(page), false, 'the changed shell is deleted');

	await online.run('install');
	const restored = await worker(builds.A, { network: offline, stores: online.stores }).run(
		'fetch',
		navigate(page),
	);
	assert.equal(await restored.text(), read(builds.A, 'index.html').toString(), 'a genuine shell');
});

test('a cache without a file table is dropped, since its files cannot be checked', async () => {
	const { run, stores } = worker(builds.A);
	stores.set(`ooxml-app-/ooxml/-older`, new Map([[`${ORIGIN}suite.js?v=old`, new Response('x')]]));
	await run('install');
	await run('activate');
	assert.equal(appKeys(stores).length, 1);
});

test('a window still on the previous build keeps loading its chunks after an update', async () => {
	const a = await runningA();
	const b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	await b.run('activate');
	assert.equal(appKeys(a.stores).length, 2, 'the previous build stays while a window runs it');

	const old = await b.run('fetch', chunk('boot-1.js', 'w1'));
	assert.equal(await old.text(), read(builds.A, 'suite-assets/boot-1.js').toString());
	assert.deepEqual(
		b.fetches.filter((href) => href.includes('boot-1')),
		[],
		'from the cache',
	);
	const offlineB = worker(builds.B, { network: offline, stores: a.stores, clients: ['w1'] });
	const offlineOld = await offlineB.run('fetch', chunk('boot-1.js', 'w1'));
	assert.equal(await offlineOld.text(), read(builds.A, 'suite-assets/boot-1.js').toString());

	const stranger = await b.run('fetch', chunk('boot-1.js', 'w2'));
	assert.equal(stranger.status, 404, 'only a window the previous build served gets its files');

	// Once the window has reloaded or closed, a page load after the grace deletes the previous build.
	clock.now += MARK_GRACE;
	const later = worker(builds.B, { stores: a.stores, clients: ['w3'] });
	await later.run('fetch', navigate(`${ORIGIN}index.html`, 'w3'));
	assert.deepEqual(appKeys(a.stores), [b.name]);
});

test("an older build's files and table are checked against the version that listed them", async () => {
	const evil = 'globalThis.owned = true;';
	const digest = (text, encoding) => createHash('sha256').update(text).digest(encoding);

	// A changed copy of the old chunk is not served, and is deleted.
	let a = await runningA();
	let b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	await b.run('activate');
	const boot = `${ORIGIN}suite-assets/boot-1.js`;
	a.cache().set(boot, new Response(evil));
	assert.equal((await b.run('fetch', chunk('boot-1.js', 'w1'))).status, 404);
	assert.equal(a.cache().has(boot), false);

	// A table rewritten to accept a changed copy no longer hashes to the build's version.
	a = await runningA();
	b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	await b.run('activate');
	const tableHref = `${ORIGIN}.ooxml-sw/files`;
	const files = JSON.parse(await a.cache().get(tableHref).clone().text());
	files['suite-assets/boot-1.js'] = digest(evil, 'base64');
	a.cache().set(tableHref, new Response(JSON.stringify(files)));
	a.cache().set(boot, new Response(evil));
	assert.equal((await b.run('fetch', chunk('boot-1.js', 'w1'))).status, 404);

	// A whole cache a page made up, with a table that matches its name, marks no real window.
	const forged = JSON.stringify(files);
	const name = `ooxml-app-/ooxml/-${digest(forged, 'hex')}`;
	a.stores.set(
		name,
		new Map([
			[tableHref, new Response(forged)],
			[boot, new Response(evil)],
		]),
	);
	assert.equal((await b.run('fetch', chunk('boot-1.js', 'w1'))).status, 404);
});

test('an install with a missing or stale file fails and the working build stays offline', async () => {
	let a;
	const index = `${ORIGIN}index.html`;
	const failures = {
		// The entry script: its stamped address is new in B, so A's saved copy cannot stand in.
		missing: (href) => (href.includes('suite.js') ? new Response('', { status: 500 }) : null),
		// An edge still serving the previous deploy's copy of a file.
		stale: (href) => (href === index ? site(builds.A)(href) : null),
	};
	for (const [kind, failure] of Object.entries(failures)) {
		a = await runningA();
		const b = worker(builds.B, {
			stores: a.stores,
			clients: ['w1'],
			network: (href) => failure(href) ?? site(builds.B)(href),
		});
		await assert.rejects(b.run('install'), /App resource unavailable/u, kind);
		const down = worker(builds.A, { network: offline, stores: a.stores, clients: ['w1'] });
		const shell = await down.run('fetch', navigate(index, 'w2'));
		assert.equal(await shell.text(), read(builds.A, 'index.html').toString(), `${kind}: A offline`);
	}

	// The next update check installs the build, reusing the files the failed attempts saved.
	const b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	assert.ok(!b.fetches.some((href) => href.includes('appearance-init')), 'saved files are kept');
	await b.run('activate');
	const down = worker(builds.B, { network: offline, stores: a.stores, clients: ['w1'] });
	const shell = await down.run('fetch', navigate(index, 'w2'));
	assert.equal(await shell.text(), read(builds.B, 'index.html').toString(), 'B offline');
	const boot = await down.run('fetch', chunk('boot-2.js', 'w2'));
	assert.equal(await boot.text(), read(builds.B, 'suite-assets/boot-2.js').toString());
});

test('the worker version is the hash of the file table it saves', () => {
	const sw = read(builds.A, 'sw.js').toString();
	const version = sw.match(/VERSION="(\w+)"/u)[1];
	const table = sw.match(/const FILES=(.*);\n/u)[1];
	assert.equal(
		createHash('sha256')
			.update(JSON.stringify(JSON.parse(table)))
			.digest('hex'),
		version,
	);
});

test('a page load the previous build handles before the update activates keeps the new build', async () => {
	const a = await runningA();
	const b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	// The previous build still controls the page until the new one activates.
	const before = worker(builds.A, { stores: a.stores, clients: ['w1', 'w4'] });
	await before.run('fetch', navigate(`${ORIGIN}index.html`, 'w4'));
	assert.ok(appKeys(a.stores).includes(b.name), 'the installed build is kept');
	await b.run('activate');

	const down = worker(builds.B, { network: offline, stores: a.stores, clients: ['w5'] });
	const shell = await down.run('fetch', navigate(`${ORIGIN}index.html`, 'w5'));
	assert.equal(await shell.text(), read(builds.B, 'index.html').toString(), 'B works offline');
	const boot = await down.run('fetch', chunk('boot-2.js', 'w5'));
	assert.equal(await boot.text(), read(builds.B, 'suite-assets/boot-2.js').toString());
});

const marksOf = (cache) => [...cache.keys()].filter((href) => href.includes('/.ooxml-sw/client/'));

test('page loads keep one mark per open window', async () => {
	const a = await runningA();
	for (let i = 0; i < 20; i++) {
		// Each load opens a window that is not a client yet, and the one before it has closed.
		clock.now += MARK_GRACE;
		const load = worker(builds.A, { stores: a.stores, clients: ['w1'] });
		await load.run('fetch', navigate(`${ORIGIN}index.html`, `n${i}`));
	}
	assert.equal(marksOf(a.cache()).length, 2, 'w1 and the window the last load opened');

	// The window the last load opened still gets its build's chunks after an update.
	const b = worker(builds.B, { stores: a.stores, clients: ['w1', 'n19'] });
	await b.run('install');
	await b.run('activate');
	const old = await b.run('fetch', chunk('boot-1.js', 'n19'));
	assert.equal(await old.text(), read(builds.A, 'suite-assets/boot-1.js').toString());
});

test('a build no window runs is deleted at the next activation, over several deploys', async () => {
	const a = await runningA();
	const b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	await b.run('activate');
	// A rollback to A with only a window that B never served open.
	const back = worker(builds.A, { stores: a.stores, clients: ['w9'] });
	await back.run('install');
	await back.run('activate');
	assert.deepEqual(appKeys(a.stores), [a.name]);
});

const INDEX = `${ORIGIN}index.html`;

// Two windows open at once (a restored session): w3's navigation lists the clients before w2 is
// one, after w2's page response marked it.
test('a window opened during another navigation keeps its build after an update', async () => {
	const a = await runningA();
	await worker(builds.A, { stores: a.stores, clients: ['w1'] }).run('fetch', navigate(INDEX, 'w2'));
	await worker(builds.A, { stores: a.stores, clients: ['w1'] }).run('fetch', navigate(INDEX, 'w3'));
	const b = worker(builds.B, { stores: a.stores, clients: ['w1', 'w2', 'w3'] });
	await b.run('install');
	await b.run('activate');
	const old = await b.run('fetch', chunk('boot-1.js', 'w2'));
	assert.equal(old.status, 200, `w2 gets A's chunk, got ${old.status}`);
	assert.equal(await old.text(), read(builds.A, 'suite-assets/boot-1.js').toString());
});

// A dedicated worker is marked when its script is served, before it is a client.
test("a worker started during a navigation's prune keeps its build after an update", async () => {
	const a = await runningA();
	const script = [...a.cache().keys()].find((href) => /suite\.js\?v=/u.test(href));
	await a.run('fetch', { request: request(script), resultingClientId: 'k1' });
	await worker(builds.A, { stores: a.stores, clients: ['w1'] }).run('fetch', navigate(INDEX, 'w3'));
	const b = worker(builds.B, { stores: a.stores, clients: ['w1', 'k1', 'w3'] });
	await b.run('install');
	await b.run('activate');
	const old = await b.run('fetch', chunk('boot-1.js', 'k1'));
	assert.equal(old.status, 200, `k1 gets A's chunk, got ${old.status}`);
});

test('a starting window keeps an older build until its mark goes stale', async () => {
	const a = await runningA();
	clock.now += MARK_GRACE;
	await worker(builds.A, { stores: a.stores, clients: ['w1'] }).run('fetch', navigate(INDEX, 'w2'));
	const b = worker(builds.B, { stores: a.stores, clients: [] });
	await b.run('install');
	// w1 has closed and w2 is not listed yet: its fresh mark keeps A.
	await b.run('activate');
	assert.ok(appKeys(a.stores).includes(a.name), "A's cache is kept for w2");
	clock.now += MARK_GRACE;
	await worker(builds.B, { stores: a.stores, clients: [] }).run('fetch', navigate(INDEX, 'w4'));
	assert.deepEqual(appKeys(a.stores), [b.name], 'A goes once no client runs it');
});

test('the install saves the shell and the workspace graph, and an editor once it is used', async () => {
	const app = worker(builds.A, { clients: ['w1'] });
	await app.run('install');
	const saved = [...app.cache().keys()].map((href) => href.slice(ORIGIN.length));
	for (const name of ['boot-1.js', 'shared-1.js', 'main-1.js', 'dep-1.js'])
		assert.ok(saved.includes(`suite-assets/${name}`), name);
	assert.ok(saved.includes('index.html') && saved.includes('apps/word/index.html'));
	for (const prefix of ['shell-', 'panels-'])
		assert.ok(
			saved.some((file) => file.startsWith(prefix) && file.endsWith('.css')),
			prefix,
		);
	assert.equal(saved.includes('suite-assets/editor-1.js'), false, 'not the editor');
	assert.equal(
		app.fetches.some((href) => href.includes('editor-1')),
		false,
	);
	await app.run('activate');
	const editor = await app.run('fetch', chunk('editor-1.js', 'w1'));
	assert.equal(await editor.text(), read(builds.A, 'suite-assets/editor-1.js').toString());
	const down = worker(builds.A, { network: offline, stores: app.stores, clients: ['w1'] });
	const offlineEditor = await down.run('fetch', chunk('editor-1.js', 'w1'));
	assert.equal(await offlineEditor.text(), read(builds.A, 'suite-assets/editor-1.js').toString());
});

test('files a window loaded before the worker controlled it are kept when it lists them', async () => {
	const app = worker(builds.A, { clients: ['w1'] });
	await app.run('install');
	await app.run('activate');
	app.fetches.length = 0;
	// A page of another origin cannot ask the worker to cache anything.
	await app.run('message', {
		origin: 'https://elsewhere.test',
		data: { type: 'ooxml-loaded', urls: [`${ORIGIN}suite-assets/editor-1.js`] },
	});
	assert.deepEqual(app.fetches, [], 'a foreign message is ignored');
	await app.run('message', {
		origin: new URL(ORIGIN).origin,
		data: {
			type: 'ooxml-loaded',
			urls: [
				`${ORIGIN}suite-assets/editor-1.js#x`,
				`${ORIGIN}suite-assets/boot-1.js`,
				'https://elsewhere.test/suite-assets/editor-1.js',
				`${ORIGIN}not-in-the-build.js`,
				42,
			],
		},
	});
	assert.deepEqual(app.fetches, [`${ORIGIN}suite-assets/editor-1.js`], 'only files of the table');
	const down = worker(builds.A, { network: offline, stores: app.stores, clients: ['w1'] });
	const editor = await down.run('fetch', chunk('editor-1.js', 'w1'));
	assert.equal(await editor.text(), read(builds.A, 'suite-assets/editor-1.js').toString());
	// A listed file that is not the build's own is not kept.
	const forged = worker(builds.A, { network: () => new Response('globalThis.owned = true;') });
	await forged.run('message', {
		origin: new URL(ORIGIN).origin,
		data: { type: 'ooxml-loaded', urls: [`${ORIGIN}suite-assets/editor-1.js`] },
	});
	assert.equal(forged.cache()?.has(`${ORIGIN}suite-assets/editor-1.js`) ?? false, false);
});

test('an update copies the files it did not change from the previous build', async () => {
	const a = await runningA();
	await a.run('fetch', chunk('editor-1.js', 'w1'));
	const b = worker(builds.B, { stores: a.stores, clients: ['w1'] });
	await b.run('install');
	const fetched = b.fetches.map((href) => href.slice(ORIGIN.length));
	for (const same of ['shared-1.js', 'main-1.js', 'dep-1.js'])
		assert.ok(!fetched.includes(`suite-assets/${same}`), `${same} is copied`);
	// A stamped shell script whose bytes did not change is copied under its new address too.
	assert.ok(!fetched.some((href) => href.startsWith('appearance-init.js')), fetched.join());
	assert.ok(fetched.includes('suite-assets/boot-2.js'), 'the renamed chunk is downloaded');
	// The editor A saved on use is kept for B as well, so it still opens offline after the update.
	await b.run('activate');
	const down = worker(builds.B, { network: offline, stores: a.stores, clients: ['w2'] });
	const editor = await down.run('fetch', chunk('editor-1.js', 'w2'));
	assert.equal(await editor.text(), read(builds.B, 'suite-assets/editor-1.js').toString());
	// A copy whose bytes were changed in the old cache is not taken.
	const c = await runningA();
	c.cache().set(`${ORIGIN}suite-assets/main-1.js`, new Response('globalThis.owned = true;'));
	const d = worker(builds.B, { stores: c.stores, clients: ['w1'] });
	await d.run('install');
	assert.ok(d.fetches.includes(`${ORIGIN}suite-assets/main-1.js`), 'a changed copy is downloaded');
	assert.equal(
		await d.cache().get(`${ORIGIN}suite-assets/main-1.js`).text(),
		read(builds.B, 'suite-assets/main-1.js').toString(),
	);
});
