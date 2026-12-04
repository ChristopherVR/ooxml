/*
 * Only generated app resources are cached. Documents remain in profile IndexedDB. The install
 * saves PRECACHE (the shell and the workspace graph, scripts/suite/build-pwa.mjs); every other file
 * of FILES is saved the first time a window loads it, so an editor opened once also opens offline.
 *
 * Every page of this origin can write Cache Storage, so nothing read back from it is trusted until
 * this script has checked it. FILES maps each file of this build to its SHA-256, and a saved copy
 * is served only while it matches. A window still running an older build after an update keeps
 * loading that build's files from its cache, checked the same way against that build's own table:
 * each build saves its table, which must hash to the VERSION in its cache's name, and marks every
 * window it serves with a hash of the window's client id, which pages never see, so a page cannot
 * pass off a table or a cache of its own as the build a window runs.
 */
const BASE = new URL('./', self.location.href);
const PREFIX = `ooxml-app-${BASE.pathname}-`;
const CACHE = PREFIX + VERSION;
/** Where a build's cache keeps its table, written last, so only a finished install has one. */
const TABLE = new URL('.ooxml-sw/files', BASE).href;
const MARKS = new URL('.ooxml-sw/client/', BASE).href;
const CHUNKS = new URL('suite-assets/', BASE).href;
const table = (files) =>
	new Map(Object.entries(files).map(([file, hash]) => [new URL(file, BASE).href, hash]));
const current = { cache: CACHE, version: VERSION, files: table(FILES) };
/** How long a page load waits for the network before it falls back to the saved shell. */
const NETWORK_WAIT = 4000;

const sha256 = async (data) =>
	new Uint8Array(
		await crypto.subtle.digest(
			'SHA-256',
			typeof data === 'string' ? new TextEncoder().encode(data) : data,
		),
	);
const hex = (bytes) => Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');

/** Whether `bytes` are the file `build` shipped at `href`. */
async function shipped(build, href, bytes) {
	const hash = build.files.get(href);
	return !!hash && btoa(String.fromCharCode(...(await sha256(bytes)))) === hash;
}
/** Whether `response` is the file `build` shipped at `href`. */
const genuine = async (build, href, response) =>
	shipped(build, href, await response.clone().arrayBuffer());
/** Saves a network response when it is this build's file; anything else is not saved. */
async function keep(href, response) {
	if (response.ok && !response.redirected && (await genuine(current, href, response)))
		await (await caches.open(CACHE)).put(href, response.clone());
	return response;
}
/**
 * `build`'s saved copy of `href`, or undefined when there is none or it has been changed. The copy
 * is a new response holding the bytes that were checked, not the one Cache Storage returned, so a
 * window gets exactly what was verified and its load is not tied to the saved entry. Chromium
 * keeps a script's compiled code with the Cache Storage entry it was served from; when a reload
 * asks for a few hundred such scripts at once (an editor's chunks, which the window before it ran),
 * some were cancelled now and then (net::ERR_ABORTED), failing the window's dynamic import of the
 * editor until the next reload. Answering with a second, unread match after the check fails the
 * same way, and would serve bytes that were not checked. The price is that compiled code: opening
 * an editor in a new browser session runs about 30-40 ms more script.
 */
async function saved(build, href) {
	const cache = await caches.open(build.cache);
	const response = await cache.match(href);
	if (!response) return undefined;
	const bytes = await response.arrayBuffer();
	if (await shipped(build, href, bytes)) {
		const { status, statusText, headers } = response;
		return new Response(bytes, { status, statusText, headers });
	}
	await cache.delete(href);
	return undefined;
}

/** The address that marks `clientId` as a window (or worker) running `build`. */
const mark = async (build, clientId) => MARKS + hex(await sha256(`${clientId}\n${build.version}`));
const runs = async (build, clientId) =>
	!!(await (await caches.open(build.cache)).match(await mark(build, clientId)));
/** A mark holds when it was written, as `Date.now()` text. */
async function remember(build, clientId) {
	if (clientId)
		await (
			await caches.open(build.cache)
		).put(await mark(build, clientId), new Response(String(Date.now())));
}
/**
 * How long a mark outlives its client's absence from `clients.matchAll`. A window or worker is
 * marked when its page or script is served, before it is a client, so a prune that listed the
 * clients just before must not take a fresh mark for a closed client's.
 */
const MARK_GRACE = 60_000;
async function fresh(cache, href) {
	const age = Date.now() - Number(await (await cache.match(href))?.text());
	return age >= 0 && age < MARK_GRACE;
}
/** The other builds whose caches are still kept: older ones, or a newer one not yet active. */
async function others() {
	return (await caches.keys())
		.filter((name) => name.startsWith(PREFIX) && name !== CACHE)
		.map((name) => ({ cache: name, version: name.slice(PREFIX.length) }));
}
/** The other build marked as run by `clientId` that ships `href`, with its checked table. */
async function builtFor(clientId, href) {
	if (!clientId) return undefined;
	for (const build of await others()) {
		if (!(await runs(build, clientId))) continue;
		const text = await (await (await caches.open(build.cache)).match(TABLE))?.text();
		if (text === undefined || hex(await sha256(text)) !== build.version) continue;
		const files = table(JSON.parse(text));
		if (files.has(href)) return { ...build, files };
	}
	return undefined;
}
/**
 * Deletes the marks of clients that are gone, and each other build's cache once no window or
 * worker runs it. A mark younger than MARK_GRACE counts as a client that is still starting. Only
 * the activating worker knows every other build is older, so it alone also deletes a cache no
 * client was ever marked by, and one without a table (an unfinished install, or a build from
 * before tables were kept). Before that, such a cache may be a newer build waiting to activate.
 * `arriving` is the window a navigation is opening, which is not a client yet.
 * Resolves to the clients it checked.
 */
async function prune(activating, arriving) {
	const clients = await self.clients.matchAll({ includeUncontrolled: true, type: 'all' });
	const ids = clients.map((client) => client.id);
	if (arriving) ids.push(arriving);
	for (const build of [current, ...(await others())]) {
		const cache = await caches.open(build.cache);
		const live = new Set(await Promise.all(ids.map((id) => mark(build, id))));
		const marks = (await cache.keys())
			.map((request) => request.url)
			.filter((href) => href.startsWith(MARKS));
		const stale = [];
		for (const href of marks) if (!live.has(href) && !(await fresh(cache, href))) stale.push(href);
		const used = stale.length < marks.length;
		const finished = !!(await cache.match(TABLE));
		const older = activating ? !used || !finished : marks.length > 0 && !used;
		if (build !== current && older) {
			await caches.delete(build.cache);
			continue;
		}
		for (const href of stale) await cache.delete(href);
	}
	return clients;
}

/** Base64 SHA-256 of a response's bytes, as FILES records them. */
const digest = async (response) =>
	btoa(String.fromCharCode(...(await sha256(await response.clone().arrayBuffer()))));
/**
 * Copies into this build's cache every file an earlier build already saved with the same bytes:
 * the chunks a deploy did not change keep their names, and a stamped shell script keeps its
 * bytes under a new address. A copy is taken for the bytes it holds, checked against this build's
 * table, so it does not matter which build (or page) saved it.
 */
async function reuse() {
	const wanted = new Map();
	for (const [href, hash] of current.files) wanted.set(hash, [...(wanted.get(hash) ?? []), href]);
	const cache = await caches.open(CACHE);
	for (const name of await caches.keys()) {
		if (!name.startsWith(PREFIX) || name === CACHE) continue;
		const old = await caches.open(name);
		for (const request of await old.keys()) {
			if (request.url === TABLE || request.url.startsWith(MARKS)) continue;
			const response = await old.match(request.url);
			const hrefs = response && wanted.get(await digest(response));
			if (!hrefs) continue;
			for (const href of hrefs)
				if (!(await cache.match(href))) await cache.put(href, response.clone());
		}
	}
}
/**
 * How a file is fetched for the cache. A content-hashed chunk or a stamped script names one
 * build's bytes, so the copy the page already downloaded (the HTTP cache) is the right one; a page,
 * manifest or icon keeps its address across deploys and is revalidated.
 */
const freshness = (href) =>
	href.startsWith(CHUNKS) || new URL(href).searchParams.has('v') ? 'default' : 'no-cache';

self.addEventListener('install', (event) =>
	event.waitUntil(
		(async () => {
			// Only the shell and the workspace graph are saved now; every other file of the table
			// (an editor, a language, a dialog) is saved, checked the same way, when it is first used.
			const required = PRECACHE.map((file) => new URL(file, BASE).href);
			await reuse();
			const queue = required.slice();
			await Promise.all(
				Array.from({ length: 4 }, async () => {
					while (queue.length) {
						const href = queue.shift();
						// A retry after an interrupted install keeps what it already saved.
						if (await saved(current, href)) continue;
						const response = await fetch(href, { cache: freshness(href) });
						// A file that is missing, redirected or not this build's (a cache still serving
						// the previous deploy) fails the install: the working build stays in charge,
						// and the browser installs again at its next update check.
						if (!response.ok || response.redirected || !(await genuine(current, href, response))) {
							queue.length = 0;
							throw new Error(`App resource unavailable: ${href}`);
						}
						await (await caches.open(CACHE)).put(href, response);
					}
				}),
			);
			const cache = await caches.open(CACHE);
			const kept = new Set((await cache.keys()).map((request) => request.url));
			if (!required.every((href) => kept.has(href)))
				throw new Error('App resources were removed during the install');
			await cache.put(TABLE, new Response(JSON.stringify(FILES)));
			// Pages load their shell from the network and every script and style URL is versioned,
			// so a new worker can take over at once. Open windows keep the code they loaded, and
			// their build's cache stays (see prune) for the chunks they have not loaded yet.
			await self.skipWaiting();
		})(),
	),
);
/**
 * A window lists the files it loaded before this worker controlled it (the first visit, or the
 * editor that opened before the worker registered), so they are there offline too. Only files of
 * this build's table are fetched, and kept only when they are this build's (`keep`).
 */
async function keepLoaded(urls) {
	const cache = await caches.open(CACHE);
	const queue = [];
	for (const url of urls.slice(0, 4000)) {
		if (typeof url !== 'string') continue;
		let href;
		try {
			const parsed = new URL(url);
			parsed.hash = '';
			href = parsed.href;
		} catch {
			continue;
		}
		if (current.files.has(href) && !queue.includes(href) && !(await cache.match(href)))
			queue.push(href);
	}
	await Promise.all(
		Array.from({ length: 4 }, async () => {
			while (queue.length) {
				const href = queue.shift();
				await fetch(href, { cache: freshness(href) })
					.then((response) => keep(href, response))
					.catch(() => {});
			}
		}),
	);
}
self.addEventListener('message', (event) => {
	// Only this origin's pages may ask the worker to cache files.
	if (event.origin !== self.location.origin) return;
	if (event.data?.type === 'ooxml-loaded' && Array.isArray(event.data.urls))
		event.waitUntil(keepLoaded(event.data.urls));
});
self.addEventListener('activate', (event) =>
	event.waitUntil(
		(async () => {
			const clients = await prune(true);
			// A window no build has marked was loaded before any worker ran (a first visit), so it
			// is taken as this build's. A wrong guess only offers files a build shipped, checked
			// against that build's table.
			const builds = await others();
			for (const client of clients) {
				let marked = false;
				for (const build of builds) marked ||= await runs(build, client.id);
				if (!marked) await remember(current, client.id);
			}
			await self.clients.claim();
		})(),
	),
);
/** Pages: the network first, so a reload after a deploy gets it; the saved shell when offline. */
async function page(event, href) {
	const network = fetch(event.request.url, { cache: 'no-cache' }).then((response) => {
		if (!response.ok) throw new Error('Page unavailable');
		return response;
	});
	network.catch(() => {});
	const timeout = new Promise((resolve) => setTimeout(resolve, NETWORK_WAIT));
	let response;
	try {
		response = await Promise.race([network, timeout]);
	} catch {}
	// A shell that is not this build's (a newer deploy) starts a window this build does not run.
	if (response && !(await genuine(current, href, response))) return response;
	response ??= await saved(current, href);
	if (!response) return network;
	await remember(current, event.resultingClientId);
	return response;
}
/** A file `build` ships, from its checked copy, else the network. A worker it starts is marked. */
async function file(event, build, href) {
	const copy = build && (await saved(build, href));
	if (copy) {
		await remember(build, event.resultingClientId);
		return copy;
	}
	const response = await fetch(event.request);
	return build === current ? keep(href, response) : response;
}
self.addEventListener('fetch', (event) => {
	if (event.request.method !== 'GET') return;
	const url = new URL(event.request.url);
	url.hash = '';
	if (url.pathname.endsWith('/')) url.pathname += 'index.html';
	if (event.request.mode === 'navigate') {
		url.search = '';
		if (!current.files.has(url.href)) return;
		event.respondWith(page(event, url.href));
		event.waitUntil(prune(false, event.resultingClientId));
		return;
	}
	if (current.files.has(url.href)) event.respondWith(file(event, current, url.href));
	// A chunk this build does not ship is one a window of an older build asks for after an update.
	else if (url.href.startsWith(CHUNKS))
		event.respondWith(
			(async () => file(event, await builtFor(event.clientId, url.href), url.href))(),
		);
});
