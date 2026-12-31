import { readFile, writeFile, mkdir, readdir } from 'node:fs/promises';
import { join, posix } from 'node:path';
import { createHash } from 'node:crypto';
import { deflateSync } from 'node:zlib';
import { bundleShellCss } from './shell-css.mjs';

const products = [
	['office', 'OOXML Office', '', '#0f6cbd'],
	['word', 'OOXML Word', 'docx', '#185abd'],
	['excel', 'OOXML Excel', 'xlsx', '#107c41'],
	['powerpoint', 'OOXML PowerPoint', 'pptx', '#c43e1c'],
	['visio', 'OOXML Visio', 'vsdx', '#3955a3'],
	['teams', 'OOXML Teams', 'teams', '#6264a7'],
];
function icon(size, color) {
	const rgb = color.match(/\w\w/g).map((v) => parseInt(v, 16));
	const pixels = Buffer.alloc((size * 4 + 1) * size);
	for (let y = 0; y < size; y++)
		for (let x = 0; x < size; x++) {
			const i = y * (size * 4 + 1) + 1 + x * 4;
			const tile =
				x > size * 0.23 &&
				x < size * 0.77 &&
				y > size * 0.23 &&
				y < size * 0.77 &&
				Math.abs(x - size / 2) > size * 0.035 &&
				Math.abs(y - size / 2) > size * 0.035;
			pixels.set(tile ? [255, 255, 255, 255] : [...rgb, 255], i);
		}
	function chunk(type, data) {
		const body = Buffer.concat([Buffer.from(type), data]);
		let crc = 0xffffffff;
		for (const byte of body) {
			crc ^= byte;
			for (let b = 0; b < 8; b++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
		}
		const len = Buffer.alloc(4),
			end = Buffer.alloc(4);
		len.writeUInt32BE(data.length);
		end.writeUInt32BE((crc ^ 0xffffffff) >>> 0);
		return Buffer.concat([len, body, end]);
	}
	const header = Buffer.alloc(13);
	header.writeUInt32BE(size, 0);
	header.writeUInt32BE(size, 4);
	header[8] = 8;
	header[9] = 6;
	return Buffer.concat([
		Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
		chunk('IHDR', header),
		chunk('IDAT', deflateSync(pixels)),
		chunk('IEND', Buffer.alloc(0)),
	]);
}
/** A static `import ... from './x.js'` or `import './x.js'` in a bundled chunk; not `import()`. */
const STATIC_IMPORT =
	/(?:^|[;}\n])\s*import\s*(?:[\w$\s{},*]+?from\s*)?["'`]\.\/([\w.-]+\.js)["'`]/g;
/** The dynamic import of the workspace module in the boot chunk. */
const MAIN_IMPORT = /["'`]\.\/(main-[\w-]+\.js)["'`]/;

/** `entries` and every chunk they import statically, as `suite-assets/<name>` paths, in order. */
export async function staticGraph(out, entries) {
	const seen = new Set();
	const visit = async (name) => {
		if (seen.has(name)) return;
		const text = await readFile(join(out, 'suite-assets', name), 'utf8').catch(() => undefined);
		if (text === undefined) return;
		seen.add(name);
		for (const match of text.matchAll(STATIC_IMPORT)) await visit(match[1]);
	};
	for (const entry of entries) await visit(entry);
	return [...seen].map((name) => `suite-assets/${name}`);
}

/**
 * The chunk of an editor's lazy dialogs with what only it imports: the rest is the editor's, which
 * is saved when it first opens.
 */
async function dialogChunks(out, files, pattern) {
	const found = [];
	for (const file of files.filter((name) => pattern.test(name))) {
		const name = posix.basename(file);
		const loaders = [];
		for (const other of files)
			if (other !== file && other.startsWith('suite-assets/') && other.endsWith('.js'))
				if ((await readFile(join(out, other), 'utf8')).includes(`./${name}`))
					loaders.push(posix.basename(other));
		const known = new Set(await staticGraph(out, loaders));
		found.push(...(await staticGraph(out, [name])).filter((chunk) => !known.has(chunk)));
	}
	return found;
}

const preloads = (files) =>
	files.map((file) => `<link rel="modulepreload" href="${file}" />`).join('\n\t\t');

/**
 * What a page loads before it can show anything, as modulepreload links at the top of its head, so
 * they download beside the first scripts instead of one import after another. The root page
 * preloads the boot chunk and its imports (`startup`), which its start screen needs too; product
 * pages always open the workspace, so they also preload the workspace module and its imports. The
 * root's workspace module then downloads, with its imports, as soon as the boot chunk runs.
 */
async function workspaceGraph(out, template) {
	const suiteEntry = await readFile(join(out, 'suite.js'), 'utf8').catch(() => '');
	const bootChunk = /import\s+['"]\.\/suite-assets\/([^'"]+)['"]/.exec(suiteEntry)?.[1];
	if (!bootChunk) return { template, graph: [], startup: [] };
	const boot = await readFile(join(out, 'suite-assets', bootChunk), 'utf8');
	const main = MAIN_IMPORT.exec(boot)?.[1];
	const startup = await staticGraph(out, [bootChunk]);
	const graph = await staticGraph(out, [bootChunk, ...(main ? [main] : [])]);
	if (!template.includes(startup[0])) {
		template = template.replace(
			'<meta name="ooxml-root"',
			`${preloads(startup)}\n\t\t<meta name="ooxml-root"`,
		);
		await writeFile(join(out, 'index.html'), template);
	}
	return { template, graph, startup };
}

/** `saving`: chunks an open editor loads for its first save, which may happen offline. */
export async function buildPwa(out, { saving = [] } = {}) {
	const shellCss = await bundleShellCss(out);
	const { template, graph, startup } = await workspaceGraph(
		out,
		await readFile(join(out, 'index.html'), 'utf8'),
	);
	await mkdir(join(out, 'icons'), { recursive: true });
	for (const [slug, name, product, color] of products) {
		const prefix = product ? '../../' : './';
		const dir = product ? join(out, 'apps', slug) : out;
		await mkdir(dir, { recursive: true });
		for (const size of [192, 512])
			await writeFile(join(out, 'icons', `${slug}-${size}.png`), icon(size, color));
		const manifest = {
			id: './',
			name,
			short_name: product ? name.replace('OOXML ', '') : 'Office',
			start_url: './',
			scope: './',
			display: 'standalone',
			background_color: '#ffffff',
			theme_color: color,
			// Opening a OneDrive link in the installed app (viewers/office-suite/src/launch-link.js): a
			// link shared to the app, or a web+ooxml:<link> address (the suite only).
			share_target: {
				action: './',
				method: 'GET',
				enctype: 'application/x-www-form-urlencoded',
				params: { title: 'title', text: 'text', url: 'open' },
			},
			...(product ? {} : { protocol_handlers: [{ protocol: 'web+ooxml', url: './?open=%s' }] }),
			icons: [192, 512].map((size) => ({
				src: `${prefix}icons/${slug}-${size}.png`,
				sizes: `${size}x${size}`,
				type: 'image/png',
				purpose: 'any maskable',
			})),
		};
		await writeFile(join(dir, 'manifest.webmanifest'), JSON.stringify(manifest, null, 2));
		if (product) {
			const html = template
				.replace('<body>', `<body data-product="${product}">`)
				.replace('<title>OOXML Office</title>', `<title>${name}</title>`)
				.replace('name="ooxml-root" content="./"', 'name="ooxml-root" content="../../"')
				// Products always enter the workspace. Discover its stylesheet in the HTML.
				.replace(/<template id="workspace-styles">(<link [^>]+>)<\/template>/u, '$1')
				// A product page always opens the workspace: it preloads the whole graph at once.
				.replace(
					'<meta name="ooxml-root"',
					`${preloads(graph.filter((file) => !startup.includes(file)))}\n\t\t<meta name="ooxml-root"`,
				)
				.replace(
					/(src|href)="(appearance-init\.js|favicon\.svg|(?:shell|panels)-[0-9a-f]+\.css|suite\.js|suite-assets\/[^"]+)"/g,
					`$1="../../$2"`,
				)
				.replace('href="icons/office-192.png"', `href="../../icons/${slug}-192.png"`);
			await writeFile(join(dir, 'index.html'), html);
		}
	}
	const files = [];
	async function walk(dir, prefix = '') {
		for (const entry of await readdir(dir, { withFileTypes: true })) {
			const rel = prefix + entry.name;
			if (
				(entry.isDirectory() && ['suite-assets', 'apps', 'icons'].includes(entry.name)) ||
				(entry.isDirectory() && prefix)
			)
				await walk(join(dir, entry.name), rel + '/');
			else if (
				entry.isFile() &&
				/\.(js|css|html|png|svg|webmanifest)$/.test(entry.name) &&
				entry.name !== 'sw.js' &&
				// The not-found page is not the app shell (the worker refuses to cache one that is
				// not), and it is only ever served by the host for a missing address.
				!/^404\./.test(rel)
			)
				files.push(rel);
		}
	}
	await walk(out);
	files.sort();
	// The shell's scripts keep fixed names, so every reference to one from a page gets
	// ?v=<hash of every asset>: a deploy changes the URL, which bypasses the HTTP cache and any
	// older service worker. The shell stylesheet and the chunks in suite-assets are content-hashed.
	const assets = createHash('sha256');
	for (const file of files.filter((f) => !f.endsWith('.html')))
		assets.update(file).update(await readFile(join(out, file)));
	const stamp = assets.digest('hex').slice(0, 12);
	const stamped = new Set();
	const versioned = (text, pattern) =>
		text.replace(pattern, (match, before, path, name, after) => {
			if (!files.includes(name) || shellCss.includes(name)) return match;
			stamped.add(name);
			return `${before}${path}${name}?v=${stamp}${after}`;
		});
	for (const file of files.filter((f) => f.endsWith('.html'))) {
		const text = await readFile(join(out, file), 'utf8');
		await writeFile(
			join(out, file),
			versioned(text, /((?:src|href)=")((?:\.\.\/\.\.\/)?)([\w-]+\.(?:js|css))(")/g)
				// The app shows this as its version (viewers/office-suite/src/updates.js).
				.replace(
					'<meta name="ooxml-root"',
					`<meta name="ooxml-build" content="${stamp}" />
		<meta name="ooxml-root"`,
				),
		);
	}
	// Subresource integrity on the shell's own tags, so the browser refuses a script or style that
	// is not this build's, whoever serves it: the stamped scripts and the content-hashed shell sheet.
	for (const file of files.filter((f) => f.endsWith('.html'))) {
		const text = await readFile(join(out, file), 'utf8');
		let next = text;
		for (const [tag, src] of text.matchAll(
			/<(?:script\b|link\b(?=[^>]*\brel="stylesheet"))[^>]*?(?:src|href)="([^"?]+)(?:\?v=\w+)?"[^>]*>/g,
		)) {
			const path = posix.join(posix.dirname(file), src);
			if (!files.includes(path) || /\sintegrity=/.test(tag)) continue;
			const digest = createHash('sha384')
				.update(await readFile(join(out, path)))
				.digest('base64');
			next = next.replace(
				tag,
				tag.replace(/(?<!\s)\s*\/?>$/, (end) => ` integrity="sha384-${digest}"${end}`),
			);
		}
		if (next !== text) await writeFile(join(out, file), next);
	}
	// The worker serves a saved copy only when it still has the SHA-256 recorded here, because any
	// page of the origin can rewrite Cache Storage (scripts/pwa/service-worker.js). The version is
	// the hash of the table itself, so a later worker can check an older build's saved table.
	const table = {};
	for (const file of files)
		table[stamped.has(file) ? `${file}?v=${stamp}` : file] = createHash('sha256')
			.update(await readFile(join(out, file)))
			.digest('base64');
	const json = JSON.stringify(table);
	const version = createHash('sha256').update(json).digest('hex');
	// These file actions were part of the shell before becoming lazy: keep them available the
	// first time they are used offline, without adding them to the pages' modulepreloads.
	const offlineActionChunks = files
		.filter((file) =>
			/^suite-assets\/(?:remove-workspace-file|version-history-dialog|export-snapshot|name-file|file-import|text-format|cards|disk-connect|disk-scan|disk-open|disk-commands|disk-files|disk-target|disk-dialogs|context|sources|relevance|chat-dialogs|sidebar-tips)-[\w-]+\.js$/u.test(
				file,
			),
		)
		.map((file) => posix.basename(file));
	const offlineGraph = new Set([
		...graph,
		...(await staticGraph(out, [...offlineActionChunks, ...saving])),
		// Excel's format, rule, sort and link dialogs were part of its editor too, and an editor that was
		// opened once has to work offline.
		...(await dialogChunks(out, files, /^suite-assets\/rule-dialogs-[\w-]+\.js$/u)),
		// PowerPoint loads the code that saves SmartArt when a deck has a diagram. The first such deck
		// may be opened offline, and saving it has to work.
		...(await dialogChunks(out, files, /^suite-assets\/smartart-save-merge-[\w-]+\.js$/u)),
	]);
	// Other lazy assets (editors, languages, dialogs) still cache on first use.
	const precache = files
		.filter((file) => !file.startsWith('suite-assets/') || offlineGraph.has(file))
		.map((file) => (stamped.has(file) ? `${file}?v=${stamp}` : file));
	const worker = await readFile(new URL('../pwa/service-worker.js', import.meta.url), 'utf8');
	await writeFile(
		join(out, 'sw.js'),
		`const VERSION=${JSON.stringify(version)};\nconst FILES=${json};\nconst PRECACHE=${JSON.stringify(precache)};\n${worker}`,
	);
}
