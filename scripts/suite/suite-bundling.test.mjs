import assert from 'node:assert/strict';
import {
	existsSync,
	mkdtempSync,
	readdirSync,
	readFileSync,
	realpathSync,
	rmSync,
	writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, relative, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { Script } from 'node:vm';
import {
	AI_SDK_NAMES,
	chunkFileNames,
	deferredImports,
	oneTiffDecoder,
	withoutLoadedChunks,
} from './suite-chunks.mjs';
import { packageSources, sourceOf } from './suite-source.mjs';
import { suiteWorkers } from './suite-workers.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const source = (id) => relative(ROOT, sourceOf(ROOT, id)).replaceAll('\\', '/');

test('every published entry of both packages has a source module', () => {
	for (const [name, dir] of [
		['ooxml-core', 'src/core'],
		['ooxml-ui', 'src/ui'],
	]) {
		const { exports } = JSON.parse(readFileSync(join(ROOT, dir, 'package.json'), 'utf8'));
		for (const [key, value] of Object.entries(exports)) {
			if (!value.import || key.includes('*')) continue;
			const id = key === '.' ? name : `${name}/${key.slice(2)}`;
			assert.ok(existsSync(sourceOf(ROOT, id)), id);
		}
	}
});

test('entries resolve to the module their package build bundles', () => {
	assert.equal(source('ooxml-core'), 'src/core/index.ts');
	assert.equal(source('ooxml-core/opc'), 'src/core/opc/index.ts');
	assert.equal(source('ooxml-core/xml'), 'src/core/xml/public.ts');
	assert.equal(source('ooxml-core/docx/embedded'), 'src/core/docx/embedded.ts');
	assert.equal(source('ooxml-core/pptx/editor/ink'), 'src/core/pptx/editor/ink/index.ts');
	assert.equal(
		source('ooxml-core/pptx/editor/render/clone'),
		'src/core/pptx/editor/render/clone.ts',
	);
	assert.equal(source('#xpath-runtime'), 'src/core/xml/xpath-runtime.ts');
	assert.equal(source('#inkml-runtime'), 'src/core/drawingml/inkml/runtime.ts');
	assert.equal(source('#list-number-formats'), 'src/core/docx/numbering-word-formats.ts');
	assert.equal(source('#live-runtime'), 'src/core/embedding/live-runtime.ts');
	assert.equal(source('#carried-drawings'), 'src/core/docx/carried-drawings.ts');
	assert.equal(source('#moved-drawings'), 'src/core/docx/moved-drawings.ts');
	assert.equal(source('#section-binding'), 'src/core/docx/section-binding.ts');
	assert.equal(
		source('#embedded-workbook-chart'),
		'src/core/xlsx/ui/dialogs/embedded-chart-entry.ts',
	);
	assert.equal(source('ooxml-ui'), 'src/ui/src/index.ts');
	assert.equal(source('ooxml-ui/teams'), 'src/ui/src/teams/index.ts');
	assert.equal(
		source('ooxml-ui/chart-format-locales'),
		'src/ui/src/chart/format-pane-locales/index.ts',
	);
	assert.equal(source('ooxml-ui/pptx/dom'), 'src/ui/src/pptx/dom/index.ts');
	assert.equal(sourceOf(ROOT, 'lit'), undefined);
	assert.equal(sourceOf(ROOT, 'ooxml-core-extra'), undefined);
});

test('the plugin resolves to the forward-slash ids Vite gives the same files', () => {
	// A Windows path would be a second id for a module Vite also reaches by a relative import,
	// and the suite would bundle that module twice (43 modules did, xlsx/index.ts among them).
	const plugin = packageSources(ROOT);
	for (const id of ['ooxml-core/opc', 'ooxml-ui/xlsx', '#xpath-runtime']) {
		const resolved = plugin.resolveId(id);
		assert.ok(!resolved.includes('\\'), resolved);
		assert.equal(resolved, sourceOf(ROOT, id).replaceAll('\\', '/'));
	}
	assert.equal(plugin.resolveId('lit'), undefined);
});

test('the suite builds its VBA sandbox Worker directly from source', async () => {
	const placeholder = join(ROOT, 'src/core/vba/worker-source/bundled.ts');
	const code = await packageSources(ROOT).load(placeholder);
	const assignment = /^export const bundledWorkerSource = (.+);$/u.exec(code);
	assert.ok(assignment);
	const source = JSON.parse(assignment[1]);
	assert.match(source, /postMessage/u);
	assert.doesNotThrow(() => new Script(source));
});

test('component styles load as minified text', async () => {
	const dir = mkdtempSync(join(tmpdir(), 'ooxml-suite-css-'));
	try {
		const file = join(dir, 'button.css');
		writeFileSync(
			file,
			':host {\n\tcolor: var(--office-text);\n}\n\n/* note */\n.a  .b { margin: 0px; }\n',
		);
		const code = await packageSources(ROOT).load(`${file}?raw`);
		const css = JSON.parse(code.replace(/^export default /, '').replace(/;$/, ''));
		assert.equal(css, ':host{color:var(--office-text)}.a .b{margin:0}');
	} finally {
		rmSync(dir, { recursive: true, force: true });
	}
});

test("Excel's command dictionaries carry one language each", async () => {
	const plugin = packageSources(ROOT);
	await plugin.buildStart();
	const locales = join(ROOT, 'src/core/xlsx/ui/locales');
	const english = await plugin.load(join(locales, 'en/commands.ts'));
	const french = await plugin.load(join(locales, 'fr/commands.ts'));
	assert.match(english, /^export const commands = Object\.fromEntries\(\[/);
	assert.match(french, /^import \{ commands as english \} from '\.\.\/en\/commands';/);
	assert.equal(await plugin.load(join(locales, 'en/grid.ts')), undefined);
});

test('shared chunks are named by hash, entries and checked chunks by name', () => {
	const facade = (path) => ({ name: 'x', facadeModuleId: path });
	assert.equal(
		chunkFileNames(facade('/r/src/core/xlsx/ui/locales/zh-CN/index.ts')),
		'suite-assets/xlsx-locale-zh-CN-[hash].js',
	);
	assert.equal(
		chunkFileNames(facade('/r/src/core/xlsx/ui/locales/ja/index.ts')),
		'suite-assets/xlsx-locale-ja-[hash].js',
	);
	assert.equal(
		chunkFileNames(facade('/r/src/core/teams/index.ts')),
		'suite-assets/[name]-[hash].js',
	);
	assert.equal(
		chunkFileNames({ name: 'opc', facadeModuleId: null }),
		'suite-assets/[name]-[hash].js',
	);
	assert.equal(
		chunkFileNames({ name: 'content-types', facadeModuleId: null }),
		'suite-assets/[hash:7].js',
	);
});

test('automation and large editor imports each defer their own dependency list once', () => {
	const plugin = deferredImports();
	for (const entry of [
		'ooxml-core/automation',
		'ooxml-ui/docx/editor',
		'ooxml-ui/xlsx',
		'pptx-vanilla-viewer',
	]) {
		const code = `const load = () => import('${entry}');`;
		const { code: out } = plugin.transform(code, '/r/entry.js');
		assert.equal(
			out,
			`const load = () => import('suite-deferred:${entry}').then((deferred) => deferred.load());`,
		);
		const id = plugin.resolveId('suite-deferred:' + entry);
		const chunk = plugin.load(id);
		assert.equal(chunk, 'export ' + code);
		assert.equal(plugin.transform(chunk, id), undefined);
	}
	assert.equal(plugin.transform("import('ooxml-core/docx')", '/r/a.js'), undefined);
});

test('the metafile converter takes the TIFF decoder of the core', () => {
	const modules = join(ROOT, 'src/core/node_modules');
	const converter = realpathSync(join(modules, 'emf-converter'));
	const chunks = join(converter, 'dist/browser-chunks');
	const chunk = readdirSync(chunks).find((name) => /^tiff-decoder-.*\.mjs$/.test(name));
	const code = readFileSync(join(chunks, chunk), 'utf8');
	const context = { warn: (message) => assert.fail(message) };
	const { transform } = oneTiffDecoder('/r/UTIF.js');
	const { code: out } = transform.call(context, code, join(chunks, chunk));
	assert.ok(out.length < 4000, `${out.length} characters are left`);
	assert.match(out, /import [\w$]+ from "\/r\/UTIF\.js";/);
	assert.match(out, /export\s*\{[\w$]+ as decodeTiff\}/);
	assert.equal(transform.call(context, code, '/r/other.mjs'), undefined);
	// Both have to be the same release.
	const { version } = JSON.parse(readFileSync(join(modules, 'utif/package.json'), 'utf8'));
	const { devDependencies } = JSON.parse(readFileSync(join(converter, 'package.json'), 'utf8'));
	assert.equal(devDependencies.utif, version);
});

test('workers become entries of the page build and preload nothing', () => {
	const { plugin, modulePreload, isWorkerEntry } = suiteWorkers();
	const emitted = [];
	const context = { emitFile: (file) => (emitted.push(file), `ref${emitted.length}`) };
	const importer = join(ROOT, 'src/ui/src/visio/worker-parser.ts');
	const code =
		"const w = () => new Worker(new URL('./parse-worker.js', import.meta.url), { type: 'module' });";
	const { code: out } = plugin.transform.call(context, code, importer);
	assert.equal(
		out,
		"const w = () => new Worker(new URL(import.meta.ROLLUP_FILE_URL_ref1), { type: 'module' });",
	);
	const worker = join(ROOT, 'src/ui/src/visio/parse-worker.ts');
	assert.deepEqual(emitted, [{ type: 'chunk', id: worker, name: 'parse-worker' }]);
	assert.ok(isWorkerEntry(worker));
	const bundle = {
		'suite-assets/parse-worker-1.js': {
			type: 'chunk',
			facadeModuleId: worker,
			fileName: 'suite-assets/parse-worker-1.js',
			imports: ['suite-assets/shared.js'],
			dynamicImports: [],
		},
		'suite-assets/shared.js': {
			type: 'chunk',
			facadeModuleId: null,
			fileName: 'suite-assets/shared.js',
			imports: [],
			dynamicImports: ['suite-assets/lazy.js'],
		},
		'suite-assets/main.js': {
			type: 'chunk',
			facadeModuleId: '/r/main.js',
			fileName: 'suite-assets/main.js',
			imports: ['suite-assets/shared.js'],
			dynamicImports: ['suite-assets/lazy.js'],
		},
	};
	plugin.generateBundle.handler({}, bundle);
	const deps = ['suite-assets/a.js'];
	const resolveFor = (hostId) =>
		modulePreload.resolveDependencies('suite-assets/lazy.js', deps, { hostId, hostType: 'js' });
	assert.deepEqual(resolveFor('suite-assets/shared.js'), []);
	assert.deepEqual(resolveFor('suite-assets/main.js'), deps);
	assert.equal(plugin.transform.call(context, 'new Worker(url)', importer), undefined);
});

test('a lazy import lists only the chunks its own chunk has not loaded', () => {
	const { plugin, missing } = withoutLoadedChunks();
	const chunk = (...imports) => ({ type: 'chunk', imports });
	plugin.generateBundle.handler(
		{},
		{ 'main.js': chunk('a.js'), 'a.js': chunk('b.js', 'main.js'), 'b.js': chunk() },
	);
	const deps = ['lazy.js', 'b.js', 'c.js', 'a.js', 'lazy.css'];
	assert.deepEqual(missing(deps, 'main.js'), ['lazy.js', 'c.js', 'lazy.css']);
	assert.deepEqual(missing(deps, 'b.js'), ['lazy.js', 'c.js', 'a.js', 'lazy.css']);
});

test('the suite has every part of the AI SDK that the assistant uses', () => {
	const folder = join(ROOT, 'src/ui/src/pptx/ai');
	const used = readdirSync(folder, { recursive: true })
		.filter((file) => file.endsWith('.ts') && !file.endsWith('.test.ts'))
		.flatMap((file) => [...readFileSync(join(folder, file), 'utf8').matchAll(/\bsdk\.(\w+)/g)])
		.map(([, name]) => name);
	assert.deepEqual([...new Set(used)].sort(), AI_SDK_NAMES);
});
