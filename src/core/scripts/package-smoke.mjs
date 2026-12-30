// Packs the built package, installs the tarball into a clean project and imports every entry
// point the way a consumer would (ESM `import`, and CJS `require` where the entry declares one).
// Run after `bun run build`. Uses `npm pack`/`npm install` only, so it behaves the same on every OS.
// Then bundles every browser entry for the browser and fails if one reaches a Node-only module.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { copyFile, mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { assertNoNodeOnlyModules } from '../../../scripts/checks/browser-bundle-guard.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const manifest = JSON.parse(await readFile(path.join(root, 'package.json'), 'utf8'));
const work = await mkdtemp(path.join(tmpdir(), 'ooxml-core-smoke-'));
const npmCli =
	process.platform === 'win32'
		? path.join(path.dirname(process.execPath), 'node_modules', 'npm', 'bin', 'npm-cli.js')
		: undefined;
const npm = 'npm';
const run = (command, args, cwd) => {
	const executable = command === 'npm' && npmCli ? process.execPath : command;
	const executableArgs = command === 'npm' && npmCli ? [npmCli, ...args] : args;
	const result = spawnSync(executable, executableArgs, {
		cwd,
		encoding: 'utf8',
		// npm pack --json lists every file; the complete manifest can exceed Node's 1 MiB default.
		maxBuffer: 16 * 1024 * 1024,
	});
	if (result.error)
		throw new Error(`${command} failed to run: ${result.error.message}`, { cause: result.error });
	if (result.status !== 0)
		throw new Error(`${command} ${args.join(' ')} failed\n${result.stdout}\n${result.stderr}`);
	return result.stdout;
};

try {
	const packed = JSON.parse(
		run(npm, ['pack', '--json', '--ignore-scripts', '--pack-destination', work], root),
	)[0];
	const files = new Set(packed.files.map((entry) => entry.path));
	for (const required of ['LICENSE', 'NOTICE', 'README.md', 'dist/index.mjs', 'dist/index.d.ts'])
		assert(files.has(required), `the package is missing ${required}`);
	assert(
		![...files].some((file) => /__tests__|\.test\.|fixtures\/|test-support\//.test(file)),
		'tests or fixtures were packed',
	);
	assert(
		!JSON.stringify(manifest.dependencies).includes('file:'),
		'a runtime dependency uses file:',
	);

	// The legacy .doc and .xls loaders, the package encryption (its CFB container), the Outlook
	// message reader and the PDF reader (its AES primitives) inline ole2: consumers must not need it.
	for (const file of [
		'dist/crypto/index.mjs',
		'dist/crypto/index.cjs',
		'dist/office-object/index.mjs',
		'dist/office-object/index.cjs',
		'dist/email/index.mjs',
		'dist/email/index.cjs',
		'dist/docx/load/index.mjs',
		'dist/docx/load/index.cjs',
		'dist/pdf/index.mjs',
		'dist/pdf/index.cjs',
		'dist/pdf/write/index.mjs',
		'dist/pdf/write/index.cjs',
		'dist/docx/pdf-convert/index.mjs',
		'dist/docx/pdf-convert/index.cjs',
		'dist/docx/pdf-export/index.mjs',
		'dist/docx/pdf-export/index.cjs',
		'dist/docx/pdf-import/index.mjs',
		'dist/docx/pdf-import/index.cjs',
		'dist/xlsx/load/index.mjs',
		'dist/xlsx/load/index.cjs',
		'dist/xlsx/ods/index.mjs',
		'dist/xlsx/ods/index.cjs',
		'dist/xlsx/xlsb/index.mjs',
		'dist/xlsx/xlsb/index.cjs',
		'dist/xlsx/links/index.mjs',
		'dist/xlsx/links/index.cjs',
	]) {
		assert(files.has(file), `the package is missing ${file}`);
		const text = await readFile(path.join(root, file), 'utf8');
		assert(!/(?:from|require\()\s*['"]@christophervr\/ole2/.test(text), `${file} imports ole2`);
	}
	assert(!('@christophervr/ole2' in (manifest.dependencies ?? {})), 'ole2 must stay inlined');
	// The VBA entries inline the interpreter (and the project model ole2's VBA codec): a page that
	// never runs a macro installs neither, and the Worker script must be self-contained.
	for (const file of [
		'dist/vba/index.mjs',
		'dist/vba/index.cjs',
		'dist/vba/worker/index.mjs',
		'dist/vba/worker/index.cjs',
		'dist/vba/worker-source/index.mjs',
		'dist/vba/run/excel/index.mjs',
		'dist/vba/run/excel/index.cjs',
		'dist/vba/run/excel-edits/index.mjs',
		'dist/vba/run/excel-edits/index.cjs',
	]) {
		assert(files.has(file), `the package is missing ${file}`);
		const text = await readFile(path.join(root, file), 'utf8');
		assert(
			!/(?:from|require\()\s*['"](?:@christophervr\/ole2|vba-interpreter)/.test(text),
			`${file} imports ole2 or vba-interpreter`,
		);
	}
	// Excel's host parts load on their own and take VbaHostError from the run entry, so the run
	// entry must not reach them and they must not carry a second copy of the class.
	for (const file of ['dist/vba/run/index.mjs', 'dist/vba/run/index.cjs']) {
		const text = await readFile(path.join(root, file), 'utf8');
		// A bundler comment names the source file `vba/run/excel-values.ts`; an import or a
		// reference to the entry would be `vba/run/excel'`, `vba/run/excel/` or `excelHostExtras`.
		assert(
			!/vba\/run\/excel(?:-edits)?(?:['"/]|\/index)|excelHostExtras|excelEditExtras/.test(text),
			`${file} reaches vba/run/excel`,
		);
	}
	for (const file of ['dist/vba/run/excel/index.mjs', 'dist/vba/run/excel-edits/index.mjs']) {
		const excelEntry = await readFile(path.join(root, file), 'utf8');
		assert(
			/from\s*["']ooxml-core\/vba\/run["']/.test(excelEntry) &&
				!/class VbaHostError/.test(excelEntry),
			`${file} must import VbaHostError from ooxml-core/vba/run`,
		);
	}
	assert(
		!('vba-interpreter' in (manifest.dependencies ?? {})),
		'vba-interpreter must stay inlined',
	);

	await writeFile(
		path.join(work, 'package.json'),
		JSON.stringify({ private: true, type: 'module' }),
	);
	run(
		npm,
		[
			'install',
			'--ignore-scripts',
			'--no-audit',
			'--no-fund',
			'--package-lock=false',
			// The optional peers some entry points import (signatures, canvas rasterisation).
			...Object.entries(manifest.peerDependencies ?? {}).map(([name, range]) => `${name}@${range}`),
			path.join(work, packed.filename),
		],
		work,
	);

	const subpaths = Object.keys(manifest.exports)
		.filter((entry) => !entry.endsWith('/cli'))
		.flatMap((entry) => {
			if (!entry.includes('*')) return [entry];
			const target = manifest.exports[entry].import.slice(2);
			const [prefix, suffix] = target.split('*');
			return [...files]
				.filter((file) => file.startsWith(prefix) && file.endsWith(suffix))
				.map((file) => entry.replaceAll('*', file.slice(prefix.length, -suffix.length)));
		});
	const checks = subpaths
		.map((entry) => {
			const specifier = path.posix.join(manifest.name, entry === '.' ? '' : entry);
			const exported =
				manifest.exports[entry] ??
				Object.entries(manifest.exports).find(
					([key]) => key.includes('*') && entry.startsWith(key.split('*')[0]),
				)?.[1];
			const declaresRequire = typeof exported === 'object' && 'require' in exported;
			return [
				`assert.ok(Object.keys(await import('${specifier}')).length > 0 || ${!manifest.exports[entry]}, '${specifier} has no exports');`,
				declaresRequire
					? `assert.ok(Object.keys(require('${specifier}')).length > 0 || ${!manifest.exports[entry]}, '${specifier} (cjs) has no exports');`
					: '',
			].join('\n');
		})
		.join('\n');
	await mkdir(path.join(work, 'check'), { recursive: true });
	await writeFile(
		path.join(work, 'consumer.mjs'),
		`import assert from 'node:assert/strict';\nimport { createRequire } from 'node:module';\nconst require = createRequire(import.meta.url);\n${checks}\n
// XML can cross a bundle boundary before another reader serializes it.
const esmXml = await import('${manifest.name}/xml');
const cjsXml = require('${manifest.name}/xml');
for (const [reader, writer] of [[esmXml, cjsXml], [cjsXml, esmXml]]) {
 const xml = '<root><data>42</data></root>';
 const doc = reader.parseLiteDocument(xml, { recordSpans: true });
 assert.equal(writer.buildXml(doc), xml);
 assert.equal(writer.buildXml(doc.documentElement), xml);
 assert.equal(writer.sliceSourceXml(doc.documentElement), xml);
}
// Exercise the lazy tools in both module formats.
for (const load of [(s) => import(s), async (s) => require(s)]) {
 const slides = await load('${manifest.name}/pptx');
 const draft = await slides.createPresentationFromOutline(['line', 'column', 'bar'].map(type => ({
  title: 'Orders', chart: { type, categories: ['May', 'June'], series: [{ name: 'Orders', values: [26, 43] }] },
 })));
 const review = await slides.inspectPresentationText(draft, { includeData: true });
 assert.equal(review.slides.length, 3);
 for (const slide of review.slides)
  assert.deepEqual(slide.elements.find(e => e.chart).chart.series[0].values, [26, 43]);
 const ui = await load('${manifest.name}/docx/ui');
 const references = await ui.loadWordReferences();
 const runs = references.referenceFieldRuns('BIBLIOGRAPHY', [{ text: 'Example' }]);
 assert.equal(runs[3].text, 'Example');
 assert.equal(runs[4].fieldChar, 'end');
 const tableTools = await ui.loadWordTableTools();
 assert.ok(tableTools.TABLE_STYLE_PRESETS.some(({ id }) => id === 'GridTable4-Accent1'));
 const sections = await ui.loadRepeatingSections();
 assert.equal(sections.placeholderPicturePng()[1], 0x50);
 const math = await load('${manifest.name}/math');
 const equations = await math.loadEquationTools();
 assert.match(equations.buildUpEquation('a/b', 'unicode', false), /<m:f>/);
 assert.equal(equations.EQUATION_STRUCTURES.length, 11);
 // The list number formats beyond the Western ones load through the package's own import map.
 const word = await load('${manifest.name}/docx');
 await word.loadListNumberFormats();
 assert.equal(word.formatListNumber('hebrew1', 15), 'טו');
 assert.equal(word.formatListNumber('custom', 2, 'α, β, γ, ...'), 'β');
}
const Y = await import('yjs');
for (const load of [(s) => import(s), async (s) => require(s)]) {
 const overlay = await load('${manifest.name}/pptx/editor/render/collaboration-overlay');
 assert.equal(typeof overlay.openPptxOverlay, 'function');
 const sync = await load('${manifest.name}/pptx/editor/render/collaboration-sync');
 const leases = await load('${manifest.name}/pptx/editor/render/collaboration-text-lease');
 const reconcile = await load('${manifest.name}/pptx/editor/render/collaboration-reconcile');
 const doc = new Y.Doc();
 const factories = { createMap: () => new Y.Map(), createArray: () => new Y.Array(), createText: () => new Y.Text() };
 const element = { id: 'text', type: 'text', x: 0, y: 0, width: 100, height: 20, text: 'before', textSegments: [{ text: 'before', style: {} }] };
 const slides = [{ id: 'slide', slideNumber: 1, elements: [element] }];
 sync.writeSlidesToYDoc(slides, doc, factories);
 const target = doc.getArray(sync.YDOC_SLIDES_KEY).get(0).get('elements').get(0);
 let checked = 0;
 const release = leases.registerCollaborationTextLease(target, () => { checked++; return false; });
 reconcile.reconcileSlidesInYDoc([{ ...slides[0], elements: [{ ...element, text: 'after', textSegments: [{ text: 'after', style: {} }] }] }], doc, factories);
 assert.equal(checked, 1, 'public editor entries must share collaboration leases');
 release(); doc.destroy();
}
console.log('all entry points import');\n`,
	);
	console.log(run('node', ['consumer.mjs'], work).trim());
	const visioSmoke = 'visio-embedded-chart-smoke.mjs';
	await copyFile(new URL(visioSmoke, import.meta.url), path.join(work, visioSmoke));
	run('node', [visioSmoke], work);
	run('node', [visioSmoke, '--missing-reader'], work);
	console.log('Visio embedded chart loading and missing-reader diagnostics pass');
	const mergeSmoke = 'docx-merge-smoke.mjs';
	await copyFile(new URL(mergeSmoke, import.meta.url), path.join(work, mergeSmoke));
	run('node', [mergeSmoke], work);
	console.log('Word merge fields fill and save through every entry pairing (ESM and CJS)');
	const controlsSmoke = 'docx-content-controls-smoke.mjs';
	await copyFile(new URL(controlsSmoke, import.meta.url), path.join(work, controlsSmoke));
	run('node', [controlsSmoke], work);
	console.log('Word content controls fill and save through every entry pairing (ESM and CJS)');
	const seedSmoke = 'pptx-package-seed-smoke.mjs';
	await copyFile(new URL(seedSmoke, import.meta.url), path.join(work, seedSmoke));
	run('node', [seedSmoke], work);
	console.log(
		'PowerPoint pictures are shared by package path through every entry pairing (ESM and CJS)',
	);

	// A web host bundles the package for the browser, with no Node fallbacks: no browser entry may
	// reach a Node built-in or a Node-only package (the Node-only subpaths are skipped).
	const browserEntries = await assertNoNodeOnlyModules({ root: work, packages: [manifest.name] });
	console.log(`${browserEntries} browser entries reach no Node-only module`);
} finally {
	await rm(work, { recursive: true, force: true });
}
