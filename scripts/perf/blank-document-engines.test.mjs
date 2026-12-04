/**
 * A blank document must not download the engines it does not use. Each product's editor entry is
 * bundled from source the way the suite compiles it, split at its dynamic imports, and the files
 * the entry loads before any of those imports run must not carry the listed engines: they load
 * when a document has one, or when one is inserted.
 */
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { dirname, join, relative, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { packageSources } from '../suite/suite-source.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

/**
 * Every source module with code in the chunks `entry` loads statically (before any of its dynamic
 * imports runs), bundled by the suite's bundler with the suite's package resolution.
 */
async function staticModules(entry) {
	const application = createRequire(join(ROOT, 'viewers/office-suite/package.json'));
	const { build } = await import(pathToFileURL(application.resolve('vite')).href);
	const result = await build({
		configFile: false,
		logLevel: 'silent',
		root: ROOT,
		publicDir: false,
		plugins: [packageSources(ROOT)],
		build: {
			write: false,
			target: 'es2022',
			modulePreload: false,
			rolldownOptions: { input: join(ROOT, entry), preserveEntrySignatures: 'strict' },
		},
	});
	const chunks = new Map(
		[result]
			.flat()
			.flatMap((output) => output.output)
			.filter((chunk) => chunk.type === 'chunk')
			.map((chunk) => [chunk.fileName, chunk]),
	);
	const start = [...chunks.values()].find((chunk) => chunk.isEntry);
	assert.ok(start, `no chunk for ${entry}`);
	const seen = new Set();
	const queue = [start.fileName];
	while (queue.length) {
		const file = queue.shift();
		if (seen.has(file) || !chunks.has(file)) continue;
		seen.add(file);
		queue.push(...chunks.get(file).imports);
	}
	const modules = new Set();
	for (const file of seen)
		for (const [id, { renderedLength }] of Object.entries(chunks.get(file).modules))
			if (renderedLength > 0)
				modules.add(relative(ROOT, id.replace(/\?.*$/, '')).replaceAll('\\', '/'));
	return modules;
}

/**
 * The modules of the SmartArt area a document without SmartArt may load: the English UI strings,
 * the SmartArt Design command list (the contextual tab is built with the ribbon) and what reading
 * a drawing's host markup takes (relationship ids and types, the generated-drawing notice).
 */
const SMARTART_LIGHT = new Set(
	[
		'strings/en',
		'strings/en-all',
		'strings/gallery',
		'edit/design-commands',
		'attributes',
		'cache-metadata',
		'dom',
		'relationships',
	].map((name) => `src/core/diagram/${name}.ts`),
);

/** Engines by the source folders that make them up. */
const ENGINES = {
	// The painter's modules (`chart-svg-util`, the formatting helpers the chart panes share, aside).
	'the chart painter': /^src\/core\/chart\/render\/chart-svg(?!-util\.ts$)/,
	'the chart reader': /^src\/core\/chart\/parse-space/,
	'the chart writer': /^src\/core\/chart\/write-space/,
	// ole2's format dispatcher and the binary document models it builds (.vsd, .doc, .xls, .ppt).
	'the legacy binary readers': /@christophervr\/ole2\/dist\/(?:ole2|vsd|doc|xls|ppt)-document\.js$/,
	// The layout engine, loader, writers, catalogue and translations of `ooxml-core/diagram`.
	'the SmartArt engine': {
		test: (input) => input.startsWith('src/core/diagram/') && !SMARTART_LIGHT.has(input),
	},
	// The shared SmartArt elements and Word's SmartArt UI (`smartart-kit.ts`).
	'the SmartArt UI':
		/^src\/ui\/src\/(?:smartart\/|docx\/smartart-(?:kit|controller|view|commands|dialog|format-galleries)\.ts)/,
	// The chart Format pane and Edit Data elements (`registerControls` leaves them to the chart UI).
	'the chart editing elements': /^src\/ui\/src\/chart\/(?:format-pane|data-sheet)\.(?:ts|css)$/,
	// Word's SmartArt reader and writers.
	'the Word SmartArt reader and writers':
		/^src\/core\/docx\/diagram-(?:resolve|save|cache|edit|data-xml)\.ts$/,
};

const PRODUCTS = {
	Word: {
		entry: 'src/ui/src/docx/index.ts',
		absent: [
			'the chart painter',
			'the chart reader',
			'the chart writer',
			'the SmartArt engine',
			'the SmartArt UI',
			'the Word SmartArt reader and writers',
			'the chart editing elements',
		],
	},
	Visio: {
		entry: 'src/ui/src/visio/index.ts',
		absent: [
			'the chart painter',
			'the chart reader',
			'the chart writer',
			'the legacy binary readers',
			'the chart editing elements',
		],
	},
	// A drawing is read in the parse worker, which loads the .vsd reader only for a .vsd file and
	// the chart reader only for a drawing with an embedded chart.
	'Visio (parse worker)': {
		entry: 'src/ui/src/visio/parse-worker.ts',
		absent: ['the chart painter', 'the chart reader', 'the legacy binary readers'],
	},
};

for (const [product, { entry, absent }] of Object.entries(PRODUCTS))
	test(`a blank ${product} document loads none of the engines it does not use`, async () => {
		const inputs = [...(await staticModules(entry))];
		for (const engine of absent) {
			const found = inputs.filter((input) => ENGINES[engine].test(input));
			assert.deepEqual(found, [], `${product} loads ${engine} up front`);
		}
	});
