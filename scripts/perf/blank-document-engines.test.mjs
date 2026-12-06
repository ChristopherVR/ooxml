/**
 * A blank document must not download the engines it does not use. Each product's editor entry is
 * bundled from source the way the suite compiles it, split at its dynamic imports, and the files
 * the entry loads before any of those imports run must not carry the listed engines: they load
 * when a document has one, or when one is inserted, or (collaboration) when a document is shared.
 */
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { dirname, join, relative, resolve } from 'node:path';
import { before, test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { packageSources } from '../suite/suite-source.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

/**
 * For each of `entries`, every source module with code in the chunks it loads statically (before
 * any of its dynamic imports runs), bundled in one build by the suite's bundler with the suite's
 * package resolution.
 */
async function staticModules(entries) {
	const application = createRequire(join(ROOT, 'viewers/office-suite/package.json'));
	const { build } = await import(pathToFileURL(application.resolve('vite')).href);
	const result = await build({
		configFile: false,
		logLevel: 'silent',
		root: ROOT,
		publicDir: false,
		plugins: [packageSources(ROOT)],
		// The suite's aliases for the PowerPoint viewer (scripts/suite/bundle-suite.mjs).
		resolve: {
			alias: [
				{
					find: /^pptx-vanilla-viewer$/,
					replacement: join(ROOT, 'viewers/pptx/packages/vanilla/src/viewer/PptxViewer.ts'),
				},
				{
					find: /^pptx-viewer-core$/,
					replacement: join(ROOT, 'viewers/pptx/packages/core/src/index.ts'),
				},
			],
		},
		build: {
			write: false,
			target: 'es2022',
			modulePreload: false,
			rolldownOptions: {
				input: entries.map((entry) => join(ROOT, entry)),
				preserveEntrySignatures: 'strict',
			},
		},
	});
	const chunks = new Map(
		[result]
			.flat()
			.flatMap((output) => output.output)
			.filter((chunk) => chunk.type === 'chunk')
			.map((chunk) => [chunk.fileName, chunk]),
	);
	const name = (id) => relative(ROOT, id.replace(/\?.*$/, '')).replaceAll('\\', '/');
	const out = new Map();
	for (const entry of entries) {
		const start = [...chunks.values()].find(
			(chunk) => chunk.isEntry && chunk.facadeModuleId && name(chunk.facadeModuleId) === entry,
		);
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
				if (renderedLength > 0) modules.add(name(id));
		out.set(entry, modules);
	}
	return out;
}

/**
 * The modules of the SmartArt area a document without SmartArt may load: the English UI strings,
 * the SmartArt Design command list (the contextual tab is built with the ribbon) and what reading
 * a drawing's host markup takes (relationship ids and types, the generated-drawing notice), and
 * the theme style resolver Word paints a saved drawing with.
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
		'drawing-theme',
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
	// The TIFF decoder (pixels and PNG): a reader inspects a TIFF picture without it.
	'the TIFF decoder': /^src\/core\/drawingml\/tiff-(?:decode|color)\.ts$/,
	// The Google Fonts catalogue and the measured look-alikes: only requesting webfonts reads them,
	// and Word, Excel and Visio request none until the reader or host turns downloads on.
	'the Google Fonts catalogue':
		/^src\/core\/text\/webfonts\/(?:google-fonts-catalogue|look-alikes)\.ts$/,
	// Word's SmartArt reader and writers.
	'the Word SmartArt reader and writers':
		/^src\/core\/docx\/diagram-(?:resolve|save|cache|edit|data-xml)\.ts$/,
	'the collaboration runtime':
		/\/node_modules\/(?:yjs|y-protocols|y-prosemirror|prosemirror-collab|lib0)\/|^src\/core\/collab\/(?:session|codec|embedding|transport-provider|provider-guard)\.ts$/,
	"Word's collaboration bindings":
		/^src\/core\/docx\/ui\/(?:collaboration|yjs-collaboration|yjs-presence|yjs-comments|yjs-media)\.ts$/,
	'the chart editor': /^src\/core\/chart\/edit\/(?:intent|series|type)\./,
	'the symbol face data': /^src\/ui\/src\/fonts\/assets\/symbol-fallback-data/,
	// PowerPoint's chart drawing and on-canvas chart editing (`src/ui/src/pptx/dom/chart-engine.ts`)
	// and its 3D chart scenes (the guarded `three` import of the 3D view aside).
	'the PowerPoint chart engine':
		/^src\/ui\/src\/pptx\/(?:dom\/elements\/chart(?:-svg|-editable|-title-editor)?|render\/chart-3d-(?!three-loader)[a-z-]+)\.ts$/,
	// The preset shape definitions and their evaluator (the shape names alone are light).
	'the preset shape geometry':
		/^src\/core\/geometry\/preset-(?:shape-(?:definitions|evaluator|exact-dsl)|text-rect|connection-sites)/,
	// Excel's SmartArt reader of the diagram parts and its engine (edits and part writers).
	'the Excel SmartArt reader and engine':
		/^src\/core\/xlsx\/(?:read\/smart-art-resolve|smart-art-kit|edit\/smart-art|write\/smart-art)\.ts$/,
};

const PRODUCTS = {
	// The suite loads Word through `ooxml-ui/docx/editor`, which leaves collaboration out.
	Word: {
		entry: 'src/ui/src/docx/editor.ts',
		absent: [
			'the chart painter',
			'the chart reader',
			'the chart writer',
			'the SmartArt engine',
			'the SmartArt UI',
			'the Word SmartArt reader and writers',
			'the chart editing elements',
			'the collaboration runtime',
			"Word's collaboration bindings",
			'the Google Fonts catalogue',
		],
	},
	Excel: {
		entry: 'src/ui/src/xlsx/index.ts',
		absent: [
			'the chart painter',
			'the chart reader',
			'the chart writer',
			'the chart editor',
			'the SmartArt engine',
			'the preset shape geometry',
			'the Excel SmartArt reader and engine',
			'the collaboration runtime',
			'the Google Fonts catalogue',
		],
	},
	PowerPoint: {
		entry: 'viewers/pptx/packages/vanilla/src/viewer/PptxViewer.ts',
		absent: ['the collaboration runtime', 'the symbol face data', 'the PowerPoint chart engine'],
	},
	Visio: {
		entry: 'src/ui/src/visio/index.ts',
		absent: [
			'the chart painter',
			'the chart reader',
			'the chart writer',
			'the legacy binary readers',
			'the chart editing elements',
			'the collaboration runtime',
			'the TIFF decoder',
			'the Google Fonts catalogue',
		],
	},
	// A drawing is read in the parse worker, which loads the .vsd reader only for a .vsd file and
	// the chart reader only for a drawing with an embedded chart.
	'Visio (parse worker)': {
		entry: 'src/ui/src/visio/parse-worker.ts',
		absent: ['the chart painter', 'the chart reader', 'the legacy binary readers'],
	},
};

let built;
before(async () => {
	built = await staticModules(Object.values(PRODUCTS).map(({ entry }) => entry));
});

for (const [product, { entry, absent }] of Object.entries(PRODUCTS))
	test(`a blank ${product} document loads none of the engines it does not use`, () => {
		const inputs = [...built.get(entry)];
		for (const engine of absent) {
			const found = inputs.filter((input) => ENGINES[engine].test(input));
			assert.deepEqual(found, [], `${product} loads ${engine} up front`);
		}
	});
