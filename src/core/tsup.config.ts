import { existsSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { dirname, posix, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig, type Options } from 'tsup';
import { withLazyEntries } from './scripts/lazy-entries';
import { withSharedAreaEntries } from './scripts/shared-area-entries';
import { staticInnerImports } from './scripts/static-inner-imports';
import { stripComments } from './scripts/strip-comments';
import {
	vbaEntries,
	vbaExcelEntry,
	vbaMacrosEntry,
	vbaOpcEntry,
	vbaRunClasses,
	vbaWorkerSource,
} from './scripts/vba-entries';
import { xlsxCjsLocaleImports, xlsxCommandLocales } from './scripts/xlsx-command-locales';

const pdfEntries = {
	'docx/pdf-convert/index': 'docx/pdf-convert/index.ts',
	'docx/pdf-import/index': 'docx/pdf-import/index.ts',
	'pdf/index': 'pdf/index.ts',
};
// The PDF writer and Word's Save as PDF are built apart from the reader, so the reader's entries keep
// only what they use. They import the areas they build on by name (`sibling-entries` below), so a
// host that already loads `ooxml-core/docx` or `ooxml-core/docx/layout` shares that copy, and the
// XML parser the writer reads SVG with when there is no DOMParser stays an entry loaded on first use.
const pdfWriteEntries = {
	'docx/pdf-export/index': 'docx/pdf-export/index.ts',
	'pdf/write/index': 'pdf/write/index.ts',
};
const xlsxPdfEntry = { 'xlsx/pdf-export/index': 'xlsx/pdf-export/index.ts' };
const emailEntry = { 'email/index': 'email/index.ts' };
const officeObjectEntry = { 'office-object/index': 'office-object/index.ts' };
const coreRoot = dirname(fileURLToPath(import.meta.url));
/** The published areas a relative import in the PDF writer (and in embedded objects) resolves to. */
const SIBLING_ENTRIES = [
	'docx',
	'docx/layout',
	'drawingml',
	'drawingml/text-warp',
	'text',
	'opc',
	'geometry',
	'digest',
	'xlsx',
	'chart',
	'visio',
];

const sharedPdfWriter: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'shared-pdf-writer',
	setup(build) {
		build.onResolve({ filter: /^\./ }, (args) => {
			const target = resolve(args.resolveDir, args.path);
			const area = relative(coreRoot, target).split(sep).join('/');
			const importer = relative(coreRoot, args.importer).split(sep).join('/');
			if (importer.startsWith('pdf/write/')) return undefined;
			if (area === 'pdf/write' || (area.startsWith('pdf/write/') && existsSync(`${target}.ts`)))
				return { path: 'ooxml-core/pdf/write', external: true };
			return undefined;
		});
	},
};

/**
 * What the PDF writer loads on demand for an SVG page (`pdf/write/pdf-svg-on-demand.ts`) are chunks
 * that take the rest of the writer from its own entry, which has loaded by then. Importing the
 * modules themselves would split the entry into the parts they share, which costs every host more
 * than the chunks save.
 */
const pdfWriteOnDemand: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'pdf-write-on-demand',
	setup(build) {
		build.onResolve({ filter: /^\.\/pdf-/ }, (args) =>
			/[\\/]pdf[\\/]write[\\/]pdf-svg-(?:directed|letters|regions|text-layer)\.ts$/.test(
				args.importer,
			)
				? { path: 'ooxml-core/pdf/write', external: true }
				: undefined,
		);
	},
};

/** Zod's `z` holds its messages in 60 languages. The tools give them in English, its default. */
const zodInEnglish: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'zod-in-english',
	setup(build) {
		build.onLoad({ filter: /[\\/]zod[\\/]v4[\\/]locales[\\/]index\.js$/ }, () => ({
			contents: "export { default as en } from './en.js';",
		}));
	},
};

/** The e-mail printer appends attached Office files with the areas' own entries, loaded on demand. */
const emailEngines: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'email-engines',
	setup(build) {
		build.onResolve({ filter: /^\.\.\/(?:docx|xlsx)\/(?:load|pdf-export)\/index$/ }, (args) =>
			args.kind === 'dynamic-import'
				? { path: `ooxml-core/${args.path.slice(3, -6)}`, external: true }
				: undefined,
		);
	},
};

/**
 * The parts of the e-mail printer that load on demand are made to import the entry, which has loaded
 * by then. What they share with it is then one chunk; else esbuild splits the entry into a file for
 * each set of parts that use the same modules, which every reader of mail would download.
 */
const emailPartsShareEntry: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'email-parts-share-entry',
	setup(build) {
		build.onLoad(
			{ filter: /[\\/]email[\\/](?:append-files|grid-layout|html-document|pdf-render)\.ts$/ },
			async ({ path }) => ({
				contents: `${await readFile(path, 'utf8')}\nexport { parseEmail as entry } from './index';\n`,
				loader: 'ts',
			}),
		);
	},
};

const siblingEntries: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'sibling-entries',
	setup(build) {
		build.onResolve({ filter: /^\./ }, (args) => {
			const target = resolve(args.resolveDir, args.path);
			const area = relative(coreRoot, target).split(sep).join('/');
			const entry = area.replace(/\/index$/, '');
			if (SIBLING_ENTRIES.includes(entry)) return { path: `ooxml-core/${entry}`, external: true };
			return undefined;
		});
	},
};

/**
 * The layout entry shares the chart renderer and preset geometry with the other product entries.
 */
const layoutSharedAreas: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'layout-shared-areas',
	setup(build) {
		build.onResolve({ filter: /^\./ }, (args) => {
			const area = relative(coreRoot, resolve(args.resolveDir, args.path)).split(sep).join('/');
			if (area === 'chart/index' || area === 'chart') {
				return { path: 'ooxml-core/chart', external: true };
			}
			if (area === 'geometry/preset-shape-evaluator') {
				return { path: 'ooxml-core/geometry/preset-shapes', external: true };
			}
			return undefined;
		});
	},
};

/**
 * Word loads its chart engine on demand (`docx/chart-engine.ts`, `parse.ts`, `save.ts`,
 * `part-relationships.ts`), and its SmartArt reader and writers (`parse.ts`, `save.ts`,
 * `part-relationships.ts`) only for a document with a diagram, which splits those engines off in
 * the split builds. A build that does not split would wrap every module behind those imports for
 * lazy evaluation and keep whole barrels it reaches, so there the imports stay static, as before:
 * the engines are in that bundle anyway. The `altChunk` and rich comment readers follow. Compare follows the same rule: its already-async public
 * entry loads the comparison engine on first use, without lifting shared dependency wrappers into
 * the non-splitting layout and UI packages. The accessibility checker and the three-way merge do
 * too.
 */
const DOCX_LAZY_LOADERS =
	/[\\/]docx[\\/](?:(?:accessibility|chart-engine|merge-snapshots-loader|parse|save|part-relationships)\.ts|compare[\\/]index\.ts)$/;
const docxLazyEnginesInline: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'docx-lazy-engines-inline',
	setup(build) {
		if (build.initialOptions.splitting) return;
		build.onLoad({ filter: DOCX_LAZY_LOADERS }, async ({ path }) => {
			const source = await readFile(path, 'utf8');
			const modules: string[] = [];
			const contents = source.replace(
				/(?<!typeof )import\('(\.\/(?:accessibility-check|chart(?:-paint|-save)?|diagram-(?:resolve|save|cache|data-xml)|compare|merge-snapshots|save|alt-chunks|comment-content|object-labels))'\)/g,
				(_, specifier: string) => {
					modules.push(specifier);
					return `Promise.resolve(__docxChartEngine${modules.length - 1})`;
				},
			);
			const imports = modules.map(
				(specifier, index) => `import * as __docxChartEngine${index} from '${specifier}';\n`,
			);
			return { contents: imports.join('') + contents, loader: 'ts' };
		});
	},
};

/**
 * The ESM builds of the Word UI and layout entries leave the chart painter in a file of its own,
 * which `chart-engine.ts` loads for a document with a chart. Its state is shared by every copy of
 * that module, so one painter serves both entries, and it takes the chart renderer from
 * `ooxml-core/chart`. Everything else they import on demand is in their bundle and stays static.
 */
const docxChartPainterApart: NonNullable<Options['esbuildPlugins']> = [
	staticInnerImports,
	{
		name: 'docx-chart-painter-apart',
		setup(build) {
			build.onResolve({ filter: /^\.\/chart-paint$/ }, (args) =>
				args.kind === 'dynamic-import' ? { path: '../chart-paint.mjs', external: true } : undefined,
			);
		},
	},
];

/**
 * The three-way merge of saved copies (`docx/merge-snapshots-loader.ts`) is a file of its own beside
 * the model entry: as a chunk it would split the package and XML modules it shares with that entry.
 */
const docxMergeApart: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'docx-merge-apart',
	setup(build) {
		build.onResolve({ filter: /^\.\/merge-snapshots$/ }, (args) =>
			args.kind === 'dynamic-import' && /[\\/]docx[\\/]/.test(args.importer)
				? { path: './merge-snapshots.mjs', external: true }
				: undefined,
		);
	},
};

/**
 * `loadDocx` (`parse.ts`) imports Word's writer on the first save, so the loader entry
 * (`docx/load`) and the PDF importer do not download it. The model, embedded and automation entries
 * use `saveDocx` themselves, so the writer is in their bundle anyway: there the import stays static
 * rather than splitting the writer into a chunk of its own beside the entry.
 */
const docxWriterInline: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'docx-writer-inline',
	setup(build) {
		build.onLoad({ filter: /[\\/]docx[\\/]parse\.ts$/ }, async ({ path }) => {
			const source = await readFile(path, 'utf8');
			const contents = source.replace(
				/(?<!typeof )import\('\.\/save'\)/g,
				'Promise.resolve(__docxWriter)',
			);
			return { contents: `import * as __docxWriter from './save';\n${contents}`, loader: 'ts' };
		});
	},
};

/**
 * Visio reads the chart of an embedded workbook on demand (`visio/prepare-embedded.ts` imports
 * the ChartEx fallback and with it the chart reader). As with Word's engine, a build that does not
 * split keeps that import static instead of wrapping the chart modules for lazy evaluation.
 */
const VISIO_CHART_READER = /[\\/]visio[\\/]prepare-embedded\.ts$/;
const visioChartReaderInline: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'visio-chart-reader-inline',
	setup(build) {
		if (build.initialOptions.splitting) return;
		build.onLoad({ filter: VISIO_CHART_READER }, async ({ path }) => {
			const source = await readFile(path, 'utf8');
			const contents = source.replace(
				/import\('\.\/prepare-embedded-chartex'\)/g,
				'Promise.resolve(__visioChartEx)',
			);
			return {
				contents: `import * as __visioChartEx from './prepare-embedded-chartex';\n${contents}`,
				loader: 'ts',
			};
		});
	},
};

/**
 * Excel's engines (`xlsx/chart-kit.ts`, `smart-art-kit.ts`, `geometry-kit.ts`) are dynamic imports
 * of their loaders (`xlsx/*-engine.ts`), so a program compiled from source (the suite) downloads
 * one only for a workbook that holds such an object. The synchronous public APIs of the entries in
 * `XLSX_ENGINE_API_ENTRIES` (`EditSession.addChart`, the shape painters) need them registered, so
 * their builds import them statically, in split builds too: a kit registers itself as it is
 * evaluated, and those entries keep working exactly as before. The other entries that carry Excel
 * code (the loader, collaboration, automation, Visio) only reach them through `loadXlsx` and
 * `saveXlsx`, which load what a workbook needs first, so they stay chunks of their own there (or,
 * in a build that does not split, code that runs on first use). The SmartArt reader's part resolver
 * (`xlsx/read/smart-art-resolve.ts`) is inlined in the same builds: they carry the SmartArt kit
 * anyway, and as a chunk of its own it would only split the OPC and diagram modules it shares.
 */
const XLSX_INLINED_IMPORTS: readonly { file: RegExp; module: string }[] = [
	{
		file: /[\\/]xlsx[\\/](?:chart|smart-art|geometry)-engine\.ts$/,
		module: '(?:chart|smart-art|geometry)-kit',
	},
	{ file: /[\\/]xlsx[\\/]read[\\/]smart-art\.ts$/, module: 'smart-art-resolve' },
];
const moduleBinding = (name: string) => `__${name.replaceAll('-', '_')}`;
const xlsxEngineInline: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'xlsx-engine-inline',
	setup(build) {
		for (const { file, module } of XLSX_INLINED_IMPORTS)
			build.onLoad({ filter: file }, async ({ path }) => {
				const source = await readFile(path, 'utf8');
				const names = new Set<string>();
				const dynamic = new RegExp(`(?<!typeof )import\\('\\./(${module})'\\)`, 'g');
				const contents = source.replace(dynamic, (_, name: string) => {
					names.add(name);
					return `Promise.resolve(${moduleBinding(name)})`;
				});
				const imports = [...names].map(
					(name) => `import * as ${moduleBinding(name)} from './${name}';\n`,
				);
				return { contents: imports.join('') + contents, loader: 'ts' };
			});
	},
};
const XLSX_ENGINE_API_ENTRIES = new Set([
	'index',
	'xlsx/index',
	'xlsx/ui/index',
	'xlsx/embedded-chart',
	'xlsx/pdf-export/index',
]);
/** Adds the plugin above to every build of an entry in `XLSX_ENGINE_API_ENTRIES`. */
const withXlsxEngineInline = (config: Options): Options => {
	const entries = config.entry && !Array.isArray(config.entry) ? Object.keys(config.entry) : [];
	if (!entries.some((name) => XLSX_ENGINE_API_ENTRIES.has(name))) return config;
	return { ...config, esbuildPlugins: [...(config.esbuildPlugins ?? []), xlsxEngineInline] };
};

const xlsxEntries = {
	'xlsx/index': 'xlsx/index.ts',
	'xlsx/ui/index': 'xlsx/ui/index.ts',
	'xlsx/embedded-chart': 'xlsx/ui/dialogs/embedded-chart-entry.ts',
	// OpenDocument Spreadsheet; `xlsx/load` imports it by name on first use.
	'xlsx/ods/index': 'xlsx/ods/index.ts',
};
// The Excel Binary Workbook reader; `xlsx/load` imports it by name on first use. It is bundled on its
// own so the chunks the other Excel entries share are not split again for the code it shares with
// them, which would grow the main entry for a reader few users load. Its own chunks hold what only
// some workbooks need (macros, drawings, pivots, signatures) and the writer.
const xlsbEntry = { 'xlsx/xlsb/index': 'xlsx/xlsb/index.ts' };
const visioEntries = {
	'visio/index': 'visio/index.ts',
	'visio/load/index': 'visio/load/index.ts',
	'visio/ui/index': 'visio/ui/index.ts',
};
const xlsxLocaleEntries = Object.fromEntries(
	['fr', 'de', 'es', 'zh-CN', 'ja', 'ko'].map((locale) => {
		return [`xlsx/ui/locales/xlsx-locale-${locale}`, `xlsx/ui/locales/${locale}/index.ts`];
	}),
);

// Every strict area (the shared building blocks and the docx format) is bundled the same way as
// the pptx area (see tsup.pptx.config.ts): ESM (`.mjs`) and CJS (`.cjs`) per subpath entry.
// Declarations come from `tsc` (tsconfig.build.json, emitDeclarationOnly).
const shared = {
	entry: {
		index: 'index.ts',
		'units/index': 'units/index.ts',
		'color/index': 'color/index.ts',
		'chart/index': 'chart/index.ts',
		'chart/region-map/index': 'chart/region-map/index.ts',
		'text/index': 'text/index.ts',
		'i18n/index': 'i18n/index.ts',
		'i18n/japanese-korean': 'i18n/japanese-korean.ts',
		'ai/index': 'ai/index.ts',
		'proofing/index': 'proofing/index.ts',
		'speech/index': 'speech/index.ts',
		'ribbon/index': 'ribbon/index.ts',
		'embedding/index': 'embedding/index.ts',
		'embedding/onedrive/index': 'embedding/onedrive/index.ts',
		'geometry/index': 'geometry/index.ts',
		'geometry/preset-shapes': 'geometry/preset-shapes.ts',
		'xml/index': 'xml/public.ts',
		'xml/xpath-runtime': 'xml/xpath-runtime.ts',
		'drawingml/inkml-runtime': 'drawingml/inkml/runtime.ts',
		'docx/list-number-formats': 'docx/numbering-word-formats.ts',
		'docx/carried-drawings': 'docx/carried-drawings.ts',
		'docx/moved-drawings': 'docx/moved-drawings.ts',
		'docx/section-binding': 'docx/section-binding.ts',
		'embedding/live-runtime': 'embedding/live-runtime.ts',
		'opc/index': 'opc/index.ts',
		'opc/compress-pictures': 'opc/compress-pictures.ts',
		'opc/vba': 'opc/vba.ts',
		'drawingml/index': 'drawingml/index.ts',
		'drawingml/plain-picture/index': 'drawingml/plain-picture/index.ts',
		'drawingml/text-warp/index': 'drawingml/text-warp/index.ts',
		'drawingml/picture-look/index': 'drawingml/picture-look/index.ts',
		'drawingml/model-import/index': 'drawingml/model-import/index.ts',
		'docx/picture-look-edit/index': 'docx/picture-look-edit/index.ts',
		'docx/shared-lists/index': 'docx/shared-lists/index.ts',
		'docx/shared-content/index': 'docx/shared-content/index.ts',
		'drawingml/word-art-edit/index': 'drawingml/word-art-edit/index.ts',
		'diagram/index': 'diagram/index.ts',
		'diagram/builtin/index': 'diagram/builtin/index.ts',
		'diagram/ui/index': 'diagram/ui/index.ts',
		'digest/index': 'digest/index.ts',
		'crypto/index': 'crypto/index.ts',
		'math/index': 'math/index.ts',
		'docx/index': 'docx/index.ts',
		'docx/embedded': 'docx/embedded.ts',
		'docx/layout/index': 'docx/layout/index.ts',
		'docx/load/index': 'docx/load/index.ts',
		'docx/mail-merge/index': 'docx/mail-merge/index.ts',
		'docx/content-controls/index': 'docx/content-controls/index.ts',
		'docx/ui/index': 'docx/ui/index.ts',
		'collab/index': 'collab/index.ts',
		'collab/light/index': 'collab/light/index.ts',
		'teams/index': 'teams/index.ts',
		...visioEntries,
		'visio/collab/index': 'visio/collab/index.ts',
		'xlsx/load/index': 'xlsx/load/index.ts',
		'xlsx/collab/index': 'xlsx/collab/index.ts',
		'xlsx/links/index': 'xlsx/links/index.ts',
		'automation/index': 'automation/index.ts',
		'automation/add-ins/index': 'automation/add-ins/index.ts',
		'automation/node': 'automation/node.ts',
	},
	outDir: 'dist',
	tsconfig: 'tsconfig.build.json',
	outExtension: ({ format }) => ({ js: format === 'esm' ? '.mjs' : '.cjs' }),
	dts: false,
	sourcemap: false,
	// dist also holds the declarations and the pptx bundle: never clean it here.
	clean: false,
	external: [
		'jszip',
		'@xmldom/xmldom',
		'yjs',
		'y-protocols',
		'lib0',
		'ooxml-core/math',
		// The accessibility checker reads text colours as laid out (`docx/accessibility.ts`).
		'ooxml-core/docx/layout',
		// The docx entry loads mail merge by name on first use (`docx/merge-fields-loader.ts`).
		'ooxml-core/docx/mail-merge',
		// And content control templating (`docx/content-controls-loader.ts`).
		'ooxml-core/docx/content-controls',
		// And the OpenDocument Spreadsheet reader and writer (`xlsx/load/ods-loader.ts`).
		'ooxml-core/xlsx/ods',
		// And Office's SmartArt definitions, for a diagram someone else put into a shared workbook
		// (`xlsx/share/diagram-share.ts`).
		'ooxml-core/diagram/builtin',
		// And the Excel Binary Workbook reader (`xlsx/load/xlsb-loader.ts`).
		'ooxml-core/xlsx/xlsb',
		// And an attached presentation (`email/append-office.ts`).
		'ooxml-core/pptx/pdf-export',
		'#embedded-workbook-chart',
		'#xpath-runtime',
		'#inkml-runtime',
		'#list-number-formats',
		'#carried-drawings',
		'#moved-drawings',
		'#section-binding',
		'#live-runtime',
	],
	treeshake: true,
	platform: 'neutral',
	// The legacy .doc and .xls loaders and the package encryption (its CFB container) inline the
	// shared ole2 codecs (a devDependency), like the pptx bundle.
	noExternal: [/^@christophervr\/ole2(?:\/|$)/, 'mtx-decompressor'],
	esbuildPlugins: [
		docxLazyEnginesInline,
		visioChartReaderInline,
		{
			name: 'worksheet-vba-entry',
			setup(build) {
				// Keep the project codec and ole2 out of the spreadsheet entry.
				build.onResolve({ filter: /^\.\.\/\.\.\/vba\/index$/ }, (args) =>
					args.kind === 'dynamic-import' &&
					/[\\/]xlsx[\\/]load[\\/]worksheet-project\.ts$/.test(args.importer)
						? { path: 'ooxml-core/vba', external: true }
						: undefined,
				);
			},
		},
		{
			name: 'teams-workbook-entry',
			setup(build) {
				build.onResolve({ filter: /^\.\.\/xlsx\/index$/ }, (args) =>
					args.kind === 'dynamic-import' && /[\\/]teams[\\/]files\.ts$/.test(args.importer)
						? { path: 'ooxml-core/xlsx', external: true }
						: undefined,
				);
			},
		},
	],
} satisfies Options;

// The PDF reader and its converters split their ESM build, so the decoders a PDF rarely needs
// (JBIG2, JPEG 2000, the security handler) are chunks loaded on first use and the three entries
// share one copy of the reader. The CJS build keeps one self-contained file per entry.
const {
	index,
	'automation/add-ins/index': addIns,
	'text/index': text,
	'xml/index': xml,
	'geometry/index': geometry,
	'geometry/preset-shapes': presetShapes,
	'drawingml/index': drawingml,
	'docx/mail-merge/index': mailMerge,
	'docx/content-controls/index': contentControls,
	'docx/ui/index': wordUi,
	'collab/index': collab,
	'collab/light/index': collabLight,
	'math/index': math,
	'xlsx/load/index': xlsxLoad,
	'xlsx/collab/index': xlsxCollab,
	'xlsx/links/index': xlsxLinks,
	'visio/index': _visio,
	'visio/load/index': _visioLoad,
	'visio/ui/index': _visioUi,
	'visio/collab/index': visioCollab,
	'docx/index': docx,
	'docx/embedded': docxEmbedded,
	'docx/load/index': docxLoad,
	'opc/index': opc,
	'opc/compress-pictures': compressPictures,
	'docx/layout/index': docxLayout,
	'automation/index': automation,
	...eagerEntries
} = shared.entry;

/**
 * Excel's measured advances (`xlsx/layout/hinted-faces.ts` with its table) download on the first
 * wrapped row. The Excel entries split them into a chunk; another build of `entry` (automation)
 * imports the file of their own beside the Excel entries instead of a second copy of the table.
 */
const lazyHintedFaces = (entry: string): NonNullable<Options['esbuildPlugins']>[number] => ({
	name: 'xlsx-lazy-hinted-faces',
	setup(build) {
		const path = posix.relative(posix.dirname(entry), 'xlsx/hinted-faces.mjs');
		build.onResolve({ filter: /^\.\/hinted-faces$/ }, (args) =>
			args.kind === 'dynamic-import' ? { path, external: true } : undefined,
		);
	},
});

/**
 * The automation entry edits files and never joins a room itself (a live workbook is the host's
 * own session, from the Excel entry), so its edit session leaves out what a shared workbook needs
 * to carry shapes (`xlsx/share/kit.ts`).
 */
const withoutDrawingShare: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'xlsx-without-drawing-share',
	setup(build) {
		build.onLoad({ filter: /[\\/]xlsx[\\/]share[\\/]kit\.ts$/ }, () => ({
			contents: 'export const registerDrawingShare = () => {};',
			loader: 'ts',
		}));
	},
};

// Word's model, embedded and loader entries each split their own ESM build, so a part only some
// documents need (the signature verifier) is a chunk loaded on first use instead of code every
// consumer downloads.
const ownChunks = (
	name: string,
	file: string,
	chunks: string,
	plugins: NonNullable<Options['esbuildPlugins']> = [],
	minifySyntax?: true,
): Options => ({
	...shared,
	entry: { [name]: file },
	format: ['esm'],
	splitting: true,
	esbuildPlugins: [...shared.esbuildPlugins, ...plugins, stripComments],
	esbuildOptions(options) {
		options.chunkNames = `${chunks}/[name]-[hash]`;
		options.minifySyntax = minifySyntax;
	},
});

const configs: Options[] = [
	{
		...shared,
		entry: {
			...eagerEntries,
			'docx/ui/references': 'docx/references/index.ts',
			'docx/ui/table-tools': 'docx/ui/table-tools.ts',
			'docx/ui/section-tools': 'docx/content-controls/editing.ts',
		},
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [staticInnerImports, ...shared.esbuildPlugins, stripComments],
	},
	{
		...shared,
		entry: { 'docx/layout/index': docxLayout, 'docx/chart-paint': 'docx/chart-paint.ts' },
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [layoutSharedAreas, ...docxChartPainterApart, stripComments],
	},
	// The automation entry splits its ESM build, so what its operations import on first use (the
	// chart, SmartArt and geometry kits, the package writers, the image decoders) are chunks of
	// their own. The chunks sit beside the entry, so the measured advances' path (`lazyHintedFaces`,
	// which keeps one copy of their table in the package) holds from every one of them.
	{
		...shared,
		entry: { 'automation/index': automation },
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [
			...shared.esbuildPlugins,
			docxWriterInline,
			lazyHintedFaces('automation/index'),
			zodInEnglish,
			// PDF export uses the writer that the other entries share.
			sharedPdfWriter,
			withoutDrawingShare,
		],
		esbuildOptions(options) {
			options.chunkNames = 'automation/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	{
		...shared,
		entry: { 'xlsx/hinted-faces': 'xlsx/layout/hinted-faces.ts' },
		format: ['esm'],
		splitting: false,
	},
	{ ...shared, format: ['cjs'], splitting: false },
	// The preset shapes and the whole geometry entry share their code, so a page that loads both
	// (Word beside PowerPoint) holds one copy of the shape definitions.
	{
		...shared,
		entry: { 'geometry/index': geometry, 'geometry/preset-shapes': presetShapes },
		format: ['esm'],
		splitting: true,
		esbuildOptions(options) {
			options.chunkNames = 'geometry/chunks/[name]-[hash]';
			// The shape definitions are one long table that every drawing needs at once, so it ships
			// without its white space; the names stay readable.
			options.minifySyntax = true;
			options.minifyWhitespace = true;
		},
	},
	ownChunks('docx/index', docx, 'docx/chunks', [docxWriterInline, docxMergeApart], true),
	{
		...shared,
		entry: { 'docx/merge-snapshots': 'docx/merge-snapshots.ts' },
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [staticInnerImports, ...shared.esbuildPlugins],
	},
	ownChunks('docx/embedded', docxEmbedded, 'docx/embedded-chunks', [docxWriterInline]),
	ownChunks('docx/load/index', docxLoad, 'docx/load/chunks'),
	// The merge of two saved drawings is a chunk loaded on first use.
	ownChunks('visio/collab/index', visioCollab, 'visio/collab/chunks'),
	// The package signer (`signature.signPackage`) downloads on the first signing, as a file of its
	// own beside the OPC entry, so reading and verifying packages does not carry it.
	{
		...shared,
		entry: {
			'opc/index': opc,
			'opc/sign-package': 'opc/signature/sign/sign-package.ts',
			'opc/compress-pictures': compressPictures,
			// What a compressed picture keeps, loaded with the first one.
			'opc/raster-metadata': 'drawingml/raster-metadata.ts',
			'opc/vba': 'opc/vba.ts',
		},
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [
			{
				name: 'opc-lazy-files',
				setup(build) {
					build.onResolve({ filter: /^\.\/(?:sign-package|raster-metadata)$/ }, (args) =>
						args.kind === 'dynamic-import'
							? { path: `${args.path}.mjs`, external: true }
							: undefined,
					);
				},
			},
		],
	},
	{
		...shared,
		entry: { 'automation/add-ins/index': addIns },
		format: ['esm'],
		splitting: true,
		esbuildOptions(options) {
			options.chunkNames = 'automation/add-ins/chunks/[name]-[hash]';
		},
	},
	{
		...shared,
		// The root re-exports DrawingML. Keep its gallery assets lazy without pulling root
		// namespace dependencies into consumers of the DrawingML subpath.
		entry: { index },
		format: ['esm'],
		splitting: true,
		// It holds most areas, each with its explanations: they are left out of the download.
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'chunks/root/[name]-[hash]';
		},
	},
	{
		...shared,
		entry: { 'text/index': text },
		format: ['esm'],
		splitting: false,
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
	{
		...shared,
		entry: { 'xml/index': xml, 'docx/content-controls/index': contentControls },
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.minifySyntax = true;
			// Keep both synchronous readers within budget, including XML's cross-bundle node checks.
			options.minifyWhitespace = true;
		},
	},
	{
		...shared,
		entry: { 'docx/mail-merge/index': mailMerge },
		format: ['esm'],
		splitting: true,
		esbuildOptions(options) {
			options.chunkNames = 'docx/mail-merge/chunks/[name]-[hash]';
		},
	},
	// The equation editor's tools (`loadEquationTools`) download on first use. They import the
	// converters through the math entry (`./index`), so they share its copy instead of a second one.
	{
		...shared,
		entry: { 'math/index': math },
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [
			{
				name: 'math-lazy-equation-tools',
				setup(build) {
					build.onResolve({ filter: /^\.\/(equation-tools|mathml-to-omml)$/ }, (args) =>
						args.kind === 'dynamic-import'
							? { path: `${args.path}.mjs`, external: true }
							: undefined,
					);
				},
			},
		],
	},
	{
		...shared,
		entry: {
			'math/equation-tools': 'math/equation-tools.ts',
			'math/mathml-to-omml': 'math/mathml-to-omml.ts',
		},
		format: ['esm'],
		splitting: false,
		esbuildPlugins: [
			{
				name: 'math-tools-use-math-entry',
				setup(build) {
					build.onResolve({ filter: /^\.\/index$/ }, (args) =>
						/[\\/]math[\\/][^\\/]+$/.test(args.importer)
							? { path: './index.mjs', external: true }
							: undefined,
					);
				},
			},
		],
	},
	// The Yjs-free part of collaboration (`collab/light`) shares its modules with the full entry,
	// so a value from one (an `UpdateRefusedError`) is the same class in the other.
	{
		...shared,
		entry: { 'collab/index': collab, 'collab/light/index': collabLight },
		format: ['esm'],
		splitting: true,
		esbuildOptions(options) {
			options.chunkNames = 'collab/chunks/[name]-[hash]';
		},
	},
	{
		...shared,
		entry: { 'docx/ui/index': wordUi },
		format: ['esm'],
		splitting: false,
		// Keep optional tools independently downloadable. Shared code can stay together in
		// the initial bundle instead of being split across several separately gzipped files.
		esbuildPlugins: [
			...docxChartPainterApart,
			{
				name: 'word-ui-lazy-tools',
				setup(build) {
					const files: Record<string, string> = {
						'../references': './references.mjs',
						'./table-tools': './table-tools.mjs',
						'../content-controls/editing': './section-tools.mjs',
					};
					build.onResolve({ filter: /^\.\.?\// }, (args) => {
						const path = args.kind === 'dynamic-import' ? files[args.path] : undefined;
						return path ? { path, external: true } : undefined;
					});
				},
			},
		],
		esbuildOptions(options) {
			options.minifySyntax = true;
			// All of it is wanted before the first edit, so only a smaller spelling fits the byte
			// budget; the names stay readable.
			options.minifyWhitespace = true;
		},
	},
	{
		...shared,
		entry: { 'drawingml/index': drawingml },
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'drawingml/chunks/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	// The viewer and parser share the Visio model in the browser.
	{
		...shared,
		entry: visioEntries,
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'visio/chunks/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	// Keep the rich-data codecs on demand in both the loader and collaboration entries.
	{
		...shared,
		entry: {
			'xlsx/load/index': xlsxLoad,
			'xlsx/collab/index': xlsxCollab,
			'xlsx/links/index': xlsxLinks,
		},
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'xlsx/loader-chunks/[name]-[hash]';
			options.minifySyntax = true;
			// Share the formula tokenizer with collaboration and keep the entry within its byte budget.
			options.minifyWhitespace = true;
		},
	},
	// Share the workbook code between Excel's model, UI and PDF entries and keep
	// each non-English dictionary in its own dynamically imported module.
	{
		...shared,
		entry: { ...xlsxEntries, ...xlsxLocaleEntries, ...xlsxPdfEntry },
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [xlsxCommandLocales, sharedPdfWriter, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'xlsx/chunks/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	{
		...shared,
		entry: xlsbEntry,
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [...shared.esbuildPlugins, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'xlsx/xlsb/chunks/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	{
		...shared,
		entry: { ...xlsxEntries, ...xlsxLocaleEntries, ...xlsbEntry },
		format: ['cjs'],
		splitting: false,
		esbuildPlugins: [xlsxCommandLocales, xlsxCjsLocaleImports],
	},
	{
		...shared,
		entry: pdfEntries,
		format: ['esm'],
		splitting: true,
		esbuildOptions(options) {
			options.chunkNames = 'pdf/chunks/[name]-[hash]';
		},
	},
	{ ...shared, entry: pdfEntries, format: ['cjs'], splitting: false },
	{
		...shared,
		// The simplification codes, the standard fonts' encoding and widths and Word's page marks get
		// files of their own, so a product that labels its report with them, picks a standard font
		// before it exports (PowerPoint's PDF notice and text fonts) or draws page borders and line
		// numbers (Word's Print Layout) does not load the writer for them.
		entry: {
			...pdfWriteEntries,
			'pdf/write/notes': 'pdf/write/pdf-svg-notes.ts',
			'pdf/write/fonts': 'pdf/write/pdf-fonts.ts',
			'docx/pdf-export/page-marks': 'docx/pdf-export/page-marks.ts',
			// The export itself too, so the entry is only re-exports and a bundler can take the page
			// marks from it without the export.
			'docx/pdf-export/export': 'docx/pdf-export/export-pdf.ts',
		},
		format: ['esm'],
		splitting: true,
		external: [...shared.external, 'ooxml-core/xml'],
		esbuildPlugins: [siblingEntries, sharedPdfWriter, pdfWriteOnDemand, stripComments],
		esbuildOptions(options) {
			options.chunkNames = 'pdf/write/chunks/[name]-[hash]';
			options.minifySyntax = true;
		},
	},
	{
		...shared,
		entry: { ...pdfWriteEntries, ...xlsxPdfEntry },
		format: ['cjs'],
		splitting: false,
		external: [...shared.external, 'ooxml-core/xml'],
		esbuildPlugins: [siblingEntries, sharedPdfWriter],
	},
	// E-mail import: the .eml and .msg readers (with ole2's CFB reader inlined) are the entry; the
	// printer is a chunk loaded on the first export, which takes the PDF writer from its own entry.
	{
		...shared,
		entry: emailEntry,
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [emailEngines, sharedPdfWriter, emailPartsShareEntry],
		esbuildOptions(options) {
			options.chunkNames = 'email/chunks/[name]-[hash]';
			// Printing is on demand already. What is left are the synchronous readers and
			// `emailHtmlBlocks`, all public, so only a smaller spelling fits the byte budget.
			options.minifySyntax = true;
			options.minifyWhitespace = true;
			options.minifyIdentifiers = true;
		},
	},
	{
		...shared,
		entry: emailEntry,
		format: ['cjs'],
		splitting: false,
		esbuildPlugins: [emailEngines, sharedPdfWriter],
	},
	// Embedded objects: a small entry whose chunks take each format from its own entry, loaded with
	// the first object of that format. Built apart, so that no other entry is split for it.
	{
		...shared,
		entry: officeObjectEntry,
		format: ['esm'],
		splitting: true,
		esbuildPlugins: [siblingEntries],
		external: [...shared.external, 'ooxml-core/pptx'],
		esbuildOptions(options) {
			options.chunkNames = 'office-object/chunks/[name]-[hash]';
		},
	},
	{
		...shared,
		entry: officeObjectEntry,
		format: ['cjs'],
		splitting: false,
		esbuildPlugins: [siblingEntries],
		external: [...shared.external, 'ooxml-core/pptx'],
	},
	// VBA: the project model, the page's run protocol, the macro Worker and the Worker as script
	// text (`scripts/vba-entries.ts`), each self-contained apart from the package transforms.
	{
		...shared,
		entry: vbaEntries,
		format: ['esm', 'cjs'],
		splitting: false,
		noExternal: [...shared.noExternal, /^vba-interpreter(?:\/|$)/],
		esbuildPlugins: [vbaOpcEntry, vbaMacrosEntry, vbaWorkerSource],
	},
	{
		...shared,
		entry: vbaExcelEntry,
		format: ['esm', 'cjs'],
		splitting: false,
		esbuildPlugins: [vbaRunClasses],
	},
];

export default defineConfig(
	configs.map((config) => withLazyEntries(withSharedAreaEntries(withXlsxEngineInline(config)))),
);
