import { readFileSync } from 'node:fs';
import { dirname, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

import { defineConfig, type Options } from 'tsup';
import { withLazyEntries } from './scripts/lazy-entries';
import { areaFileEntry, starExported, withSharedAreaEntries } from './scripts/shared-area-entries';
import { pptxEditorCommonJs, pptxEditorEntries } from './tsup.pptx-editor.config';

const coreRoot = dirname(fileURLToPath(import.meta.url));
/** Shared areas the pptx bundle imports by their published entry (`../../text` in the source). */
const SHARED_ENTRIES = new Set([
	'docx/embedded',
	'drawingml',
	'drawingml/index',
	'diagram/builtin',
	'diagram/builtin/index',
	'text',
	'text/index',
	'pdf/write',
	'pdf/write/index',
	'pptx/converter',
	'pptx/converter/index',
]);

/**
 * A pptx file that imports a shared area's entry (not one of its files) gets it as
 * `ooxml-core/<area>`, so a host that also loads that entry (`ooxml-ui` draws text with
 * `ooxml-core/text`) loads one copy, not a second one inside the pptx bundle.
 */
const sharedEntries: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'shared-entries',
	setup(build) {
		build.onResolve({ filter: /^\./ }, (args) => {
			const area = relative(coreRoot, resolve(args.resolveDir, args.path)).split(sep).join('/');
			return SHARED_ENTRIES.has(area)
				? { path: `ooxml-core/${area.replace(/\/index$/, '')}`, external: true }
				: undefined;
		});
	},
};

/**
 * Every PowerPoint page loads `ooxml-core/text`, and the engine and the screen renderer
 * (`ooxml-ui/pptx`) load `ooxml-core/drawingml` and `ooxml-core/geometry`. A file those entries
 * export therefore comes from them in the ESM build, where a deep import would add a second copy.
 *
 * The files listed here stay inlined: `pptx/ui` and `pptx/pdf-export` use the small ones and
 * nothing else of their area, whose whole entry they would load instead, and the `raster-` files
 * hold names that the area does not export.
 */
const DEEP_IMPORT_AREAS: ReadonlyMap<string, ReadonlySet<string>> = new Map([
	['text', new Set<string>()],
	[
		'drawingml',
		new Set([
			'color-transforms',
			'dom',
			'drawing-color',
			'ordered-color-transforms',
			'preset-colors',
			'raster-decode',
			'raster-encode',
			'raster-image',
		]),
	],
	['geometry', new Set(['indexed'])],
]);

const STAR_EXPORT = /^export\s*\*\s*from\s*['"]([^'"]+)['"]/gm;

/** The specifiers `file` re-exports with `export *`. */
function starExports(file: string): Set<string> {
	return new Set([...readFileSync(file, 'utf8').matchAll(STAR_EXPORT)].map((match) => match[1]!));
}

const deepImportEntries: NonNullable<Options['esbuildPlugins']>[number] = {
	name: 'deep-import-entries',
	setup(build) {
		const exported = new Map(
			[...DEEP_IMPORT_AREAS.keys()].map((area) => [area, starExported(area)] as const),
		);
		build.onResolve({ filter: /^\./ }, (args) => {
			if (args.kind !== 'import-statement') return undefined;
			const target = areaFileEntry(args.resolveDir, args.path);
			if (!target || !exported.get(target.area)?.has(target.file)) return undefined;
			// Inside its own area a file imports its neighbours, which are bundled with it.
			if (relative(coreRoot, args.importer).split(sep)[0] === target.area) return undefined;
			if (DEEP_IMPORT_AREAS.get(target.area)?.has(target.name)) return undefined;
			// `export *` from an external module would keep every export of the file that has it.
			if (starExports(args.importer).has(args.path)) return undefined;
			return { path: `ooxml-core/${target.area}`, external: true };
		});
	},
};

// The pptx area is bundled separately from the tsc build of the other areas: consumers
// (pptx-viewer-core and the CLI `bin`) need dual ESM/CJS output with the legacy Office codecs
// (`@christophervr/ole2`) inlined, which a plain tsc build cannot produce.
const shared: Options = {
	entry: {
		'pptx/automation/schemas/cell-format-schemas': 'pptx/automation/schemas/cell-format-schemas.ts',
		'pptx/automation/schemas/chart-formatting-schemas':
			'pptx/automation/schemas/chart-formatting-schemas.ts',
		'pptx/automation/schemas/chart-schemas': 'pptx/automation/schemas/chart-schemas.ts',
		'pptx/automation/schemas/chart-user-shape-schemas':
			'pptx/automation/schemas/chart-user-shape-schemas.ts',
		'pptx/automation/schemas/custom-xml-schemas': 'pptx/automation/schemas/custom-xml-schemas.ts',
		'pptx/automation/schemas/element-schemas': 'pptx/automation/schemas/element-schemas.ts',
		'pptx/automation/schemas/export-schemas': 'pptx/automation/schemas/export-schemas.ts',
		'pptx/automation/schemas/geometry-schemas': 'pptx/automation/schemas/geometry-schemas.ts',
		'pptx/automation/schemas/hyperlink-schemas': 'pptx/automation/schemas/hyperlink-schemas.ts',
		'pptx/automation/schemas/index': 'pptx/automation/schemas/index.ts',
		'pptx/automation/schemas/json-schemas': 'pptx/automation/schemas/json-schemas.ts',
		'pptx/automation/schemas/layout-schemas': 'pptx/automation/schemas/layout-schemas.ts',
		'pptx/automation/schemas/lock-schemas': 'pptx/automation/schemas/lock-schemas.ts',
		'pptx/automation/schemas/metadata-schemas': 'pptx/automation/schemas/metadata-schemas.ts',
		'pptx/automation/schemas/ole-schemas': 'pptx/automation/schemas/ole-schemas.ts',
		'pptx/automation/schemas/presentation-schemas':
			'pptx/automation/schemas/presentation-schemas.ts',
		'pptx/automation/schemas/section-schemas': 'pptx/automation/schemas/section-schemas.ts',
		'pptx/automation/schemas/slide-schemas': 'pptx/automation/schemas/slide-schemas.ts',
		'pptx/automation/schemas/smartart-schemas': 'pptx/automation/schemas/smartart-schemas.ts',
		'pptx/automation/schemas/table-style-schemas': 'pptx/automation/schemas/table-style-schemas.ts',
		'pptx/automation/schemas/template-schemas': 'pptx/automation/schemas/template-schemas.ts',
		'pptx/automation/schemas/theme-schemas': 'pptx/automation/schemas/theme-schemas.ts',
		'pptx/automation/schemas/validation-schemas': 'pptx/automation/schemas/validation-schemas.ts',

		'pptx/automation/index': 'pptx/automation/index.ts',
		'pptx/automation/object-model/index': 'pptx/automation/object-model/index.ts',
		'pptx/ui/index': 'pptx/ui/index.ts',
		'pptx/index': 'pptx/index.ts',
		'pptx/converter/index': 'pptx/converter/index.ts',
		'pptx/pdf-export/index': 'pptx/pdf-export/index.ts',
		'pptx/cli/index': 'pptx/cli/index.ts',
		'pptx/signature-node/index': 'pptx/signature-node/index.ts',
		'pptx/node/index': 'pptx/node/index.ts',
		'pptx/designer/index': 'pptx/designer/index.ts',
		'pptx/smartart-layouts/index': 'pptx/smartart-layouts/index.ts',
	},
	outDir: 'dist',
	tsconfig: 'tsconfig.pptx.json',
	outExtension: ({ format }) => ({ js: format === 'esm' ? '.mjs' : '.cjs' }),
	dts: false,
	splitting: false,
	sourcemap: false,
	// dist also holds the tsc output of the other areas: never clean it here.
	clean: false,
	external: [
		/^ooxml-core(?:\/|$)/,
		'yjs',
		'emf-converter',
		'mtx-decompressor',
		'jszip',
		'fast-xml-parser',
		'fflate',
		'fs',
		'path',
		'node-forge',
		'@xmldom/xmldom',
		'@napi-rs/canvas',
		'crypto',
		'http',
		'https',
		'tls',
	],
	treeshake: true,
	platform: 'neutral',
	noExternal: [/^@christophervr\/ole2(?:\/|$)/],
	esbuildPlugins: [sharedEntries],
};

// The ESM build splits shared code into chunks: without it every subpath entry (for example
// `pptx` and `pptx/automation`) carries its own copy of the engine, and a consumer that imports
// both ships it twice. The CJS build keeps one self-contained file per entry.
export default defineConfig(
	[
		{
			...shared,
			entry: {
				...shared.entry,
				...pptxEditorEntries,
				// Not exported: it only gives the editors of embedded objects a chunk of their own. A
				// chunk is one module to a host's bundler, so together with code that every deck needs
				// they would be downloaded with it, although the viewers import them on demand.
				'pptx/ole-content-chunk': 'pptx/ole-content-chunk.ts',
			},
			format: ['esm'],
			splitting: true,
			esbuildPlugins: [sharedEntries, deepImportEntries],
		},
		{ ...shared, format: ['cjs'] },
		pptxEditorCommonJs,
	].map((config) => withLazyEntries(withSharedAreaEntries(config))),
);
