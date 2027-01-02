/**
 * The suite compiles `ooxml-core` and `ooxml-ui` from source. Their published ESM entries each
 * inline private copies of what they share (xml, opc, drawingml and chart in the core entries, the
 * shared controls in `ooxml-ui/pptx`), which suits a consumer that loads one entry; the suite loads
 * them all, and as one module graph every module is in one chunk.
 *
 * What the packages' own builds (`src/core/tsup.config.ts`, `src/ui/tsup.config.ts`) do with
 * plugins is repeated here: the core's `#` imports resolve to their source modules, Excel's command
 * dictionaries are projected per language so no chunk carries every language, and component
 * styles (`./x.css?raw`) are imported as text, minified. The other plugins of those builds only
 * keep their entries apart (lazy chunks, shared-area entries, ole2 inlining), which one graph does
 * by itself.
 */
import { existsSync, readFileSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { join } from 'node:path';
import { buildVbaWorkerSource } from '../../src/core/scripts/vba-worker-source.mjs';

/** Each package: its folder, its source folder and the entries not named after their module. */
const PACKAGES = {
	'ooxml-core': { dir: 'src/core', source: 'src/core', renamed: { 'xml/index': 'xml/public' } },
	'ooxml-ui': {
		dir: 'src/ui',
		source: 'src/ui/src',
		renamed: { 'chart-format-locales': 'chart/format-pane-locales/index' },
	},
};
/** The core's own `#` imports (`src/core/package.json`), as its tsconfig paths name them. */
const RUNTIMES = {
	'#xpath-runtime': 'src/core/xml/xpath-runtime.ts',
	'#inkml-runtime': 'src/core/drawingml/inkml/runtime.ts',
	'#list-number-formats': 'src/core/docx/numbering-word-formats.ts',
	'#live-runtime': 'src/core/embedding/live-runtime.ts',
	'#carried-drawings': 'src/core/docx/carried-drawings.ts',
	'#moved-drawings': 'src/core/docx/moved-drawings.ts',
	'#section-binding': 'src/core/docx/section-binding.ts',
	'#embedded-workbook-chart': 'src/core/xlsx/ui/dialogs/embedded-chart-entry.ts',
};
const SPECIFIER = /^(ooxml-core|ooxml-ui)(?:\/(.+))?$/;

/** The published ESM file of `subpath` (`.` or `./x`) in a manifest's `exports`. */
function exported(exports, subpath) {
	if (exports[subpath]?.import) return exports[subpath].import;
	for (const [pattern, value] of Object.entries(exports))
		if (pattern.endsWith('/*') && subpath.startsWith(pattern.slice(0, -1)))
			return value.import?.replaceAll('*', subpath.slice(pattern.length - 1));
	return undefined;
}

/** The source module of a package specifier (`ooxml-core/opc`, `#xpath-runtime`), or undefined. */
export function sourceOf(root, id) {
	if (Object.hasOwn(RUNTIMES, id)) return join(root, RUNTIMES[id]);
	const match = SPECIFIER.exec(id);
	if (!match) return undefined;
	const { dir, source, renamed } = PACKAGES[match[1]];
	const { exports } = JSON.parse(readFileSync(join(root, dir, 'package.json'), 'utf8'));
	const file = exported(exports, match[2] ? `./${match[2]}` : '.');
	// A subpath the manifest does not export (a declaration file's type import) is its folder.
	const stem = file ? file.replace(/^\.\/dist\//, '').replace(/\.m?js$/, '') : match[2];
	const path = renamed[stem] ?? stem;
	for (const candidate of [`${path}.ts`, `${path}/index.ts`, `${path}.mjs`])
		if (existsSync(join(root, source, candidate))) return join(root, source, candidate);
	throw new Error(`No source module for ${id} in ${source}`);
}

const COMMAND_LOCALE =
	/[\\/]xlsx[\\/]ui[\\/]locales[\\/](en|fr|de|es|zh-CN|ja|ko)[\\/]commands\.ts$/;
const VBA_WORKER_PLACEHOLDER = /[\\/]vba[\\/]worker-source[\\/]bundled\.ts$/;

/** Excel's flattened command tables per language, as `xlsxCommandLocales` writes them. */
async function commandTables(root, esbuild) {
	const result = await esbuild.build({
		entryPoints: [join(root, 'src/core/xlsx/ui/commands/i18n/index.ts')],
		bundle: true,
		format: 'esm',
		platform: 'neutral',
		write: false,
		logLevel: 'silent',
	});
	const code = result.outputFiles[0].text;
	const url = `data:text/javascript;base64,${Buffer.from(code).toString('base64')}`;
	return (await import(url)).commandStrings;
}

/** The module text `src/core/scripts/xlsx-command-locales.ts` writes for one language. */
function commandModule(locale, entries) {
	return locale === 'en'
		? `export const commands = Object.fromEntries(${JSON.stringify(Object.keys(entries))}.map(key => [key, key]));`
		: `import { commands as english } from '../en/commands';
const values = ${JSON.stringify(Object.values(entries))};
export const commands = Object.fromEntries(Object.keys(english).map((key, index) => [key, values[index]]));`;
}

/** The Vite plugin: both packages from source, with their builds' projections. */
export function packageSources(root) {
	const esbuild = createRequire(join(root, 'package.json'))('esbuild');
	let commandStrings;
	let workerSource;
	return {
		name: 'suite-package-sources',
		enforce: 'pre',
		async buildStart() {
			commandStrings ??= await commandTables(root, esbuild);
		},
		resolveId(id) {
			// Vite spells the modules it resolves with forward slashes; a Windows path here would be a
			// second id for the same file, and the module would be bundled (and run) twice.
			return sourceOf(root, id)?.replaceAll('\\', '/');
		},
		async load(id) {
			if (VBA_WORKER_PLACEHOLDER.test(id)) {
				workerSource ??= buildVbaWorkerSource(join(root, 'src/core'), esbuild);
				return `export const bundledWorkerSource = ${JSON.stringify(await workerSource)};`;
			}
			if (id.endsWith('.css?raw')) {
				const css = await readFile(id.slice(0, -'?raw'.length), 'utf8');
				const { code } = await esbuild.transform(css, { loader: 'css', minify: true });
				return `export default ${JSON.stringify(code.trimEnd())};`;
			}
			const locale = COMMAND_LOCALE.exec(id)?.[1];
			return locale ? commandModule(locale, commandStrings(locale)) : undefined;
		},
	};
}
