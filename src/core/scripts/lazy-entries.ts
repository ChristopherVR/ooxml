import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Options } from 'tsup';

type EsbuildPlugin = NonNullable<Options['esbuildPlugins']>[number];

const coreRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/**
 * Core files a product only imports dynamically, mapped to the published entry that holds them. A
 * build that does not split would inline every dynamic import, so code only some packages need
 * (the VBA project transform, for macro-enabled files) would weigh on every product bundle; this
 * loads the entry instead, one copy for every product.
 */
const LAZY_ENTRIES: ReadonlyMap<string, string> = new Map([
	[join(coreRoot, 'opc', 'vba'), 'ooxml-core/opc/vba'],
	// The editor, which lays connectors out again in a merged drawing.
	[join(coreRoot, 'visio', 'index'), 'ooxml-core/visio'],
]);

/**
 * Marks a dynamic import of a lazy entry's file as that published entry. ESM bundles keep the
 * `import()`. CommonJS bundles get a `require()` of the entry's `.cjs`, made when the import runs,
 * so CommonJS consumers (Jest) never meet a native `import()` and share the entry's classes. (tsup
 * builds CommonJS as ESM and converts it with Rollup, which would keep an external `import()`, so
 * the format is told by the `.cjs` extension.)
 */
export const lazyEntries: EsbuildPlugin = {
	name: 'lazy-entries',
	setup(build) {
		const { format, outExtension } = build.initialOptions;
		const cjs = format === 'cjs' || outExtension?.['.js'] === '.cjs';
		const entries = new Set(LAZY_ENTRIES.values());
		build.onResolve({ filter: /^\./ }, (args) => {
			if (args.kind !== 'dynamic-import') return undefined;
			const entry = LAZY_ENTRIES.get(resolve(args.resolveDir, args.path).replace(/\.ts$/, ''));
			if (!entry) return undefined;
			return cjs ? { path: entry, namespace: 'lazy-entry' } : { path: entry, external: true };
		});
		build.onResolve({ filter: /^ooxml-core\// }, (args) =>
			entries.has(args.path) ? { path: args.path, external: true } : undefined,
		);
		build.onLoad({ filter: /.*/, namespace: 'lazy-entry' }, (args) => ({
			contents: `module.exports = require(${JSON.stringify(args.path)});`,
			loader: 'js',
		}));
	},
};

/** Adds the plugin, first, to a build. */
export function withLazyEntries<T extends Options>(config: T): T {
	return { ...config, esbuildPlugins: [lazyEntries, ...(config.esbuildPlugins ?? [])] };
}
