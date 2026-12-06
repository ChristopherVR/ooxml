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
]);

/** Marks a dynamic import of a lazy entry's file as that published entry. */
export const lazyEntries: EsbuildPlugin = {
	name: 'lazy-entries',
	setup(build) {
		build.onResolve({ filter: /^\./ }, (args) => {
			if (args.kind !== 'dynamic-import') return undefined;
			const entry = LAZY_ENTRIES.get(resolve(args.resolveDir, args.path).replace(/\.ts$/, ''));
			return entry ? { path: entry, external: true } : undefined;
		});
	},
};

/** Adds the plugin, first, to a build. */
export function withLazyEntries<T extends Options>(config: T): T {
	return { ...config, esbuildPlugins: [lazyEntries, ...(config.esbuildPlugins ?? [])] };
}
