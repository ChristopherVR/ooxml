/**
 * Build plugins that resolve `pptx-viewer-core` to the external `ooxml-core/pptx`.
 *
 * `pptx-viewer-core` is a thin `export * from 'ooxml-core/pptx'`. Bundling it turns that star
 * re-export into a runtime namespace copy, which makes every export of `ooxml-core/pptx` reachable
 * for a host bundler: it can no longer tree-shake the core, nor leave the parts that the viewers
 * import on demand (the editors of embedded objects) out of the first download. Rewriting the
 * specifier keeps the imports static and named.
 */
const FACADE = 'pptx-viewer-core';
const CORE = 'ooxml-core/pptx';

/** For tsup (esbuild). */
export const coreAsOoxmlCoreEsbuild = {
	name: 'pptx-viewer-core-as-ooxml-core',
	/** @param {import('esbuild').PluginBuild} build */
	setup(build) {
		// esbuild runs the filter as a Go expression, which takes no `u` flag.
		build.onResolve({ filter: new RegExp(`^${FACADE}$`) }, () => ({
			path: CORE,
			external: true,
		}));
	},
};

/** For library builds with Vite (Rolldown). */
export const coreAsOoxmlCoreVite = {
	name: 'pptx-viewer-core-as-ooxml-core',
	/** @type {'build'} */
	apply: 'build',
	/** @type {'pre'} */
	enforce: 'pre',
	/** @param {string} source */
	resolveId(source) {
		return source === FACADE ? { id: CORE, external: true } : undefined;
	},
};
