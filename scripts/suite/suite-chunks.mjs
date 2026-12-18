/**
 * How the suite's chunks are named and how much a lazy import costs before it runs.
 *
 * Vite gives every chunk with a dynamic import the full list of files that import needs, so the
 * browser can fetch them in parallel. With the packages compiled from source the chunks are small
 * and many, and those lists are what the first screens download most of: the page's main chunk
 * lists every file of the four editors. Two things keep them short:
 *
 * - A chunk that is only shared code (no module of its own to name it) is named by its hash
 *   alone, and by as few characters of it as the bundler takes for this many chunks: the lists name
 *   hundreds of them. The chunks the app imports keep their names (`main-`, `teams-`,
 *   `xlsx-locale-fr-`), and so do the shared ones the checks look for, so the request checks and the
 *   service worker can still tell them apart.
 * - The assistant's automation bundle, which the chat page and the model providers import on the
 *   first tool call, is imported through a small chunk of its own that holds its list. The call
 *   waits for that chunk first, which is short next to the model's reply.
 */
/** Shared chunks the request checks (`suite-requests-check.mjs`) look for by name. */
const NAMED = new Set(['opc', 'jszip', 'yjs', 'xpath', 'teams', 'automation', 'builtin']);
const LOCALE = /[\\/]xlsx[\\/]ui[\\/]locales[\\/](fr|de|es|zh-CN)[\\/]index\.ts$/;

/** `output.chunkFileNames` of the suite build. */
export function chunkFileNames(chunk) {
	const locale = LOCALE.exec(chunk.facadeModuleId ?? '')?.[1];
	if (locale) return `suite-assets/xlsx-locale-${locale}-[hash].js`;
	return chunk.facadeModuleId || NAMED.has(chunk.name)
		? 'suite-assets/[name]-[hash].js'
		: 'suite-assets/[hash:7].js';
}

/** Specifiers whose dynamic imports go through a chunk that only imports them. */
const DEFERRED = ['ooxml-core/automation'];
const PREFIX = 'suite-deferred:';

/** The Vite plugin that defers the dependency lists of the DEFERRED imports. */
export function deferredImports() {
	return {
		name: 'suite-deferred-imports',
		enforce: 'pre',
		transform(code, id) {
			if (id.startsWith(`\0${PREFIX}`)) return undefined;
			let result = code;
			for (const specifier of DEFERRED)
				result = result.replaceAll(
					`import('${specifier}')`,
					`import('${PREFIX}${specifier}').then((deferred) => deferred.load())`,
				);
			return result === code ? undefined : { code: result, map: null };
		},
		resolveId(id) {
			return id.startsWith(PREFIX) ? `\0${id}` : undefined;
		},
		load(id) {
			if (!id.startsWith(`\0${PREFIX}`)) return undefined;
			return `export const load = () => import('${id.slice(PREFIX.length + 1)}');`;
		},
	};
}
