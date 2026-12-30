/**
 * How the suite's chunks are named and how much a lazy import costs before it runs.
 *
 * Vite gives every chunk with a dynamic import the full list of files that import needs, so the
 * browser can fetch them in parallel. With the packages compiled from source the chunks are small
 * and many, and those lists are what the first screens download most of: the page's main chunk
 * lists every file of the four editors. Three things keep them short:
 *
 * - A chunk that is only shared code (no module of its own to name it) is named by its hash
 *   alone, and by as few characters of it as the bundler takes for this many chunks: the lists name
 *   hundreds of them. The chunks the app imports keep their names (`main-`, `teams-`,
 *   `xlsx-locale-fr-`), and so do the shared ones the checks look for, so the request checks and the
 *   service worker can still tell them apart.
 * - Automation and the large editor entry points each keep their dependency list in a small
 *   separate chunk. Opening a drawing no longer downloads the lists for all the other editors.
 * - A list names only what is not loaded yet when the import runs (`withoutLoadedChunks`).
 */
/** Shared chunks the request checks (`suite-requests-check.mjs`) look for by name. */
const NAMED = new Set(['opc', 'jszip', 'yjs', 'xpath', 'teams', 'automation', 'builtin']);
const LOCALE = /[\\/]xlsx[\\/]ui[\\/]locales[\\/](fr|de|es|zh-CN|ja|ko)[\\/]index\.ts$/;

/** Keep the names used by the service worker and the request checks. */
export function hasChunkName(chunk) {
	return Boolean(chunk.facadeModuleId || NAMED.has(chunk.name));
}

/** `output.chunkFileNames` of the suite build. */
export function chunkFileNames(chunk) {
	const locale = LOCALE.exec(chunk.facadeModuleId ?? '')?.[1];
	if (locale) return `suite-assets/xlsx-locale-${locale}-[hash].js`;
	return hasChunkName(chunk) ? 'suite-assets/[name]-[hash].js' : 'suite-assets/[hash:7].js';
}

/** Specifiers whose dynamic imports go through a chunk that only imports them. */
const DEFERRED = [
	'ooxml-core/automation',
	'ooxml-ui/docx/editor',
	'ooxml-ui/xlsx',
	'pptx-vanilla-viewer',
];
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

/**
 * Leaves out of a lazy import's list what is there before it runs: the chunks that the importing
 * chunk itself imports. Vite lists them all the same, and skips them only when the import runs.
 */
export function withoutLoadedChunks() {
	let chunks = {};
	const loaded = new Map();
	const loadedWith = (fileName) => {
		if (!loaded.has(fileName)) {
			const found = new Set();
			const pending = [fileName];
			while (pending.length) {
				const next = pending.pop();
				if (found.has(next)) continue;
				found.add(next);
				pending.push(...(chunks[next]?.imports ?? []));
			}
			loaded.set(fileName, found);
		}
		return loaded.get(fileName);
	};
	return {
		plugin: {
			name: 'suite-loaded-chunks',
			generateBundle: {
				order: 'pre',
				handler(_options, bundle) {
					chunks = bundle;
					loaded.clear();
				},
			},
		},
		/** The files of `deps` that a lazy import in the chunk `hostId` has to fetch. */
		missing: (deps, hostId) => deps.filter((file) => !loadedWith(hostId).has(file)),
	};
}

/** Optional parts of jsPDF, which only its `html()` and `addSvgAsImage()` import. */
const JSPDF_PARTS = new Set(['html2canvas', 'canvg']);
const UNUSED = '\0suite-unused:';

/**
 * The Vite plugin that leaves those parts out. The editors only place pictures with jsPDF
 * (`addImage`), so no screen can reach them, yet they were about 95 KB of the built site. Should
 * one ever be asked for, jsPDF reports that it could not load it.
 */
export function withoutUnusedPdfParts() {
	return {
		name: 'suite-unused-pdf-parts',
		enforce: 'pre',
		resolveId(id, importer) {
			return JSPDF_PARTS.has(id) && /[\\/]jspdf[\\/]/.test(importer ?? '')
				? `${UNUSED}${id}`
				: undefined;
		},
		load(id) {
			if (!id.startsWith(UNUSED)) return undefined;
			return `throw new Error('${id.slice(UNUSED.length)} is not part of the suite.');`;
		},
	};
}

/** What the assistant uses of the AI SDK (`sdk.x` in `src/ui/src/pptx/ai`, which a test compares). */
export const AI_SDK_NAMES = [
	'AbstractChat',
	'DefaultChatTransport',
	'DirectChatTransport',
	'ToolLoopAgent',
	'lastAssistantMessageIsCompleteWithToolCalls',
	'stepCountIs',
	'tool',
];
const AI_SDK = '\0suite-ai-sdk:';

/**
 * The Vite plugin that leaves the rest of the AI SDK out (its gateway, speech, images, realtime).
 * The loader imports the package as a whole, since a host may have none, and the bundler then keeps
 * every export of it.
 */
export function onlyUsedAiSdk() {
	return {
		name: 'suite-used-ai-sdk',
		enforce: 'pre',
		async resolveId(id, importer, options) {
			if (id !== 'ai' || !/[\\/]pptx[\\/]ai[\\/]loader\.ts$/.test(importer ?? '')) return undefined;
			const found = await this.resolve(id, importer, { ...options, skipSelf: true });
			return found ? `${AI_SDK}${found.id}` : undefined;
		},
		load(id) {
			if (!id.startsWith(AI_SDK)) return undefined;
			return `export { ${AI_SDK_NAMES.join(', ')} } from ${JSON.stringify(id.slice(AI_SDK.length))};`;
		},
	};
}

const TIFF_CHUNK = /[\\/]emf-converter[\\/]dist[\\/]browser-chunks[\\/]tiff-decoder-\w+\.mjs$/;
/** The copy of UTIF (and of pako, which it needs) in that chunk, up to where the chunk asks for it. */
const TIFF_COPY =
	/var \w+=(\w+)\(\w+=>\{var \w+=typeof Uint8Array<[\s\S]*?UTIF=[\s\S]*?var ([\w$]+)=\w+\(\w+\(\)\);(?=function )/;

/**
 * The Vite plugin that gives the metafile converter the TIFF decoder that the core has. The
 * converter ships with a copy inlined, of the same release, which the site held as a second 29 KB.
 */
export function oneTiffDecoder(utif) {
	return {
		name: 'suite-one-tiff-decoder',
		enforce: 'pre',
		transform(code, id) {
			if (!TIFF_CHUNK.test(id.replace(/\?.*$/, ''))) return undefined;
			const result = code.replace(
				TIFF_COPY,
				(_copy, _wrap, name) => `import ${name} from ${JSON.stringify(utif)};`,
			);
			// Without the copy the plugin has nothing to do; one that it does not find is still there.
			if (result === code) this.warn('emf-converter: its copy of UTIF was not found.');
			return { code: result, map: null };
		},
	};
}
