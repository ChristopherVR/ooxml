/**
 * The suite's module workers are entries of the main build, not separate worker builds. Vite
 * bundles each `new Worker(new URL('./x.js', import.meta.url))` on its own, so every worker
 * carried a private copy of the code it shares with the page and with the other workers (the
 * workbook model, the Visio parser, the embedded chart reader, the JPEG and EMF decoders). As
 * entries of one graph they load the same chunks as the page, which the browser has often fetched
 * already.
 *
 * A dynamic import in a chunk a worker loads must not preload its dependencies: Vite's preload
 * helper adds `<link rel="modulepreload">` tags, and a worker has no document. `resolveDependencies`
 * drops those lists for the chunks reachable from a worker entry.
 */
import { existsSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';

const WORKER_URL =
	/new\s+Worker\(\s*new\s+URL\(\s*(['"])(\.{1,2}\/[^'"]+)\1\s*,\s*import\.meta\.url\s*\)/g;

/** The module a worker URL names: the file itself, or its TypeScript source for a `.js` name. */
function workerModule(importer, url) {
	const file = join(dirname(importer.replace(/[?#].*$/, '')), url);
	if (existsSync(file)) return file;
	const source = file.replace(/\.js$/, '.ts');
	if (source !== file && existsSync(source)) return source;
	throw new Error(`Worker ${url} of ${importer} not found`);
}

/** The Vite plugin, and the `build.modulePreload` options that go with it. */
export function suiteWorkers() {
	const entries = new Set();
	const inWorker = new Set();
	const plugin = {
		name: 'suite-workers',
		enforce: 'pre',
		transform(code, id) {
			if (!code.includes('new Worker(')) return undefined;
			let changed = false;
			const result = code.replace(WORKER_URL, (_whole, _quote, url) => {
				const file = workerModule(id, url);
				entries.add(file.replaceAll('\\', '/'));
				const name = basename(file).replace(/\.[cm]?[jt]s$/, '');
				const ref = this.emitFile({ type: 'chunk', id: file, name });
				changed = true;
				return `new Worker(new URL(import.meta.ROLLUP_FILE_URL_${ref})`;
			});
			return changed ? { code: result, map: null } : undefined;
		},
		generateBundle: {
			order: 'pre',
			handler(_options, bundle) {
				const pending = Object.values(bundle)
					.filter((chunk) => chunk.type === 'chunk' && chunk.facadeModuleId)
					.filter((chunk) => entries.has(chunk.facadeModuleId.replaceAll('\\', '/')))
					.map((chunk) => chunk.fileName);
				while (pending.length) {
					const fileName = pending.pop();
					if (inWorker.has(fileName)) continue;
					inWorker.add(fileName);
					const chunk = bundle[fileName];
					if (chunk?.type === 'chunk') pending.push(...chunk.imports, ...chunk.dynamicImports);
				}
			},
		},
	};
	const modulePreload = {
		resolveDependencies: (_file, deps, { hostId, hostType }) =>
			hostType === 'js' && inWorker.has(hostId) ? [] : deps,
	};
	return { plugin, modulePreload, isWorkerEntry: (id) => entries.has(id.replaceAll('\\', '/')) };
}
