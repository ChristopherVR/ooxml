import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Options } from 'tsup';

type EsbuildPlugin = NonNullable<Options['esbuildPlugins']>[number];

const coreRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/**
 * The VBA area's entries. None is reachable from another entry: a product loads them on demand,
 * for a macro-enabled file. The VBA interpreter and ole2's project codec are inlined, like ole2 in
 * the other entries.
 */
export const vbaEntries = {
	'vba/index': 'vba/index.ts',
	'vba/run/index': 'vba/run/index.ts',
	'vba/worker/index': 'vba/worker/index.ts',
	'vba/worker-source/index': 'vba/worker-source/index.ts',
};

/** The project model takes the package transforms from their entry, one copy for every product. */
export const vbaOpcEntry: EsbuildPlugin = {
	name: 'vba-opc-entry',
	setup(build) {
		const opcVba = join(coreRoot, 'opc', 'vba');
		build.onResolve({ filter: /^\.\.?\/.*opc\/vba$/ }, (args) =>
			resolve(args.resolveDir, args.path) === opcVba
				? { path: 'ooxml-core/opc/vba', external: true }
				: undefined,
		);
	},
};

const WORKER_SOURCE = /[\\/]vba[\\/]worker-source[\\/]bundled\.ts$/;

/**
 * `vba/worker-source` exports the Worker as the text of one classic script, so a sandbox without
 * network access can start it from a `blob:` URL: the build bundles `vba/worker/index.ts` (the
 * interpreter and the protocol, nothing else) into that text.
 */
export const vbaWorkerSource: EsbuildPlugin = {
	name: 'vba-worker-source',
	setup(build) {
		build.onLoad({ filter: WORKER_SOURCE }, async () => {
			const result = await build.esbuild.build({
				entryPoints: [join(coreRoot, 'vba', 'worker', 'index.ts')],
				absWorkingDir: coreRoot,
				bundle: true,
				write: false,
				format: 'iife',
				platform: 'browser',
				target: 'es2022',
				minify: true,
				legalComments: 'none',
				tsconfig: join(coreRoot, 'tsconfig.build.json'),
			});
			const text = result.outputFiles[0]?.text;
			if (!text) throw new Error('The VBA Worker bundle is empty.');
			if (/\b(?:eval|Function)\s*\(|importScripts|fetch\s*\(|XMLHttpRequest|WebSocket/.test(text))
				throw new Error('The VBA Worker bundle reaches eval, Function or the network.');
			return {
				contents: `export const bundledWorkerSource: string | undefined = ${JSON.stringify(text)};\n`,
				loader: 'ts',
			};
		});
	},
};
