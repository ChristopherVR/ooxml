import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Options } from 'tsup';
import { buildVbaWorkerSource } from './vba-worker-source.mjs';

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

/**
 * `vba/run/excel` holds Excel's larger host parts and `vba/run/excel-edits` the members its macro
 * recorder writes most. They are built on their own so that they can take
 * the run entry's `VbaHostError` instead of a second copy: the page tells host errors apart with
 * `instanceof`, and a copy would turn error 1004 into a failed run. `vba/run` never imports them.
 */
export const vbaExcelEntry = {
	'vba/run/excel/index': 'vba/run/excel/index.ts',
	'vba/run/excel-edits/index': 'vba/run/excel-edits/index.ts',
};

export const vbaRunClasses: EsbuildPlugin = {
	name: 'vba-run-classes',
	setup(build) {
		const hostObjects = join(coreRoot, 'vba', 'run', 'host-objects');
		build.onResolve({ filter: /^\.\.?\/(?:.*\/)?host-objects$/ }, (args) =>
			resolve(args.resolveDir, args.path) === hostObjects
				? { path: 'ooxml-core/vba/run', external: true }
				: undefined,
		);
	},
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

/**
 * Reading the libraries of OpenDocument Basic and their procedures needs the package and XML readers
 * and the VBA parser, which the model's entry holds.
 * The run entry loads it from there on demand rather than carry a second copy for every document.
 */
export const vbaMacrosEntry: EsbuildPlugin = {
	name: 'vba-macros-entry',
	setup(build) {
		build.onResolve({ filter: /^\.\.\/(?:macros|basic-library|basic-source)$/ }, ({ kind }) =>
			kind === 'dynamic-import' ? { path: 'ooxml-core/vba', external: true } : undefined,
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
			const text = await buildVbaWorkerSource(coreRoot, build.esbuild);
			return {
				contents: `export const bundledWorkerSource: string | undefined = ${JSON.stringify(text)};\n`,
				loader: 'ts',
			};
		});
	},
};
