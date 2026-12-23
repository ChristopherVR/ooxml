import { readFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import type { Options } from 'tsup';

type EsbuildPlugin = NonNullable<Options['esbuildPlugins']>[number];

const DYNAMIC_IMPORT = /(?<!typeof )\bimport\(\s*'(\.[^']+)'\s*\)(?!\s*\.[A-Z])/g;

/**
 * Keeps the `import()` of a module that is in the bundle anyway static.
 *
 * A build that does not split has no other file to put such a module in, and esbuild then wraps it,
 * and everything it imports, in a function that runs on first use. It does that for every `import()`
 * it meets, also in modules only a barrel names and the bundle then drops, so the 1,500 modules
 * behind Word's UI entry had 250 wrappers around code that starts with the page, and code behind
 * them that nothing uses could not be dropped. The namespace is handed over in a resolved promise
 * instead.
 *
 * An import another plugin sends to a file of its own (the chart painter, `ooxml-core/opc/vba`)
 * stays an `import()`. The static imports go after the module's own ones, so what they load is
 * evaluated last and the order of the rest is the source's. Not for a build whose modules must wait
 * for their first use, as Excel's engine kits do.
 */
export const staticInnerImports: EsbuildPlugin = {
	name: 'static-inner-imports',
	setup(build) {
		if (build.initialOptions.splitting) return;
		build.onLoad({ filter: /[\\/]src[\\/]core[\\/].*\.ts$/ }, async ({ path }) => {
			const source = await readFile(path, 'utf8');
			const inner = new Map<string, string>();
			for (const [, specifier = ''] of source.matchAll(DYNAMIC_IMPORT)) {
				if (inner.has(specifier)) continue;
				const target = await build.resolve(specifier, {
					kind: 'dynamic-import',
					importer: path,
					resolveDir: dirname(path),
				});
				if (!target.errors.length && !target.external && target.namespace === 'file')
					inner.set(specifier, `__inner${inner.size}`);
			}
			if (!inner.size) return undefined;
			const contents = source.replace(DYNAMIC_IMPORT, (call, specifier: string) => {
				const name = inner.get(specifier);
				return name ? `Promise.resolve(${name})` : call;
			});
			const imports = [...inner].map(
				([specifier, name]) => `import * as ${name} from '${specifier}';\n`,
			);
			return { contents: `${contents}\n${imports.join('')}`, loader: 'ts' };
		});
	},
};
