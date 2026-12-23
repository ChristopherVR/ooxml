import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { staticInnerImports } from './static-inner-imports';

type Load = (args: { path: string }) => Promise<{ contents: string; loader: string } | undefined>;

const folders: string[] = [];
afterEach(async () => {
	for (const folder of folders.splice(0)) await rm(folder, { recursive: true, force: true });
});

/** What the plugin makes of one module; `external` are the imports another plugin takes over. */
async function transform(source: string, { external = [''], splitting = false } = {}) {
	const root = await mkdtemp(join(tmpdir(), 'static-inner-imports-'));
	folders.push(root);
	const folder = join(root, 'src', 'core');
	await mkdir(folder, { recursive: true });
	const path = join(folder, 'loader.ts');
	await writeFile(path, source);
	let load: Load | undefined;
	const build = {
		initialOptions: { splitting },
		onLoad: (options: { filter: RegExp }, callback: Load) => {
			expect(options.filter.test(path)).toBe(true);
			load = callback;
		},
		resolve: async (specifier: string) => ({
			errors: specifier === './missing' ? [{ text: 'not found' }] : [],
			external: external.includes(specifier),
			namespace: 'file',
			path: specifier,
		}),
	};
	await staticInnerImports.setup(
		build as unknown as Parameters<typeof staticInnerImports.setup>[0],
	);
	return load?.({ path });
}

describe('static inner imports', () => {
	it('hands over a module of the bundle in a resolved promise', async () => {
		const result = await transform(
			"import { a } from './a';\nexport const load = () => import('./engine');\nexport const again = async () => (await import('./engine')).run(a);\n",
		);
		expect(result).toEqual({
			contents:
				"import { a } from './a';\nexport const load = () => Promise.resolve(__inner0);\nexport const again = async () => (await Promise.resolve(__inner0)).run(a);\n\nimport * as __inner0 from './engine';\n",
			loader: 'ts',
		});
	});

	it('leaves an import another plugin sends to a file of its own', async () => {
		const source = "export const load = () => [import('./chart-paint'), import('./engine')];\n";
		const result = await transform(source, { external: ['./chart-paint'] });
		expect(result?.contents).toContain("[import('./chart-paint'), Promise.resolve(__inner0)]");
		expect(result?.contents).not.toContain("from './chart-paint'");
		expect(await transform(source, { external: ['./chart-paint', './engine'] })).toBeUndefined();
	});

	it('leaves types, packages and imports it cannot resolve', async () => {
		const source =
			"type Engine = typeof import('./engine');\nexport interface Box { fill?: import('./types').Fill }\nexport const load = () => [import('ooxml-core/xlsx'), import('./missing')];\n";
		expect(await transform(source)).toBeUndefined();
	});

	it('does nothing in a build that splits', async () => {
		const result = await transform("export const load = () => import('./engine');\n", {
			splitting: true,
		});
		expect(result).toBeUndefined();
	});
});
