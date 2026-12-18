import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { cpSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import { build, transformWithOxc } from 'vite';
import { VIEWER_PACKAGES } from './viewer-packages.mjs';
import { rewriteEsmDeclarationImports } from '../../../scripts/checks/esm-declarations.mjs';

const root = resolve(import.meta.dirname, '..');
const bindingsRequire = createRequire(resolve(root, 'packages/bindings/package.json'));
const bindingPlugin = async (name) => import(pathToFileURL(bindingsRequire.resolve(name)).href);
process.chdir(root);
const temporary = resolve(root, '.package-build');
rmSync(temporary, { recursive: true, force: true });
mkdirSync(temporary);
writeFileSync(
	resolve(temporary, 'tsconfig.json'),
	JSON.stringify({
		extends: '../packages/bindings/tsconfig.json',
		compilerOptions: {
			noEmit: false,
			declaration: true,
			// Vite bundles every package's JavaScript; tsc only writes declarations.
			emitDeclarationOnly: true,
			rootDir: '..',
			outDir: './output',
			paths: { 'visio-core': ['../packages/core/src/index.ts'] },
		},
		include: [
			'../src/**/*.ts',
			'../packages/bindings/src/**/*.ts',
			'../packages/bindings/src/**/*.tsx',
			'../packages/*/src/**/*.ts',
			'../packages/*/src/**/*.tsx',
		],
		exclude: [
			'../src/**/*.test.ts',
			'../packages/*/src/**/*.test.ts',
			'../packages/*/src/**/*.test.tsx',
			'../packages/*/src/*Harness.svelte',
			'../packages/svelte/src/index.ts',
		],
	}),
);
execFileSync(
	process.execPath,
	[resolve(root, 'node_modules/typescript/bin/tsc'), '-p', resolve(temporary, 'tsconfig.json')],
	{ stdio: 'inherit' },
);

const declarations = resolve(temporary, 'output');
const copyDeclarations = (from, to) =>
	cpSync(from, to, {
		recursive: true,
		filter: (file) => !/\.(?:js|jsx)$/.test(file),
	});
/** Copies a binding's declaration and every binding declaration it imports, so no type is missing. */
function copyBindingDeclarations(name, to, copied = new Set()) {
	if (copied.has(name)) return;
	copied.add(name);
	const source = readFileSync(resolve(declarations, `packages/bindings/src/${name}.d.ts`), 'utf8');
	writeFileSync(resolve(to, `${name}.d.ts`), source);
	for (const [, imported] of source.matchAll(/\bfrom ['"]\.\/([\w-]+)['"]/g))
		copyBindingDeclarations(imported, to, copied);
}
for (const [key, meta] of Object.entries(VIEWER_PACKAGES)) {
	const directory = resolve(root, meta.dir);
	const outDir = resolve(directory, 'dist');
	rmSync(outDir, { recursive: true, force: true });
	mkdirSync(outDir);
	if (key === 'core') {
		const entry = "export * from 'ooxml-core/visio';\n";
		writeFileSync(resolve(outDir, 'index.js'), entry);
		writeFileSync(resolve(outDir, 'index.d.ts'), entry);
	} else {
		const plugins =
			key === 'solid'
				? [(await bindingPlugin('vite-plugin-solid')).default({ hot: false })]
				: key === 'svelte'
					? [(await bindingPlugin('@sveltejs/vite-plugin-svelte')).svelte()]
					: [];
		const entry = resolve(directory, 'src/index.ts');
		await build({
			configFile: false,
			root,
			base: './',
			plugins,
			// Angular's binding uses legacy decorators with inject(); Vite's Oxc transform lowers them.
			...(key === 'angular' ? { oxc: { decorator: { legacy: true } } } : {}),
			worker: { format: 'es' },
			build: {
				outDir,
				emptyOutDir: false,
				minify: false,
				lib: { entry, formats: ['es'], fileName: () => 'index.js' },
				rolldownOptions: {
					external: (id) =>
						/^(?:visio-core|ooxml-core|ooxml-ui|emf-converter|react|vue|@angular\/core|solid-js|svelte)(?:\/|$)/.test(
							id,
						),
				},
			},
		});
		if (key === 'solid' || key === 'svelte') {
			const serverPlugins =
				key === 'solid'
					? [(await bindingPlugin('vite-plugin-solid')).default({ hot: false, ssr: true })]
					: [(await bindingPlugin('@sveltejs/vite-plugin-svelte')).svelte()];
			await build({
				configFile: false,
				root,
				base: './',
				plugins: serverPlugins,
				worker: { format: 'es' },
				build: {
					ssr: entry,
					outDir,
					emptyOutDir: false,
					minify: false,
					rolldownOptions: {
						output: { entryFileNames: 'index.server.js' },
						external: (id) =>
							/^(?:visio-core|ooxml-core|ooxml-ui|emf-converter|solid-js|svelte)(?:\/|$)/.test(id),
					},
				},
			});
		}
		const types = resolve(outDir, 'types');
		copyDeclarations(resolve(declarations, 'src'), resolve(types, 'src'));
		const bindings = resolve(types, 'packages/bindings/src');
		mkdirSync(bindings, { recursive: true });
		for (const name of ['common', 'building-blocks', 'toolbar-controls'])
			copyBindingDeclarations(name, bindings);
		if (key === 'svelte') {
			cpSync(
				resolve(root, 'packages/bindings/src/VisioViewer.svelte'),
				resolve(outDir, 'VisioViewer.svelte'),
			);
			// Svelte compiles its component in the host project; its shared UI runtime is prebuilt.
			const component = readFileSync(resolve(outDir, 'VisioViewer.svelte'), 'utf8').replace(
				/(['"])\.\/(?:common|svelte-features)(?:\.js)?\1/g,
				(_match, quote) => `${quote}./runtime.js${quote}`,
			);
			assert.ok(
				!/(['"])\.\/(?:common|svelte-features)(?:\.js)?\1/.test(component),
				'Packaged Svelte imports resolve',
			);
			writeFileSync(resolve(outDir, 'VisioViewer.svelte'), component);
			const runtimeEntry = resolve(temporary, 'svelte-runtime.ts');
			writeFileSync(
				runtimeEntry,
				"export * from '../src/index';\nexport * from '../packages/bindings/src/common';\nexport * from '../packages/bindings/src/building-blocks';\nexport * from '../packages/bindings/src/toolbar-controls';\nexport * from '../packages/bindings/src/svelte-features';\nexport * from '../packages/svelte/src/building-blocks';\nexport * from 'visio-core';\n",
			);
			await build({
				configFile: false,
				root,
				base: './',
				worker: { format: 'es' },
				build: {
					outDir,
					emptyOutDir: false,
					minify: false,
					lib: {
						entry: runtimeEntry,
						formats: ['es'],
						fileName: () => 'runtime.js',
					},
					rolldownOptions: {
						external: /^(?:visio-core|ooxml-core|ooxml-ui|emf-converter|svelte)(?:\/|$)/,
					},
				},
			});
			writeFileSync(
				resolve(outDir, 'runtime.d.ts'),
				"export * from './types/packages/bindings/src/common.js';\nexport * from './types/packages/bindings/src/svelte-features.js';\nexport * from './types/packages/bindings/src/building-blocks.js';\nexport * from './types/packages/bindings/src/toolbar-controls.js';\nexport * from './types/packages/svelte/src/building-blocks.js';\nexport * from './types/src/index.js';\nexport * from 'visio-core';\n",
			);
			writeFileSync(
				resolve(outDir, 'VisioViewer.svelte.d.ts'),
				`import type { Component } from 'svelte';
import type { Readable } from 'svelte/store';
import type { ViewerProps, ViewerHandle, ViewerState } from './types/packages/bindings/src/common.js';
declare const VisioViewer: Component<ViewerProps & { class?: string; style?: string; 'aria-label'?: string }, Omit<ViewerHandle, 'element' | 'controller'> & { getHandle(): ViewerHandle; getState(): Readable<ViewerState | null> }>;
export default VisioViewer;
`,
			);
			writeFileSync(
				resolve(outDir, 'index.d.ts'),
				"export * from './types/src/index.js';\nexport * from 'visio-core';\nexport * from './types/packages/bindings/src/svelte-features.js';\nexport { default, default as VisioViewer } from './VisioViewer.svelte';\n",
			);
			writeFileSync(
				resolve(outDir, 'index.svelte.js'),
				"export * from './runtime.js';\nexport { default, default as VisioViewer } from './VisioViewer.svelte';\n",
			);
			copyBindingDeclarations('svelte-features', bindings);
			copyDeclarations(resolve(declarations, 'packages/svelte'), resolve(types, 'packages/svelte'));
			// The runes helpers are their own subpath (`visio-svelte-viewer/runes`, `svelte` condition only):
			// they stay a `.svelte.js` module so the host's Svelte compiler handles `$state`, and the
			// plain `import` and `node` entries never list an export they cannot run.
			const runesSource = resolve(root, 'packages/bindings/src/viewer-state.svelte.ts');
			const runes = await transformWithOxc(readFileSync(runesSource, 'utf8'), runesSource, {
				lang: 'ts',
			});
			writeFileSync(resolve(outDir, 'runes.svelte.js'), runes.code);
			writeFileSync(
				resolve(outDir, 'runes.svelte.d.ts'),
				// The compiler's own declaration, so it cannot drift from the source.
				readFileSync(
					resolve(declarations, 'packages/bindings/src/viewer-state.svelte.d.ts'),
					'utf8',
				).replace("'./common'", "'./runtime.js'"),
			);
			const names = ['DiagramCanvas', 'Toolbar', 'PageNavigation', 'Inspector', 'ShapesPane'];
			for (const name of names) {
				const source = readFileSync(resolve(directory, `src/${name}.svelte`), 'utf8').replace(
					/\.\.\/\.\.\/bindings\/src\/(?:building-blocks|toolbar-controls)/g,
					'./runtime.js',
				);
				assert.ok(!source.includes('../../bindings/'), `Packaged ${name}.svelte imports resolve`);
				writeFileSync(resolve(outDir, `${name}.svelte`), source);
				const props =
					name === 'DiagramCanvas'
						? '{ mount(node: HTMLElement | null): void; class?: string }'
						: name === 'Inspector'
							? '{ controller: ViewerController }'
							: name === 'ShapesPane'
								? '{ controller: ViewerController; locale?: string | undefined }'
								: name === 'Toolbar'
									? '{ toolbarProps: DiagramToolbarProps; include?: readonly ToolbarGroupId[] }'
									: '{ toolbarProps: DiagramToolbarProps }';
				writeFileSync(
					resolve(outDir, `${name}.svelte.d.ts`),
					`import type { Component } from 'svelte';\nimport type { ViewerController, DiagramToolbarProps, ToolbarGroupId } from './runtime.js';\ndeclare const component: Component<${props}>;\nexport default component;\n`,
				);
			}
			const exports = names
				.map((name) => `export { default as ${name} } from './${name}.svelte';\n`)
				.join('');
			const { appendFileSync } = await import('node:fs');
			appendFileSync(
				resolve(outDir, 'index.d.ts'),
				"export * from './types/packages/svelte/src/building-blocks.js';\n" + exports,
			);
			appendFileSync(
				resolve(outDir, 'index.svelte.js'),
				"export { createViewerBuildingBlocks } from './runtime.js';\n" + exports,
			);
		} else {
			copyBindingDeclarations(key, bindings);
			copyDeclarations(resolve(declarations, meta.dir), resolve(types, meta.dir));
			writeFileSync(
				resolve(outDir, 'index.d.ts'),
				`export * from './types/${meta.dir}/src/index.js';\n`,
			);
		}
	}
	rewriteEsmDeclarationImports(resolve(directory, 'dist'));
	for (const name of ['LICENSE', 'NOTICE']) cpSync(resolve(root, name), resolve(directory, name));
}
console.log('Built seven installable Visio packages.');
