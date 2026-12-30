/**
 * Bundle the suite host and its lazy editor chunks. Both Pages and desktop consume this output.
 * The static site contains no Office engine; the host imports the existing core and UI packages.
 */
import { createRequire } from 'node:module';
import { rm, writeFile } from 'node:fs/promises';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { packageSources } from './suite-source.mjs';
import { sharedChunkGroups } from './suite-shared-chunks.mjs';
import { suiteWorkers } from './suite-workers.mjs';
import {
	chunkFileNames,
	deferredImports,
	oneTiffDecoder,
	onlyUsedAiSdk,
	withoutLoadedChunks,
	withoutUnusedPdfParts,
} from './suite-chunks.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const MACRO_CHECK = /[\\/]src[\\/]core[\\/]opc[\\/]vba\.ts$/u;

/**
 * @param {string} outfile where to write the module
 * @param {{ logLevel?: 'info' | 'warn' | 'error' | 'silent', onChunk?: (chunk: { fileName: string, modules: Record<string, { renderedLength: number }> }) => void }} [options]
 * @returns {Promise<{ saving: string[] }>} the chunks that an open editor loads for its first save
 */
export async function bundleSuite(outfile, { logLevel = 'info', onChunk } = {}) {
	// Remove only the known generated chunk directory inside this build's output directory.
	const output = resolve(dirname(outfile));
	const chunks = resolve(output, 'suite-assets');
	if (dirname(chunks) !== output) throw new Error('Invalid generated asset directory');
	// The first build plans the groups in memory. Use a fresh build for the final
	// files so the rendered module sizes reported to onChunk refer to those files.
	const groups = sharedChunkGroups((await render(outfile, 'error')).outputs);
	await rm(chunks, { recursive: true, force: true });
	const { outputs, workers } = await render(outfile, logLevel, groups);
	if (onChunk) for (const chunk of outputs) if (chunk.type === 'chunk') onChunk(chunk);
	const entry = outputs.find(
		(chunk) =>
			chunk.type === 'chunk' && chunk.isEntry && !workers.isWorkerEntry(chunk.facadeModuleId ?? ''),
	);
	if (!entry) throw new Error('The suite build produced no entry chunk');
	await writeFile(outfile, `import './${entry.fileName}';\n`);
	// Every editor checks a package for macros when it writes one, and loads that code then.
	const saving = outputs
		.filter((chunk) => chunk.type === 'chunk' && chunk.moduleIds.some((id) => MACRO_CHECK.test(id)))
		.map((chunk) => basename(chunk.fileName));
	if (!saving.length)
		throw new Error('The suite build has no chunk with the macro check of a save');
	return { saving };
}

async function render(outfile, logLevel, groups) {
	const workers = suiteWorkers();
	const loaded = withoutLoadedChunks();
	const shared = {
		debugName: 'shared',
		name: (id) => groups.get(id),
		includeDependenciesRecursively: false,
	};
	const boot = join(ROOT, 'viewers/office-suite/src/boot.js');
	const application = createRequire(join(ROOT, 'viewers/office-suite/package.json'));
	const core = createRequire(join(ROOT, 'src/core/package.json'));
	const { build } = await import(pathToFileURL(application.resolve('vite')).href);
	const result = await build({
		configFile: false,
		logLevel,
		root: join(ROOT, 'viewers/office-suite/src'),
		base: './',
		publicDir: false,
		plugins: [
			packageSources(ROOT),
			workers.plugin,
			loaded.plugin,
			deferredImports(),
			withoutUnusedPdfParts(),
			onlyUsedAiSdk(),
			oneTiffDecoder(core.resolve('utif').replaceAll('\\', '/')),
		],
		resolve: {
			alias: [
				{
					find: /^pptx-vanilla-viewer$/,
					replacement: join(ROOT, 'viewers/pptx/packages/vanilla/src/viewer/PptxViewer.ts'),
				},
				{
					// PowerPoint's display languages (Settings > Language), from the locale workspace.
					find: /^pptx-viewer-locales\/(fr|es|de|zh-CN|ja|ko)$/,
					replacement: join(ROOT, 'viewers/pptx/packages/locales/src/$1/index.ts'),
				},
				{
					find: /^pptx-viewer-core$/,
					replacement: join(ROOT, 'viewers/pptx/packages/core/src/index.ts'),
				},
			],
		},
		build: {
			...(!groups && { write: false, minify: false, reportCompressedSize: false }),
			outDir: dirname(outfile),
			emptyOutDir: false,
			target: 'es2022',
			chunkSizeWarningLimit: 4000,
			modulePreload: {
				resolveDependencies: (file, deps, context) =>
					loaded.missing(
						workers.modulePreload.resolveDependencies(file, deps, context),
						context.hostId,
					),
			},
			rolldownOptions: {
				input: boot,
				output: {
					// Group helpers that each screen already fetches. The start screen precedes the
					// workspace, so keep the controls and their dependencies out of that first load.
					codeSplitting: {
						groups: [
							...(groups ? [shared] : []),
							{
								name: 'start-shared',
								includeDependenciesRecursively: false,
								test: /[\\/]office-suite[\\/]src[\\/](?:errors|ui|start-icons|product|settings|themes|theme-tokens)\.js$/u,
							},
							{
								name: 'workspace-controls',
								includeDependenciesRecursively: false,
								test: /[\\/]office-suite[\\/]src[\\/](?:icons|profile|profile-state|context-menu|document-bar|library-model|template-gallery|session-lock|starters|attachments|cloud-files|ai[\\/]attach)\.js$/u,
							},
						],
					},
					// The entry also holds code the lazy chunks import, so it is content-hashed like
					// them; suite.js below only imports it. A versioned suite.js?v= URL in a page then
					// cannot load the shared code a second time under another URL. The workers are
					// entries too (suite-workers.mjs), named after their modules.
					entryFileNames: (chunk) =>
						workers.isWorkerEntry(chunk.facadeModuleId ?? '')
							? 'suite-assets/[name]-[hash].js'
							: 'suite-assets/boot-[hash].js',
					chunkFileNames,
					assetFileNames: 'suite-assets/[name]-[hash][extname]',
				},
			},
		},
	});
	return { outputs: [result].flat().flatMap((r) => r.output), workers };
}
