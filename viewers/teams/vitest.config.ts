import { existsSync, realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { compile } from 'svelte/compiler';

/** Compiles `.svelte` files for the half a project tests: the browser or the server. */
const svelteFiles = (generate: 'client' | 'server') => ({
	name: 'svelte-files',
	transform(code: string, id: string) {
		return id.endsWith('.svelte') ? compile(code, { filename: id, generate }).js : undefined;
	},
});
/** The real path: through the package's link, a framework would load a second time. */
const installed = (path: string): string =>
	realpathSync(fileURLToPath(new URL(`./packages/${path}`, import.meta.url))).replaceAll(
		String.fromCharCode(92),
		'/',
	);

// Tests run against the sibling ooxml checkout's source when there is one, like the demos (no build
// needed). Without it (CI) or with TEAMS_USE_DIST=1 they run against the
// published ooxml-core and ooxml-ui installed in node_modules.
const ooxml = fileURLToPath(new URL(process.env.OOXML_DIR ?? '../../', import.meta.url)).replaceAll(
	String.fromCharCode(92),
	'/',
);
const useSource =
	process.env.TEAMS_USE_DIST !== '1' && existsSync(`${ooxml}src/core/teams/index.ts`);

export default {
	resolve: {
		dedupe: ['yjs', 'lib0', 'y-protocols', 'lit'],
		alias: [
			...(useSource
				? [
						{ find: /^ooxml-core\/(.+)$/, replacement: `${ooxml}src/core/$1/index.ts` },
						{ find: /^ooxml-ui$/, replacement: `${ooxml}src/ui/src/index.ts` },
						{ find: /^ooxml-ui\/teams$/, replacement: `${ooxml}src/ui/src/teams/index.ts` },
						{
							find: /^ooxml-ui\/teams\/blocks$/,
							replacement: `${ooxml}src/ui/src/teams/blocks.ts`,
						},
						{
							find: /^ooxml-ui\/bindings$/,
							replacement: `${ooxml}src/ui/src/bindings/index.ts`,
						},
						{
							find: /^ooxml-ui\/bindings\/(react|vue|solid|angular|element-state)$/,
							replacement: `${ooxml}src/ui/src/bindings/$1.ts`,
						},
						{
							find: /^ooxml-ui\/bindings\/(collaboration|defaults|assistant)$/,
							replacement: `${ooxml}src/ui/src/bindings/$1/index.ts`,
						},
						{
							find: /^ooxml-ui\/bindings\/(collaboration|defaults|assistant)\/(react|vue|solid)$/,
							replacement: `${ooxml}src/ui/src/bindings/$1/$2.ts`,
						},
					]
				: []),
			{
				find: /^teams-viewer\/blocks$/,
				replacement: fileURLToPath(
					new URL('./packages/web-component/src/blocks.ts', import.meta.url),
				),
			},
			{
				find: /^teams-viewer$/,
				replacement: fileURLToPath(
					new URL('./packages/web-component/src/index.ts', import.meta.url),
				),
			},
		],
	},
	server: { fs: { strict: false } },
	test: {
		globals: true,
		exclude: ['node_modules', 'dist'],
		testTimeout: 15000,
		projects: [
			{
				extends: true,
				plugins: [svelteFiles('client')],
				resolve: {
					// Node's own resolution picks the server builds of Solid and Svelte.
					alias: [
						{
							find: /^solid-js$/,
							replacement: installed('solid/node_modules/solid-js/dist/solid.js'),
						},
						{
							find: /^solid-js\/web$/,
							replacement: installed('solid/node_modules/solid-js/web/dist/web.js'),
						},
						{
							find: /^svelte$/,
							replacement: installed('svelte/node_modules/svelte/src/index-client.js'),
						},
						{
							find: /^svelte\/internal\/init-operations$/,
							replacement: installed('svelte/node_modules/svelte/src/internal/init-operations.js'),
						},
						{
							find: /^svelte\/store$/,
							replacement: installed('svelte/node_modules/svelte/src/store/index-client.js'),
						},
					],
				},
				test: {
					name: 'browser',
					environment: 'jsdom',
					include: ['packages/*/src/**/*.test.ts'],
					exclude: ['packages/*/src/**/*.ssr.test.ts'],
					server: { deps: { inline: [/solid-js/, /node_modules\/svelte\//] } },
				},
			},
			{
				extends: true,
				plugins: [svelteFiles('server')],
				test: {
					name: 'server',
					environment: 'node',
					include: ['packages/*/src/**/*.ssr.test.ts'],
				},
			},
		],
	},
};
