import { defineConfig } from 'vitest/config';
import { fileURLToPath } from 'node:url';
import { svelte } from '@sveltejs/vite-plugin-svelte';
export default defineConfig({
	// Compiles the Svelte component and runes the feature tests mount.
	plugins: [svelte()],
	resolve: {
		// Svelte 5's `mount` exists only in its browser build.
		conditions: ['browser'],
		alias: [
			{
				find: /^solid-js\/web$/,
				replacement: fileURLToPath(
					new URL('./node_modules/solid-js/web/dist/web.js', import.meta.url),
				),
			},
			{
				find: /^solid-js$/,
				replacement: fileURLToPath(
					new URL('./node_modules/solid-js/dist/solid.js', import.meta.url),
				),
			},
			{
				find: /^docx-core\/embedded$/,
				replacement: fileURLToPath(new URL('./packages/core/src/embedded.ts', import.meta.url)),
			},
			{
				find: /^docx-bindings\/(react|vue|angular|solid|common)$/,
				replacement: fileURLToPath(new URL('./packages/bindings/src/$1', import.meta.url)),
			},
			...['core', 'web-component', 'bindings'].map((name) => ({
				find: new RegExp(`^docx-${name}$`),
				replacement: fileURLToPath(new URL(`./packages/${name}/src/index.ts`, import.meta.url)),
			})),
		],
	},
	test: {
		include: ['packages/**/*.test.ts', 'packages/**/*.test.tsx', 'scripts/**/*.test.ts'],
		environment: 'node',
		// Editor-mounting tests build a full ProseMirror view; under the parallel full run (vitest 5,
		// jsdom 30) a few took 5 to 7 s. They pass alone in about 1 s, so this is load, not a hang.
		testTimeout: 20_000,
	},
});
