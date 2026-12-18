// @vitest-environment node
// The editors render on a server under the defaults provider and beside both hooks: no DOM, no
// mount, the off state. (Angular's server platform is not installed in this workspace.)
import { fileURLToPath } from 'node:url';
import { svelte } from '@sveltejs/vite-plugin-svelte';
import { createElement, createRef } from 'react';
import { renderToString as renderReact } from 'react-dom/server';
import { createSSRApp, h, ref } from 'vue';
import { renderToString as renderVue } from 'vue/server-renderer';
import { runnerImport } from 'vite';
import { expect, it, vi } from 'vitest';
import type { EditorHandle } from './index';
import * as react from './react';
import * as vue from './vue';

const here = (path: string) => fileURLToPath(new URL(path, import.meta.url));
const solidServer = (path: string) => here(`../../../node_modules/solid-js/${path}`);
// The workspace test setup points Solid at its browser build; a server renders with this one.
vi.mock('solid-js', () => vi.importActual(solidServer('dist/server.js')));
vi.mock('solid-js/web', () => vi.importActual(solidServer('web/dist/server.js')));

it('has no DOM here', () => expect(typeof document).toBe('undefined'));

it('React', () => {
	function Status() {
		const editor = createRef<EditorHandle>();
		const { status, mounted } = react.useExcelCollaboration(editor);
		const { pending } = react.useExcelAssistant(editor);
		return `${react.useOfficeDefaults().locale} ${status} ${mounted} ${pending.length}`;
	}
	const html = renderReact(
		createElement(
			react.OfficeDefaultsProvider,
			{ locale: 'de' },
			createElement(react.SpreadsheetEditor, { className: 'sheet' }),
			createElement(Status),
		),
	);
	expect(html).toBe('<div class="sheet"></div>de off false 0');
});

it('Vue', async () => {
	const Status = {
		setup() {
			const editor = ref<EditorHandle>();
			const { state } = vue.useExcelCollaboration(editor);
			const assistant = vue.useExcelAssistant(editor);
			const defaults = vue.useOfficeDefaults();
			return () =>
				h('p', `${defaults.value.locale} ${state.value.status} ${assistant.state.value.mode}`);
		},
	};
	const html = await renderVue(
		createSSRApp(() =>
			h(vue.OfficeDefaultsProvider, { locale: 'de' }, () => [h(vue.SpreadsheetEditor), h(Status)]),
		),
	);
	expect(html).toContain('<p>de off review</p>');
});

it('Solid', async () => {
	const { renderToString } = await import('solid-js/web');
	const { createComponent } = await import('solid-js');
	const solid = await import('./solid');
	const html = renderToString(() =>
		createComponent(solid.OfficeDefaultsProvider, {
			locale: 'de',
			get children() {
				const { state } = solid.createExcelCollaboration(() => undefined);
				const assistant = solid.createExcelAssistant(() => undefined);
				return [
					createComponent(solid.SpreadsheetEditor, { class: 'sheet' }),
					`${solid.useOfficeDefaults()().locale} ${state().status} ${assistant.state().mode}`,
				];
			},
		}),
	);
	expect(html).toMatch(/class="sheet"[^>]*><\/div>de off review$/);
});

it('Svelte', async () => {
	// Vitest compiles `.svelte` files for the browser here, so load the host through a server build.
	const fixture = here('./FeaturesHost.fixture.svelte').replaceAll('\\', '/');
	const { module } = await runnerImport<{ html: string }>('virtual:page', {
		configFile: false,
		root: here('../../..'),
		logLevel: 'error',
		plugins: [
			svelte(),
			{
				name: 'page',
				resolveId: (id) => (id === 'virtual:page' ? id : undefined),
				load: (id) =>
					id === 'virtual:page'
						? `import { render } from 'svelte/server';
import Host from '${fixture}';
export const html = render(Host, { props: { defaults: { locale: 'de' } } }).body;`
						: undefined,
			},
		],
		resolve: {
			alias: [
				{
					find: /^@christophervr\/xlsx-core\/load$/,
					replacement: here('../../core/src/load.ts'),
				},
				{ find: /^@christophervr\/xlsx-core$/, replacement: here('../../core/src/index.ts') },
				{ find: /^xlsx-web-component$/, replacement: here('../../web-component/src/index.ts') },
			],
		},
	});
	expect(module.html).toContain('off 0 none</p>');
}, 60_000);
