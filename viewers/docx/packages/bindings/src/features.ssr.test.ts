// @vitest-environment node
// The provider, the editor and both hooks render on a server in every framework with a server
// renderer here: no DOM, the off state and the provider's values.
import { createElement, createRef } from 'react';
import { renderToString as renderReact } from 'react-dom/server';
import { render as renderSvelte } from 'svelte/server';
import { createSSRApp, h, ref } from 'vue';
import { renderToString as renderVue } from 'vue/server-renderer';
import { expect, it, vi } from 'vitest';
import type { EditorHandle } from './index';
import * as react from './react';
import type { FeatureHost } from './test-support/feature-host';
import * as vue from './vue';

// The test config picks the browser builds of Solid and Svelte; a server renders with these.
vi.mock('solid-js', () => vi.importActual('../../../node_modules/solid-js/dist/server.js'));
vi.mock('solid-js/web', () => vi.importActual('../../../node_modules/solid-js/web/dist/server.js'));
vi.mock('svelte', () => vi.importActual('../../../node_modules/svelte/src/index-server.js'));

it('has no DOM here', () => expect(typeof document).toBe('undefined'));

it('React', () => {
	function Status() {
		const editor = createRef<EditorHandle>();
		const { status } = react.useWordCollaboration(editor);
		const { pending } = react.useWordAssistant(editor);
		return `${react.useOfficeDefaults().locale} ${status} ${pending.length}`;
	}
	const page = createElement(
		react.OfficeDefaultsProvider,
		{ locale: 'de' },
		createElement(react.WordEditor, { className: 'page' }),
		createElement(Status),
	);
	expect(renderReact(page)).toBe('<div class="page"></div>de off 0');
});

it('Vue', async () => {
	const Status = {
		setup() {
			const editor = ref<EditorHandle>();
			const { state } = vue.useWordCollaboration(editor);
			const assistant = vue.useWordAssistant(editor);
			const defaults = vue.useOfficeDefaults();
			return () =>
				h(
					'p',
					`${defaults.value.locale} ${state.value.status} ${assistant.state.value.pending.length}`,
				);
		},
	};
	const app = createSSRApp(() =>
		h(vue.OfficeDefaultsProvider, { locale: 'de' }, () => [h(vue.WordEditor), h(Status)]),
	);
	expect(await renderVue(app)).toMatch(/<div[^>]*><\/div><p>de off 0<\/p>/);
});

it('Solid', async () => {
	const { createComponent } = await import('solid-js');
	const { renderToString } = await import('solid-js/web');
	const solid = await import('./solid');
	const html = renderToString(() =>
		createComponent(solid.OfficeDefaultsProvider, {
			locale: 'de',
			get children() {
				const { state } = solid.createWordCollaboration(() => undefined);
				const assistant = solid.createWordAssistant(() => undefined);
				return [
					createComponent(solid.WordEditor, { class: 'page' }),
					`${solid.useOfficeDefaults()().locale} ${state().status} ${assistant.state().pending.length}`,
				] as never;
			},
		}),
	);
	expect(html).toMatch(/^<div data-hk="[^"]*" class="page"><\/div>de off 0$/);
});

it('Svelte', async () => {
	const { default: Host } = await import('./test-support/FeatureHost.svelte');
	let host!: Omit<FeatureHost, 'destroy'>;
	const { body } = renderSvelte(Host, {
		props: {
			initial: { show: true, defaults: { locale: 'de' } },
			ready: (value: typeof host) => (host = value),
		},
	});
	expect(body).toContain('<div></div>');
	expect(host.defaults!().locale).toBe('de');
	expect(host.collaboration().status).toBe('off');
	expect(host.assistant().pending).toEqual([]);
});
