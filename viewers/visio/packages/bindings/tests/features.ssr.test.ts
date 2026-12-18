// Server rendering with the defaults provider and both hooks: the off state, nothing mounted.
import { expect, it } from 'vitest';
import '@angular/compiler';
import { Injector, runInInjectionContext } from '@angular/core';
import { createElement, createRef } from 'react';
import { renderToString as renderReact } from 'react-dom/server';
import { createSSRApp, h, ref } from 'vue';
import { renderToString as renderVue } from '@vue/server-renderer';
import { createComponent } from 'solid-js';
import { renderToString as renderSolid } from 'solid-js/web';
import { render as renderSvelte } from 'svelte/server';
import * as angular from '../src/angular';
import type { ViewerHandle } from '../src/common';
import * as react from '../src/react';
import * as solid from '../src/solid';
import * as vanilla from '../src/vanilla';
import * as vue from '../src/vue';
import FeaturesHarness from './FeaturesHarness.svelte';

it('React renders', () => {
	function Status() {
		const viewer = createRef<ViewerHandle>();
		const { status } = react.useVisioCollaboration(viewer);
		const { pending } = react.useVisioAssistant(viewer);
		return `${react.useOfficeDefaults().locale} ${status} ${pending.length}`;
	}
	const html = renderReact(
		createElement(
			react.OfficeDefaultsProvider,
			{ locale: 'de' },
			createElement(react.VisioViewer, { className: 'viewer' }),
			createElement(Status),
		),
	);
	expect(html).toBe('<div class="viewer"></div>de off 0');
});

it('Vue renders', async () => {
	const Status = {
		setup() {
			const viewer = ref<ViewerHandle>();
			const sharing = vue.useVisioCollaboration(viewer);
			const assistant = vue.useVisioAssistant(viewer);
			const defaults = vue.useOfficeDefaults();
			return () =>
				h(
					'p',
					`${defaults.value.locale} ${sharing.state.value.status} ${assistant.state.value.pending.length}`,
				);
		},
	};
	const app = createSSRApp({
		setup() {
			vue.provideOfficeDefaults({ locale: 'de' });
			return () => h('main', [h(vue.VisioViewer, { class: 'viewer' }), h(Status)]);
		},
	});
	expect(await renderVue(app)).toBe('<main><div class="viewer"></div><p>de off 0</p></main>');
});

it('Solid renders', () => {
	const html = renderSolid(() =>
		createComponent(solid.OfficeDefaultsProvider, {
			locale: 'de',
			get children() {
				const sharing = solid.createVisioCollaboration(() => undefined);
				const assistant = solid.createVisioAssistant(() => undefined);
				const { locale } = solid.useOfficeDefaults()();
				return [
					createComponent(solid.VisioViewer, { class: 'viewer' }),
					`${locale} ${sharing.state().status} ${assistant.state().pending.length}`,
				];
			},
		}),
	);
	expect(html).toMatch(/^<div[^>]* class="viewer"[^>]*><\/div>de off 0$/);
});

it('Svelte renders', () => {
	const { body } = renderSvelte(FeaturesHarness, {
		props: { initial: { defaults: { locale: 'de' }, props: {} } },
	});
	expect(body).toContain('off 0 de');
	expect(body).not.toContain('<visio-viewer');
});

it('Angular and plain JavaScript create their hooks', () => {
	const injector = Injector.create({
		providers: [angular.provideOfficeDefaults({ locale: 'de' })],
	});
	expect(runInInjectionContext(injector, () => angular.injectOfficeDefaults()())).toEqual({
		locale: 'de',
	});
	expect(vanilla.createVisioCollaboration().getSnapshot().status).toBe('off');
	expect(vanilla.createVisioAssistant().getSnapshot().pending).toEqual([]);
});
