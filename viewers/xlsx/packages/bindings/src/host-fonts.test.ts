// @vitest-environment jsdom
// `fonts` is a shared prop: every binding forwards it to `<xlsx-editor>`, and a re-render that
// builds a new array of the same files is not a change (the element would register them again).
import '@angular/compiler';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { render } from 'solid-js/web';
import { flushSync, mount, unmount } from 'svelte';
import { createApp, h, nextTick, shallowRef } from 'vue';
import { afterEach, describe, expect, it } from 'vitest';
import type { HostFont, HostFontsOption, XlsxEditorElement } from 'xlsx-web-component';
import { SpreadsheetEditorComponent } from './angular';
import { EDITOR_PROP_KEYS, mountEditor } from './index';
import { SpreadsheetEditor as ReactEditor } from './react';
import { SpreadsheetEditor as SolidEditor } from './solid';
import { SpreadsheetEditor as VueEditor } from './vue';
import XlsxEditor from './XlsxEditor.svelte';
import { reactiveProps } from './test-svelte-props.svelte';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
afterEach(() => document.body.replaceChildren());

const data = new Uint8Array([0, 1, 0, 0]);
const acme: HostFont = { family: 'Acme', data };
const brand: HostFont = { family: 'Brand', src: 'https://fonts.example.test/brand.woff2' };
function host(): HTMLElement {
	const element = document.createElement('div');
	document.body.append(element);
	return element;
}
const editorIn = (root: ParentNode) => root.querySelector('xlsx-editor') as XlsxEditorElement;

describe('fonts through every binding', () => {
	it('is part of the shared contract', () => {
		expect(EDITOR_PROP_KEYS).toContain('fonts');
	});

	it('Vanilla: forwards the files, keeps them for an equal array, clears them when left out', () => {
		const binding = mountEditor(host(), { fonts: [acme] });
		const written = binding.element.fonts;
		expect(written).toStrictEqual([acme]);
		// A new array of the same bytes (and a copy of the entry) is no change.
		binding.update({ fonts: [{ family: 'Acme', data }] });
		expect(binding.element.fonts).toBe(written);
		binding.update({ fonts: [acme, brand] });
		expect(binding.element.fonts).toStrictEqual([acme, brand]);
		binding.update({ fonts: [{ family: 'Acme', data: new Uint8Array(data) }, brand] });
		expect(binding.element.fonts?.[0]).not.toBe(acme);
		binding.update({});
		expect(binding.element.fonts).toBeUndefined();
		binding.destroy();
	});

	it('React', () => {
		const container = host();
		const root = createRoot(container);
		act(() => root.render(createElement(ReactEditor, { fonts: [acme] })));
		const written = editorIn(container).fonts;
		expect(written).toStrictEqual([acme]);
		act(() => root.render(createElement(ReactEditor, { fonts: [acme] })));
		expect(editorIn(container).fonts).toBe(written);
		act(() => root.render(createElement(ReactEditor, { fonts: null })));
		expect(editorIn(container).fonts).toBeUndefined();
		act(() => root.unmount());
	});

	it('Vue', async () => {
		const container = host();
		const current = shallowRef<HostFontsOption>([acme]);
		const app = createApp({ render: () => h(VueEditor, { fonts: current.value }) });
		app.mount(container);
		expect(editorIn(container).fonts).toStrictEqual([acme]);
		current.value = [brand];
		await nextTick();
		expect(editorIn(container).fonts).toStrictEqual([brand]);
		current.value = null;
		await nextTick();
		expect(editorIn(container).fonts).toBeUndefined();
		app.unmount();
	});

	it('Solid', () => {
		const container = host();
		const [current, setCurrent] = createSignal<HostFontsOption>([acme]);
		let dispose!: () => void;
		createSolidRoot((stop) => {
			dispose = stop;
			render(
				() =>
					SolidEditor({
						get fonts() {
							return current();
						},
					}),
				container,
			);
		});
		expect(editorIn(container).fonts).toStrictEqual([acme]);
		setCurrent([brand]);
		expect(editorIn(container).fonts).toStrictEqual([brand]);
		setCurrent(undefined);
		expect(editorIn(container).fonts).toBeUndefined();
		dispose();
	});

	it('Angular', async () => {
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const hostElement = document.createElement('spreadsheet-editor');
		document.body.append(hostElement);
		const component = createComponent(SpreadsheetEditorComponent, {
			environmentInjector: app.injector,
			hostElement,
		});
		component.setInput('fonts', [acme]);
		app.attachView(component.hostView);
		component.changeDetectorRef.detectChanges();
		expect(editorIn(hostElement).fonts).toStrictEqual([acme]);
		component.setInput('fonts', null);
		component.changeDetectorRef.detectChanges();
		expect(editorIn(hostElement).fonts).toBeUndefined();
		component.destroy();
		app.destroy();
	});

	it('Svelte', () => {
		const target = host();
		const props = reactiveProps<{ fonts: HostFontsOption }>({ fonts: [acme] });
		const component = mount(XlsxEditor, { target, props });
		flushSync();
		expect(editorIn(target).fonts).toStrictEqual([acme]);
		props.fonts = [brand];
		flushSync();
		expect(editorIn(target).fonts).toStrictEqual([brand]);
		props.fonts = undefined;
		flushSync();
		expect(editorIn(target).fonts).toBeUndefined();
		unmount(component);
	});
});
