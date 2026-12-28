// @vitest-environment jsdom
// `fonts` is a shared prop: every binding forwards it to `<docx-editor>`, which registers the
// faces before a loaded document is laid out. A new array of the same entries is not a change.
import '@angular/compiler';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { render } from 'solid-js/web';
import { createApp, h, nextTick, shallowRef } from 'vue';
import { afterEach, describe, expect, it } from 'vitest';
import type { DocxEditorElement, HostFont, HostFontsOption } from 'docx-web-component';
import { WordEditorComponent } from './angular';
import { EDITOR_PROP_KEYS, mountEditor } from './index';
import { WordEditor as ReactEditor } from './react';
import { WordEditor as SolidEditor } from './solid';
import { WordEditor as VueEditor } from './vue';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
afterEach(() => document.body.replaceChildren());

const data = new Uint8Array([0, 1, 0, 0]);
const fonts = (): HostFont[] => [{ family: 'Acme Sans', data }];
function host(): HTMLElement {
	const element = document.createElement('div');
	document.body.append(element);
	return element;
}
const editorIn = (root: ParentNode) => root.querySelector('docx-editor') as DocxEditorElement;

describe('fonts through every binding', () => {
	it('is part of the shared contract', () => {
		expect(EDITOR_PROP_KEYS).toContain('fonts');
	});

	it('Vanilla: forwards the files, keeps them for the same entries, clears them when left out', () => {
		const first = fonts();
		const binding = mountEditor(host(), { fonts: first });
		expect(binding.element.fonts).toBe(first);
		// A re-render with a new array of the same entries writes nothing.
		binding.update({ fonts: fonts() });
		expect(binding.element.fonts).toBe(first);
		binding.update({});
		expect(binding.element.fonts).toBeUndefined();
		binding.destroy();
	});

	it('React', () => {
		const container = host();
		const root = createRoot(container);
		const first = fonts();
		act(() => root.render(createElement(ReactEditor, { fonts: first })));
		expect(editorIn(container).fonts).toBe(first);
		act(() => root.render(createElement(ReactEditor, { fonts: null })));
		expect(editorIn(container).fonts).toBeUndefined();
		act(() => root.unmount());
	});

	it('Vue', async () => {
		const container = host();
		const first = fonts();
		const current = shallowRef<HostFontsOption>(first);
		const app = createApp({ render: () => h(VueEditor, { fonts: current.value }) });
		app.mount(container);
		expect(editorIn(container).fonts).toBe(first);
		current.value = null;
		await nextTick();
		expect(editorIn(container).fonts).toBeUndefined();
		app.unmount();
	});

	it('Solid', () => {
		const container = host();
		const first = fonts();
		const [current, setCurrent] = createSignal<HostFontsOption>(first);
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
		expect(editorIn(container).fonts).toBe(first);
		setCurrent(undefined);
		expect(editorIn(container).fonts).toBeUndefined();
		dispose();
	});

	it('Angular', async () => {
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const hostElement = document.createElement('word-editor');
		document.body.append(hostElement);
		const component = createComponent(WordEditorComponent, {
			environmentInjector: app.injector,
			hostElement,
		});
		const first = fonts();
		component.setInput('fonts', first);
		app.attachView(component.hostView);
		component.changeDetectorRef.detectChanges();
		expect(editorIn(hostElement).fonts).toBe(first);
		component.setInput('fonts', null);
		component.changeDetectorRef.detectChanges();
		expect(editorIn(hostElement).fonts).toBeUndefined();
		component.destroy();
		app.destroy();
	});

	it('Svelte', () => {
		// The component is compiled by the package build, not here; check what it forwards instead.
		const source = readFileSync(resolve(__dirname, 'WordEditor.svelte'), 'utf8');
		const attach = /use:attach=\{resolveDefaults\(\s*\{([^}]*)\}/.exec(source)?.[1] ?? '';
		expect(attach).toMatch(/\bfonts\b/);
		expect(source).toMatch(/let \{[^}]*\bfonts\b[^}]*\}: Props = \$props\(\)/);
	});
});
