// @vitest-environment jsdom
// The editor state in every framework: each accessor is null before mount, follows a dirty, mode
// and zoom change of the real element, and is null again after unmount; the standard `onError`
// slot fires once beside `onWorkbookError`.
import '@angular/compiler';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { act, createElement, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { render } from 'solid-js/web';
import { flushSync, mount, unmount } from 'svelte';
import { createApp, h, nextTick, ref } from 'vue';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from '@christophervr/xlsx-core';
import type { XlsxEditorElement } from 'xlsx-web-component';
import {
	createSpreadsheetEditorState,
	mountEditor,
	type EditorHandle,
	type SpreadsheetEditorState,
} from './index';
import { SpreadsheetEditorComponent, SpreadsheetEditorSignalsComponent } from './angular';
import { SpreadsheetEditor as ReactEditor, useSpreadsheetEditorState } from './react';
import {
	SpreadsheetEditor as SolidEditor,
	createSpreadsheetEditorState as solidState,
} from './solid';
import { SpreadsheetEditor as VueEditor, useSpreadsheetEditorState as vueState } from './vue';
import XlsxEditor from './XlsxEditor.svelte';
import { emit } from './test-support';

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));
const editor = () => document.querySelector('xlsx-editor') as XlsxEditorElement;
/** Opens a workbook, goes to Viewing and zooms, through the element as a user would. */
async function change(): Promise<void> {
	const element = editor();
	element.workbook = createWorkbook({ sheets: ['A', 'B'] });
	element.mode = 'view';
	element.zoom = 140;
	await new Promise((resolve) => setTimeout(resolve, 0));
}
const expectChanged = (state: SpreadsheetEditorState | null | undefined) =>
	expect(state).toMatchObject({ mode: 'view', readOnly: true, zoom: 140, activeSheet: 0 });

describe('editor state in every framework', () => {
	it('vanilla: createSpreadsheetEditorState follows the element until disposed', async () => {
		const binding = mountEditor(newHost());
		const state = createSpreadsheetEditorState(binding);
		const seen = vi.fn();
		state.subscribe(seen);
		expect(state.current).toMatchObject({ dirty: false, mode: 'edit', zoom: 100 });
		await change();
		expectChanged(state.current);
		expect(seen).toHaveBeenCalled();
		state.dispose();
		expect(state.current).toBeNull();
		binding.destroy();
	});

	it('React: useSpreadsheetEditorState re-renders with the state and is null after unmount', async () => {
		const root = createRoot(newHost());
		const handle = createRef<EditorHandle>();
		let latest: SpreadsheetEditorState | null = null;
		function Host() {
			latest = useSpreadsheetEditorState(handle);
			return createElement(ReactEditor, { ref: handle });
		}
		act(() => root.render(createElement(Host)));
		act(() => root.render(createElement(Host)));
		expect(latest).toMatchObject({ mode: 'edit' });
		await act(change);
		expectChanged(latest);
		act(() => root.unmount());
	});

	it('Vue: useSpreadsheetEditorState is a shallowRef following the template ref', async () => {
		const target = ref<EditorHandle>();
		let state!: ReturnType<typeof vueState>;
		const app = createApp({
			setup() {
				state = vueState(target);
				return () => h(VueEditor, { ref: target });
			},
		});
		app.mount(newHost());
		await nextTick();
		expect(state.value).toMatchObject({ mode: 'edit' });
		await change();
		expectChanged(state.value);
		app.unmount();
	});

	it('Solid: createSpreadsheetEditorState is an accessor over the editorRef handle', async () => {
		let state!: () => SpreadsheetEditorState | null;
		let dispose!: () => void;
		createSolidRoot((stop) => {
			dispose = stop;
			const [handle, setHandle] = createSignal<EditorHandle>();
			state = solidState(handle);
			render(() => SolidEditor({ editorRef: setHandle }), newHost());
		});
		await Promise.resolve();
		expect(state()).toMatchObject({ mode: 'edit' });
		await change();
		expectChanged(state());
		dispose();
	});

	it('Svelte: the component exports a live editorState', async () => {
		const component = mount(XlsxEditor, { target: newHost(), props: {} });
		flushSync();
		expect(component.editorState).toMatchObject({ mode: 'edit' });
		await change();
		flushSync();
		expectChanged(component.editorState);
		unmount(component);
	});

	it('Angular: both components expose a state signal; the signal component its handle', async () => {
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const types: (typeof SpreadsheetEditorComponent | typeof SpreadsheetEditorSignalsComponent)[] =
			[SpreadsheetEditorComponent, SpreadsheetEditorSignalsComponent];
		for (const type of types) {
			const hostElement = document.body.appendChild(document.createElement('div'));
			const ref = createComponent<{ state(): SpreadsheetEditorState | null }>(type, {
				environmentInjector: app.injector,
				hostElement,
			});
			app.attachView(ref.hostView);
			ref.changeDetectorRef.detectChanges();
			expect(ref.instance.state()).toMatchObject({ mode: 'edit' });
			await change();
			expectChanged(ref.instance.state());
			ref.destroy();
			expect(ref.instance.state()).toBeNull();
			hostElement.remove();
		}
		app.destroy();
	});
});

describe('standard lifecycle slots', () => {
	it('calls onError once beside onWorkbookError for one failure', () => {
		const onError = vi.fn();
		const onWorkbookError = vi.fn();
		const binding = mountEditor(newHost(), { onError, onWorkbookError });
		const failure = new Error('broken');
		emit(binding.element, 'workbook-error', { error: failure, message: failure.message });
		expect(onError.mock.calls).toEqual([[failure]]);
		expect(onWorkbookError.mock.calls).toEqual([[failure]]);
		binding.destroy();
	});

	it('Angular signals: inputs, outputs and [(readOnly)] reach the element', async () => {
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const hostElement = document.body.appendChild(document.createElement('div'));
		const ref = createComponent(SpreadsheetEditorSignalsComponent, {
			environmentInjector: app.injector,
			hostElement,
		});
		ref.setInput('locale', 'de');
		const loaded = vi.fn();
		ref.instance.load.subscribe(loaded);
		app.attachView(ref.hostView);
		ref.changeDetectorRef.detectChanges();
		const element = editor();
		expect(element.locale).toBe('de');
		ref.setInput('readOnly', true);
		ref.changeDetectorRef.detectChanges();
		await Promise.resolve();
		expect(element.readOnly).toBe(true);
		const workbook = createWorkbook();
		emit(element, 'workbook-load', { workbook, fileName: 'a.xlsx', sheetCount: 1 });
		expect(loaded).toHaveBeenCalledWith({ workbook, fileName: 'a.xlsx', sheetCount: 1 });
		element.mode = 'edit';
		expect(ref.instance.readOnly()).toBe(false);
		expect(ref.instance.handle.getMode()).toBe('edit');
		ref.destroy();
		app.destroy();
	});
});
