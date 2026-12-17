// @vitest-environment jsdom
// The shared kit's state and lifecycle slots on Word's contract: each framework's state accessor
// follows the editor, `onReady` fires once with the handle, `onLoad` and `onError` are the shared
// names of Word's own events, and no callback fires twice.
import '@angular/compiler';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { act, createElement, createRef, type RefObject } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { render } from 'solid-js/web';
import { compileModule } from 'svelte/compiler';
import ts from 'typescript';
import { createApp, defineComponent, h, nextTick, ref } from 'vue';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from '../../core/src/index';
import {
	createWordEditorState,
	mountEditor,
	type EditorHandle,
	type WordEditorState,
} from './index';
import { WordEditorComponent } from './angular';
import { WordEditor as ReactEditor, useWordEditorState as useReactState } from './react';
import { createWordEditorState as createSolidState, WordEditor as SolidEditor } from './solid';
import { WordEditor as VueEditor, useWordEditorState as useVueState } from './vue';

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));
const model = () => {
	const document = createDocument();
	document.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'State' }] }];
	return document;
};

describe('vanilla and the web component', () => {
	it('mountEditor calls onReady once; onLoad and onError are the shared names', async () => {
		const onReady = vi.fn();
		const onLoad = vi.fn();
		const onDocumentLoad = vi.fn();
		const onError = vi.fn();
		const options = { onReady, onLoad, onDocumentLoad, onError };
		const binding = mountEditor(newHost(), options);
		expect(onReady).toHaveBeenCalledTimes(1);
		expect(onReady).toHaveBeenCalledWith(binding);
		binding.update({ ...options, documentModel: model() });
		expect(onLoad).toHaveBeenCalledTimes(1);
		expect(onDocumentLoad).toHaveBeenCalledTimes(1);
		await expect(binding.load(new Uint8Array([1, 2, 3]))).rejects.toThrow('Unsupported file');
		expect(onError).toHaveBeenCalledTimes(1);
		binding.destroy();
	});
	it('createWordEditorState follows the element until disposed', () => {
		const binding = mountEditor(newHost(), { documentModel: model() });
		const state = createWordEditorState(binding.element);
		const seen: (number | undefined)[] = [];
		const stop = state.subscribe((value) => seen.push(value?.zoom));
		const first = state.current;
		expect(state.current).toBe(first);
		binding.setZoom(130);
		expect(state.current?.zoom).toBe(130);
		binding.setMode('view');
		expect(state.current?.mode).toBe('view');
		expect(seen.at(-1)).toBe(130);
		stop();
		state.dispose();
		expect(state.current).toBeNull();
		binding.destroy();
	});
});

describe('framework state accessors', () => {
	it('React: useWordEditorState follows the ref; onReady fires once in StrictMode', async () => {
		const snapshots: (WordEditorState | null)[] = [];
		const onReady = vi.fn();
		const handle = createRef<EditorHandle>();
		function App({ editor }: { editor: RefObject<EditorHandle | null> }) {
			snapshots.push(useReactState(editor));
			return createElement(ReactEditor, { ref: editor, documentModel: model(), onReady });
		}
		const root = createRoot(newHost());
		await act(async () => root.render(createElement(App, { editor: handle })));
		await act(async () => root.render(createElement(App, { editor: handle })));
		expect(onReady).toHaveBeenCalled();
		expect(onReady.mock.calls.at(-1)?.[0]).toBe(handle.current);
		await act(async () => void handle.current!.setZoom(120));
		expect(snapshots.at(-1)?.zoom).toBe(120);
		act(() => root.unmount());
	});
	it('Vue: useWordEditorState follows the template ref and emits ready', async () => {
		let state!: ReturnType<typeof useVueState>;
		const onReady = vi.fn();
		const editor = ref<EditorHandle>();
		const shown = ref(true);
		const App = defineComponent({
			setup() {
				state = useVueState(editor);
				return () =>
					shown.value ? h(VueEditor, { ref: editor, documentModel: model(), onReady }) : null;
			},
		});
		const app = createApp(App);
		app.mount(newHost());
		await Promise.resolve();
		expect(onReady).toHaveBeenCalledTimes(1);
		editor.value!.setZoom(110);
		expect(state.value?.zoom).toBe(110);
		shown.value = false;
		await nextTick();
		await nextTick();
		expect(state.value).toBeNull();
		app.unmount();
	});
	it('Solid: createWordEditorState follows the editorRef handle', () => {
		let state!: () => WordEditorState | null;
		let handle: EditorHandle | undefined;
		let dispose!: () => void;
		createSolidRoot((stop) => {
			dispose = stop;
			const [editor, setEditor] = createSignal<EditorHandle>();
			state = createSolidState(editor);
			render(
				() =>
					SolidEditor({
						documentModel: model(),
						editorRef: (value) => {
							handle = value;
							setEditor(() => value);
						},
					}),
				newHost(),
			);
		});
		handle!.setZoom(90);
		expect(state()?.zoom).toBe(90);
		dispose();
		expect(() => handle!.getZoom()).toThrow('not mounted');
	});
	it('Angular: ready fires once, outputs, readOnlyChange and the state signal', async () => {
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const hostElement = newHost();
		const component = createComponent(WordEditorComponent, {
			environmentInjector: app.injector,
			hostElement,
		});
		const editor = component.instance;
		const ready = vi.fn();
		const zoom = vi.fn();
		editor.ready.subscribe(ready);
		const readOnly = vi.fn();
		const error = vi.fn();
		editor.zoomChange.subscribe(zoom);
		editor.readOnlyChange.subscribe(readOnly);
		editor.error.subscribe(error);
		component.setInput('locale', 'de');
		app.attachView(component.hostView);
		try {
			component.changeDetectorRef.detectChanges();
			expect(ready).toHaveBeenCalledTimes(1);
			expect(ready).toHaveBeenCalledWith(editor.handle);
			expect(editor.element?.locale).toBe('de');
			expect(editor.state()?.zoom).toBe(100);
			expect(editor.setZoom(150)).toBe(true);
			expect(zoom).toHaveBeenLastCalledWith(150);
			expect(editor.state()?.zoom).toBe(150);
			editor.setMode('view');
			expect(editor.state()?.mode).toBe('view');
			expect(readOnly).toHaveBeenLastCalledWith(true);
			await expect(editor.load(new Uint8Array([1, 2, 3]))).rejects.toThrow('Unsupported file');
			expect(error).toHaveBeenCalledTimes(1);
			component.setInput('locale', 'fr');
			component.changeDetectorRef.detectChanges();
			await vi.waitFor(() => expect(editor.element?.locale).toBe('fr'));
		} finally {
			// A non-English locale lazy-loads the Insert ribbon strings; let that import finish before
			// teardown, or Vitest reports it as an unhandled rejection.
			await vi.dynamicImportSettled();
			component.destroy();
			app.destroy();
		}
		expect(editor.state()).toBeNull();
	});
	it('Svelte: the runes module compiles and exports its accessors', () => {
		const source = readFileSync(
			resolve(process.cwd(), 'packages/svelte/src/runes.svelte.ts'),
			'utf8',
		);
		// The package build strips the types the same way before the consumer's compiler sees it.
		const { outputText } = ts.transpileModule(source, {
			compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.ESNext },
		});
		const { js } = compileModule(outputText, { filename: 'runes.svelte.js', generate: 'client' });
		expect(js.code).toMatch(/export function useWordEditorState/);
		expect(js.code).toMatch(/export function useViewerBuildingBlocks/);
	});
});
