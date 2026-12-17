// @vitest-environment jsdom
// The lifecycle surface every adapter shares: the new element events reach their callbacks, the
// handle drives pages, zoom, history and mode, and the building blocks report dirty, selection,
// collaboration and action availability.
import '@angular/compiler';
import { act, createElement, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot } from 'solid-js';
import { render } from 'solid-js/web';
import { createApp, h, ref } from 'vue';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from '../../core/src/index';
import { createBuildingBlockSession } from './building-blocks';
import { mountEditor, type EditorHandle } from './index';
import { WordEditor as ReactEditor } from './react';
import { WordEditor as SolidEditor } from './solid';
import { WordEditor as VueEditor } from './vue';

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
interface TestView {
	state: { doc: unknown; selection: object; tr: { setSelection(selection: unknown): unknown } };
	dispatch(transaction: unknown): void;
}
const newHost = () => document.body.appendChild(document.createElement('div'));
function model() {
	const document = createDocument();
	document.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Lifecycle' }] }];
	return document;
}

/** The same checks for every framework's handle, once it is mounted with a document. */
function exercise(handle: EditorHandle) {
	expect(handle.setZoom(140)).toBe(true);
	expect(handle.getZoom()).toBe(140);
	expect(handle.getMode()).toBe('edit');
	handle.setMode('view');
	expect(handle.getMode()).toBe('view');
	expect(handle.element.readOnly).toBe(true);
	handle.setMode('edit');
	expect(handle.setView('draft')).toBe(true);
	expect(handle.getView()).toBe('draft');
	expect(handle.getPageCount()).toBe(1);
	expect(handle.goToPage(2)).toBe(false);
	expect(handle.canUndo()).toBe(false);
	expect(handle.undo()).toBe(false);
	expect(handle.getSelection()).not.toBeUndefined();
}

describe('mountEditor (vanilla and the web component)', () => {
	it('reports document-load, zoom-change and mode-change and drives the handle', () => {
		const onDocumentLoad = vi.fn();
		const onZoomChange = vi.fn();
		const onModeChange = vi.fn();
		const binding = mountEditor(newHost(), { onDocumentLoad, onZoomChange, onModeChange });
		const document = model();
		binding.update({ documentModel: document, onDocumentLoad, onZoomChange, onModeChange });
		expect(onDocumentLoad).toHaveBeenCalledWith(expect.objectContaining({ model: document }));
		exercise(binding);
		expect(onZoomChange).toHaveBeenCalledWith(140);
		expect(onModeChange).toHaveBeenCalledWith({ mode: 'view', view: expect.any(String) });
		binding.destroy();
	});
});

describe('every framework handle', () => {
	it('React ref', async () => {
		const root = createRoot(newHost());
		const handle = createRef<EditorHandle>();
		await act(async () =>
			root.render(createElement(ReactEditor, { ref: handle, documentModel: model() })),
		);
		exercise(handle.current!);
		act(() => root.unmount());
	});
	it('Vue template ref', () => {
		const editor = ref<EditorHandle>();
		const app = createApp({
			render: () => h(VueEditor, { ref: editor, documentModel: model() }),
		});
		app.mount(newHost());
		exercise(editor.value!);
		app.unmount();
	});
	it('Solid editorRef', () => {
		let handle: EditorHandle | undefined;
		let dispose!: () => void;
		createSolidRoot((stop) => {
			dispose = stop;
			render(
				() => SolidEditor({ documentModel: model(), editorRef: (value) => (handle = value) }),
				newHost(),
			);
		});
		exercise(handle!);
		dispose();
	});
	it('Angular component instance', async () => {
		const { WordEditorComponent } = await import('./angular');
		const host = newHost();
		const instance = Object.create(WordEditorComponent.prototype) as InstanceType<
			typeof WordEditorComponent
		>;
		expect(() => instance.getZoom()).toThrow('not mounted');
		const binding = mountEditor(host, { documentModel: model() });
		Object.assign(instance, { binding });
		exercise(instance as unknown as EditorHandle);
		binding.destroy();
	});
});

describe('building blocks', () => {
	it('report dirty, selection, collaboration and action availability', () => {
		const session = createBuildingBlockSession({ documentModel: model(), canEdit: true });
		try {
			expect(session.state.actions.availability.undo).toBe(false);
			expect(session.state.collaboration).toBeNull();
			session.canvasProps.mount(newHost());
			expect(session.state.mode).toBe('edit');
			expect(session.state.collaboration).toMatchObject({ active: false, status: 'off' });
			expect(session.state.actions.availability.save).toBe(true);
			const actions = session.state.actions;
			// The editor's own view (a test seam); its selection class makes a text selection.
			const view = (session.handle.element as unknown as { view: TestView }).view;
			const Selection = view.state.selection.constructor as unknown as {
				create(doc: unknown, from: number, to: number): unknown;
			};
			view.dispatch(view.state.tr.setSelection(Selection.create(view.state.doc, 1, 4)));
			expect(session.state.toolbarProps!.onBold()).toBe(true);
			expect(session.state.dirty).toBe(true);
			expect(session.state.actions.availability.undo).toBe(true);
			expect(session.state.actions).not.toBe(actions);
			expect(session.state.selection).toMatchObject({ text: 'Lif' });
			expect(session.state.actions.undo()).toBe(true);
			session.handle.markClean();
			expect(session.state.dirty).toBe(false);
			session.handle.setMode('view');
			expect(session.state.mode).toBe('view');
			expect(session.handle.setZoom(120)).toBe(true);
			expect(session.state.statusProps?.zoom).toBe(120);
		} finally {
			session.destroy();
		}
	});
});
