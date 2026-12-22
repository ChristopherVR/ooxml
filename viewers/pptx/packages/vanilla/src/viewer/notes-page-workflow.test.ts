import { afterEach, describe, expect, it, vi } from 'vitest';

import type { EditorController } from './editor';
import { createTranslator } from './i18n';
import { createNotesPageWorkflow } from './notes-page-workflow';
import { createInitialViewerState, createStore } from './state';
import type { ViewerState } from './state';
import { openMasterTab, toggleMasterView } from './template-view-control';

afterEach(() => document.body.replaceChildren());

function state(): ViewerState {
	return {
		...createInitialViewerState(),
		editable: true,
		notesCanvasSize: { width: 720, height: 960 },
		slides: [1, 2].map((n) => ({
			id: `slide-${n}`,
			rId: `rId${n}`,
			slideNumber: n,
			elements: [],
			notes: `Notes ${n}`,
		})),
	};
}

describe('notes page workflow', () => {
	it('follows the store while open and routes its events to the editor', () => {
		const store = createStore(state());
		const commitNotes = vi.fn();
		const commitNotesShapes = vi.fn();
		const goToSlide = vi.fn();
		const workflow = createNotesPageWorkflow({
			doc: document,
			t: createTranslator(),
			store,
			editor: { commitNotes, commitNotesShapes } as unknown as EditorController,
			root: () => document.body,
			goToSlide,
		});
		workflow.open();
		const view = document.querySelector('pptx-ui-notes-page')!;
		expect(view.state?.slideIndex).toBe(0);
		store.set({ currentSlide: 1 });
		expect(view.state?.slideIndex).toBe(1);

		const segments = [{ text: 'New', style: {} }];
		const send = (type: string, detail?: object) =>
			view.dispatchEvent(new CustomEvent(type, { detail }));
		send('notes-page-change', { slideIndex: 1, notes: 'New', segments });
		expect(commitNotes).toHaveBeenCalledExactlyOnceWith('New', segments, 1);
		const notesShapes = [{ id: 'notes-added-1', type: 'text', x: 1, y: 2, width: 3, height: 4 }];
		send('notes-page-objects', { slideIndex: 1, notesShapes });
		expect(commitNotesShapes).toHaveBeenCalledExactlyOnceWith(1, notesShapes);
		send('notes-page-select', { slideIndex: 0 });
		expect(goToSlide).toHaveBeenCalledExactlyOnceWith(0);

		send('notes-page-close');
		expect(document.querySelector('pptx-ui-notes-page')).toBeNull();
		store.set({ currentSlide: 0 });
		expect(view.state?.slideIndex).toBe(1);
	});
});

it('reports notes still being typed when the viewer takes the page away', async () => {
	const commitNotes = vi.fn();
	const workflow = createNotesPageWorkflow({
		doc: document,
		t: createTranslator(),
		store: createStore(state()),
		editor: { commitNotes } as unknown as EditorController,
		root: () => document.body,
		goToSlide: vi.fn(),
	});
	workflow.open();
	const view = document.querySelector('pptx-ui-notes-page')!;
	// What the page shows loads when it first opens.
	await vi.waitFor(() => expect(view.shadowRoot!.querySelector('.notes')).not.toBeNull(), 60_000);
	const editor = view.shadowRoot!.querySelector('.notes')!;
	editor.innerHTML = '<div>Last words</div>';
	editor.dispatchEvent(new Event('input', { bubbles: true }));
	workflow.close();
	expect(commitNotes).toHaveBeenCalledExactlyOnceWith('Last words', expect.anything(), 0);
}, 90_000);

describe('notes and handout master tabs', () => {
	it('open on a default master without marking the deck as changed', () => {
		const patch = toggleMasterView(state(), 'notes')!;
		expect(patch).toMatchObject({ masterViewTab: 'notes', editTemplateMode: true });
		expect(patch.notesMaster?.elements?.length).toBeGreaterThan(0);
		expect(patch).not.toHaveProperty('dirty');
	});

	it('move between tabs, and leave the view from the open one', () => {
		const open = { ...state(), ...openMasterTab(state(), 'notes') };
		expect(toggleMasterView(open, 'handout')).toMatchObject({ masterViewTab: 'handout' });
		expect(toggleMasterView(open, 'notes')).toMatchObject({ masterViewTarget: null });
	});
});
