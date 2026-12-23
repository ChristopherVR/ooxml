import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createStore } from '../state/store';
import { createInitialViewerState } from '../state/viewer-state';
import type { ViewerState } from '../state/viewer-state';
import { getElementsOwning } from './editor-active-elements';
import { createClipboardActions } from './editor-clipboard-actions';
import type { EditorOps } from './editor-operations';

function el(id: string, extra: Partial<PptxElement> = {}): PptxElement {
	return { type: 'shape', id, x: 0, y: 0, width: 10, height: 10, ...extra } as PptxElement;
}

function slide(elements: PptxElement[]): PptxSlide {
	return { id: 's', rId: 'rId-s', slideNumber: 1, elements };
}

/** An open file that names the elements it takes over. */
function file(name: string): PptxHandler {
	const source = {};
	return {
		copySource: () => source,
		ownsCopySource: (other: unknown) => other === source,
		adoptElements: vi.fn(async (elements: PptxElement[]) => ({
			elements: elements.map((element) => ({ ...element, name })),
			leftOut: ['part'],
		})),
	} as unknown as PptxHandler;
}

function harness(elements: PptxElement[]) {
	const store = createStore<ViewerState>({
		...createInitialViewerState(),
		editable: true,
		slides: [slide(elements)],
		currentSlide: 0,
	});
	const ops: EditorOps = {
		selectedElement: () => undefined,
		select: vi.fn(),
		pushHistory: vi.fn(),
		commitChange: vi.fn(),
		deleteSelected: vi.fn(),
	} as unknown as EditorOps;
	const actions = createClipboardActions({ store, ops });
	return { store, actions };
}

describe('createClipboardActions copy (system clipboard)', () => {
	it('keeps the internal payload and offers the shape text to other apps', async () => {
		const writeText = vi.fn(async () => undefined);
		vi.stubGlobal('ClipboardItem', undefined);
		vi.stubGlobal('navigator', { clipboard: { writeText } });
		try {
			const shape = el('a', { text: 'Copied' } as Partial<PptxElement>);
			const store = createStore<ViewerState>({
				...createInitialViewerState(),
				editable: true,
				slides: [slide([shape])],
				currentSlide: 0,
				selectedElementId: 'a',
				selectedElementIds: ['a'],
			});
			const ops = { selectedElement: () => shape } as unknown as EditorOps;
			createClipboardActions({ store, ops }).copy();
			expect(store.get().clipboardPayload?.element.id).toBe('a');
			await vi.waitFor(() => expect(writeText).toHaveBeenCalledWith('Copied'));
		} finally {
			vi.unstubAllGlobals();
		}
	});
});

describe('createClipboardActions paste (Keep Source Formatting)', () => {
	it('records the pasted clone as its own pristine Paste Options source', () => {
		const { store, actions } = harness([el('a')]);
		store.set({ clipboardPayload: { element: el('a'), isTemplate: false } });
		actions.paste();
		const toolbar = store.get().pasteOptionsToolbar;
		expect(toolbar).toHaveLength(1);
		expect(toolbar?.[0].id).toBe(store.get().slides[0].elements[1].id);
	});
});

describe('pasting into the template layer', () => {
	it.each(['paste', 'pasteSpecial'] as const)(
		'%s keeps the pasted shape in the template layer',
		(command) => {
			const shape = el('a');
			const { store, actions } = harness([shape]);
			store.set({
				editTemplateMode: true,
				templateElementsBySlideId: { s: [el('layout-original')] },
				clipboardPayload: { element: shape, isTemplate: false },
			});

			if (command === 'paste') {
				actions.paste();
			} else {
				actions.pasteWithFormat('keep-source-formatting');
			}

			expect(store.get().slides[0]?.elements).toEqual([shape]);
			const template = store.get().templateElementsBySlideId.s;
			expect(template?.map(({ id }) => id)).toEqual([
				'layout-original',
				expect.stringMatching(/^(layout|master)-/),
			]);
			const selected = store.get().selectedElementId;
			expect(typeof selected).toBe('string');
			if (!selected) throw new Error('Paste did not select an element');
			expect(getElementsOwning(store.get(), selected)).toBe(template);
		},
	);
});
it('routes every pasted group member to the active template, not the source slide', () => {
	const shape = el('original-slide-child');
	const group: PptxElement = {
		type: 'group',
		id: 'original-slide-group',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		children: [shape],
	};
	const { store, actions } = harness([group]);
	store.set({
		editTemplateMode: true,
		clipboardPayload: { element: group, isTemplate: false },
	});
	actions.paste();
	const template = store.get().templateElementsBySlideId.s;
	const pasted = template?.[0];
	if (pasted?.type !== 'group') throw new Error('Paste did not insert a template group');
	const child = pasted.children[0];
	expect(child?.id).toMatch(/^layout-/);
	if (!child) throw new Error('Paste did not preserve the group child');
	expect(getElementsOwning(store.get(), child.id)).toBe(template);
	expect(store.get().slides[0]?.elements).toEqual([group]);
});

describe('createClipboardActions pasteWithFormat', () => {
	it('applies use-destination-theme to the inserted clone', () => {
		const styled = el('a', { shapeStyle: { fillColor: '#ff0000' } } as Partial<PptxElement>);
		const { store, actions } = harness([styled]);
		store.set({ clipboardPayload: { element: styled, isTemplate: false } });
		const id = actions.pasteWithFormat('use-destination-theme');
		expect(id).not.toBeNull();
		const pasted = store.get().slides[0].elements.find((e) => e.id === id) as PptxElement & {
			shapeStyle?: { fillColor?: string };
		};
		expect(pasted.shapeStyle?.fillColor).toBeUndefined();
	});

	it('inserts a bare text box for keep-text-only', () => {
		const withText = el('a', { text: 'Hello' } as Partial<PptxElement>);
		const { store, actions } = harness([withText]);
		store.set({ clipboardPayload: { element: withText, isTemplate: false } });
		const id = actions.pasteWithFormat('keep-text-only');
		const pasted = store.get().slides[0].elements.find((e) => e.id === id);
		expect(pasted).toMatchObject({ type: 'text', text: 'Hello' });
	});

	it('returns null with an empty clipboard', () => {
		const { actions } = harness([el('a')]);
		expect(actions.pasteWithFormat('picture')).toBeNull();
	});
});

describe('createClipboardActions reformatPasted / replaceElement', () => {
	it('re-derives from the frozen source clone, never cumulatively', () => {
		const styled = el('a', {
			text: 'Hello',
			shapeStyle: { fillColor: '#ff0000' },
		} as Partial<PptxElement>);
		const { store, actions } = harness([styled]);
		store.set({ clipboardPayload: { element: styled, isTemplate: false } });
		const id = actions.pasteWithFormat('keep-source-formatting') as string;
		const sourceClone = store.get().pasteOptionsToolbar?.[0]?.sourceClone as PptxElement;

		actions.reformatPasted(id, sourceClone, 'keep-text-only');
		expect(store.get().slides[0].elements.find((e) => e.id === id)?.type).toBe('text');

		actions.reformatPasted(id, sourceClone, 'use-destination-theme');
		const reformatted = store.get().slides[0].elements.find((e) => e.id === id) as PptxElement & {
			shapeStyle?: { fillColor?: string };
		};
		expect(reformatted.type).toBe('shape');
		expect(reformatted.shapeStyle?.fillColor).toBeUndefined();
	});

	it('is a no-op for picture (the caller rasterizes and calls replaceElement itself)', () => {
		const { store, actions } = harness([el('a')]);
		const before = store.get().slides[0].elements;
		actions.reformatPasted('a', el('a'), 'picture');
		expect(store.get().slides[0].elements).toBe(before);
	});
});

it('pastes a copy from another file as part of the open one, with a notice', async () => {
	vi.stubGlobal('ClipboardItem', undefined);
	vi.stubGlobal('navigator', {});
	try {
		const shape = el('a');
		const { store } = harness([shape]);
		const [first, second] = [file('first'), file('second')];
		let open = first;
		const ops = {
			selectedElement: () => shape,
			pushHistory: vi.fn(),
			commitChange: vi.fn(),
		} as unknown as EditorOps;
		const actions = createClipboardActions({ store, ops, getHandler: () => open });
		actions.copy();
		open = second;
		const done = vi.fn();
		expect(actions.pasteWithFormat('keep-source-formatting', done)).toBeNull();
		await vi.waitFor(() => expect(done).toHaveBeenCalledOnce());
		actions.paste();
		expect(store.get().slides[0].elements.map(({ name }) => name)).toEqual([
			undefined,
			'second',
			'second',
		]);
		expect(second.adoptElements).toHaveBeenCalledOnce();
		expect(store.get().compatToasts).toMatchObject([{ id: 'paste-left-out' }]);

		// Another slide is shown when the paste ends: it still goes to its own, and selects nothing.
		store.set({ slides: [...store.get().slides, { ...slide([]), id: 'other' }] });
		const selected = store.get().selectedElementId;
		open = file('third');
		actions.pasteWithFormat('keep-source-formatting', done);
		store.set({ currentSlide: 1 });
		await vi.waitFor(() => expect(store.get().slides[0].elements).toHaveLength(4));
		expect(store.get().slides[1].elements).toEqual([]);
		expect(store.get().selectedElementId).toBe(selected);
		expect(done).toHaveBeenCalledOnce();
	} finally {
		vi.unstubAllGlobals();
	}
});
