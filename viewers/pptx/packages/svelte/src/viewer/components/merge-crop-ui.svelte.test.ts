import { registerPptxWebControls } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import type { Component } from 'svelte';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { EditorState } from '../editor/editor-state.svelte';
import CropOverlay from './CropOverlay.svelte';
import ContextualTab from './ribbon/galleries/ContextualTab.svelte';
import ArrangeExtras from './ribbon/home/ArrangeExtras.svelte';

/**
 * The Merge Shapes and Crop ribbon controls and the on-canvas crop overlay,
 * mounted against a real `EditorState`.
 */

registerPptxWebControls();

let cleanups: Array<() => void> = [];

afterEach(() => {
	for (const cleanup of cleanups) {
		cleanup();
	}
	cleanups = [];
});

const RECT: PptxElement = {
	type: 'shape',
	id: 'a',
	x: 0,
	y: 0,
	width: 100,
	height: 100,
	shapeType: 'rect',
};
const ELLIPSE: PptxElement = {
	type: 'shape',
	id: 'b',
	x: 50,
	y: 50,
	width: 100,
	height: 100,
	shapeType: 'ellipse',
};
const PICTURE = {
	type: 'picture',
	id: 'pic',
	x: 200,
	y: 100,
	width: 200,
	height: 100,
	imageData: 'data:image/png;base64,AAAA',
} as PptxElement;

function makeEditor(elements: PptxElement[]): EditorState {
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	editor.setSlides([{ id: 's1', rId: 'rId1', slideNumber: 1, elements }]);
	return editor;
}

function render<P extends Record<string, unknown>>(component: Component<P>, props: P): HTMLElement {
	const target = document.createElement('div');
	document.body.appendChild(target);
	const instance = mount(component, { target, props });
	flushSync();
	cleanups.push(() => {
		unmount(instance);
		target.remove();
	});
	return target;
}

function control(target: HTMLElement, id: string): HTMLButtonElement {
	const node = target.querySelector<HTMLButtonElement>(`[data-pptx-ribbon-control="${id}"]`);
	if (!node) {
		throw new Error(`missing ribbon control ${id}`);
	}
	return node;
}

describe('merge shapes ribbon button', () => {
	it('is disabled with the hint until two mergeable shapes are selected', () => {
		const editor = makeEditor([RECT, ELLIPSE]);
		editor.selection.set('a');
		const target = render(ArrangeExtras, { editor });

		const button = control(target, 'merge-shapes');
		expect(button.disabled).toBeTruthy();
		expect(button.title).toBe('Select two or more shapes to merge them');

		editor.selection.setAll(['a', 'b']);
		flushSync();
		expect(button.disabled).toBeFalsy();
		expect(button.getAttribute('aria-label')).toBe('Merge Shapes');
	});

	it('lists five operations and replaces the two shapes with one custom shape', () => {
		const editor = makeEditor([RECT, ELLIPSE]);
		editor.selection.setAll(['a', 'b']);
		const target = render(ArrangeExtras, { editor });

		control(target, 'merge-shapes').click();
		flushSync();
		const items = [...target.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')];
		expect(items.map((item) => item.dataset.pptxMergeOp)).toStrictEqual([
			'union',
			'combine',
			'fragment',
			'intersect',
			'subtract',
		]);
		items[0].click();
		flushSync();

		expect(editor.activeElements).toHaveLength(1);
		const merged = editor.activeElements[0];
		expect(merged.type === 'shape' && merged.pathData).toBeTruthy();
	});
});

describe('crop ribbon controls', () => {
	it('toggles crop mode on a selected picture and is disabled for a shape', () => {
		const editor = makeEditor([PICTURE, RECT]);
		editor.selection.set('a');
		const target = render(ArrangeExtras, { editor });
		const crop = control(target, 'crop');
		expect(crop.disabled).toBeTruthy();
		expect(crop.title).toBe('Select a picture to crop it');

		editor.selection.set('pic');
		flushSync();
		crop.click();
		flushSync();
		expect(editor.cropOps.active).toBeTruthy();
		expect(crop.getAttribute('aria-pressed')).toBe('true');
	});

	it('applies a 1:1 aspect preset as one undoable update', () => {
		const editor = makeEditor([PICTURE]);
		editor.selection.set('pic');
		const target = render(ArrangeExtras, { editor });

		control(target, 'crop-menu').click();
		flushSync();
		target.querySelector<HTMLButtonElement>('[data-pptx-crop-aspect="1:1"]')?.click();
		flushSync();

		const pic = editor.elementById('pic');
		expect(pic?.width).toBeCloseTo(100);
		expect(pic?.height).toBeCloseTo(100);
		editor.undo();
		expect(editor.elementById('pic')?.width).toBe(200);
	});
});

describe('crop overlay', () => {
	function enterCrop(): { editor: EditorState; target: HTMLElement } {
		const editor = makeEditor([PICTURE]);
		editor.selection.set('pic');
		editor.cropOps.enter();
		const target = render(CropOverlay, { editor, scale: 1, mediaDataUrls: new Map() });
		return { editor, target };
	}

	it('renders the ghost, the frame and eight handles', () => {
		const { target } = enterCrop();

		expect(target.querySelector('[data-pptx-crop-overlay="true"]')).not.toBeNull();
		expect(target.querySelector('[data-pptx-crop-frame]')).not.toBeNull();
		const handles = [...target.querySelectorAll('[data-pptx-crop-handle]')];
		expect(handles.map((node) => node.getAttribute('data-pptx-crop-handle'))).toStrictEqual([
			'nw',
			'n',
			'ne',
			'e',
			'se',
			's',
			'sw',
			'w',
		]);
		expect(handles[0].getAttribute('aria-label')).toBe('Crop handle');
	});

	it('a left-handle drag crops the picture live', () => {
		const { editor, target } = enterCrop();
		const west = target.querySelector<HTMLElement>('[data-pptx-crop-handle="w"]');

		west?.dispatchEvent(
			new PointerEvent('pointerdown', { bubbles: true, button: 0, clientX: 0, clientY: 0 }),
		);
		window.dispatchEvent(new PointerEvent('pointermove', { clientX: 40, clientY: 0 }));
		window.dispatchEvent(new PointerEvent('pointerup', { clientX: 40, clientY: 0 }));
		flushSync();

		const pic = editor.elementById('pic');
		expect(pic?.x).toBeCloseTo(240);
		expect(pic?.cropLeft).toBeCloseTo(0.2);
		expect(editor.canUndo).toBeFalsy();
	});
});

describe('contextual ribbon customisation', () => {
	it('adds a chart title from the shared Chart Design menu', async () => {
		const chart: PptxElement = {
			id: 'c',
			type: 'chart',
			x: 20,
			y: 20,
			width: 300,
			height: 160,
			chartData: {
				chartType: 'bar',
				categories: ['A', 'B'],
				series: [{ name: 'Series', values: [3, 4] }],
			},
		};
		const editor = makeEditor([chart]);
		editor.selection.set('c');
		const root = render(ContextualTab, { tab: 'chartDesign', editor });
		const title = await vi.waitFor(() => {
			const item = root
				.querySelector('office-ui-menu-item[command="title"]')
				?.shadowRoot?.querySelector<HTMLElement>('[role="menuitemcheckbox"]');
			expect(item?.getAttribute('aria-checked')).toBe('false');
			return item!;
		});
		title.click();
		flushSync();
		expect(editor.activeElements[0]).toMatchObject({
			id: 'c',
			chartData: { style: { hasTitle: true } },
		});
		expect(editor.canUndo).toBe(true);
	});

	it('applies one width to both selected shapes without changing the picture', async () => {
		const editor = makeEditor([RECT, ELLIPSE, PICTURE]);
		editor.selection.setAll(['a', 'b']);
		const root = render(ContextualTab, { tab: 'shapeFormat', editor });
		const width = await vi.waitFor(() => {
			const field = root.querySelector<HTMLInputElement>(
				'[data-ribbon-control="shapeFormat.size.width"] input',
			);
			expect(field?.disabled).toBe(false);
			return field!;
		});
		width.value = '205';
		width.dispatchEvent(new Event('change'));
		flushSync();
		expect(editor.activeElements.map((element) => element.width)).toEqual([205, 205, 200]);
		expect(editor.canUndo).toBe(true);
	});
	it.each([
		{ tab: 'shapeFormat', group: 'arrange', ids: ['merge-shapes'], selection: ['a', 'b'] },
		{ tab: 'pictureFormat', group: 'size', ids: ['crop', 'crop-menu'], selection: ['pic'] },
	] as const)(
		'shows $tab controls by default and hides them on host request',
		({ tab, group, ids, selection }) => {
			const editor = makeEditor([RECT, ELLIPSE, PICTURE]);
			editor.selection.setAll([...selection]);
			const shown = render(ContextualTab, { tab, editor });
			const hidden = render(ContextualTab, { tab, editor, hiddenActions: ['mergeShapes', 'crop'] });
			for (const id of ids) {
				const selector = `[data-ribbon-group="${tab}.${group}"] [data-pptx-ribbon-control="${id}"]`;
				const shownButton = shown.querySelector<HTMLButtonElement>(selector);
				const hiddenButton = hidden.querySelector<HTMLButtonElement>(selector);
				expect(shownButton).toHaveProperty('disabled', false);
				expect(shownButton?.closest('[hidden]')).toBeNull();
				expect(hiddenButton?.closest('[hidden]')).toBeInstanceOf(HTMLElement);
			}
		},
	);
});
