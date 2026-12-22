// @vitest-environment jsdom
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../on-demand-loader';
import { definePptxNotesPage } from './notes-page';

definePptxNotesPage(customElements);
beforeAll(async () => void (await loadOnDemand()), 120_000);
afterEach(() => document.body.replaceChildren());

/** Without a notes placeholder, a loose text box may be the notes of an older deck. */
const body = {
	id: 'body',
	type: 'text',
	placeholderType: 'body',
	x: 72,
	y: 480,
	width: 576,
	height: 180,
};
const box = { id: 'box', type: 'text', x: 100, y: 700, width: 200, height: 40, text: 'Box' };

/** A page whose host applies what it reports, as every binding does. */
function mount(shapes: object[] = [box], canEdit = true) {
	const view = document.createElement('pptx-ui-notes-page');
	const events: string[] = [];
	const closed = vi.fn();
	const patch = (index: number, change: Partial<PptxSlide>) => {
		const slides = view.state!.slides.map((item, i) =>
			i === index ? { ...item, ...change } : item,
		);
		view.state = { ...view.state!, slides };
	};
	view.addEventListener('notes-page-change', (event) => {
		const { slideIndex, notes, segments } = (event as CustomEvent).detail;
		events.push('notes');
		patch(slideIndex, { notes, notesSegments: segments });
	});
	view.addEventListener('notes-page-objects', (event) => {
		const { slideIndex, notesShapes } = (event as CustomEvent).detail;
		events.push('objects');
		patch(slideIndex, { notesShapes });
	});
	view.addEventListener('notes-page-close', closed);
	view.state = {
		slides: [
			{
				id: 's1',
				rId: '',
				slideNumber: 1,
				elements: [],
				notes: 'Notes',
				notesShapes: [body, ...shapes],
			},
		] as unknown as PptxSlide[],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		notesSize: { width: 720, height: 960 },
		canEdit,
	};
	document.body.append(view);
	const root = view.shadowRoot!;
	const objects = () => [...root.querySelectorAll<HTMLElement>('.object')];
	return {
		view,
		root,
		events,
		closed,
		objects,
		kind: (name: string) => objects().find(({ dataset }) => dataset.kind === name)!,
		boxes: () =>
			view.state!.slides[0]!.notesShapes!.filter(
				({ id, placeholderType }) => id.startsWith('notes-added-') && !placeholderType,
			),
		shape: (id: string) => view.state!.slides[0]!.notesShapes?.find((item) => item.id === id),
		settle: async () => void (await view.updateComplete),
	};
}

const press = (target: Element, key: string, init: KeyboardEventInit = {}) =>
	target.dispatchEvent(
		new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true, ...init }),
	);

const pointer = (target: Element, type: string, clientX: number, clientY: number) =>
	target.dispatchEvent(
		Object.assign(new MouseEvent(type, { bubbles: true, button: 0, clientX, clientY }), {
			pointerId: 1,
		}),
	);

it('offers the objects, the slide picture and the notes, and nothing to a reader', async () => {
	const page = mount();
	await page.settle();
	expect(page.objects().map(({ dataset }) => dataset.kind)).toEqual(['object', 'slide', 'notes']);
	const reader = mount([box], false);
	await reader.settle();
	expect(reader.objects()).toEqual([]);
});

it('moves, sizes and deletes an object with the keyboard, one report each', async () => {
	const { kind, shape, events, settle } = mount();
	await settle();
	press(kind('object'), 'ArrowRight');
	await settle();
	expect(shape('box')).toMatchObject({ x: 108, y: 700, width: 200 });
	press(kind('object'), 'ArrowDown', { shiftKey: true });
	await settle();
	expect(shape('box')).toMatchObject({ x: 108, height: 48 });
	press(kind('object'), 'Delete');
	await settle();
	expect(shape('box')).toBeUndefined();
	expect(events).toEqual(['objects', 'objects', 'objects']);
});

it('keeps the slide picture and the notes on the page', async () => {
	const { kind, shape, settle } = mount();
	await settle();
	press(kind('slide'), 'Delete');
	press(kind('notes'), 'Backspace');
	await settle();
	expect(kind('slide')).toBeDefined();
	expect(kind('notes')).toBeDefined();
	expect(shape('box')).toBeDefined();
});

it('drags an object in one step, and gives a drag up on Escape', async () => {
	const { kind, shape, events, closed, settle } = mount();
	await settle();
	const node = kind('object');
	pointer(node, 'pointerdown', 10, 10);
	pointer(node, 'pointermove', 5, 5);
	pointer(node, 'pointermove', 0, 0);
	expect(events).toEqual([]);
	pointer(node, 'pointerup', 0, 0);
	await settle();
	expect(events).toEqual(['objects']);
	expect(shape('box')!.x).toBeLessThan(100);

	const { left } = node.style;
	pointer(node, 'pointerdown', 10, 10);
	pointer(node, 'pointermove', 0, 0);
	press(node, 'Escape');
	expect(closed).not.toHaveBeenCalled();
	expect(node.style.left).toBe(left);
	pointer(node, 'pointerup', 0, 0);
	expect(events).toEqual(['objects']);
	press(node, 'Escape');
	expect(closed).toHaveBeenCalledOnce();
});

it('adds a text box to type in, and removes one left empty', async () => {
	const { root, boxes, settle } = mount();
	await settle();
	const add = root.querySelector<HTMLElement>('[data-action="add-text-box"]')!;
	add.click();
	await settle();
	const field = root.querySelector('textarea')!;
	field.value = 'Typed';
	field.blur();
	await settle();
	expect(boxes()).toMatchObject([{ text: 'Typed' }]);
	add.click();
	await settle();
	root.querySelector('textarea')!.blur();
	await settle();
	expect(boxes()).toHaveLength(1);
});

it('reports typed notes before a change to an object, and a text box on close', async () => {
	const { view, root, events, boxes, kind, settle } = mount();
	await settle();
	const notes = root.querySelector<HTMLElement>('.notes')!;
	notes.innerHTML = '<div>More</div>';
	notes.dispatchEvent(new Event('input', { bubbles: true }));
	press(kind('object'), 'ArrowLeft');
	await settle();
	expect(events).toEqual(['notes', 'objects']);
	root.querySelector<HTMLElement>('[data-action="add-text-box"]')!.click();
	await settle();
	root.querySelector('textarea')!.value = 'Last words';
	view.commitNotes();
	expect(boxes()).toMatchObject([{ text: 'Last words' }]);
});

it('lets the editor undo when the focus is on an object, not in the text', async () => {
	const { root, kind, settle } = mount();
	await settle();
	const heard = vi.fn();
	document.addEventListener('keydown', heard);
	press(root.querySelector('.notes')!, 'z', { ctrlKey: true });
	expect(heard).not.toHaveBeenCalled();
	press(kind('object'), 'z', { ctrlKey: true });
	expect(heard).toHaveBeenCalledOnce();
	document.removeEventListener('keydown', heard);
});
