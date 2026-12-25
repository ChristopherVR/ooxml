// @vitest-environment jsdom
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../on-demand-loader';
import { definePptxNotesPage } from './notes-page';

definePptxNotesPage(customElements);
// The page paints its pictures with code of its own; a load left running breaks the next file.
beforeAll(
	async () => void (await Promise.all([loadOnDemand(), import('../dom/notes-page-artwork')])),
	120_000,
);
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

/** A text box as the loader reads it from a file. */
const run = (text: string, style = {}) => ({ text, style });
const fileBox = (paragraph: object, runs: object[], text: string) => ({
	...box,
	id: 'notes-shape-40',
	text,
	textSegments: runs,
	locks: { txBox: true },
	rawXml: { 'p:txBody': { 'a:p': paragraph } },
});
const plainBox = () =>
	fileBox(
		{ 'a:r': [{ 'a:rPr': { '@_b': '1' }, 'a:t': 'Bold' }, { 'a:t': ' text' }] },
		[run('Bold', { bold: true, fontSize: 40 }), run(' text')],
		'Bold text',
	);

it('changes the text of a box that came with the file and keeps its look', async () => {
	const { kind, shape, events, settle } = mount([plainBox()]);
	await settle();
	press(kind('object'), 'Enter');
	const field = kind('object').querySelector('textarea')!;
	expect(field.value).toBe('Bold text');
	expect(field.style.fontSize).toBe('40px');
	field.value = 'Bolder text\nmore';
	field.blur();
	await settle();
	expect(events).toEqual(['objects']);
	expect(shape('notes-shape-40')).toMatchObject({
		text: 'Bolder text\nmore',
		textSegments: [
			run('Bold', { bold: true, fontSize: 40 }),
			run('er', { bold: true, fontSize: 40 }),
			run(' text'),
			{ text: '\n', isParagraphBreak: true },
			run('more'),
		],
	});
});

it('keeps the look between two paragraphs changed at once', async () => {
	const lines = [run('One'), run('\n'), run('Red', { color: '#ff0000' }), run('\n'), run('Two')];
	const { kind, shape, settle } = mount([
		fileBox([{ 'a:r': { 'a:t': 'One' } }], lines, 'One\nRed\nTwo'),
	]);
	await settle();
	press(kind('object'), 'Enter');
	const field = kind('object').querySelector('textarea')!;
	field.value = 'Ones\nRed\nTwos\nThree';
	field.blur();
	await settle();
	const { textSegments } = shape('notes-shape-40') as { textSegments: { text: string }[] };
	expect(textSegments.map(({ text }) => text).join('')).toBe('Ones\nRed\nTwos\nThree');
	expect(textSegments).toContainEqual(run('Red', { color: '#ff0000' }));
});

it.each(['One', 'Red\nTwo', 'New\nOne\nRed\nTwo', 'One\nTwo', '\nRed', 'One\n\nRed\nTwo'])(
	'has the same text in its runs after %j',
	async (text) => {
		const lines = [run('One'), run('\n'), run('Red', { bold: true }), run('\n'), run('Two')];
		const { kind, shape, settle } = mount([
			fileBox([{ 'a:r': { 'a:t': 'One' } }], lines, 'One\nRed\nTwo'),
		]);
		await settle();
		press(kind('object'), 'Enter');
		const field = kind('object').querySelector('textarea')!;
		field.value = text;
		field.blur();
		await settle();
		const { textSegments } = shape('notes-shape-40') as {
			textSegments: { text: string; style: object }[];
		};
		expect(textSegments.map((item) => item.text).join('')).toBe(text);
		expect(textSegments.filter((item) => 'bold' in item.style).map((item) => item.text)).toEqual(
			text.includes('Red') ? ['Red'] : [],
		);
	},
);

it('leaves an empty box of the file where it is when nothing is typed', async () => {
	const { kind, shape, events, settle } = mount([fileBox({}, [], '')]);
	await settle();
	press(kind('object'), 'Enter');
	kind('object').querySelector('textarea')!.blur();
	await settle();
	expect(events).toEqual([]);
	expect(shape('notes-shape-40')).toBeDefined();
});

it('says why the text of a box with more than plain text cannot be changed', async () => {
	const { kind, root, settle } = mount([fileBox({ 'a:fld': { 'a:t': '1' } }, [run('1')], '1')]);
	await settle();
	expect(kind('object').title).toContain('plain text');
	press(kind('object'), 'Enter');
	expect(kind('object').querySelector('textarea')).toBeNull();
	expect(root.querySelector('[role=status]')!.textContent).toContain('plain text');
});

it('zooms with the buttons and Ctrl and the wheel, and moves by page pixels at any zoom', async () => {
	const { root, kind, shape, settle } = mount();
	Object.defineProperties(root.querySelector('.viewport')!, {
		offsetWidth: { value: 720 + 32 },
		offsetHeight: { value: 960 + 32 },
	});
	const click = (action: string) =>
		root.querySelector<HTMLElement>(`[data-action=${action}]`)!.click();
	const zoom = () => root.querySelector('.zoom')!.textContent;
	click('zoom-fit');
	expect(zoom()).toBe('100%');
	click('zoom-in');
	expect(zoom()).toBe('125%');
	click('zoom-out');
	expect(zoom()).toBe('100%');
	const wheel = (deltaY: number, ctrlKey: boolean) => {
		const event = new WheelEvent('wheel', { deltaY, ctrlKey, bubbles: true, cancelable: true });
		root.querySelector('.sheet')!.dispatchEvent(event);
		return event.defaultPrevented;
	};
	expect(wheel(-100, false)).toBe(false);
	expect(zoom()).toBe('100%');
	expect(wheel(-100, true)).toBe(true);
	expect(zoom()).toBe('125%');
	for (let press = 0; press < 20; press++) click('zoom-in');
	expect(zoom()).toBe('400%');
	await settle();
	const node = kind('object');
	pointer(node, 'pointerdown', 0, 0);
	pointer(node, 'pointermove', 40, 80);
	pointer(node, 'pointerup', 40, 80);
	await settle();
	expect(shape('box')).toMatchObject({ x: 110, y: 720 });
	click('zoom-fit');
	expect(zoom()).toBe('100%');
});
