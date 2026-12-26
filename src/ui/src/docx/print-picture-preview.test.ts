// @vitest-environment jsdom
// A picture's preview on the Print Layout pages: over the picture drawn there, and gone again.
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import {
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
} from './__fixtures__/picture-stories';
import { pictureAttrs, pictureOf } from './picture-format-commands';
import { endCropMode, handleCursor, startCropMode, turnMove } from './picture-crop-mode';
import { paintOnPages } from './print-picture-preview';

setUpEditors();

async function onPages() {
	const { view, picturePositions } = await openPackage(
		await packageOf({
			body: paragraph(pictureRun({ id: 1 })),
			bodyRels: imageRel('rId1', 'media/image1.png'),
			parts: { 'word/media/image1.png': noisePng(240, 120) },
		}),
	);
	const pos = picturePositions()[0]!;
	const node = view.state.doc.nodeAt(pos)!;
	const $pos = view.state.doc.resolve(pos);
	const element = document.createElement('div');
	const line = document.createElement('div');
	line.className = 'dve-print-line';
	line.dataset.blockId = String($pos.parent.attrs.id);
	const drawn = document.createElement('img');
	drawn.className = 'dve-print-picture';
	drawn.dataset.sourceStart = String($pos.parentOffset);
	Object.assign(drawn.style, { left: '12px', top: '3px', width: '240px', height: '120px' });
	const other = drawn.cloneNode() as HTMLElement;
	other.dataset.sourceStart = '99';
	line.append(drawn, other);
	element.append(line);
	document.body.append(element);
	const show = (partName: string) => {
		const undo: (() => void)[] = [];
		paintOnPages(
			{ view, pos },
			{
				node: node.type.create(pictureAttrs(node, { ...pictureOf(node), partName })),
				source: (part) => (part === 'preview' ? 'blob:preview' : undefined),
			},
			{ element, pictureUrl: () => 'blob:document', theme: undefined },
			undo,
		);
		return () => undo.forEach((step) => step());
	};
	return { line, drawn, other, show, view, pos, node };
}

describe('a picture preview on the pages', () => {
	it('stands in the place of the picture until it is taken away', async () => {
		const { line, drawn, other, show } = await onPages();
		const undo = show('preview');
		const shown = line.querySelector<HTMLElement>('.dve-print-picture-preview')!;
		expect(shown.getAttribute('src')).toBe('blob:preview');
		expect(shown.style).toMatchObject({ left: '12px', top: '3px', width: '240px' });
		// Not a picture of the document, for a press or a command that looks for one.
		expect(shown.dataset.sourceStart).toBeUndefined();
		expect(drawn.style.visibility).toBe('hidden');
		expect(other.style.visibility).toBe('');
		undo();
		expect(line.children).toHaveLength(2);
		expect(drawn.style.visibility).toBe('');
	});

	it('uses the images of the document for a look that needs no drawing', async () => {
		const { line, show } = await onPages();
		show('word/media/image1.png');
		expect(line.querySelector('.dve-print-picture-preview')!.getAttribute('src')).toBe(
			'blob:document',
		);
	});

	it('shows nothing where the pages do not have the picture', async () => {
		const { view, pos, node } = await onPages();
		const preview = { node, source: () => undefined };
		const element = document.createElement('div');
		const pages = { element, pictureUrl: () => undefined, theme: undefined };
		const undo: (() => void)[] = [];
		paintOnPages({ view, pos }, preview, pages, undo);
		paintOnPages({ view, pos }, preview, undefined, undo);
		expect(undo).toEqual([]);
	});
});

describe('Crop on the pages', () => {
	const crop = async () => {
		const pages = await onPages();
		const { drawn, line, view, pos } = pages;
		const element = line.parentElement!;
		const size = view.state.doc.nodeAt(pos)!.attrs;
		const [width, height] = [Number(size.widthPx), Number(size.heightPx)];
		// At a zoom of 150%.
		const rect = new DOMRect(30, 40, width * 1.5, height * 1.5);
		const onScreen = (picture: HTMLElement) => {
			Object.defineProperty(picture, 'offsetWidth', { value: width });
			Object.defineProperty(picture, 'offsetHeight', { value: height });
			picture.getBoundingClientRect = () => rect;
		};
		onScreen(drawn);
		expect(startCropMode(view, pos, element)).toBe(true);
		const overlay = () => document.querySelector<HTMLElement>('.dve-crop-overlay');
		return { ...pages, element, onScreen, overlay, size };
	};
	const drag = (dx: number) => {
		const point = (clientX: number) => ({ bubbles: true, button: 0, clientX, clientY: 0 });
		document
			.querySelector('.dve-crop-r')!
			.dispatchEvent(new PointerEvent('pointerdown', point(200)));
		document.dispatchEvent(new PointerEvent('pointermove', point(200 + dx)));
		document.dispatchEvent(new PointerEvent('pointerup', point(200 + dx)));
	};
	const cropOf = (view: EditorView, pos: number) =>
		pictureOf(view.state.doc.nodeAt(pos)!).pictureFill?.crop?.cropRight;

	it('has its handles over the picture there, and is one step to undo', async () => {
		const { view, pos, element, overlay, size } = await crop();
		expect(overlay()!.style.left).toBe('30px');
		expect(overlay()!.style.width).toBe(`${Number(size.widthPx) * 1.5}px`);
		expect(element.classList.contains('dve-print-cropping')).toBe(true);
		drag(-Number(size.widthPx) * 1.5 * 0.25);
		endCropMode();
		expect(cropOf(view, pos)).toBeCloseTo(0.25, 5);
		expect(overlay()).toBeNull();
		expect(element.classList.contains('dve-print-cropping')).toBe(false);
		undo(view.state, view.dispatch);
		expect(cropOf(view, pos)).toBeUndefined();
	});

	it('goes on over the picture drawn again, and ends when it is no longer drawn', async () => {
		const { view, pos, drawn, onScreen, overlay, size } = await crop();
		drag(-Number(size.widthPx) * 1.5 * 0.25);
		const again = drawn.cloneNode() as HTMLElement;
		onScreen(again);
		drawn.replaceWith(again);
		await Promise.resolve();
		expect(overlay()).not.toBeNull();
		again.remove();
		await Promise.resolve();
		expect(overlay()).toBeNull();
		expect(cropOf(view, pos)).toBeCloseTo(0.25, 5);
	});

	it('turns the handles with a rotated and flipped picture, and follows its sides', async () => {
		const { view, pos, line, drawn } = await onPages();
		view.dispatch(view.state.tr.setNodeAttribute(pos, 'transform', '{"rotation":90,"flipH":true}'));
		const { widthPx, heightPx } = view.state.doc.nodeAt(pos)!.attrs;
		const [width, height] = [Number(widthPx), Number(heightPx)];
		Object.defineProperty(drawn, 'offsetWidth', { value: width });
		Object.defineProperty(drawn, 'offsetHeight', { value: height });
		// The page turns the element itself: its box on the screen is as wide as the picture is high.
		drawn.getBoundingClientRect = () => new DOMRect(100, 50, height, width);
		expect(startCropMode(view, pos, line.parentElement!)).toBe(true);
		const overlay = document.querySelector<HTMLElement>('.dve-crop-overlay')!;
		expect(overlay.style.transform).toContain('rotate(90deg)');
		expect(Number.parseFloat(overlay.style.width)).toBeCloseTo(width);
		expect(Number.parseFloat(overlay.style.left)).toBeCloseTo(100 + (height - width) / 2);
		expect(Number.parseFloat(overlay.style.top)).toBeCloseTo(50 + (width - height) / 2);
		// Flipped and then turned a quarter, the picture's right side is the upper one on the screen.
		const right = overlay.querySelector<HTMLElement>('.dve-crop-r')!;
		expect(right.style.cursor).toBe('ns-resize');
		const point = (clientY: number) => ({ bubbles: true, button: 0, clientX: 0, clientY });
		right.dispatchEvent(new PointerEvent('pointerdown', point(50)));
		document.dispatchEvent(new PointerEvent('pointermove', point(50 + width / 4)));
		document.dispatchEvent(new PointerEvent('pointerup', point(50 + width / 4)));
		// What is left stays where it was: its centre moves down by half of what is gone.
		expect(Number.parseFloat(overlay.style.width)).toBeCloseTo(width * 0.75);
		expect(Number.parseFloat(overlay.style.top)).toBeCloseTo(50 + (width - height) / 2 + width / 8);
		endCropMode();
		expect(cropOf(view, pos)).toBeCloseTo(0.25, 5);
	});

	it('converts a move between the screen and the sides of a turned picture', () => {
		const transform = { rotation: 30, flipV: true };
		const there = turnMove(12, -5, transform, true);
		const back = turnMove(there.x, there.y, transform);
		expect(back.x).toBeCloseTo(12);
		expect(back.y).toBeCloseTo(-5);
		expect(handleCursor(['r'], {})).toBe('ew-resize');
		expect(handleCursor(['l', 't'], {})).toBe('nwse-resize');
		expect(handleCursor(['l', 't'], { flipH: true })).toBe('nesw-resize');
		expect(handleCursor(['b'], { rotation: 45 })).toBe('nesw-resize');
	});
});
