// Picture Format > Crop on the editing surface, as Word does it: black crop handles on the
// picture's sides and corners, the cropped-away part of the picture shown faded around them, and
// dragging the picture itself moving it under the crop. Enter, Escape, a click elsewhere or Crop
// again ends the mode and applies the crop as one undo step, keeping the picture's scale. On a Print
// Layout page the handles are over the picture as the page draws it. A rotated or flipped picture has
// them turned with it, and a drag follows its sides.
import type { EditorView } from 'prosemirror-view';
import {
	isValidPictureCrop,
	pictureCropOf,
	uncroppedPictureSize,
	type DrawingTransform,
} from 'ooxml-core/docx';
import { drawingField } from 'ooxml-core/docx/ui';
import type { CropInsets } from 'ooxml-core/geometry';
import { cssPictureUrl } from 'ooxml-core/opc';
import css from './styles/picture-crop.css?raw';
import { focusView } from './focus-view';
import { isPictureNode, pictureOf, setPictureCropAt } from './picture-format-commands';
import { drawnPictures } from './print-float-locate';
import { pictureTransformCss } from './picture-transform';

type Side = 'l' | 't' | 'r' | 'b';
const HANDLES: ReadonlyArray<readonly Side[]> = [
	['l', 't'],
	['t'],
	['r', 't'],
	['r'],
	['r', 'b'],
	['b'],
	['l', 'b'],
	['l'],
];
const KEY = { l: 'cropLeft', t: 'cropTop', r: 'cropRight', b: 'cropBottom' } as const;
/** The least a crop leaves showing, in CSS pixels. */
const MIN_PX = 8;

/**
 * Moves `sides` of `crop` by a pointer move of (dx, dy) CSS pixels on a picture whose whole size
 * is `whole`; with no sides, the picture moves under the crop. Returns `crop` when the move would
 * leave less than `MIN_PX` showing.
 */
export function dragCrop(
	crop: CropInsets,
	sides: readonly Side[],
	dx: number,
	dy: number,
	whole: { widthPx: number; heightPx: number },
): CropInsets {
	const fx = dx / Math.max(1, whole.widthPx);
	const fy = dy / Math.max(1, whole.heightPx);
	const next = { ...crop };
	if (!sides.length) {
		next.cropLeft -= fx;
		next.cropRight += fx;
		next.cropTop -= fy;
		next.cropBottom += fy;
	}
	if (sides.includes('l')) next.cropLeft += fx;
	if (sides.includes('r')) next.cropRight -= fx;
	if (sides.includes('t')) next.cropTop += fy;
	if (sides.includes('b')) next.cropBottom -= fy;
	const spanX = (1 - next.cropLeft - next.cropRight) * whole.widthPx;
	const spanY = (1 - next.cropTop - next.cropBottom) * whole.heightPx;
	return isValidPictureCrop(next) && spanX >= MIN_PX && spanY >= MIN_PX ? next : crop;
}

/** A move of the pointer along the sides of a turned picture (`inverse`), or back on the screen. */
export function turnMove(
	x: number,
	y: number,
	{ rotation = 0, flipH, flipV }: DrawingTransform,
	inverse = false,
): { x: number; y: number } {
	const angle = (inverse ? -rotation : rotation) * (Math.PI / 180);
	const [sx, sy] = [flipH ? -1 : 1, flipV ? -1 : 1];
	const [fromX, fromY] = inverse ? [x, y] : [x * sx, y * sy];
	const turnedX = fromX * Math.cos(angle) - fromY * Math.sin(angle);
	const turnedY = fromX * Math.sin(angle) + fromY * Math.cos(angle);
	return inverse ? { x: turnedX * sx, y: turnedY * sy } : { x: turnedX, y: turnedY };
}

/** The resize cursor of a handle on the screen, where the sides of a turned picture point elsewhere. */
export function handleCursor(sides: readonly Side[], transform: DrawingTransform): string {
	const x = sides.includes('l') ? -1 : sides.includes('r') ? 1 : 0;
	const y = sides.includes('t') ? -1 : sides.includes('b') ? 1 : 0;
	const at = turnMove(x, y, transform);
	const eighth = Math.round(Math.atan2(at.y, at.x) / (Math.PI / 4));
	return ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'][(eighth + 8) % 4]!;
}

/** The picture's image source, for the faded uncropped copy. */
function sourceOf(frame: HTMLElement): string | undefined {
	const img = frame instanceof HTMLImageElement ? frame : frame.querySelector('img');
	if (img?.src) return img.src;
	const image = frame.querySelector('image');
	return image?.getAttribute('href') ?? image?.getAttribute('xlink:href') ?? undefined;
}

let active: { pos: number; end: (apply: boolean) => void } | undefined;

/** Whether crop mode is on (for the picture at `pos`, when given). */
export function isCropping(pos?: number): boolean {
	return Boolean(active && (pos === undefined || active.pos === pos));
}

/** Ends crop mode, applying the crop. */
export function endCropMode(): void {
	active?.end(true);
}

/** The picture at `pos` as `pages` draws it, the one on screen where a table header repeats it. */
function onPages(pages: HTMLElement, view: EditorView, pos: number): HTMLElement | undefined {
	const drawn = drawnPictures(pages, view.state.doc, pos);
	const height = pages.ownerDocument.defaultView?.innerHeight ?? 0;
	return (
		drawn.find((element) => {
			const { top, bottom } = element.getBoundingClientRect();
			return bottom > 0 && top < height;
		}) ?? drawn[0]
	);
}

/**
 * Starts crop mode on the picture at `pos`, on `pages` when Print Layout shows them. Returns false
 * (nothing starts) when it is not a croppable picture that is shown there: the caller opens the
 * crop fields instead.
 */
export function startCropMode(view: EditorView, pos: number, pages?: HTMLElement): boolean {
	endCropMode();
	const node = view.state.doc.nodeAt(pos);
	const drawnFrame = () => (pages ? onPages(pages, view, pos) : view.nodeDOM(pos));
	const frame = drawnFrame();
	if (
		!isPictureNode(node) ||
		(node.attrs.vmlFloat && !node.attrs.vmlPicture) ||
		!(frame instanceof HTMLElement)
	)
		return false;
	const picture = pictureOf(node);
	const transform = drawingField(node.attrs, 'transform') ?? {};
	const { rotation = 0 } = transform;
	let shownAs: HTMLElement = frame;
	const start = pictureCropOf(picture);
	const whole = uncroppedPictureSize(picture);
	let crop = start;
	const doc = frame.ownerDocument;
	const overlay = doc.createElement('div');
	overlay.className = 'dve-crop-overlay';
	overlay.setAttribute('aria-hidden', 'true');
	const ghost = doc.createElement('div');
	ghost.className = 'dve-crop-ghost';
	// The window shows the picture as cropped now, at full strength, over the faded whole.
	const cropWindow = doc.createElement('div');
	cropWindow.className = 'dve-crop-window';
	const shown = doc.createElement('div');
	shown.className = 'dve-crop-shown';
	cropWindow.append(shown);
	const paint = cssPictureUrl(sourceOf(shownAs));
	for (const layer of [ghost, shown]) if (paint) layer.style.backgroundImage = paint;
	overlay.style.transform = pictureTransformCss(transform);
	const style = doc.createElement('style');
	style.textContent = css;
	overlay.append(style, ghost, cropWindow);
	const handles = HANDLES.map((sides) => {
		const handle = doc.createElement('span');
		handle.className = `dve-crop-handle dve-crop-${sides.join('')}`;
		handle.dataset.sides = sides.join('');
		handle.style.cursor = handleCursor(sides, transform);
		overlay.append(handle);
		return handle;
	});
	// Inside the editor's shadow root, so its styles apply; fixed, so no ancestor clips it.
	const root = shownAs.getRootNode();
	(root instanceof ShadowRoot ? root : doc.body).append(overlay);
	pages?.classList.add('dve-print-cropping');

	// The frame of the editing surface stays upright around a turned picture; a page turns the picture
	// itself, and its box on the screen is then the box around it. The centre is the same in both.
	const turned = pages ? Math.abs(rotation) * (Math.PI / 180) : 0;
	const zoomOf = () => {
		const { offsetWidth, offsetHeight } = shownAs;
		const width =
			Math.abs(Math.cos(turned)) * offsetWidth + Math.abs(Math.sin(turned)) * offsetHeight;
		return shownAs.getBoundingClientRect().width / Math.max(1, width) || 1;
	};
	const layout = () => {
		const box = shownAs.getBoundingClientRect();
		const zoom = zoomOf();
		const [wholeX, wholeY] = [whole.widthPx * zoom, whole.heightPx * zoom];
		const width = (1 - crop.cropLeft - crop.cropRight) * wholeX;
		const height = (1 - crop.cropTop - crop.cropBottom) * wholeY;
		// The frame still shows the starting crop; the overlay shows the one being dragged, whose
		// centre is this far from the frame's.
		const moved = (from: number, to: number, fromStart: number, toStart: number) =>
			(from - to - fromStart + toStart) / 2;
		const centre = turnMove(
			moved(crop.cropLeft, crop.cropRight, start.cropLeft, start.cropRight) * wholeX,
			moved(crop.cropTop, crop.cropBottom, start.cropTop, start.cropBottom) * wholeY,
			transform,
		);
		Object.assign(overlay.style, {
			left: `${box.left + (box.width - width) / 2 + centre.x}px`,
			top: `${box.top + (box.height - height) / 2 + centre.y}px`,
			width: `${width}px`,
			height: `${height}px`,
		});
		for (const layer of [ghost, shown])
			Object.assign(layer.style, {
				left: `${-crop.cropLeft * wholeX}px`,
				top: `${-crop.cropTop * wholeY}px`,
				width: `${wholeX}px`,
				height: `${wholeY}px`,
			});
	};
	layout();

	const drag = (sides: readonly Side[]) => (event: PointerEvent) => {
		if (event.button !== 0) return;
		event.preventDefault();
		event.stopPropagation();
		const zoom = zoomOf();
		const from = crop;
		const x = event.clientX;
		const y = event.clientY;
		const move = (moveEvent: PointerEvent) => {
			const by = turnMove(moveEvent.clientX - x, moveEvent.clientY - y, transform, true);
			crop = dragCrop(from, sides, by.x / zoom, by.y / zoom, whole);
			layout();
		};
		const up = () => {
			doc.removeEventListener('pointermove', move);
			doc.removeEventListener('pointerup', up);
		};
		doc.addEventListener('pointermove', move);
		doc.addEventListener('pointerup', up);
	};
	for (const handle of handles)
		handle.addEventListener('pointerdown', drag(handle.dataset.sides!.split('') as Side[]));
	overlay.addEventListener('pointerdown', (event) => {
		const handle = event.composedPath()[0];
		if (!(handle instanceof Element && handle.classList.contains('dve-crop-handle')))
			drag([])(event);
	});
	// Events from inside the editor's shadow root reach the document retargeted to its host.
	const outside = (event: PointerEvent) => {
		const path = event.composedPath();
		// Crop and its menu end or change the mode themselves.
		const command = path.some(
			(target) => target instanceof HTMLElement && target.dataset.pictureCrop !== undefined,
		);
		if (!path.includes(overlay) && !command) end(true);
	};
	const keys = (event: KeyboardEvent) => {
		if (event.key !== 'Enter' && event.key !== 'Escape') return;
		event.preventDefault();
		event.stopPropagation();
		end(true);
	};
	// A page is drawn again after a change of the document, and emptied when it is scrolled away. A
	// header, footer or note closes with its editor.
	const drawnAgain = new MutationObserver(() => {
		if (shownAs.isConnected) return;
		const next =
			!view.isDestroyed && view.state.doc.nodeAt(pos) === node ? drawnFrame() : undefined;
		if (!(next instanceof HTMLElement)) return end(true);
		shownAs = next;
		layout();
	});
	drawnAgain.observe(pages ?? root, { childList: true, subtree: true });
	const end = (apply: boolean) => {
		if (active?.end !== end) return;
		active = undefined;
		overlay.remove();
		drawnAgain.disconnect();
		pages?.classList.remove('dve-print-cropping');
		doc.removeEventListener('pointerdown', outside, true);
		doc.removeEventListener('keydown', keys, true);
		doc.defaultView?.removeEventListener('scroll', layout, true);
		doc.defaultView?.removeEventListener('resize', layout);
		const changed = (Object.values(KEY) as Array<keyof CropInsets>).some(
			(key) => Math.abs(crop[key] - start[key]) > 1e-6,
		);
		if (view.isDestroyed) return;
		if (apply && changed && view.state.doc.nodeAt(pos) === node) setPictureCropAt(view, pos, crop);
		focusView(view);
	};
	doc.addEventListener('pointerdown', outside, true);
	doc.addEventListener('keydown', keys, true);
	doc.defaultView?.addEventListener('scroll', layout, true);
	doc.defaultView?.addEventListener('resize', layout);
	active = { pos, end };
	return true;
}
