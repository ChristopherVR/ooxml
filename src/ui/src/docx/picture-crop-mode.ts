// Picture Format > Crop on the editing surface, as Word does it: black crop handles on the
// picture's sides and corners, the cropped-away part of the picture shown faded around them, and
// dragging the picture itself moving it under the crop. Enter, Escape, a click elsewhere or Crop
// again ends the mode and applies the crop as one undo step, keeping the picture's scale. On a Print
// Layout page the handles are over the picture as the page draws it.
import type { EditorView } from 'prosemirror-view';
import { isValidPictureCrop, pictureCropOf, uncroppedPictureSize } from 'ooxml-core/docx';
import { drawingField } from 'ooxml-core/docx/ui';
import type { CropInsets } from 'ooxml-core/geometry';
import { cssPictureUrl } from 'ooxml-core/opc';
import { focusView } from './focus-view';
import { isPictureNode, pictureOf, setPictureCropAt } from './picture-format-commands';
import { drawnPictures } from './print-float-locate';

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
	const frame = pages ? onPages(pages, view, pos) : view.nodeDOM(pos);
	if (
		!isPictureNode(node) ||
		(node.attrs.vmlFloat && !node.attrs.vmlPicture) ||
		!(frame instanceof HTMLElement)
	)
		return false;
	// A header's or note's own surface over a Print Layout page.
	if (!pages && frame.closest('[data-print-view]')) return false;
	const picture = pictureOf(node);
	const { rotation, flipH, flipV } = drawingField(node.attrs, 'transform') ?? {};
	// The box of a turned picture on a page is not that of its sides.
	if (pages && (rotation || flipH || flipV)) return false;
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
	overlay.append(ghost, cropWindow);
	const handles = HANDLES.map((sides) => {
		const handle = doc.createElement('span');
		handle.className = `dve-crop-handle dve-crop-${sides.join('')}`;
		handle.dataset.sides = sides.join('');
		overlay.append(handle);
		return handle;
	});
	// Inside the editor's shadow root, so its styles apply; fixed, so no ancestor clips it.
	const root = shownAs.getRootNode();
	(root instanceof ShadowRoot ? root : doc.body).append(overlay);
	pages?.classList.add('dve-print-cropping');

	const zoomOf = () =>
		shownAs.getBoundingClientRect().width / Math.max(1, shownAs.offsetWidth) || 1;
	const layout = () => {
		const box = shownAs.getBoundingClientRect();
		const zoom = zoomOf();
		// The frame still shows the starting crop; the overlay shows the one being dragged.
		const originX = box.left - start.cropLeft * whole.widthPx * zoom;
		const originY = box.top - start.cropTop * whole.heightPx * zoom;
		const left = originX + crop.cropLeft * whole.widthPx * zoom;
		const top = originY + crop.cropTop * whole.heightPx * zoom;
		Object.assign(overlay.style, {
			left: `${left}px`,
			top: `${top}px`,
			width: `${(1 - crop.cropLeft - crop.cropRight) * whole.widthPx * zoom}px`,
			height: `${(1 - crop.cropTop - crop.cropBottom) * whole.heightPx * zoom}px`,
		});
		for (const layer of [ghost, shown])
			Object.assign(layer.style, {
				left: `${originX - left}px`,
				top: `${originY - top}px`,
				width: `${whole.widthPx * zoom}px`,
				height: `${whole.heightPx * zoom}px`,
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
			crop = dragCrop(
				from,
				sides,
				(moveEvent.clientX - x) / zoom,
				(moveEvent.clientY - y) / zoom,
				whole,
			);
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
	// A page is drawn again after a change of the document, and emptied when it is scrolled away.
	const drawnAgain =
		pages &&
		new MutationObserver(() => {
			if (shownAs.isConnected) return;
			const next = view.state.doc.nodeAt(pos) === node ? onPages(pages, view, pos) : undefined;
			if (!next) return end(true);
			shownAs = next;
			layout();
		});
	drawnAgain?.observe(pages!, { childList: true, subtree: true });
	const end = (apply: boolean) => {
		if (active?.end !== end) return;
		active = undefined;
		overlay.remove();
		drawnAgain?.disconnect();
		pages?.classList.remove('dve-print-cropping');
		doc.removeEventListener('pointerdown', outside, true);
		doc.removeEventListener('keydown', keys, true);
		doc.defaultView?.removeEventListener('scroll', layout, true);
		doc.defaultView?.removeEventListener('resize', layout);
		const changed = (Object.values(KEY) as Array<keyof CropInsets>).some(
			(key) => Math.abs(crop[key] - start[key]) > 1e-6,
		);
		if (apply && changed && view.state.doc.nodeAt(pos) === node) setPictureCropAt(view, pos, crop);
		if (!view.isDestroyed) focusView(view);
	};
	doc.addEventListener('pointerdown', outside, true);
	doc.addEventListener('keydown', keys, true);
	doc.defaultView?.addEventListener('scroll', layout, true);
	doc.defaultView?.addEventListener('resize', layout);
	active = { pos, end };
	return true;
}
